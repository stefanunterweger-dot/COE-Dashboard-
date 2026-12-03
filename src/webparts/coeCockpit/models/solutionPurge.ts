import { AadHttpClientFactory } from '@microsoft/sp-http';
import { DataverseError, DataverseService } from '../services/DataverseService';
import { adminRequest, DirectActionError, POWERAPPS_RESOURCE } from '../services/DirectActionService';
import { IRunDeps, runLoggedAction } from '../services/actionRunner';
import { IRecord } from './ITableConfig';
import { connectionDeleteRequest, IConnVerdict, verifyConnections } from './connections';
import { ACTIVE_SOLUTION_ID, CDS_DEFAULT_NAME, DEFAULT_SOLUTION_ID, ISolCandidate, protectedSolution, usageCutoff } from './solutionCleanup';

/**
 * „Solution gesamt löschen (inkl. Inhalt)“ – Live-Vorschau und Ausführung im Webpart mit dem delegierten Token der angemeldeten Person
 * (Funktionen wie RetrieveDependenciesForDelete und Metadaten-DELETEs gibt es im Dataverse-Connector eines Flows nicht).
 *
 * Grundsatz: im Zweifel nie löschen. Was sich nicht sicher prüfen lässt, sperrt die ganze Solution („nicht prüfbar“).
 *  - Verwaltet: Deinstallation über UninstallSolutionAsync (Microsoft entfernt die Komponenten samt Daten), nur ohne Abhängigkeiten.
 *  - Nicht verwaltet: Das Löschen der Solution allein entfernt keinen Inhalt – das Cockpit löscht die Komponenten, die nur zu dieser
 *    Solution gehören, nicht verwaltet sind, einen bekannten Löschweg haben und von nichts außerhalb verwendet werden; danach die Solution.
 *  - Vorschau-Plan mit Hash; die Ausführung prüft alles neu und bricht ab, wenn sich etwas geändert hat.
 */

/** Vorlagen-ID der Sicherheitsrolle „Systemadministrator“ (in jedem Environment gleich) */
export const SYSADMIN_TEMPLATE = '627090ff-40a3-4053-8790-584edc5be201';
/** Mehr Komponenten = zu groß für das Cockpit (bitte manuell) */
export const MAX_COMPONENTS = 300;
/** Höchstdauer der Deinstallation (Microsofts Auftrag läuft danach weiter) */
export const UNINSTALL_MAX_MS = 30 * 60000;
const POWERAPPS_ADMIN = 'https://api.powerapps.com/providers/Microsoft.PowerApps/scopes/admin/environments';

export type PurgeKind = 'flow' | 'canvas' | 'appmodule' | 'sitemap' | 'form' | 'view' | 'chart' | 'envvalue' | 'envdef' | 'connref'
  | 'relationship' | 'column' | 'table' | 'choice' | 'webresource' | 'role';
/** Löschreihenfolge (abhängige Komponenten zuerst, die Solution selbst zuletzt) */
export const PURGE_ORDER: PurgeKind[] = ['flow', 'canvas', 'appmodule', 'sitemap', 'form', 'view', 'chart', 'envvalue', 'envdef', 'connref',
  'relationship', 'column', 'table', 'choice', 'webresource', 'role'];
export const KIND_LABEL: { [k in PurgeKind]: [string, string] } = {
  flow: ['Flow', 'Flows'], canvas: ['App', 'Apps'], appmodule: ['Model-driven App', 'Model-driven Apps'], sitemap: ['Sitemap', 'Sitemaps'],
  form: ['Formular', 'Formulare'], view: ['Ansicht', 'Ansichten'], chart: ['Diagramm', 'Diagramme'],
  envvalue: ['Umgebungsvariablen-Wert', 'Umgebungsvariablen-Werte'], envdef: ['Umgebungsvariable', 'Umgebungsvariablen'],
  connref: ['Verbindungsreferenz', 'Verbindungsreferenzen'], relationship: ['Beziehung', 'Beziehungen'], column: ['Spalte', 'Spalten'],
  table: ['Tabelle', 'Tabellen'], choice: ['Auswahl', 'Auswahlen'], webresource: ['Webressource', 'Webressourcen'], role: ['Sicherheitsrolle', 'Sicherheitsrollen']
};

/** Komponententypen (solutioncomponent.componenttype) – Anzeige */
const TYPE_NAME: { [t: number]: string } = {
  1: 'Tabelle', 2: 'Spalte', 3: 'Beziehung', 9: 'Auswahl', 10: 'Beziehung', 14: 'Tabellenschlüssel', 20: 'Sicherheitsrolle', 24: 'Formular',
  26: 'Ansicht', 29: 'Prozess', 31: 'Bericht', 36: 'E-Mail-Vorlage', 44: 'Duplikaterkennungsregel', 59: 'Diagramm', 60: 'Formular', 61: 'Webressource',
  62: 'Sitemap', 63: 'Verbindungsrolle', 65: 'Hierarchieregel', 66: 'Benutzerdefiniertes Steuerelement', 70: 'Feldsicherheitsprofil', 80: 'Model-driven App',
  90: 'Plug-in-Typ', 91: 'Plug-in-Assembly', 92: 'Plug-in-Schritt', 93: 'Plug-in-Schrittbild', 95: 'Dienstendpunkt', 150: 'Routingregel', 152: 'SLA',
  161: 'Mobile-Offline-Profil', 300: 'Canvas App', 371: 'Connector', 372: 'Connector', 380: 'Umgebungsvariable', 381: 'Umgebungsvariablen-Wert',
  400: 'KI-Projekttyp', 401: 'KI-Modell', 402: 'KI-Konfiguration'
};
const WORKFLOW_CATEGORY: { [c: number]: string } = {
  0: 'Klassischer Workflow', 1: 'Dialog', 2: 'Geschäftsregel', 3: 'Aktion', 4: 'Geschäftsprozessfluss', 5: 'Cloud-Flow', 6: 'Desktop Flow', 7: 'KI-Flow', 9: 'Flow'
};
/** Prozess-Kategorien mit Löschweg: klassischer Workflow, Aktion, Cloud-Flow */
const DELETABLE_CATEGORIES = [0, 3, 5];

export interface IPurgeComponent {
  kind: PurgeKind;
  type: number;
  objectId: string;
  name: string;
  /** logischer Name der Tabelle (Tabellen, Spalten, Formulare, Ansichten, Diagramme) */
  table?: string;
  /** MetadataId der Tabelle (Spalten) */
  tableId?: string;
  /** Entity-Set (Tabellen – Datenstand) */
  entitySet?: string;
  /** Flow/Workflow eingeschaltet (vor dem Löschen ausschalten) */
  on?: boolean;
}

export interface IPurgeKeep { name: string; typeName: string; reason: string }
export interface IPurgeConnection { name: string; connector: string; reference: string }

/** ready = löschbar; blocked = gesperrt (Gründe); gone = nicht mehr vorhanden; norole = Systemadministrator fehlt; error = nicht prüfbar */
export type PurgeState = 'ready' | 'blocked' | 'gone' | 'norole' | 'error';

export interface IPurgePlan {
  candidate: ISolCandidate;
  state: PurgeState;
  /** Sperrgründe (leer = löschbar) */
  blocks: string[];
  /** in Löschreihenfolge (nicht verwaltet) bzw. Inhalt, den die Deinstallation entfernt (verwaltet) */
  deletes: IPurgeComponent[];
  keeps: IPurgeKeep[];
  warnings: string[];
  /** Datensätze in Tabellen, die mitgelöscht werden (-1 = unbekannt) */
  records: number;
  connections: IPurgeConnection[];
  hash: string;
  version: string;
  modifiedOn: string;
  componentCount: number;
  checkedAt: Date;
}

export interface IPurgeContext {
  factory: AadHttpClientFactory;
  /** CoE-Dataverse (App-Starts, Nachziehen des Inventars, Verbindungsprüfung) */
  coe: DataverseService;
  months: number;
  launchesTracked: boolean | undefined;
  /** Dataverse-Dienst je Environment-URL */
  env: (url: string) => DataverseService;
}

interface IPage { value?: IRecord[]; '@odata.nextLink'?: string }
const str = (v: unknown): string => (v === null || v === undefined ? '' : String(v));
const errText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
const enc = encodeURIComponent;
const lit = (s: string): string => s.replace(/'/g, "''");
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const day = (iso: string): string => (iso ? new Date(iso).toLocaleDateString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' }) : '');
const labelOf = (v: unknown): string => {
  const l = v as { UserLocalizedLabel?: { Label?: string } } | undefined;
  return (l && l.UserLocalizedLabel && l.UserLocalizedLabel.Label) || '';
};

async function pool<T>(items: T[], size: number, fn: (item: T) => Promise<void>): Promise<void> {
  let next = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length) {
      const i = next++;
      await fn(items[i]);
    }
  };
  const workers: Promise<void>[] = [];
  for (let w = 0; w < Math.min(size, items.length); w++) {
    workers.push(worker());
  }
  await Promise.all(workers);
}

function chunks<T>(items: T[], size: number): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < items.length; i += size) {
    out.push(items.slice(i, i + size));
  }
  return out;
}

/** Einfacher, stabiler Hash (djb2) für den Vorschau-Plan */
function hashOf(text: string): string {
  let h = 5381;
  for (let i = 0; i < text.length; i++) {
    h = ((h << 5) + h + text.charCodeAt(i)) | 0;
  }
  return (h >>> 0).toString(16);
}

/** Abhängigkeiten aus RetrieveDependenciesFor… (Web API liefert „value“, ältere Antworten „EntityCollection“) */
function dependencyRows(res: unknown): IRecord[] {
  const r = res as { value?: IRecord[]; EntityCollection?: { Entities?: IRecord[] } | IRecord[] } | undefined;
  if (!r) {
    return [];
  }
  if (Array.isArray(r.value)) {
    return r.value;
  }
  if (Array.isArray(r.EntityCollection)) {
    return r.EntityCollection;
  }
  return (r.EntityCollection && r.EntityCollection.Entities) || [];
}

/** Eintrag im Vorschau-Text: „2 Flows“ */
function countText(n: number, kind: PurgeKind): string {
  return `${n} ${KIND_LABEL[kind][n === 1 ? 0 : 1]}`;
}

/** Kurztext „wird gelöscht: 1 Flow, 1 App, 1 Tabelle (42 Datensätze) …“ */
export function planSummary(plan: IPurgePlan): string {
  const parts: string[] = [];
  PURGE_ORDER.forEach(k => {
    const n = plan.deletes.filter(d => d.kind === k).length;
    if (n) {
      parts.push(k === 'table' && plan.records > 0 ? `${countText(n, k)} (${plan.records.toLocaleString('de-AT')} Datensätze)` : countText(n, k));
    }
  });
  return parts.length ? parts.join(', ') : 'nur der Solution-Container';
}

interface IComp {
  type: number;
  objectId: string;
  behavior: number;
  name: string;
  typeName: string;
  kind?: PurgeKind;
  /** bleibt – Grund */
  keep?: string;
  /** nicht prüfbar – sperrt */
  unreadable?: string;
  /** Typ ohne Löschweg */
  unsupported?: boolean;
  managed?: boolean;
  table?: string;
  tableId?: string;
  entitySet?: string;
  /** eigene Tabelle (benutzerdefiniert, nicht verwaltet, mit allen Unterkomponenten) */
  ownTable?: boolean;
  /** Tabelle laut Metadaten benutzerdefiniert */
  custom?: boolean;
  on?: boolean;
  modified?: string;
  category?: number;
  connectionId?: string;
  connector?: string;
}

/** Datensatz-Komponenten: Entity-Set, Schlüssel, Spalten */
const RECORD_TYPES: { [type: number]: { set: string; pk: string; select: string[]; kind: PurgeKind } } = {
  29: { set: 'workflows', pk: 'workflowid', select: ['name', 'category', 'statecode', 'ismanaged', 'modifiedon'], kind: 'flow' },
  300: { set: 'canvasapps', pk: 'canvasappid', select: ['name', 'displayname', 'ismanaged'], kind: 'canvas' },
  80: { set: 'appmodules', pk: 'appmoduleid', select: ['name', 'uniquename', 'ismanaged'], kind: 'appmodule' },
  62: { set: 'sitemaps', pk: 'sitemapid', select: ['sitemapname', 'ismanaged'], kind: 'sitemap' },
  60: { set: 'systemforms', pk: 'formid', select: ['name', 'objecttypecode', 'ismanaged'], kind: 'form' },
  24: { set: 'systemforms', pk: 'formid', select: ['name', 'objecttypecode', 'ismanaged'], kind: 'form' },
  26: { set: 'savedqueries', pk: 'savedqueryid', select: ['name', 'returnedtypecode', 'ismanaged'], kind: 'view' },
  59: { set: 'savedqueryvisualizations', pk: 'savedqueryvisualizationid', select: ['name', 'primaryentitytypecode', 'ismanaged'], kind: 'chart' },
  61: { set: 'webresourceset', pk: 'webresourceid', select: ['name', 'displayname', 'ismanaged'], kind: 'webresource' },
  380: { set: 'environmentvariabledefinitions', pk: 'environmentvariabledefinitionid', select: ['schemaname', 'displayname', 'ismanaged'], kind: 'envdef' },
  381: { set: 'environmentvariablevalues', pk: 'environmentvariablevalueid', select: ['schemaname', 'ismanaged'], kind: 'envvalue' },
  20: { set: 'roles', pk: 'roleid', select: ['name', 'ismanaged'], kind: 'role' }
};
const CONNREF = { set: 'connectionreferences', pk: 'connectionreferenceid', select: ['connectionreferencelogicalname', 'connectionreferencedisplayname', 'connectionid', 'connectorid', 'ismanaged'] };
const SET_OF: { [k in PurgeKind]?: string } = {
  flow: 'workflows', canvas: 'canvasapps', appmodule: 'appmodules', sitemap: 'sitemaps', form: 'systemforms', view: 'savedqueries',
  chart: 'savedqueryvisualizations', envvalue: 'environmentvariablevalues', envdef: 'environmentvariabledefinitions', connref: 'connectionreferences',
  relationship: 'RelationshipDefinitions', table: 'EntityDefinitions', choice: 'GlobalOptionSetDefinitions', webresource: 'webresourceset', role: 'roles'
};

function isNeutral(sol: IRecord | undefined): boolean {
  if (!sol) {
    return false;
  }
  const id = str(sol.solutionid).toLowerCase();
  const u = str(sol.uniquename).toLowerCase();
  return id === DEFAULT_SOLUTION_ID || id === ACTIVE_SOLUTION_ID || u === 'default' || u === 'active' || u === 'basic'
    || str(sol.friendlyname).toLowerCase() === CDS_DEFAULT_NAME.toLowerCase();
}

/**
 * Live-Vorschau für eine Solution: Zugriff, Rolle, Sperren, Komponenten, Mitgliedschaft, Verwendung von außen, Datenstand, Warnungen.
 * Wirft nicht – Fehler stehen als „nicht prüfbar“ im Plan (state 'error' bzw. Sperrgrund).
 */
export async function previewPurge(ctx: IPurgeContext, c: ISolCandidate, onStep?: (text: string) => void): Promise<IPurgePlan> {
  const plan: IPurgePlan = {
    candidate: c, state: 'ready', blocks: [], deletes: [], keeps: [], warnings: [], records: 0, connections: [], hash: '',
    version: '', modifiedOn: '', componentCount: 0, checkedAt: new Date()
  };
  try {
    await buildPlan(ctx, c, plan, t => { if (onStep) { onStep(t); } });
  } catch (e) {
    plan.state = 'error';
    plan.blocks.push(`Nicht prüfbar: ${errText(e)}`);
  }
  if (plan.state === 'ready' && plan.blocks.length) {
    plan.state = 'blocked';
  }
  return plan;
}

async function buildPlan(ctx: IPurgeContext, c: ISolCandidate, plan: IPurgePlan, step: (t: string) => void): Promise<void> {
  const block = (t: string): void => { if (plan.blocks.indexOf(t) < 0) { plan.blocks.push(t); } };
  const warn = (t: string): void => { if (plan.warnings.indexOf(t) < 0) { plan.warnings.push(t); } };
  if (c.blocked) {
    plan.state = 'error';
    block(c.blocked);
    return;
  }
  const svc = ctx.env(c.envUrl);
  const cut = usageCutoff(ctx.months).getTime();
  const recent = (iso: string): boolean => !!iso && Date.parse(iso) >= cut;

  // 1. Zugriff und Rolle „Systemadministrator“ (direkt zugewiesen)
  step('Zugriff prüfen …');
  let userId = '';
  try {
    userId = str((await svc.whoAmI()).UserId);
  } catch (e) {
    plan.state = 'error';
    block(`Kein Zugriff auf das Environment: ${errText(e)}`);
    return;
  }
  try {
    const roles = await svc.raw<IPage>(`systemusers(${userId})/systemuserroles_association?$select=roleid,name&$filter=${enc(`_roletemplateid_value eq ${SYSADMIN_TEMPLATE}`)}`);
    if (!(roles.value || []).length) {
      plan.state = 'norole';
      block('Dir fehlt in diesem Environment die Sicherheitsrolle „Systemadministrator“ – ohne sie lässt sich nicht sicher prüfen und löschen.');
      return;
    }
  } catch (e) {
    plan.state = 'error';
    block(`Sicherheitsrolle im Environment nicht prüfbar: ${errText(e)}`);
    return;
  }

  // 2. Solution live
  step('Solution prüfen …');
  let sol: IRecord;
  try {
    sol = await svc.raw<IRecord>(`solutions(${c.envSolutionId})?$select=solutionid,uniquename,friendlyname,ismanaged,isvisible,version,modifiedon,_parentsolutionid_value`
      + '&$expand=publisherid($select=uniquename,friendlyname)');
  } catch (e) {
    if (e instanceof DataverseError && e.status === 404) {
      // Gegenprobe über den Namen: dieselbe Solution mit anderer ID wäre ein Widerspruch zum CoE – dann nichts tun
      const same = await svc.raw<IPage>(`solutions?$select=solutionid&$filter=${enc(`uniquename eq '${lit(c.uniqueName)}'`)}&$top=1`);
      if ((same.value || []).length) {
        plan.state = 'error';
        block('Die Solution hat im Environment eine andere ID als im CoE erfasst – bitte das CoE-Inventar prüfen (nichts gelöscht).');
        return;
      }
      plan.state = 'gone';
      plan.hash = 'gone';
      warn('Die Solution ist im Environment nicht mehr vorhanden (bereits gelöscht) – beim Ausführen wird nur das CoE-Inventar nachgezogen.');
      return;
    }
    throw e;
  }
  const uniq = str(sol.uniquename);
  const pub = (sol.publisherid || {}) as IRecord;
  plan.version = str(sol.version);
  plan.modifiedOn = str(sol.modifiedon);
  if (uniq.toLowerCase() !== c.uniqueName.toLowerCase()) {
    block(`Der Name der Solution im Environment („${uniq}“) passt nicht zum CoE („${c.uniqueName}“).`);
  }
  const prot = protectedSolution(uniq, str(sol.friendlyname), str(pub.friendlyname)) || (/^microsoft/i.test(str(pub.uniquename)) ? 'Herausgeber Microsoft' : undefined);
  if (prot) {
    block(`Geschützt: ${prot}.`);
  }
  if (sol.isvisible === false) {
    block('Unsichtbare System-Solution.');
  }
  const managed = sol.ismanaged === true;
  if (managed !== c.managed) {
    block('„Verwaltet“ stimmt nicht mit dem CoE überein – bitte die Liste neu laden.');
  }
  if (str(sol._parentsolutionid_value)) {
    block('Die Solution ist ein Patch – Patches nur zusammen mit ihrer Basis-Solution entfernen (manuell).');
  }
  if (!plan.modifiedOn) {
    block('Änderungsdatum der Solution nicht lesbar.');
  } else if (recent(plan.modifiedOn)) {
    block(`Die Solution wurde am ${day(plan.modifiedOn)} geändert – jünger als ${ctx.months} Monate.`);
  }
  const [patches, upgrade] = await Promise.all([
    svc.raw<IPage>(`solutions?$select=solutionid,uniquename&$filter=${enc(`_parentsolutionid_value eq ${c.envSolutionId}`)}&$top=5`),
    svc.raw<IPage>(`solutions?$select=solutionid&$filter=${enc(`uniquename eq '${lit(`${uniq}_Upgrade`)}'`)}&$top=1`)
  ]);
  if ((patches.value || []).length) {
    block(`Zur Solution gibt es Patches (${(patches.value || []).map(p => str(p.uniquename)).join(', ')}) – bitte manuell zusammenführen bzw. entfernen.`);
  }
  if ((upgrade.value || []).length) {
    block(`Ein Upgrade der Solution ist ausstehend („${uniq}_Upgrade“) – erst abschließen.`);
  }

  // 3. Komponenten
  step('Komponenten lesen …');
  const listed = await svc.queryAll('solutioncomponents', ['solutioncomponentid', 'componenttype', 'objectid', 'rootcomponentbehavior', 'ismetadata'],
    `_solutionid_value eq ${c.envSolutionId}`, MAX_COMPONENTS + 1);
  plan.componentCount = listed.records.length;
  if (listed.truncated || listed.records.length > MAX_COMPONENTS) {
    block(`Zu groß: mehr als ${MAX_COMPONENTS} Komponenten – bitte manuell löschen.`);
    return;
  }
  const comps: IComp[] = listed.records.map(r => ({
    type: Number(r.componenttype), objectId: str(r.objectid).toLowerCase(), behavior: Number(r.rootcomponentbehavior || 0), name: '', typeName: TYPE_NAME[Number(r.componenttype)] || ''
  })).filter(x => GUID_RE.test(x.objectId));
  if (comps.length < listed.records.length) {
    block('Mindestens eine Komponente hat keine lesbare ID – nicht prüfbar.');
  }

  // Namen/Typnamen und Tabelle (Spalten) aus der Komponentenübersicht – tolerant
  const summary: { [id: string]: { name: string; typeName: string; table: string } } = {};
  try {
    const rows = await svc.query('msdyn_solutioncomponentsummaries', ['msdyn_objectid', 'msdyn_componenttypename', 'msdyn_displayname', 'msdyn_name', 'msdyn_primaryentityname'],
      `msdyn_solutionid eq ${c.envSolutionId}`, 2000);
    rows.forEach(r => {
      summary[str(r.msdyn_objectid).toLowerCase()] = {
        name: str(r.msdyn_displayname) || str(r.msdyn_name), typeName: str(r.msdyn_componenttypename), table: str(r.msdyn_primaryentityname).toLowerCase()
      };
    });
  } catch {
    // ohne Übersicht: Namen aus den Tabellen; Spalten ohne Tabellenangabe sind dann nicht prüfbar
  }
  // Dynamische Typnummern (Verbindungsreferenz, Copilot …)
  const dynTypes = comps.map(x => x.type).filter((t, i, a) => t >= 10000 && a.indexOf(t) === i);
  const dyn: { [t: number]: string } = {};
  if (dynTypes.length) {
    try {
      const defs = await svc.query('solutioncomponentdefinitions', ['solutioncomponenttype', 'primaryentityname'], dynTypes.map(t => `solutioncomponenttype eq ${t}`).join(' or '), 200);
      defs.forEach(d => { dyn[Number(d.solutioncomponenttype)] = str(d.primaryentityname).toLowerCase(); });
    } catch {
      // unbekannte Typen bleiben unbekannt (sperren, falls exklusiv)
    }
  }
  comps.forEach(x => {
    const s = summary[x.objectId];
    x.name = (s && s.name) || '';
    x.typeName = x.typeName || (s && s.typeName) || (x.type >= 10000 && dyn[x.type] ? dyn[x.type] : `Typ ${x.type}`);
    if (s && s.table) {
      x.table = s.table;
    }
  });

  // 4. Details je Komponente (Datensätze gebündelt, Metadaten einzeln)
  step('Komponenten prüfen …');
  const byType = (pred: (x: IComp) => boolean): IComp[] => comps.filter(pred);
  const readRecords = async (list: IComp[], set: string, pk: string, select: string[], apply: (x: IComp, r: IRecord) => void): Promise<void> => {
    for (const part of chunks(list, 25)) {
      const rows = await svc.query(set, [pk].concat(select), part.map(x => `${pk} eq ${x.objectId}`).join(' or '), 100).catch((e: unknown) => {
        part.forEach(x => { x.unreadable = `${x.typeName} nicht lesbar: ${errText(e)}`; });
        return undefined;
      });
      if (!rows) {
        continue;
      }
      const m: { [id: string]: IRecord } = {};
      rows.forEach(r => { m[str(r[pk]).toLowerCase()] = r; });
      part.forEach(x => {
        const r = m[x.objectId];
        if (!r) {
          x.unreadable = `${x.typeName} ${x.name ? `„${x.name}“ ` : ''}im Environment nicht gefunden`;
          return;
        }
        x.managed = r.ismanaged === true;
        apply(x, r);
      });
    }
  };
  const recordJobs: Promise<void>[] = [];
  // verwaltet: nur, was die Nutzung zeigt (Flows, Apps) – den Rest entfernt Microsoft bei der Deinstallation
  Object.keys(RECORD_TYPES).filter(k => !managed || ['29', '300', '80'].indexOf(k) >= 0).forEach(k => {
    const t = Number(k);
    const cfg = RECORD_TYPES[t];
    const list = byType(x => x.type === t);
    if (!list.length) {
      return;
    }
    recordJobs.push(readRecords(list, cfg.set, cfg.pk, cfg.select, (x, r) => {
      x.kind = cfg.kind;
      x.name = str(r.displayname) || str(r.name) || str(r.sitemapname) || str(r.schemaname) || x.name;
      if (t === 29) {
        const cat = Number(r.category);
        x.category = cat;
        x.typeName = WORKFLOW_CATEGORY[cat] || 'Prozess';
        x.on = Number(r.statecode) === 1;
        x.modified = str(r.modifiedon);
        if (DELETABLE_CATEGORIES.indexOf(cat) < 0) {
          x.unsupported = true;
        }
      } else if (t === 60 || t === 24) {
        x.table = str(r.objecttypecode).toLowerCase();
      } else if (t === 26) {
        x.table = str(r.returnedtypecode).toLowerCase();
      } else if (t === 59) {
        x.table = str(r.primaryentitytypecode).toLowerCase();
      }
    }));
  });
  const connrefs = managed ? [] : byType(x => x.type >= 10000 && dyn[x.type] === 'connectionreference');
  if (connrefs.length) {
    recordJobs.push(readRecords(connrefs, CONNREF.set, CONNREF.pk, CONNREF.select, (x, r) => {
      x.kind = 'connref';
      x.typeName = 'Verbindungsreferenz';
      x.name = str(r.connectionreferencedisplayname) || str(r.connectionreferencelogicalname) || x.name;
      x.connectionId = str(r.connectionid);
      x.connector = str(r.connectorid).split('/').pop() || '';
    }));
  }
  await Promise.all(recordJobs);
  // Metadaten
  const metaJobs = comps.filter(x => x.type === 1 || (!managed && [2, 3, 10, 9].indexOf(x.type) >= 0));
  await pool(metaJobs, 4, async x => {
    try {
      if (x.type === 1) {
        const m = await svc.raw<IRecord>(`EntityDefinitions(${x.objectId})?$select=LogicalName,EntitySetName,IsCustomEntity,IsManaged,DisplayName`);
        x.table = str(m.LogicalName).toLowerCase();
        x.entitySet = str(m.EntitySetName);
        x.name = labelOf(m.DisplayName) || x.table;
        x.managed = m.IsManaged === true;
        x.custom = m.IsCustomEntity === true;
        x.ownTable = x.custom && !x.managed && x.behavior === 0;
        x.kind = 'table';
        if (!x.ownTable) {
          x.keep = m.IsCustomEntity === true && !x.managed ? 'nur teilweise in der Solution (ohne alle Unterkomponenten)'
            : 'nur Verweis auf eine System- bzw. verwaltete Tabelle';
        }
      } else if (x.type === 2) {
        if (!x.table) {
          x.unreadable = `Spalte ${x.objectId} ist keiner Tabelle zuordenbar (Komponentenübersicht nicht lesbar)`;
          return;
        }
        const m = await svc.raw<IRecord>(`EntityDefinitions(LogicalName='${lit(x.table)}')/Attributes(${x.objectId})?$select=LogicalName,IsCustomAttribute,IsManaged,DisplayName`);
        const t = await svc.raw<IRecord>(`EntityDefinitions(LogicalName='${lit(x.table)}')?$select=MetadataId,IsCustomEntity`);
        x.tableId = str(t.MetadataId).toLowerCase();
        x.name = `${labelOf(m.DisplayName) || str(m.LogicalName)} (${x.table})`;
        x.managed = m.IsManaged === true;
        x.kind = 'column';
        if (m.IsCustomAttribute !== true || x.managed) {
          x.keep = 'Systemspalte bzw. verwaltete Spalte';
        }
      } else if (x.type === 3 || x.type === 10) {
        const m = await svc.raw<IRecord>(`RelationshipDefinitions(${x.objectId})?$select=SchemaName,IsCustomRelationship,IsManaged`);
        x.name = str(m.SchemaName);
        x.managed = m.IsManaged === true;
        x.kind = 'relationship';
        if (m.IsCustomRelationship !== true || x.managed) {
          x.keep = 'System- bzw. verwaltete Beziehung';
        }
      } else if (x.type === 9) {
        const m = await svc.raw<IRecord>(`GlobalOptionSetDefinitions(${x.objectId})?$select=Name,IsCustomOptionSet,IsManaged`);
        x.name = str(m.Name);
        x.managed = m.IsManaged === true;
        x.kind = 'choice';
        if (m.IsCustomOptionSet !== true || x.managed) {
          x.keep = 'System- bzw. verwaltete Auswahl';
        }
      }
    } catch (e) {
      x.unreadable = `${x.typeName} ${x.name ? `„${x.name}“ ` : ''}nicht lesbar: ${errText(e)}`;
    }
  });
  comps.forEach(x => {
    if (!x.kind && !x.unreadable && !managed) {
      x.unsupported = true;
    }
    if (!x.name) {
      x.name = `${x.objectId.slice(0, 8)}…`;
    }
  });

  if (managed) {
    await managedChecks(ctx, svc, c, plan, comps, recent, block, warn, step);
    finishHash(plan, comps);
    return;
  }

  // 5. Eigene Tabellen: Unterkomponenten (Spalten, Formulare, Ansichten) für die Mitgliedschafts- und Abhängigkeitsprüfung
  step('Mitgliedschaft in anderen Solutions prüfen …');
  const subOf: { [id: string]: string } = {};
  const ownTables = comps.filter(x => x.ownTable && !x.unreadable);
  await pool(ownTables, 3, async t => {
    try {
      const [attrs, forms, views] = await Promise.all([
        svc.raw<IPage>(`EntityDefinitions(${t.objectId})/Attributes?$select=MetadataId,LogicalName`),
        svc.query('systemforms', ['formid'], `objecttypecode eq '${lit(t.table || '')}'`, 500),
        svc.query('savedqueries', ['savedqueryid'], `returnedtypecode eq '${lit(t.table || '')}'`, 500)
      ]);
      (attrs.value || []).forEach(a => { subOf[str(a.MetadataId).toLowerCase()] = t.objectId; });
      forms.forEach(f => { subOf[str(f.formid).toLowerCase()] = t.objectId; });
      views.forEach(v => { subOf[str(v.savedqueryid).toLowerCase()] = t.objectId; });
    } catch (e) {
      t.unreadable = `Unterkomponenten der Tabelle „${t.name}“ nicht lesbar: ${errText(e)}`;
    }
  });

  // 6. Mitgliedschaft in anderen Solutions (Blöcke ≤ 50 IDs)
  const ids = comps.map(x => x.objectId).concat(Object.keys(subOf)).filter((v, i, a) => a.indexOf(v) === i);
  const elsewhere: { [id: string]: string } = {};
  for (const part of chunks(ids, 50)) {
    let rows: IRecord[] = [];
    try {
      let url: string | undefined = `solutioncomponents?$select=objectid,componenttype,_solutionid_value&$filter=${enc(`(${part.map(i => `objectid eq ${i}`).join(' or ')}) and _solutionid_value ne ${c.envSolutionId}`)}`
        + '&$expand=solutionid($select=solutionid,uniquename,friendlyname,ismanaged)';
      while (url) {
        const page: IPage = await svc.raw<IPage>(url, 5000);
        rows = rows.concat(page.value || []);
        url = page['@odata.nextLink'];
        // Folgeseiten nur vom selben Host (das Token geht nie an einen anderen Host)
        if (url && url.toLowerCase().indexOf(`${svc.baseUrl.toLowerCase()}/`) !== 0) {
          throw new Error('Folgeseite verweist auf einen anderen Host');
        }
      }
    } catch (e) {
      block(`Mitgliedschaft in anderen Solutions nicht prüfbar: ${errText(e)}`);
      break;
    }
    rows.forEach(r => {
      const other = r.solutionid as IRecord | undefined;
      if (other && isNeutral(other)) {
        return;
      }
      const id = str(r.objectid).toLowerCase();
      const name = other ? str(other.friendlyname) || str(other.uniquename) : 'unbekannt';
      const reason = !other ? 'auch in einer anderen Solution' : other.ismanaged === true
        ? `nur Anpassung einer verwalteten Komponente (Solution „${name}“)` : `auch in Solution „${name}“`;
      if (!elsewhere[id]) {
        elsewhere[id] = reason;
      }
      // Teil einer eigenen Tabelle in einer anderen Solution → die Tabelle bleibt
      const parent = subOf[id];
      if (parent && !elsewhere[parent]) {
        elsewhere[parent] = `Teil der Tabelle ist ${reason}`;
      }
    });
  }

  // 7. Einordnen: bleibt / sperrt / wird gelöscht
  const unsupported: string[] = [];
  const del: IComp[] = [];
  comps.forEach(x => {
    if (elsewhere[x.objectId]) {
      plan.keeps.push({ name: x.name, typeName: x.typeName, reason: elsewhere[x.objectId] });
    } else if (x.unreadable) {
      block(`Nicht prüfbar: ${x.unreadable}.`);
    } else if (x.unsupported) {
      unsupported.push(`${x.typeName} „${x.name}“`);
    } else if (x.keep) {
      plan.keeps.push({ name: x.name, typeName: x.typeName, reason: x.keep });
    } else if (x.managed) {
      plan.keeps.push({ name: x.name, typeName: x.typeName, reason: 'verwaltete Komponente' });
    } else {
      del.push(x);
    }
  });
  if (unsupported.length) {
    block(`Enthält Komponenten, die das Cockpit nicht sicher löschen kann (bitte manuell): ${unsupported.slice(0, 8).join(', ')}${unsupported.length > 8 ? ` und ${unsupported.length - 8} weitere` : ''}.`);
  }
  // Formulare/Ansichten/Diagramme und Spalten eigener Tabellen gehen mit der Tabelle
  const deletedTables: { [logical: string]: boolean } = {};
  del.filter(x => x.kind === 'table').forEach(x => { deletedTables[x.table || ''] = true; });
  const final = del.filter(x => !((x.kind === 'form' || x.kind === 'view' || x.kind === 'chart' || x.kind === 'column') && x.table && deletedTables[x.table]));

  // 8. Nutzung live: Flows, Apps (App-Starts laut CoE), Datenstand eigener Tabellen
  step('Nutzung live prüfen …');
  await usageChecks(ctx, svc, final, recent, block, warn);
  const modelApps = final.filter(x => x.kind === 'appmodule');
  if (modelApps.length && !final.some(x => x.kind === 'table')) {
    block(`Die Nutzung der Model-driven App „${modelApps[0].name}“ ist nicht prüfbar (keine eigene Tabelle mit Datenstand) – bitte manuell.`);
  } else if (modelApps.length) {
    warn('Model-driven Apps: Starts werden nicht erfasst – geprüft wurde der Datenstand der eigenen Tabellen.');
  }

  // 9. Verwendung von außen (RetrieveDependenciesForDelete je Komponente)
  step('Verwendung von außen prüfen …');
  const inside: { [id: string]: boolean } = {};
  final.forEach(x => { inside[x.objectId] = true; });
  Object.keys(subOf).forEach(id => { if (inside[subOf[id]]) { inside[id] = true; } });
  const names: { [id: string]: string } = {};
  comps.forEach(x => { names[x.objectId] = `${x.typeName} „${x.name}“`; });
  await pool(final, 4, async x => {
    try {
      const res = await svc.raw<unknown>(`RetrieveDependenciesForDelete(ObjectId=@p1,ComponentType=@p2)?@p1=${x.objectId}&@p2=${x.type}`);
      dependencyRows(res).forEach(d => {
        const dep = str(d.dependentcomponentobjectid).toLowerCase();
        if (dep && !inside[dep]) {
          const t = Number(d.dependentcomponenttype);
          block(`Wird noch verwendet: ${names[dep] || `${TYPE_NAME[t] || `Typ ${t}`} ${dep.slice(0, 8)}…`} hängt von ${x.typeName} „${x.name}“ ab.`);
        }
      });
    } catch (e) {
      block(`Verwendung von ${x.typeName} „${x.name}“ nicht prüfbar: ${errText(e)}`);
    }
  });

  // 10. Warnungen: Datensätze eigener Tabellen, Spalten an bleibenden Tabellen
  await recordWarnings(svc, final.filter(x => x.kind === 'table'), plan, warn);
  final.filter(x => x.kind === 'column').forEach(x => warn(`Spalte ${x.name}: Die Daten dieser Spalte gehen verloren (die Tabelle bleibt).`));

  plan.deletes = PURGE_ORDER.reduce((acc, k) => acc.concat(final.filter(x => x.kind === k).map(x => ({
    kind: k, type: x.type, objectId: x.objectId, name: x.name, table: x.table, tableId: x.tableId, entitySet: x.entitySet, on: x.on
  }))), [] as IPurgeComponent[]);
  plan.connections = final.filter(x => x.kind === 'connref' && !!x.connectionId).map(x => ({ name: x.connectionId || '', connector: x.connector || '', reference: x.name }))
    .filter((v, i, a) => a.map(y => y.name).indexOf(v.name) === i);
  finishHash(plan, comps);
}

function finishHash(plan: IPurgePlan, comps: IComp[]): void {
  const key = comps.map(x => `${x.type}:${x.objectId}:${x.kind || '-'}:${x.keep ? 'k' : ''}`).sort().join('|');
  plan.hash = hashOf(`${key}#${plan.version}#${plan.modifiedOn}#${plan.deletes.map(d => d.objectId).join(',')}#${plan.connections.map(x => x.name).join(',')}`);
}

/** Nutzung live: eingeschaltete/kürzlich geänderte Flows, App-Starts laut CoE, Datenstand eigener Tabellen */
async function usageChecks(ctx: IPurgeContext, svc: DataverseService, list: IComp[], recent: (iso: string) => boolean,
  block: (t: string) => void, warn: (t: string) => void): Promise<void> {
  list.filter(x => x.kind === 'flow').forEach(x => {
    if (x.on) {
      block(`${x.typeName} „${x.name}“ ist eingeschaltet – Läufe sind nicht prüfbar.`);
    } else if (recent(x.modified || '')) {
      block(`${x.typeName} „${x.name}“ wurde am ${day(x.modified || '')} geändert.`);
    }
  });
  const apps = list.filter(x => x.kind === 'canvas');
  if (apps.length) {
    if (ctx.launchesTracked !== true) {
      block(`App-Starts werden im CoE nicht erfasst – die Nutzung der App „${apps[0].name}“ ist nicht prüfbar.`);
    } else {
      for (const part of chunks(apps, 25)) {
        try {
          const rows = await ctx.coe.query('admin_apps', ['admin_appid', 'admin_displayname', 'admin_applastlaunchedon', 'admin_appmodifiedon'],
            part.map(x => `admin_appid eq ${x.objectId}`).join(' or '), 100);
          const m: { [id: string]: IRecord } = {};
          rows.forEach(r => { m[str(r.admin_appid).toLowerCase()] = r; });
          part.forEach(x => {
            const r = m[x.objectId];
            if (!r) {
              block(`Die Nutzung der App „${x.name}“ ist nicht prüfbar (im CoE nicht erfasst).`);
            } else if (recent(str(r.admin_applastlaunchedon))) {
              block(`App „${x.name}“ wurde am ${day(str(r.admin_applastlaunchedon))} gestartet.`);
            } else if (recent(str(r.admin_appmodifiedon))) {
              block(`App „${x.name}“ wurde am ${day(str(r.admin_appmodifiedon))} geändert.`);
            }
          });
        } catch (e) {
          block(`App-Starts laut CoE nicht lesbar: ${errText(e)}`);
        }
      }
    }
  }
  await pool(list.filter(x => x.kind === 'table'), 3, async x => {
    if (!x.entitySet) {
      block(`Datenstand der Tabelle „${x.name}“ nicht prüfbar (Entity-Set unbekannt).`);
      return;
    }
    try {
      const res = await svc.raw<IPage>(`${x.entitySet}?$select=modifiedon&$orderby=modifiedon desc&$top=1`, 1);
      const last = str(((res.value || [])[0] || {}).modifiedon);
      if (recent(last)) {
        block(`Tabelle „${x.name}“: Daten am ${day(last)} geändert.`);
      }
    } catch (e) {
      block(`Datenstand der Tabelle „${x.name}“ nicht prüfbar: ${errText(e)}`);
    }
  });
  if (list.some(x => x.kind === 'appmodule')) {
    warn('Model-driven Apps werden mit gelöscht.');
  }
}

async function recordWarnings(svc: DataverseService, tables: IComp[], plan: IPurgePlan, warn: (t: string) => void): Promise<void> {
  if (!tables.length) {
    return;
  }
  try {
    const list = tables.map(t => `'${lit(t.table || '')}'`).join(',');
    const res = await svc.raw<{ EntityRecordCountCollection?: { Keys?: string[]; Values?: number[] } }>(`RetrieveTotalRecordCount(EntityNames=@p1)?@p1=${enc(`[${list}]`)}`);
    const keys = (res.EntityRecordCountCollection && res.EntityRecordCountCollection.Keys) || [];
    const values = (res.EntityRecordCountCollection && res.EntityRecordCountCollection.Values) || [];
    let sum = 0;
    tables.forEach(t => {
      const i = keys.map(k => String(k).toLowerCase()).indexOf((t.table || '').toLowerCase());
      const n = i >= 0 ? Number(values[i]) || 0 : 0;
      sum += n;
      warn(`Tabelle „${t.name}“: ${n.toLocaleString('de-AT')} Datensätze werden mitgelöscht (nur über eine Environment-Wiederherstellung zurückzuholen).`);
    });
    plan.records = sum;
  } catch {
    plan.records = -1;
    warn(`Tabellen ${tables.map(t => `„${t.name}“`).join(', ')}: Anzahl der Datensätze nicht ermittelbar – alle Daten werden mitgelöscht.`);
  }
}

/** Verwaltete Solutions: Nutzung live, Datenstand, Abhängigkeiten für die Deinstallation */
async function managedChecks(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, plan: IPurgePlan, comps: IComp[],
  recent: (iso: string) => boolean, block: (t: string) => void, warn: (t: string) => void, step: (t: string) => void): Promise<void> {
  comps.filter(x => x.unreadable && (x.type === 29 || x.type === 300 || x.type === 80 || x.type === 1)).forEach(x => block(`Nicht prüfbar: ${x.unreadable}.`));
  // Benutzerdefinierte Tabellen dieser Solution (mit allen Unterkomponenten) – ihre Daten entfernt die Deinstallation
  const custom = comps.filter(x => x.type === 1 && !x.unreadable && x.behavior === 0 && x.custom === true);
  step('Nutzung live prüfen …');
  const used = comps.filter(x => !x.unreadable && (x.kind === 'flow' || x.kind === 'canvas' || x.kind === 'appmodule'));
  await usageChecks(ctx, svc, used.concat(custom.map(t => ({ ...t, kind: 'table' as PurgeKind }))), recent, block, warn);
  if (used.some(x => x.kind === 'appmodule') && !custom.length) {
    block('Die Nutzung der enthaltenen Model-driven App ist nicht prüfbar (keine eigene Tabelle mit Datenstand) – bitte manuell.');
  }
  step('Abhängigkeiten für die Deinstallation prüfen …');
  try {
    const res = await svc.raw<unknown>(`RetrieveDependenciesForUninstall(SolutionUniqueName=@p1)?@p1=${enc(`'${lit(c.uniqueName)}'`)}`);
    const deps = dependencyRows(res);
    if (deps.length) {
      const shown = deps.slice(0, 5).map(d => {
        const t = Number(d.dependentcomponenttype);
        return `${TYPE_NAME[t] || `Typ ${t}`} ${str(d.dependentcomponentobjectid).slice(0, 8)}…`;
      });
      block(`Andere Komponenten hängen davon ab: ${shown.join(', ')}${deps.length > 5 ? ` und ${deps.length - 5} weitere` : ''}.`);
    }
  } catch (e) {
    block(`Abhängigkeiten nicht prüfbar: ${errText(e)}`);
  }
  await recordWarnings(svc, custom, plan, warn);
  warn('Verwaltete Solution: Microsoft deinstalliert sie mit allen Komponenten und Daten (UninstallSolutionAsync).');
  // Anzeige: was die Deinstallation entfernt
  plan.deletes = comps.filter(x => !x.unreadable && (x.kind === 'flow' || x.kind === 'canvas' || x.kind === 'appmodule' || custom.indexOf(x) >= 0))
    .map(x => ({ kind: custom.indexOf(x) >= 0 ? 'table' as PurgeKind : x.kind as PurgeKind, type: x.type, objectId: x.objectId, name: x.name, table: x.table, entitySet: x.entitySet }));
  const other = plan.componentCount - plan.deletes.length;
  if (other > 0) {
    // kein „bleibt“-Eintrag: diese Komponenten entfernt die Deinstallation ebenfalls
    warn(`Außerdem entfernt Microsoft ${other === 1 ? '1 weitere Komponente' : `${other} weitere Komponenten`} dieser Solution, sofern keine andere Solution sie enthält.`);
  }
}

// ---------------------------------------------------------------------------------------------------------------
// Ausführung
// ---------------------------------------------------------------------------------------------------------------

export interface IPurgeOutcome {
  status: 'Erledigt' | 'Fehler' | 'Abgelehnt';
  /** Text fürs Aktionsprotokoll und die Ergebnisliste */
  text: string;
  deleted: string[];
  remaining: string[];
  connections: string[];
  coeUpdated: boolean;
}

export interface IPurgeRun {
  reason: string;
  /** Abfrageintervall der Deinstallation (Webpart 5 s) */
  pollMs: number;
  maxMs?: number;
  onProgress: (text: string) => void;
  /** für das Löschen nicht mehr verwendeter Verbindungen (eigener Protokolleintrag je Verbindung) */
  runDeps?: IRunDeps;
}

const wait = (ms: number): Promise<void> => new Promise(resolve => setTimeout(resolve, ms));

/**
 * Führt einen Plan aus: zuerst die Vorschau neu berechnen (Hash muss gleich sein), dann löschen bzw. deinstallieren,
 * danach das CoE nachziehen und Verbindungen der gelöschten Verbindungsreferenzen prüfen (nur ungenutzte löschen).
 */
export async function executePurge(ctx: IPurgeContext, approved: IPurgePlan, run: IPurgeRun): Promise<IPurgeOutcome> {
  const c = approved.candidate;
  const out: IPurgeOutcome = { status: 'Fehler', text: '', deleted: [], remaining: [], connections: [], coeUpdated: false };
  run.onProgress('Live-Prüfung wird wiederholt …');
  const fresh = await previewPurge(ctx, c, t => run.onProgress(t));
  if (fresh.state === 'gone') {
    out.coeUpdated = await markCoeDeleted(ctx.coe, c.coeId);
    out.status = 'Erledigt';
    out.text = `Die Solution war im Environment bereits gelöscht – ${out.coeUpdated ? 'CoE-Inventar nachgezogen' : 'CoE-Inventar konnte nicht nachgezogen werden (keine Schreibrechte)'}.`;
    return out;
  }
  if (fresh.state !== 'ready') {
    out.status = 'Abgelehnt';
    out.text = `Nicht gelöscht – die Live-Prüfung sperrt: ${fresh.blocks.join(' ')}`;
    return out;
  }
  if (approved.state !== 'ready' || fresh.hash !== approved.hash) {
    out.status = 'Abgelehnt';
    out.text = 'Nicht gelöscht – die Solution hat sich seit der Vorschau geändert. Bitte die Vorschau neu starten.';
    return out;
  }
  const svc = ctx.env(c.envUrl);
  if (c.managed) {
    await uninstall(svc, c, fresh, run, out);
  } else {
    await deleteUnmanaged(ctx, svc, c, fresh, run, out);
  }
  if (out.status !== 'Erledigt') {
    return out;
  }
  out.coeUpdated = await markCoeDeleted(ctx.coe, c.coeId);
  // Verbindungen der gelöschten Verbindungsreferenzen: nur löschen, wenn sie nirgends sonst verwendet werden
  if (fresh.connections.length) {
    run.onProgress('Verbindungen prüfen …');
    let verdicts: IConnVerdict[] = [];
    let problem = '';
    try {
      verdicts = await verifyConnections(ctx.factory, ctx.coe, { envId: c.envId, url: c.envUrl, displayName: c.envName, coeId: c.envCoeId },
        fresh.connections.map(x => x.name), ctx.months);
    } catch (e) {
      problem = errText(e);
    }
    for (const conn of fresh.connections) {
      const v = verdicts.filter(x => x.name === conn.name)[0];
      if (problem || !v) {
        out.connections.push(`Verbindung behalten: ${conn.name} (Prüfung nicht möglich${problem ? `: ${problem}` : ''})`);
      } else if (v.missing) {
        out.connections.push(`Verbindung ${v.displayName || conn.name} gibt es nicht mehr.`);
      } else if (v.status !== 'unused') {
        out.connections.push(`Verbindung behalten: ${v.displayName || conn.name} (${v.reasons.join(', ') || v.status})`);
      } else if (!run.runDeps) {
        out.connections.push(`Verbindung behalten: ${v.displayName || conn.name} (Löschen hier nicht möglich)`);
      } else {
        try {
          const r = await runLoggedAction(connectionDeleteRequest({ name: v.name, connector: v.connector || conn.connector, displayName: v.displayName, envId: c.envId },
            `${run.reason} (Verbindung der gelöschten Solution „${c.displayName}“)`), run.runDeps, { skipTokenRefresh: true });
          out.connections.push(r.status === 'Erledigt' ? `Verbindung gelöscht: ${v.displayName || conn.name}` : `Verbindung behalten: ${v.displayName || conn.name} (${r.status}: ${r.result})`);
        } catch (e) {
          out.connections.push(`Verbindung behalten: ${v.displayName || conn.name} (${errText(e)})`);
        }
      }
    }
  }
  const keep = fresh.keeps.map(k => `${k.typeName} „${k.name}“ (${k.reason})`);
  out.text = [
    c.managed ? 'Verwaltete Solution deinstalliert.' : `Gelöscht: ${out.deleted.length ? out.deleted.join(', ') : 'kein Inhalt'}; danach die Solution selbst.`,
    keep.length ? `Bleibt: ${keep.slice(0, 15).join(', ')}${keep.length > 15 ? ` und ${keep.length - 15} weitere` : ''}.` : '',
    out.connections.length ? out.connections.join('; ') + '.' : '',
    out.coeUpdated ? 'CoE-Inventar nachgezogen.' : 'CoE-Inventar nicht nachgezogen (keine Schreibrechte) – der nächste CoE-Lauf erkennt die Löschung.'
  ].filter(Boolean).join(' ');
  return out;
}

async function uninstall(svc: DataverseService, c: ISolCandidate, plan: IPurgePlan, run: IPurgeRun, out: IPurgeOutcome): Promise<void> {
  run.onProgress('Deinstallation wird gestartet …');
  let opId = '';
  try {
    const res = await svc.post<{ AsyncOperationId?: string }>('UninstallSolutionAsync', { SolutionUniqueName: c.uniqueName });
    opId = str(res.AsyncOperationId);
  } catch (e) {
    out.text = `Deinstallation nicht gestartet: ${errText(e)}`;
    return;
  }
  if (!GUID_RE.test(opId)) {
    out.text = 'Deinstallation gestartet, aber ohne Auftragsnummer – bitte im Environment prüfen.';
    return;
  }
  const started = Date.now();
  const max = run.maxMs || UNINSTALL_MAX_MS;
  let failures = 0;
  for (;;) {
    await wait(run.pollMs);
    let op: IRecord;
    try {
      op = await svc.raw<IRecord>(`asyncoperations(${opId})?$select=statecode,statuscode,message,friendlymessage`);
      failures = 0;
    } catch (e) {
      if (++failures >= 3) {
        out.text = `Stand der Deinstallation nicht lesbar (Auftrag ${opId} läuft bei Microsoft weiter): ${errText(e)}`;
        return;
      }
      continue;
    }
    const status = Number(op.statuscode);
    const minutes = Math.floor((Date.now() - started) / 60000);
    const seconds = Math.floor(((Date.now() - started) % 60000) / 1000);
    run.onProgress(`Deinstallation läuft (${minutes}:${String(seconds).padStart(2, '0')}) – das Schließen des Fensters bricht Microsofts Auftrag nicht ab.`);
    if (status === 30) {
      break;
    }
    if (status === 31 || status === 32 || Number(op.statecode) === 3) {
      out.text = `Deinstallation fehlgeschlagen: ${str(op.friendlymessage) || str(op.message) || `Status ${status}`}`;
      return;
    }
    if (Date.now() - started > max) {
      out.text = `Deinstallation nach ${Math.round(max / 60000)} Minuten nicht abgeschlossen – Microsoft setzt den Auftrag ${opId} fort; bitte später neu laden.`;
      return;
    }
  }
  // Gegenprobe: Solution weg?
  const still = await svc.raw<IPage>(`solutions?$select=solutionid&$filter=${enc(`solutionid eq ${c.envSolutionId}`)}&$top=1`).catch(() => undefined);
  if (!still || (still.value || []).length) {
    out.text = still ? 'Microsoft meldet die Deinstallation als erfolgreich, die Solution ist aber noch vorhanden – bitte im Environment prüfen.'
      : 'Deinstallation gemeldet; ob die Solution weg ist, ließ sich nicht prüfen – bitte im Environment kontrollieren.';
    return;
  }
  out.deleted = [planSummary(plan)];
  out.status = 'Erledigt';
}

async function deleteUnmanaged(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, plan: IPurgePlan, run: IPurgeRun, out: IPurgeOutcome): Promise<void> {
  const total = plan.deletes.length;
  for (let i = 0; i < plan.deletes.length; i++) {
    const d = plan.deletes[i];
    const label = `${KIND_LABEL[d.kind][0]} „${d.name}“`;
    run.onProgress(`Wird gelöscht (${i + 1} von ${total}): ${label}`);
    try {
      if (d.kind === 'flow' && d.on) {
        await svc.update('workflows', d.objectId, { statecode: 0, statuscode: 1 });
      }
      if (d.kind === 'canvas') {
        await deleteCanvas(ctx, svc, c, d);
      } else if (d.kind === 'column') {
        await svc.remove(`EntityDefinitions(${d.tableId})/Attributes`, d.objectId);
      } else {
        await svc.remove(SET_OF[d.kind] || '', d.objectId);
      }
      out.deleted.push(label);
    } catch (e) {
      out.remaining = plan.deletes.slice(i).map(x => `${KIND_LABEL[x.kind][0]} „${x.name}“`);
      out.text = `Teilweise gelöscht – angehalten bei ${label}: ${errText(e)}. Gelöscht: ${out.deleted.join(', ') || 'nichts'}. `
        + `Noch vorhanden: ${out.remaining.join(', ')} und die Solution selbst. Erneut starten setzt fort.`;
      return;
    }
  }
  run.onProgress('Die Solution selbst wird gelöscht …');
  try {
    await svc.remove('solutions', c.envSolutionId);
  } catch (e) {
    out.remaining = ['Solution-Container'];
    out.text = `Inhalt gelöscht (${out.deleted.join(', ') || 'keiner'}), die Solution selbst aber nicht: ${errText(e)}. Erneut starten setzt fort.`;
    return;
  }
  out.status = 'Erledigt';
}

/**
 * Canvas App: zuerst über Dataverse, falls abgelehnt über die Power-Apps-Verwaltung. Danach Gegenprobe in Dataverse –
 * „nicht gefunden“ der Verwaltung gilt nur als gelöscht, wenn die App auch in Dataverse fehlt.
 */
async function deleteCanvas(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, d: IPurgeComponent): Promise<void> {
  let first: unknown;
  try {
    await svc.remove('canvasapps', d.objectId);
    return;
  } catch (e) {
    if (!c.envId) {
      throw e;
    }
    first = e;
  }
  try {
    await adminRequest(() => ctx.factory.getClient(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'DELETE',
      `${POWERAPPS_ADMIN}/${encodeURIComponent(c.envId)}/apps/${encodeURIComponent(d.objectId)}?api-version=2016-11-01`);
  } catch (e) {
    if (!(e instanceof DirectActionError && e.kind === 'notFound')) {
      throw e;
    }
  }
  const still = await svc.raw<IPage>(`canvasapps?$select=canvasappid&$filter=${enc(`canvasappid eq ${d.objectId}`)}&$top=1`);
  if ((still.value || []).length) {
    throw new Error(`Die App ist noch vorhanden (Dataverse: ${errText(first)})`);
  }
}

/** CoE-Zeile als gelöscht markieren (wenn Schreibrecht besteht); false = nicht nachgezogen */
async function markCoeDeleted(coe: DataverseService, coeId: string): Promise<boolean> {
  try {
    if ((await coe.canWrite('admin_solution')) === 'no') {
      return false;
    }
    const attrs = await coe.getAttributes('admin_solution').catch(() => []);
    const values: { [f: string]: unknown } = { admin_solutiondeleted: true };
    if (attrs.some(a => a.logicalName === 'admin_solutiondeletedon')) {
      values.admin_solutiondeletedon = new Date().toISOString();
    }
    await coe.update('admin_solutions', coeId, values);
    return true;
  } catch {
    return false;
  }
}
