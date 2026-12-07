import { AadHttpClientFactory } from '@microsoft/sp-http';
import { DataverseError, DataverseService } from '../services/DataverseService';
import { adminRequest, DirectActionError, FLOW_RESOURCE, POWERAPPS_RESOURCE } from '../services/DirectActionService';
import { IRunDeps, runLoggedAction } from '../services/actionRunner';
import { IRecord } from './ITableConfig';
import { connectionDeleteRequest, IConnVerdict, verifyConnections } from './connections';
import { ACTIVE_SOLUTION_ID, DEFAULT_SOLUTION_ID, envNewestRun, FLOW_LAST_RUN, IFlowRunsInfo, ISolCandidate, protectedSolution, runsIssue,
  usageCutoff } from './solutionCleanup';

/**
 * „Solution gesamt löschen (inkl. Inhalt)“ – Live-Vorschau und Ausführung im Webpart mit dem delegierten Token der angemeldeten Person
 * (Funktionen wie RetrieveDependenciesForDelete und Metadaten-DELETEs gibt es im Dataverse-Connector eines Flows nicht).
 *
 * Grundsatz: im Zweifel nie löschen. Was sich nicht sicher prüfen lässt, sperrt die ganze Solution („nicht prüfbar“).
 *  - Ersteller live: createdby der Solution im Environment muss ein echter Benutzer sein (kein Anwendungsbenutzer, nicht SYSTEM/INTEGRATION)
 *    und – wenn der Grund der Ersteller ist – im Environment deaktiviert.
 *  - Verwaltet: Deinstallation über UninstallSolutionAsync (Microsoft entfernt die Komponenten samt Daten), nur ohne Abhängigkeiten und nur mit
 *    Komponenten, deren Nutzung das Cockpit prüfen kann bzw. die keine eigene Laufzeitnutzung haben.
 *  - Nicht verwaltet: Das Löschen der Solution allein entfernt keinen Inhalt – das Cockpit löscht die Komponenten, die nur zu dieser
 *    Solution gehören, nicht verwaltet sind, einen bekannten Löschweg haben und von nichts außerhalb verwendet werden; danach die Solution.
 *    Unterkomponenten (Spalten, Formulare, Ansichten …) bleibender Tabellen werden nie einzeln gelöscht.
 *  - Daten, die verloren gingen (Tabellen, Spalten), stehen als „Datenverlust“ im Plan und brauchen je Solution eine eigene Bestätigung.
 *  - Ausführbare Webressourcen (JS, HTML …), N:N-Beziehungen und Alternativschlüssel an bleibenden Tabellen sperren (Nutzung nicht prüfbar).
 *  - Umgebungsvariablen: Schemaname, Standardwert und aktueller Wert schreibt das Cockpit vor dem ersten Lösch- bzw. Deinstallationsschritt
 *    ins Protokoll (Zwischenstand des Eintrags „In Arbeit“) – bleiben also erhalten, auch wenn das Fenster danach geschlossen wird
 *    (Geheimnisse ohne Wert; bei sehr vielen Variablen kürzere Werte bzw. nur die Schemanamen, aber keine Variable fehlt).
 *  - Ergebnis: Anzeige mit vollständigem Text; das Protokoll (höchstens PROTOCOL_TEXT_MAX Zeichen) nach Wichtigkeit begrenzt.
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
/**
 * Grundreihenfolge beim Löschen: Abhängige vor ihren Zielen (Model-driven Apps, Sitemaps, Formulare vor Canvas Apps und Flows,
 * Flows vor Verbindungsreferenzen und Umgebungsvariablen, Spalten und Beziehungen vor Tabellen, die Solution selbst zuletzt).
 * Bekannte Abhängigkeiten innerhalb der Solution gehen vor (topologisch sortiert); diese Reihenfolge entscheidet nur bei Gleichstand.
 */
export const PURGE_ORDER: PurgeKind[] = ['appmodule', 'sitemap', 'form', 'view', 'chart', 'canvas', 'flow', 'envvalue', 'envdef', 'connref',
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
/** Prozess-Kategorien mit Löschweg und Nutzungsprüfung: klassischer Workflow, Aktion, Cloud-Flow */
const DELETABLE_CATEGORIES = [0, 3, 5];
/** Webressourcen ohne eigene Laufzeit (Bilder, Stylesheets): PNG, JPG, GIF, CSS, ICO, SVG */
const PASSIVE_WEBRESOURCES = [2, 5, 6, 7, 10, 11];
/** Ladbare bzw. ausführbare Webressourcen – Nutzung über Menüband, Skripte, Formulare oder Links ist nicht als Abhängigkeit erfasst */
const EXEC_WEBRESOURCES: { [t: number]: string } = { 1: 'HTML', 3: 'JS', 4: 'XML', 8: 'XAP', 9: 'XSL', 12: 'RESX' };
/** Umgebungsvariable vom Typ „Geheimnis“ (environmentvariabledefinition.type) – Wert nie protokollieren */
const ENV_SECRET_TYPE = 100000005;
/**
 * Höchstlänge eines Umgebungsvariablen-Werts im Protokoll – Stufen: passt der Umgebungsvariablen-Teil nicht in ENV_TEXT_MAX,
 * werden die Werte kürzer; passt er auch mit der letzten Stufe nicht, stehen die übrigen Variablen nur mit Schemanamen drin.
 */
const ENV_VALUE_STEPS = [200, 60, 30];
/** Anfang des Umgebungsvariablen-Teils, wenn die Werte gelesen werden konnten */
const ENV_PREFIX = 'Umgebungsvariablen (Werte vor dem Löschen): ';
/** Höchstlänge des Ergebnistexts im Aktionsprotokoll (SolutionCleanupView kürzt darauf). */
export const PROTOCOL_TEXT_MAX = 4000;
/** Höchstlänge des Umgebungsvariablen-Teils, damit er im Protokoll immer vollständig Platz hat. */
const ENV_TEXT_MAX = 2400;
/** Protokoll: Kopf (Status bzw. Ursache, Hinweis zum erneuten Start, „Noch vorhanden“) und „Datenverlust bestätigt“ – je höchstens */
const LOG_HEAD_MAX = 900;
const LOG_LOSS_MAX = 500;
/** Protokoll: Fehlermeldungen (z. B. HTML-Fehlerseiten eines Gateways) und einzelne Einträge werden darauf gekürzt */
const LOG_ERROR_MAX = 300;
/**
 * Verwaltete Solutions: Komponententypen, deren Nutzung das Cockpit prüft bzw. die keine eigene Laufzeitnutzung haben
 * (Metadaten, Oberfläche). Alles andere (Plug-ins, Dienstendpunkte, Connectors, KI-Modelle, Copilot, Power Pages …) sperrt.
 * Dazu Verbindungsreferenzen (dynamischer Typ); Prozesse (29) nur in DELETABLE_CATEGORIES.
 */
const CHECKED_TYPES = [1, 2, 3, 9, 10, 14, 20, 24, 26, 29, 59, 60, 61, 62, 80, 300, 380, 381];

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
export interface IPurgeConnection {
  name: string;
  connector: string;
  /** Anzeigename der (ersten) Verbindungsreferenz */
  reference: string;
  /** objectIds aller Verbindungsreferenzen dieser Solution mit dieser Verbindung (Abbruch: erst wenn alle gelöscht sind, jetzt prüfen) */
  referenceIds: string[];
}
/** Daten, die beim Löschen bzw. Deinstallieren endgültig verloren gehen (Bestätigung je Solution nötig) */
export interface IPurgeDataLoss {
  kind: 'table' | 'column';
  /** Anzeigename (Spalten: „Spalte (Tabelle)“) */
  name: string;
  /** logischer Name (Spalten: tabelle.spalte) */
  logical: string;
  /** Anzahl der Datensätze (Tabellen) bzw. der Datensätze mit Wert in der Spalte */
  count: number;
  /** count ist eine Untergrenze („mindestens“) */
  atLeast?: boolean;
}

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
  /** Datensätze in Tabellen, die mitgelöscht werden */
  records: number;
  /** Daten, die verloren gehen (Anzahl bekannt – unbekannte Anzahl sperrt) */
  dataLoss: IPurgeDataLoss[];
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
  /** Ab wann das CoE App-Starts erfasst (ältester erfasster Start, ISO; '' = unbekannt) */
  launchesSince?: string;
  /** Flow-Läufe laut „Flow Last Run On“ (fehlt = unbekannt: eingeschaltete Flows sperren) */
  runs?: IFlowRunsInfo;
  /** Dataverse-Dienst je Environment-URL */
  env: (url: string) => DataverseService;
}

interface IPage { value?: IRecord[]; '@odata.nextLink'?: string; '@odata.count'?: number }
const str = (v: unknown): string => (v === null || v === undefined ? '' : String(v));
const errText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
const enc = encodeURIComponent;
const DAY_MS = 86400000;
const lit = (s: string): string => s.replace(/'/g, "''");
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
/** logische Namen (Tabellen, Spalten) – nur diese Zeichen gehen in eine Abfrage */
const LOGICAL_RE = /^[a-z0-9_]+$/i;
const day = (iso: string): string => (iso ? new Date(iso).toLocaleDateString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' }) : '');
const labelOf = (v: unknown): string => {
  const l = v as { UserLocalizedLabel?: { Label?: string } } | undefined;
  return (l && l.UserLocalizedLabel && l.UserLocalizedLabel.Label) || '';
};
const listText = (items: string[], max: number = 8): string => `${items.slice(0, max).join(', ')}${items.length > max ? ` und ${items.length - max} weitere` : ''}`;
/** Text auf eine Zeile bringen und auf max Zeichen kürzen (mit „…“) */
const clip = (text: string, max: number): string => {
  const t = text.replace(/\s+/g, ' ').trim();
  return t.length > max ? `${t.slice(0, Math.max(0, max - 1))}…` : t;
};
/** Fehlermeldung fürs Protokoll: HTML-Tags (Fehlerseiten von Gateways) entfernt, eine Zeile, höchstens LOG_ERROR_MAX Zeichen */
const logError = (message: string): string => clip(message.replace(/<[^>]*>/g, ' '), LOG_ERROR_MAX);
/** Satzende: Punkt nur anhängen, wenn der Text nicht schon mit einem Satzzeichen endet (Meldungen von Dataverse enden oft mit „.“) */
const sentence = (text: string): string => (/[.!?…]$/.test(text.trim()) ? text.trim() : `${text.trim()}.`);
/**
 * „<Präfix>A, B und n weitere<Ende>“ in höchstens max Zeichen – so viele Einträge, wie hineinpassen (keiner: „n Einträge“).
 * '' ohne Einträge bzw. wenn nicht einmal das passt.
 */
function fitList(prefix: string, items: string[], max: number, end: string = '.', sep: string = ', '): string {
  if (!items.length) {
    return '';
  }
  // Längen der Anfänge einmal aufsummieren (linear – auch bei Tausenden Einträgen kein Einfrieren)
  const lens: number[] = [0];
  items.forEach((x, i) => lens.push(lens[i] + x.length + (i > 0 ? sep.length : 0)));
  if (prefix.length + lens[items.length] + end.length <= max) {
    return `${prefix}${items.join(sep)}${end}`;
  }
  for (let n = items.length - 1; n > 0; n--) {
    const tail = ` und ${items.length - n} weitere${end}`;
    if (prefix.length + lens[n] + tail.length <= max) {
      return `${prefix}${items.slice(0, n).join(sep)}${tail}`;
    }
  }
  const t = `${prefix}${items.length} ${items.length === 1 ? 'Eintrag' : 'Einträge'}${end}`;
  return t.length <= max ? t : '';
}
const countLabel = (n: number, atLeast?: boolean): string => `${atLeast ? 'mind. ' : ''}${n.toLocaleString('de-AT')} ${n === 1 ? 'Datensatz' : 'Datensätze'}`;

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

/** Alle Seiten einer Abfrage – Folgeseiten nur vom selben Host (das Token geht nie an einen anderen Host) */
async function rawAll(svc: DataverseService, path: string, max: number, pageSize: number = 5000): Promise<IRecord[]> {
  let url: string | undefined = path;
  let rows: IRecord[] = [];
  while (url && rows.length < max) {
    const page: IPage = await svc.raw<IPage>(url, pageSize);
    rows = rows.concat(page.value || []);
    url = page['@odata.nextLink'];
    if (url && url.toLowerCase().indexOf(`${svc.baseUrl.toLowerCase()}/`) !== 0) {
      throw new Error('Folgeseite verweist auf einen anderen Host');
    }
  }
  if (url) {
    throw new Error(`mehr als ${max} Einträge`);
  }
  return rows;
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

/** Einträge der Datenverlust-Bestätigung: „Tabelle „Reiseantrag“ (42 Datensätze)“, „Spalte „Budget (account)“ (mind. 1 Datensatz)“ */
function dataLossItems(plan: IPurgePlan): string[] {
  return plan.dataLoss.map(d => `${d.kind === 'table' ? 'Tabelle' : 'Spalte'} „${d.name}“ (${countLabel(d.count, d.atLeast)})`);
}

/** Text der Datenverlust-Bestätigung: „Tabelle „Reiseantrag“ (42 Datensätze), Spalte „Budget (account)“ (mind. 1 Datensatz)“ */
export function dataLossText(plan: IPurgePlan): string {
  return dataLossItems(plan).join(', ');
}

interface IComp {
  type: number;
  objectId: string;
  /** solutioncomponentid und rootsolutioncomponentid (Unterkomponente → Stammkomponente) */
  componentId: string;
  rootId: string;
  behavior: number;
  name: string;
  typeName: string;
  kind?: PurgeKind;
  /** Unterkomponente einer Tabelle (Spalte, Formular, Ansicht, Diagramm, Schlüssel) – nie einzeln, nur mit der Tabelle löschen */
  sub?: boolean;
  /** bleibt – Grund */
  keep?: string;
  /** nicht prüfbar – sperrt */
  unreadable?: string;
  /** Typ ohne Löschweg bzw. ohne prüfbare Nutzung */
  unsupported?: boolean;
  managed?: boolean;
  table?: string;
  tableId?: string;
  entitySet?: string;
  /** eigene Tabelle (benutzerdefiniert, nicht verwaltet, mit allen Unterkomponenten) */
  ownTable?: boolean;
  /** Tabelle bzw. Spalte laut Metadaten benutzerdefiniert */
  custom?: boolean;
  on?: boolean;
  modified?: string;
  category?: number;
  connectionId?: string;
  connector?: string;
  /** Umgebungsvariablen-Wert: ID der Definition */
  parentId?: string;
  /** Beziehung: 1:N = [Tabelle mit Nachschlagespalte, Zieltabelle]; N:N = [Tabelle 1, Tabelle 2] */
  refs?: string[];
  relType?: '1n' | 'nn';
  /** Model-driven App: appmoduleidunique */
  uniqueId?: string;
  /** Tabelle: Datensätze vorhanden (aus der Datenstands-Abfrage) */
  hasRows?: boolean;
  /** Tabelle: Primärschlüssel (Live-Zählung, wenn die Momentaufnahme veraltet ist) */
  pk?: string;
  /** Beziehung N:N: Zwischentabelle; 1:N: Nachschlagespalte an der Tabelle refs[0] */
  intersect?: string;
  refAttr?: string;
  /** Sperrgrund unabhängig von der Mitgliedschaft (z. B. ausführbare Webressource) – greift nur, wenn die Komponente entfernt würde */
  execBlock?: string;
}

/** Datensatz-Komponenten: Entity-Set, Schlüssel, Spalten */
const RECORD_TYPES: { [type: number]: { set: string; pk: string; select: string[]; kind: PurgeKind } } = {
  29: { set: 'workflows', pk: 'workflowid', select: ['name', 'category', 'statecode', 'ismanaged', 'modifiedon'], kind: 'flow' },
  300: { set: 'canvasapps', pk: 'canvasappid', select: ['name', 'displayname', 'ismanaged'], kind: 'canvas' },
  80: { set: 'appmodules', pk: 'appmoduleid', select: ['name', 'uniquename', 'appmoduleidunique', 'ismanaged'], kind: 'appmodule' },
  62: { set: 'sitemaps', pk: 'sitemapid', select: ['sitemapname', 'ismanaged'], kind: 'sitemap' },
  60: { set: 'systemforms', pk: 'formid', select: ['name', 'objecttypecode', 'ismanaged'], kind: 'form' },
  24: { set: 'systemforms', pk: 'formid', select: ['name', 'objecttypecode', 'ismanaged'], kind: 'form' },
  26: { set: 'savedqueries', pk: 'savedqueryid', select: ['name', 'returnedtypecode', 'ismanaged'], kind: 'view' },
  59: { set: 'savedqueryvisualizations', pk: 'savedqueryvisualizationid', select: ['name', 'primaryentitytypecode', 'ismanaged'], kind: 'chart' },
  61: { set: 'webresourceset', pk: 'webresourceid', select: ['name', 'displayname', 'webresourcetype', 'ismanaged'], kind: 'webresource' },
  380: { set: 'environmentvariabledefinitions', pk: 'environmentvariabledefinitionid', select: ['schemaname', 'displayname', 'ismanaged'], kind: 'envdef' },
  381: { set: 'environmentvariablevalues', pk: 'environmentvariablevalueid', select: ['schemaname', '_environmentvariabledefinitionid_value', 'ismanaged'], kind: 'envvalue' },
  20: { set: 'roles', pk: 'roleid', select: ['name', 'ismanaged'], kind: 'role' }
};
/** Verwaltete Solutions: nur diese Datensatz-Typen lesen (Nutzung, Zuweisungen, Definition der Werte, Art der Webressource) – den Rest prüft die Deinstallation */
const MANAGED_RECORD_TYPES = ['29', '300', '80', '20', '381', '61'];
const CONNREF = { set: 'connectionreferences', pk: 'connectionreferenceid', select: ['connectionreferencelogicalname', 'connectionreferencedisplayname', 'connectionid', 'connectorid', 'ismanaged'] };
const SET_OF: { [k in PurgeKind]?: string } = {
  flow: 'workflows', canvas: 'canvasapps', appmodule: 'appmodules', sitemap: 'sitemaps', form: 'systemforms', view: 'savedqueries',
  chart: 'savedqueryvisualizations', envvalue: 'environmentvariablevalues', envdef: 'environmentvariabledefinitions', connref: 'connectionreferences',
  relationship: 'RelationshipDefinitions', table: 'EntityDefinitions', choice: 'GlobalOptionSetDefinitions', webresource: 'webresourceset', role: 'roles'
};

/** Neutrale Container: Default (enthält alles), Active und Basic. Die „Common Data Services Default Solution“ ist eine normale Solution. */
function isNeutral(sol: IRecord | undefined): boolean {
  if (!sol) {
    return false;
  }
  const id = str(sol.solutionid).toLowerCase();
  const u = str(sol.uniquename).toLowerCase();
  return id === DEFAULT_SOLUTION_ID || id === ACTIVE_SOLUTION_ID || u === 'default' || u === 'active' || u === 'basic';
}

/** Mitgliedschaft von Komponenten in anderen Solutions (Blöcke ≤ 50 IDs) – wirft, wenn nicht prüfbar */
async function otherMemberships(svc: DataverseService, solutionId: string, ids: string[]): Promise<IRecord[]> {
  let rows: IRecord[] = [];
  for (const part of chunks(ids, 50)) {
    const path = `solutioncomponents?$select=objectid,componenttype,_solutionid_value&$filter=${enc(`(${part.map(i => `objectid eq ${i}`).join(' or ')}) and _solutionid_value ne ${solutionId}`)}`
      + '&$expand=solutionid($select=solutionid,uniquename,friendlyname,ismanaged)';
    rows = rows.concat(await rawAll(svc, path, 20000));
  }
  return rows;
}

/**
 * Live-Vorschau für eine Solution: Zugriff, Rolle, Ersteller, Sperren, Komponenten, Mitgliedschaft, Verwendung von außen, Datenstand,
 * Datenverlust, Warnungen. Wirft nicht – Fehler stehen als „nicht prüfbar“ im Plan (state 'error' bzw. Sperrgrund).
 */
export async function previewPurge(ctx: IPurgeContext, c: ISolCandidate, onStep?: (text: string) => void): Promise<IPurgePlan> {
  const plan: IPurgePlan = {
    candidate: c, state: 'ready', blocks: [], deletes: [], keeps: [], warnings: [], records: 0, dataLoss: [], connections: [], hash: '',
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

/**
 * Ersteller der Solution live im Environment (createdby): Anwendungsbenutzer, SYSTEM/INTEGRATION bzw. ohne Entra-Objekt sperren immer;
 * der Ersteller muss im Environment deaktiviert sein – auch wenn laut CoE nur der eingetragene Besitzer ungültig ist (ein aktiver Ersteller
 * ist eine verantwortliche Person, die man fragen kann). Status nicht lesbar → sperren. Liefert die Kennung für den Hash.
 */
function creatorCheck(c: ISolCandidate, cb: IRecord | undefined, block: (t: string) => void): string {
  if (!cb || !str(cb.systemuserid)) {
    block('Ersteller der Solution im Environment nicht lesbar – Besitz nicht prüfbar.');
    return 'unbekannt';
  }
  const name = str(cb.fullname) || str(cb.systemuserid);
  const access = cb.accessmode === null || cb.accessmode === undefined || cb.accessmode === '' ? NaN : Number(cb.accessmode);
  const sig = [cb.systemuserid, cb.applicationid, cb.isdisabled, cb.azureactivedirectoryobjectid, cb.accessmode].map(str).join('|');
  if (str(cb.applicationid)) {
    block(`Ersteller „${name}“ ist ein Anwendungsbenutzer (Dienstprinzipal) – zählt als gültiger Besitzer, nicht bearbeitbar.`);
  } else if (/^(system|integration)$/i.test(name.trim())) {
    block(`Ersteller SYSTEM/INTEGRATION – Besitz nicht prüfbar („${name}“).`);
  } else if (!str(cb.azureactivedirectoryobjectid) || [0, 1, 2].indexOf(access) < 0) {
    block(`Ersteller „${name}“ ist kein interaktiver Entra-Benutzer (z. B. SYSTEM/INTEGRATION, Support) – Besitz nicht prüfbar.`);
  } else if (cb.isdisabled === false) {
    block(c.reasons.some(r => r !== 'ownerinvalid')
      ? `Ersteller ist im Environment noch aktiv: ${name} – laut CoE ungültig, live aber nicht deaktiviert.`
      : `Ersteller ist im Environment noch aktiv: ${name} – bitte als Besitzer eintragen (laut CoE ist nur der eingetragene Besitzer ungültig).`);
  } else if (cb.isdisabled !== true) {
    block(`Status des Erstellers „${name}“ im Environment nicht lesbar – Besitz nicht prüfbar.`);
  }
  return sig;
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

  // 2. Solution live (mit Ersteller)
  step('Solution prüfen …');
  let sol: IRecord;
  try {
    sol = await svc.raw<IRecord>(`solutions(${c.envSolutionId})?$select=solutionid,uniquename,friendlyname,ismanaged,isvisible,version,modifiedon,_parentsolutionid_value`
      + '&$expand=publisherid($select=uniquename,friendlyname),createdby($select=systemuserid,fullname,applicationid,isdisabled,azureactivedirectoryobjectid,accessmode)');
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
  const creatorSig = creatorCheck(c, (sol.createdby || undefined) as IRecord | undefined, block);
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
  const listed = await svc.queryAll('solutioncomponents', ['solutioncomponentid', 'componenttype', 'objectid', 'rootcomponentbehavior', 'rootsolutioncomponentid', 'ismetadata'],
    `_solutionid_value eq ${c.envSolutionId}`, MAX_COMPONENTS + 1);
  plan.componentCount = listed.records.length;
  if (listed.truncated || listed.records.length > MAX_COMPONENTS) {
    block(`Zu groß: mehr als ${MAX_COMPONENTS} Komponenten – bitte manuell löschen.`);
    return;
  }
  const comps: IComp[] = listed.records.map(r => ({
    type: Number(r.componenttype), objectId: str(r.objectid).toLowerCase(), componentId: str(r.solutioncomponentid).toLowerCase(),
    rootId: str(r.rootsolutioncomponentid).toLowerCase(), behavior: Number(r.rootcomponentbehavior || 0), name: '', typeName: TYPE_NAME[Number(r.componenttype)] || ''
  })).filter(x => GUID_RE.test(x.objectId));
  if (comps.length < listed.records.length) {
    block('Mindestens eine Komponente hat keine lesbare ID – nicht prüfbar.');
  }

  // Namen/Typnamen und Tabelle (Spalten, Schlüssel) aus der Komponentenübersicht – tolerant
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
    // ohne Übersicht: Namen aus den Tabellen; Spalten und Schlüssel ohne Tabellenangabe sind dann nicht prüfbar
  }
  // Dynamische Typnummern (Verbindungsreferenz, Copilot …)
  const dynTypes = comps.map(x => x.type).filter((t, i, a) => t >= 10000 && a.indexOf(t) === i);
  const dyn: { [t: number]: string } = {};
  if (dynTypes.length) {
    try {
      const defs = await svc.query('solutioncomponentdefinitions', ['solutioncomponenttype', 'primaryentityname'], dynTypes.map(t => `solutioncomponenttype eq ${t}`).join(' or '), 200);
      defs.forEach(d => { dyn[Number(d.solutioncomponenttype)] = str(d.primaryentityname).toLowerCase(); });
    } catch {
      // unbekannte Typen bleiben unbekannt (sperren)
    }
  }
  comps.forEach(x => {
    const s = summary[x.objectId];
    x.name = (s && s.name) || '';
    x.typeName = x.typeName || (s && s.typeName) || (x.type >= 10000 && dyn[x.type] ? dyn[x.type] : `Typ ${x.type}`);
    if (s && s.table && LOGICAL_RE.test(s.table)) {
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
  // verwaltet: nur, was die Nutzung zeigt (Flows, Apps), Rollen (Zuweisungen) und Umgebungsvariablen-Werte (Definition)
  Object.keys(RECORD_TYPES).filter(k => !managed || MANAGED_RECORD_TYPES.indexOf(k) >= 0).forEach(k => {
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
        const table = str(r.objecttypecode).toLowerCase();
        // Dashboards (objecttypecode „none“) gehören zu keiner Tabelle
        if (table !== 'none') {
          x.table = table;
          x.sub = true;
        }
      } else if (t === 26) {
        x.table = str(r.returnedtypecode).toLowerCase();
        x.sub = true;
      } else if (t === 59) {
        x.table = str(r.primaryentitytypecode).toLowerCase();
        x.sub = true;
      } else if (t === 381) {
        x.parentId = str(r._environmentvariabledefinitionid_value).toLowerCase();
      } else if (t === 80) {
        x.uniqueId = str(r.appmoduleidunique).toLowerCase();
      } else if (t === 61) {
        const wt = r.webresourcetype === null || r.webresourcetype === undefined || r.webresourcetype === '' ? NaN : Number(r.webresourcetype);
        if (EXEC_WEBRESOURCES[wt]) {
          x.execBlock = `Webressource „${x.name}“ (${EXEC_WEBRESOURCES[wt]}) – Nutzung über Menüband, Skripte oder Links nicht prüfbar – bitte manuell löschen.`;
        } else if (PASSIVE_WEBRESOURCES.indexOf(wt) < 0) {
          x.unreadable = `Webressource „${x.name}“: Art nicht lesbar${isNaN(wt) ? '' : ` (Typ ${wt})`} – Nutzung nicht prüfbar`;
        }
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
  // Metadaten (verwaltet: Tabellen und Beziehungen hier, Spalten und Schlüssel erst in managedChecks – nur an bleibenden Tabellen)
  const metaJobs = comps.filter(x => x.type === 1 || (managed ? [3, 10] : [2, 3, 10, 9]).indexOf(x.type) >= 0);
  await pool(metaJobs, 4, async x => {
    try {
      if (x.type === 1) {
        const m = await svc.raw<IRecord>(`EntityDefinitions(${x.objectId})?$select=LogicalName,EntitySetName,PrimaryIdAttribute,IsCustomEntity,IsManaged,DisplayName`);
        x.table = str(m.LogicalName).toLowerCase();
        x.entitySet = str(m.EntitySetName);
        x.pk = str(m.PrimaryIdAttribute).toLowerCase();
        x.name = labelOf(m.DisplayName) || x.table;
        x.managed = m.IsManaged === true;
        x.custom = m.IsCustomEntity === true;
        x.ownTable = x.custom && !x.managed && x.behavior === 0;
        x.kind = 'table';
        if (!x.ownTable && !managed) {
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
        x.sub = true;
        if (m.IsCustomAttribute !== true || x.managed) {
          x.keep = 'Systemspalte bzw. verwaltete Spalte';
        }
      } else if (x.type === 3 || x.type === 10) {
        // ohne $select: liefert den abgeleiteten Typ samt Tabellen (1:N bzw. N:N), Zwischentabelle bzw. Nachschlagespalte
        const m = await svc.raw<IRecord>(`RelationshipDefinitions(${x.objectId})`);
        x.name = str(m.SchemaName) || x.name;
        x.managed = m.IsManaged === true;
        x.kind = 'relationship';
        // benutzerdefiniert unbekannt (nicht true/false) → wie benutzerdefiniert behandeln (im Zweifel prüfen)
        x.custom = m.IsCustomRelationship === false ? false : m.IsCustomRelationship === true ? true : undefined;
        if (str(m.Entity1LogicalName) || str(m.Entity2LogicalName)) {
          x.relType = 'nn';
          x.refs = [str(m.Entity1LogicalName).toLowerCase(), str(m.Entity2LogicalName).toLowerCase()];
          x.intersect = str(m.IntersectEntityName).toLowerCase();
        } else if (str(m.ReferencingEntity) || str(m.ReferencedEntity)) {
          x.relType = '1n';
          x.refs = [str(m.ReferencingEntity).toLowerCase(), str(m.ReferencedEntity).toLowerCase()];
          x.refAttr = str(m.ReferencingAttribute).toLowerCase();
        }
        if (!managed && (m.IsCustomRelationship !== true || x.managed)) {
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
    if (!x.unreadable && !x.unsupported) {
      if (managed) {
        // Positivliste: nur geprüfte bzw. passive Typen; dazu Verbindungsreferenzen
        if (CHECKED_TYPES.indexOf(x.type) < 0 && !(x.type >= 10000 && dyn[x.type] === 'connectionreference')) {
          x.unsupported = true;
        }
      } else if (x.type === 14) {
        // Tabellenschlüssel: nur mit seiner Tabelle (nie einzeln)
        x.sub = true;
      } else if (!x.kind) {
        x.unsupported = true;
      }
    }
    if (!x.name) {
      x.name = `${x.objectId.slice(0, 8)}…`;
    }
  });

  if (managed) {
    await managedChecks(ctx, svc, c, plan, comps, recent, block, warn, step);
    finishHash(plan, comps, creatorSig);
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

  // 6. Mitgliedschaft in anderen Solutions (Default/Active/Basic sind neutral)
  const ids = comps.map(x => x.objectId).concat(Object.keys(subOf)).filter((v, i, a) => a.indexOf(v) === i);
  const elsewhere: { [id: string]: string } = {};
  try {
    (await otherMemberships(svc, c.envSolutionId, ids)).forEach(r => {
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
  } catch (e) {
    block(`Mitgliedschaft in anderen Solutions nicht prüfbar: ${errText(e)}`);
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
    } else if (x.execBlock) {
      block(x.execBlock);
    } else {
      del.push(x);
    }
  });
  if (unsupported.length) {
    block(`Enthält Komponenten, die das Cockpit nicht sicher löschen kann (bitte manuell): ${listText(unsupported)}.`);
  }
  // Tabellen, die gelöscht werden; Unterkomponenten gehen nur mit ihrer Tabelle – an bleibenden Tabellen bleiben sie
  const deletedTables: { [logical: string]: boolean } = {};
  del.filter(x => x.kind === 'table').forEach(x => { deletedTables[x.table || ''] = true; });
  const byComponentId: { [id: string]: IComp } = {};
  comps.forEach(x => { if (x.componentId) { byComponentId[x.componentId] = x; } });
  const tableName = (logical: string): string => {
    const t = comps.filter(x => x.type === 1 && x.table === logical)[0];
    return t ? t.name : logical;
  };
  const keepAs = (x: IComp, reason: string): void => { plan.keeps.push({ name: x.name, typeName: x.typeName, reason }); };
  let final: IComp[] = [];
  del.forEach(x => {
    const root = x.rootId ? byComponentId[x.rootId] : undefined;
    const rootTable = root && root !== x && root.type === 1 ? root.table || '' : '';
    if (rootTable && !deletedTables[rootTable]) {
      // Stammkomponente ist eine bleibende Tabelle → nie einzeln löschen
      keepAs(x, `gehört zur bleibenden Tabelle „${tableName(rootTable)}“`);
      return;
    }
    if (x.sub) {
      const t = x.table || rootTable;
      if (!t) {
        block(`Nicht prüfbar: ${x.typeName} „${x.name}“ ist keiner Tabelle zuordenbar.`);
      } else if (!deletedTables[t]) {
        keepAs(x, `gehört zur bleibenden Tabelle „${tableName(t)}“`);
      }
      // sonst: geht mit der Tabelle
      return;
    }
    if (x.kind === 'relationship') {
      const refs = x.refs || [];
      if (refs.length !== 2 || !refs[0] || !refs[1]) {
        block(`Nicht prüfbar: Tabellen der Beziehung „${x.name}“ unbekannt.`);
      } else if (x.relType === 'nn') {
        if (deletedTables[refs[0]] && deletedTables[refs[1]]) {
          final.push(x);
        } else if (deletedTables[refs[0]] || deletedTables[refs[1]]) {
          const stays = deletedTables[refs[0]] ? refs[1] : refs[0];
          block(`Beziehung „${x.name}“ verbindet die bleibende Tabelle „${tableName(stays)}“ mit einer zu löschenden Tabelle – deren Zuordnungen gingen verloren (bitte manuell).`);
        } else {
          keepAs(x, 'Beziehung zwischen bleibenden Tabellen');
        }
      } else if (deletedTables[refs[0]]) {
        final.push(x);
      } else if (deletedTables[refs[1]]) {
        block(`Beziehung „${x.name}“ legt eine Nachschlagespalte an der bleibenden Tabelle „${tableName(refs[0])}“ an (Verweis auf die zu löschende Tabelle „${tableName(refs[1])}“) – bitte manuell.`);
      } else {
        keepAs(x, 'Beziehung zwischen bleibenden Tabellen');
      }
      return;
    }
    final.push(x);
  });
  // Umgebungsvariablen-Werte nur zusammen mit ihrer Definition löschen
  const finalDefs: { [id: string]: boolean } = {};
  final.filter(x => x.kind === 'envdef').forEach(x => { finalDefs[x.objectId] = true; });
  final = final.filter(x => {
    if (x.kind !== 'envvalue') {
      return true;
    }
    if (!x.parentId || !GUID_RE.test(x.parentId)) {
      block(`Nicht prüfbar: Zugehörige Umgebungsvariable des Werts „${x.name}“ unbekannt.`);
      return false;
    }
    if (!finalDefs[x.parentId]) {
      const def = comps.filter(d => d.objectId === x.parentId)[0];
      keepAs(x, `Wert der bleibenden Umgebungsvariable${def ? ` „${def.name}“` : ''}`);
      return false;
    }
    return true;
  });

  // 8. Nutzung live: Flows, Apps (App-Starts laut CoE), Datenstand eigener Tabellen, Rollen-Zuweisungen, Model-driven Apps
  step('Nutzung live prüfen …');
  await usageChecks(ctx, svc, c, final, recent, block, warn);
  await roleChecks(svc, final.filter(x => x.kind === 'role'), block);
  const deletedTableIds: { [metadataId: string]: boolean } = {};
  final.filter(x => x.kind === 'table').forEach(x => { deletedTableIds[x.objectId] = true; });
  await appModuleChecks(svc, final.filter(x => x.kind === 'appmodule'), deletedTableIds, comps, block, warn);

  // 9. Verwendung von außen (RetrieveDependenciesForDelete je Komponente) und Reihenfolge nach Abhängigkeiten innerhalb der Solution
  step('Verwendung von außen prüfen …');
  const inFinal: { [id: string]: boolean } = {};
  final.forEach(x => { inFinal[x.objectId] = true; });
  /** Komponente in der Löschmenge, mit der eine abhängige Komponente gelöscht wird (Unterkomponente → ihre Tabelle) */
  const carrier = (id: string): string => (inFinal[id] ? id : subOf[id] && inFinal[subOf[id]] ? subOf[id] : '');
  const names: { [id: string]: string } = {};
  comps.forEach(x => { names[x.objectId] = `${x.typeName} „${x.name}“`; });
  /** [vorher, nachher]: die abhängige Komponente muss vor ihrem Ziel gelöscht werden */
  const edges: [string, string][] = [];
  await pool(final, 4, async x => {
    try {
      const res = await svc.raw<unknown>(`RetrieveDependenciesForDelete(ObjectId=@p1,ComponentType=@p2)?@p1=${x.objectId}&@p2=${x.type}`);
      dependencyRows(res).forEach(d => {
        const dep = str(d.dependentcomponentobjectid).toLowerCase();
        if (!dep) {
          return;
        }
        const via = carrier(dep);
        if (!via) {
          const t = Number(d.dependentcomponenttype);
          block(`Wird noch verwendet: ${names[dep] || `${TYPE_NAME[t] || `Typ ${t}`} ${dep.slice(0, 8)}…`} hängt von ${x.typeName} „${x.name}“ ab.`);
        } else if (via !== x.objectId) {
          edges.push([via, x.objectId]);
        }
      });
    } catch (e) {
      block(`Verwendung von ${x.typeName} „${x.name}“ nicht prüfbar: ${errText(e)}`);
    }
  });
  const ordered = orderByDependencies(final, edges);
  if (!ordered) {
    block('Zyklische Abhängigkeiten zwischen Komponenten der Solution – keine sichere Löschreihenfolge (bitte manuell).');
  }

  // 10. Datenverlust: Datensätze eigener Tabellen (Anzahl unbekannt → sperren); feste Reihenfolge für Anzeige, Bestätigung und Hash
  await tableDataLoss(svc, final.filter(x => x.kind === 'table'), plan, block);
  sortDataLoss(plan);

  plan.deletes = (ordered || final).map(x => ({
    kind: x.kind as PurgeKind, type: x.type, objectId: x.objectId, name: x.name, table: x.table, tableId: x.tableId, entitySet: x.entitySet, on: x.on
  }));
  // je Verbindung ein Eintrag; die objectIds aller ihrer Verbindungsreferenzen (Abbruch: Prüfung, sobald keine mehr besteht)
  plan.connections = [];
  final.filter(x => x.kind === 'connref' && !!x.connectionId).forEach(x => {
    const hit = plan.connections.filter(y => y.name === x.connectionId)[0];
    if (hit) {
      hit.referenceIds.push(x.objectId);
    } else {
      plan.connections.push({ name: x.connectionId || '', connector: x.connector || '', reference: x.name, referenceIds: [x.objectId] });
    }
  });
  finishHash(plan, comps, creatorSig);
}

/** Topologische Sortierung (Kahn): Kanten [vorher, nachher]; bei Gleichstand PURGE_ORDER, dann Reihenfolge der Komponenten. Zyklus → undefined. */
function orderByDependencies(list: IComp[], edges: [string, string][]): IComp[] | undefined {
  const index: { [id: string]: number } = {};
  list.forEach((x, i) => { index[x.objectId] = i; });
  const indeg = list.map(() => 0);
  const next: number[][] = list.map(() => []);
  edges.forEach(([a, b]) => {
    const ia = index[a];
    const ib = index[b];
    if (ia === undefined || ib === undefined || ia === ib || next[ia].indexOf(ib) >= 0) {
      return;
    }
    next[ia].push(ib);
    indeg[ib]++;
  });
  const rank = (i: number): number => PURGE_ORDER.indexOf(list[i].kind as PurgeKind) * 100000 + i;
  const open = list.map((_x, i) => i).filter(i => indeg[i] === 0);
  const out: IComp[] = [];
  while (open.length) {
    open.sort((a, b) => rank(a) - rank(b));
    const i = open.shift() as number;
    out.push(list[i]);
    next[i].forEach(j => {
      indeg[j]--;
      if (indeg[j] === 0) {
        open.push(j);
      }
    });
  }
  return out.length === list.length ? out : undefined;
}

/** Datenverlust in fester Reihenfolge (Tabellen vor Spalten, dann nach logischem Namen) – unabhängig von der Antwortreihenfolge */
function sortDataLoss(plan: IPurgePlan): void {
  plan.dataLoss.sort((a, b) => (a.kind !== b.kind ? (a.kind === 'table' ? -1 : 1) : a.logical < b.logical ? -1 : a.logical > b.logical ? 1 : 0));
}

function finishHash(plan: IPurgePlan, comps: IComp[], creatorSig: string): void {
  const key = comps.map(x => `${x.type}:${x.objectId}:${x.kind || '-'}:${x.keep ? 'k' : ''}:${x.parentId || ''}:${(x.refs || []).join('>')}`
    + `:${x.custom === false ? 's' : ''}:${x.refAttr || ''}:${x.execBlock ? 'x' : ''}`).sort().join('|');
  const keeps = plan.keeps.map(k => `${k.name}=${k.reason}`).sort().join('|');
  // zusätzlich sortiert: die Reihenfolge der Antworten darf den Hash nie ändern
  const loss = plan.dataLoss.map(d => `${d.kind}:${d.logical}:${d.count}${d.atLeast ? '+' : ''}`).sort().join(',');
  plan.hash = hashOf(`${key}#${plan.version}#${plan.modifiedOn}#${plan.deletes.map(d => d.objectId).join(',')}#${plan.connections.map(x => x.name).join(',')}`
    + `#${creatorSig}#${keeps}#${loss}`);
}

/**
 * Nutzung live: kürzlich geänderte Flows, eingeschaltete Flows (Läufe laut „Flow Last Run On“ im CoE), App-Starts laut CoE, Datenstand der
 * Tabellen, die gelöscht werden
 */
async function usageChecks(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, list: IComp[], recent: (iso: string) => boolean,
  block: (t: string) => void, warn: (t: string) => void): Promise<void> {
  const flows = list.filter(x => x.kind === 'flow');
  flows.forEach(x => {
    if (recent(x.modified || '')) {
      block(`${x.typeName} „${x.name}“ wurde am ${day(x.modified || '')} geändert.`);
    }
  });
  await runChecks(ctx, svc, c, flows.filter(x => x.on && !recent(x.modified || '')), recent, block, warn);
  const apps = list.filter(x => x.kind === 'canvas');
  if (apps.length) {
    const since = ctx.launchesSince || '';
    if (ctx.launchesTracked !== true) {
      block(`App-Starts werden im CoE nicht (aktuell) erfasst – die Nutzung der App „${apps[0].name}“ ist nicht prüfbar.`);
    } else if (!since || isNaN(Date.parse(since)) || Date.parse(since) > usageCutoff(ctx.months).getTime()) {
      block(`App-Starts werden im CoE erst seit ${since ? day(since) : 'unbekannt'} lückenlos erfasst – die Nutzung der App „${apps[0].name}“ über ${ctx.months} Monate ist nicht prüfbar.`);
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
      const row = (res.value || [])[0];
      x.hasRows = !!row;
      const last = str((row || {}).modifiedon);
      if (recent(last)) {
        block(`Tabelle „${x.name}“: Daten am ${day(last)} geändert.`);
      }
    } catch (e) {
      block(`Datenstand der Tabelle „${x.name}“ nicht prüfbar: ${errText(e)}`);
    }
  });
}

/**
 * Eingeschaltete Flows: Nur Cloud-Flows (Kategorie 5) lassen sich belegen – über „Flow Last Run On“ im CoE, den Ausführungsverlauf in Power Automate
 * und den Laufverlauf im Environment (alle drei müssen passen):
 * 1. Erfassung im Tenant (vom Laden) und im Environment (jüngster Wert jetzt neu gelesen, höchstens RUN_STALE_DAYS alt) – runsIssue wie die Liste.
 * 2. Je Flow die CoE-Zeile desselben Environments (admin_workflowentityid = workflowid oder admin_flowid = workflowid; die Flow-ID in Power
 *    Automate, admin_flowid, kann von der workflowid abweichen – ältere CoE-Versionen ohne die Spalte: nur admin_flowid): fehlt sie, ist sie mehrdeutig oder als gelöscht geführt, ist der Wert leer
 *    (nicht belegt) oder lief der Flow im Zeitraum → sperren.
 * 2b. Ausführungsverlauf in Power Automate (Admin-Schnittstelle, laut Microsoft transaktional, 28–30 Tage, enthält auch laufende bzw. wartende
 *    Läufe, die „Flow Run“ erst nach dem Ende schreibt): ein Lauf im Zeitraum, ein nicht beendeter Lauf oder nicht lesbar → sperren. Eine leere
 *    Antwort allein gilt nicht als Beleg (nicht nachgewiesen, dass die Admin-Schnittstelle alle Läufe liefert) – deshalb zusätzlich Schritt 3.
 * 3. Laufverlauf im Environment (Dataverse-Tabelle „Flow Run“, nur Solution-Flows, Aufbewahrung laut Organisation, Standard 28 Tage): ein Lauf
 *    im Zeitraum → sperren. Er muss mindestens bis zum jüngsten „Flow Last Run On“ des Environments zurückreichen (sonst wäre die Zeit dazwischen
 *    unbelegt) – laut Aufbewahrung, unverändert seit diesem Tag (Änderungsdatum der Organisationseinstellungen) und tatsächlich (ein vor diesem Tag
 *    geschriebener Lauf ist vorhanden); Aufbewahrung 0/unbekannt, nicht lesbar, zu kurz oder seither geändert → sperren. Meldet „Flow Event“ seit
 *    diesem Tag eine unvollständige Erfassung (z. B. Besitzer ohne Leserecht auf „Flow Run“, hohe Last, Speicher voll) → sperren.
 * Sonst Hinweis: Das Löschen schaltet den Flow zuerst aus (nicht verwaltet) bzw. die Deinstallation entfernt ihn (verwaltet).
 */
async function runChecks(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, on: IComp[], recent: (iso: string) => boolean,
  block: (t: string) => void, warn: (t: string) => void): Promise<void> {
  if (!on.length) {
    return;
  }
  const cut = usageCutoff(ctx.months).getTime();
  const envCoeId = (c.envCoeId || '').toLowerCase();
  const nonCloud = on.filter(x => x.category !== 5 || !GUID_RE.test(x.objectId));
  nonCloud.forEach(x => block(`${x.typeName} „${x.name}“ ist eingeschaltet – Läufe sind nicht prüfbar.`));
  const cloud = on.filter(x => nonCloud.indexOf(x) < 0);
  if (!cloud.length) {
    return;
  }
  const notCheckable = (text: string): void => cloud.forEach(x => block(`${x.typeName} „${x.name}“ ist eingeschaltet – ${text}`));
  if (!GUID_RE.test(envCoeId)) {
    notCheckable('Environment im CoE unbekannt, Läufe sind nicht prüfbar.');
    return;
  }
  // 1. jüngster Wert im Environment jetzt (die Werte vom Laden können Tage alt sein)
  let runs: IFlowRunsInfo | undefined = ctx.runs;
  let envNewest = '';
  if (runs && runs.column && runs.checked) {
    const envNew: { [k: string]: string } = {};
    const envFail: { [k: string]: string } = {};
    Object.keys(runs.envNewest).forEach(k => { envNew[k] = runs!.envNewest[k]; });
    Object.keys(runs.envFailed).forEach(k => { envFail[k] = runs!.envFailed[k]; });
    try {
      envNewest = await envNewestRun(ctx.coe, envCoeId);
      envNew[envCoeId] = envNewest;
      delete envFail[envCoeId];
    } catch (e) {
      envFail[envCoeId] = errText(e);
    }
    runs = { column: runs.column, checked: runs.checked, tracked: runs.tracked, since: runs.since, envNewest: envNew, envFailed: envFail };
  }
  const issue = runsIssue(cloud[0].name, runs, envCoeId, cut, ctx.months, day);
  if (issue) {
    notCheckable(`${issue.reason} Läufe sind nicht prüfbar.`);
    return;
  }
  // 2. je Flow „Flow Last Run On“ im CoE (Zuordnung über admin_workflowentityid, sonst admin_flowid)
  let passed: Array<{ x: IComp; ran: string; flowName: string }> = [];
  let byEntity = true;
  for (const part of chunks(cloud, 25)) {
    let rows: IRecord[] | undefined;
    let failed = '';
    for (;;) {
      try {
        const ids = part.map(x => (byEntity ? `admin_workflowentityid eq '${x.objectId}' or ` : '') + `admin_flowid eq ${x.objectId}`).join(' or ');
        rows = await ctx.coe.query('admin_flows', ['admin_flowid', FLOW_LAST_RUN, 'admin_flowdeleted'].concat(byEntity ? ['admin_workflowentityid'] : []),
          `(${ids}) and _admin_flowenvironment_value eq ${envCoeId}`, 100);
        break;
      } catch (e) {
        // ältere CoE-Versionen ohne die Spalte: nur admin_flowid
        if (byEntity && /admin_workflowentityid/i.test(errText(e))) {
          byEntity = false;
          continue;
        }
        failed = errText(e);
        break;
      }
    }
    if (!rows) {
      part.forEach(x => block(`${x.typeName} „${x.name}“ ist eingeschaltet – „Flow Last Run On“ im CoE nicht lesbar: ${failed}`));
      continue;
    }
    const found = rows;
    part.forEach(x => {
      const id = x.objectId.toLowerCase();
      const mine = found.filter(r => str(r.admin_workflowentityid).toLowerCase() === id || str(r.admin_flowid).toLowerCase() === id);
      const r = mine[0];
      const ran = r ? str(r[FLOW_LAST_RUN]) : '';
      if (!r) {
        block(`${x.typeName} „${x.name}“ ist eingeschaltet und im CoE für dieses Environment nicht erfasst – Läufe sind nicht prüfbar.`);
      } else if (mine.length > 1) {
        block(`${x.typeName} „${x.name}“ ist eingeschaltet und im CoE mehrfach erfasst – Läufe sind nicht eindeutig prüfbar.`);
      } else if (!GUID_RE.test(str(r.admin_flowid))) {
        block(`${x.typeName} „${x.name}“ ist eingeschaltet, seine Flow-ID im CoE ist ungültig – Läufe sind nicht prüfbar.`);
      } else if (r.admin_flowdeleted === true) {
          block(`${x.typeName} „${x.name}“ ist eingeschaltet, im CoE aber als gelöscht geführt – Läufe sind nicht prüfbar.`);
      } else if (!ran || isNaN(Date.parse(ran))) {
        block(`${x.typeName} „${x.name}“ ist eingeschaltet, „Flow Last Run On“ ist für ihn im CoE leer (nicht erfasst oder nie gelaufen) – Läufe sind nicht prüfbar.`);
      } else if (recent(ran)) {
        block(`${x.typeName} „${x.name}“ ist eingeschaltet und lief am ${day(ran)} (laut „Flow Last Run On“).`);
      } else {
        passed.push({ x, ran, flowName: str(r.admin_flowid).toLowerCase() });
      }
    });
  }
  if (!passed.length) {
    return;
  }
  // 2b. Ausführungsverlauf in Power Automate (auch laufende Läufe)
  if (!c.envId || !ENV_NAME_RE.test(c.envId)) {
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – Environment in Power Automate unbekannt, der Ausführungsverlauf ist nicht prüfbar.`));
    return;
  }
  const apiOk: typeof passed = [];
  await pool(passed, 3, async p => {
    try {
      const hit = await flowApiRun(ctx, c.envId, p.flowName, cut);
      if (hit) {
        block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet und ${hit} (Ausführungsverlauf in Power Automate).`);
      } else {
        apiOk.push(p);
      }
    } catch (e) {
      block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – Ausführungsverlauf in Power Automate nicht lesbar: ${errText(e)}`);
    }
  });
  passed = apiOk;
  if (!passed.length) {
    return;
  }
  // 3. Laufverlauf im Environment
  let ttl = NaN;
  let orgChanged = '';
  try {
    const org = await svc.raw<IPage>('organizations?$select=flowruntimetoliveinseconds,modifiedon', 1);
    const row = (org.value || [])[0] || {};
    const v = row.flowruntimetoliveinseconds;
    ttl = typeof v === 'number' ? v : NaN;
    orgChanged = str(row.modifiedon);
  } catch (e) {
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – Aufbewahrung des Laufverlaufs im Environment nicht lesbar: ${errText(e)}`));
    return;
  }
  const since = Date.now() - ttl * 1000;
  if (isNaN(ttl) || ttl <= 0) {
    const why = isNaN(ttl) ? 'die Aufbewahrung des Laufverlaufs („Flow Run“) im Environment ist unbekannt (kein Wert)'
      : 'der Laufverlauf im Environment wird nicht gespeichert (Aufbewahrung „Flow Run“ 0)';
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – ${why}, Läufe seit dem ${day(envNewest)} sind nicht prüfbar.`));
    return;
  }
  // Der Laufverlauf muss bis vor den jüngsten „Flow Last Run On“ zurückreichen: laut Aufbewahrung …
  const need = Date.parse(envNewest) - DAY_MS;
  if (since > need) {
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – der Laufverlauf im Environment reicht nur ${Math.floor(ttl / 86400)} Tage zurück, `
      + `„Flow Last Run On“ ist dort nur bis ${day(envNewest)} erfasst – die Zeit dazwischen ist nicht prüfbar.`));
    return;
  }
  // … und unverändert: Die Aufbewahrung gilt je Lauf ab seiner Erfassung. War sie seit dem Stichtag zwischendurch 0 oder kürzer (z. B. um
  // Speicher zu sparen), fehlen Läufe aus dieser Zeit – das zeigt nur das Änderungsdatum der Organisationseinstellungen (jede Änderung, auch
  // andere Einstellungen; im Zweifel sperren).
  if (!orgChanged || isNaN(Date.parse(orgChanged)) || Date.parse(orgChanged) > need) {
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – die Einstellungen des Environments wurden ${orgChanged && !isNaN(Date.parse(orgChanged))
      ? `am ${day(orgChanged)} geändert` : 'zu unbekannter Zeit geändert'} (die Aufbewahrung des Laufverlaufs könnte seit dem ${day(new Date(need).toISOString())} `
      + 'zwischendurch kürzer gewesen sein) – Läufe seither sind nicht sicher prüfbar.'));
    return;
  }
  // … und tatsächlich: Ein Lauf, der vor dem Stichtag zuletzt geschrieben wurde (modifiedon – die Aufbewahrung zählt ab dem Schreiben, lange
  // Läufe werden erst am Ende geschrieben), ist noch vorhanden
  try {
    const old = await svc.raw<IPage>(`flowruns?$select=flowrunid&$filter=${enc(`modifiedon le ${new Date(need).toISOString()}`)}&$top=1`, 1);
    if (!(old.value || []).length) {
      passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – der Laufverlauf im Environment enthält keinen Lauf, der vor dem ${day(new Date(need).toISOString())} `
        + `gespeichert wurde (Aufbewahrung erst kürzlich erhöht oder eingeschaltet, oder liefen dort vorher keine Flows?), „Flow Last Run On“ ist dort nur bis ${day(envNewest)} erfasst – die Zeit dazwischen ist nicht prüfbar.`));
      return;
    }
  } catch (e) {
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – Tiefe des Laufverlaufs im Environment („Flow Run“) nicht prüfbar: ${errText(e)}`));
    return;
  }
  // … und vollständig: „Flow Event“ meldet ausgelassene Läufe (Besitzer ohne Leserecht auf „Flow Run“, hohe Last, Speicher, Aufbewahrung 0 …);
  // fehlende Meldungen beweisen laut Microsoft keine Vollständigkeit – deshalb zusätzlich der Ausführungsverlauf in Power Automate (2b)
  try {
    const needIso = new Date(need).toISOString();
    const codes = FLOW_EVENT_CODES.map(k => `eventcode eq '${k}'`).join(' or ');
    const ev = await svc.raw<IPage>(`flowevents?$select=eventcode,createdon,modifiedon&$filter=${enc(`(createdon ge ${needIso} or modifiedon ge ${needIso}) `
      + `and (eventtype eq 'FlowRunIngestion' or ${codes})`)}&$top=1`, 1);
    const e0 = (ev.value || [])[0];
    if (e0) {
      const code = str(e0.eventcode) || 'unbekannt';
      passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – der Laufverlauf im Environment ist seit dem ${day(needIso)} unvollständig `
        + `(„Flow Event“ ${code}${code === 'ElasticTableNoRoleForUser' ? ': ein Flow-Besitzer hat kein Leserecht auf „Flow Run“' : ''}) – Läufe sind nicht sicher prüfbar.`));
      return;
    }
  } catch (e) {
    passed.forEach(p => block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – Meldungen zur Vollständigkeit des Laufverlaufs („Flow Event“) nicht lesbar: ${errText(e)}`));
    return;
  }
  const from = new Date(cut).toISOString();
  await pool(passed, 3, async p => {
    try {
      const res = await svc.raw<IPage>(`flowruns?$select=starttime&$filter=${enc(`_workflow_value eq ${p.x.objectId} and starttime ge ${from}`)}&$top=1`, 1);
      const r = (res.value || [])[0];
      if (r) {
        block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet und lief am ${day(str(r.starttime))} (Laufverlauf im Environment).`);
      } else {
        warn(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet, lief laut „Flow Last Run On“ zuletzt am ${day(p.ran)} und laut Ausführungsverlauf in Power Automate `
          + `und Laufverlauf im Environment (${Math.floor(ttl / 86400)} Tage) seither nicht und läuft gerade nicht – ${c.managed ? 'die Deinstallation entfernt ihn (das Cockpit schaltet ihn vorher nicht aus).'
            : 'wird beim Löschen zuerst ausgeschaltet.'}`);
      }
    } catch (e) {
      block(`${p.x.typeName} „${p.x.name}“ ist eingeschaltet – Laufverlauf im Environment („Flow Run“) nicht lesbar: ${errText(e)}`);
    }
  });
}

const FLOW_ADMIN_ENVS = 'https://api.flow.microsoft.com/providers/Microsoft.ProcessSimple/scopes/admin/environments';
/** Name eines Environments in Power Automate (GUID bzw. „Default-<Tenant>“) */
const ENV_NAME_RE = /^[A-Za-z0-9-]+$/;
/** Folgeseiten nur auf dem Power-Automate-Host bzw. regionalen Unterdomains (sonst ginge das Token an einen fremden Server) */
const FLOW_HOST_RE = /^https:\/\/([a-z0-9-]+\.)*api\.flow\.microsoft\.com(:443)?\//i;
/** beendete Läufe – alles andere (Running, Waiting, Suspended …) gilt als laufend */
const RUN_DONE = ['succeeded', 'failed', 'cancelled', 'canceled', 'timedout', 'skipped', 'aborted', 'faulted', 'ignored'];
/** „Flow Event“-Codes, die eine unvollständige Erfassung in „Flow Run“ melden (laut Microsoft) */
const FLOW_EVENT_CODES = ['isFlowRunIngestionECSDisabled', 'TtlSettingEqual0', 'IngestionDisabledByOrgSettings', 'ElasticTableStorageCapacityReached',
  'ElasticTablePartitionLimitReached', 'IngestionRateDataLoss', 'FlowRunsEventLoadingFailed', 'FlowRunsTTlSettingFailedMessage', 'ElasticTableNoRoleForUser'];
interface IFlowApiRun { properties?: { startTime?: string; endTime?: string; status?: string } }

/**
 * Ausführungsverlauf eines Flows in Power Automate (Admin-Schnittstelle, neueste zuerst): '' = kein Lauf ab from und keiner, der noch läuft;
 * sonst die Beschreibung des Treffers („lief am …“ bzw. „läuft gerade …“). Nur HTTP 200 mit Liste zählt; höchstens 10 Seiten.
 */
async function flowApiRun(ctx: IPurgeContext, envId: string, flowName: string, from: number): Promise<string> {
  let url = `${FLOW_ADMIN_ENVS}/${enc(envId)}/flows/${enc(flowName)}/runs?api-version=2016-11-01`;
  for (let page = 0; url; page++) {
    if (page >= 10) {
      throw new Error('mehr als 10 Seiten Läufe');
    }
    if (!FLOW_HOST_RE.test(url)) {
      throw new Error('Folgeseite auf einem unerwarteten Server');
    }
    const text = await adminRequest(() => ctx.factory.getClient(FLOW_RESOURCE), FLOW_RESOURCE, 'GET', url);
    let body: { value?: IFlowApiRun[]; nextLink?: string; '@odata.nextLink'?: string } | undefined;
    try {
      body = text ? JSON.parse(text) : undefined;
    } catch (e) {
      body = undefined;
    }
    if (!body || !Array.isArray(body.value)) {
      throw new Error('unerwartete Antwort');
    }
    for (const r of body.value) {
      const p = (r && r.properties) || {};
      const start = Date.parse(p.startTime || '');
      const status = String(p.status || '');
      const since = isNaN(start) ? '' : ` (gestartet am ${day(p.startTime || '')})`;
      if (RUN_DONE.indexOf(status.toLowerCase()) < 0) {
        return `läuft gerade${since} – Status „${status || 'unbekannt'}“`;
      }
      if (!p.endTime) {
        return `hat einen Lauf ohne Endzeit${since} – Status „${status}“`;
      }
      if (isNaN(start) || start >= from) {
        return isNaN(start) ? 'hat einen Lauf ohne lesbare Startzeit' : `lief am ${day(p.startTime || '')}`;
      }
    }
    url = String(body.nextLink || body['@odata.nextLink'] || '');
  }
  return '';
}

/**
 * Sicherheitsrollen: Zuweisungen an Benutzer und Teams (Stammrolle und ihre Kopien in den Geschäftsbereichen).
 * Mindestens eine Zuweisung bzw. nicht prüfbar → sperren.
 */
async function roleChecks(svc: DataverseService, roles: IComp[], block: (t: string) => void): Promise<void> {
  await pool(roles, 3, async x => {
    try {
      const copies = (await rawAll(svc, `roles?$select=roleid&$filter=${enc(`roleid eq ${x.objectId} or _parentrootroleid_value eq ${x.objectId}`)}`, 5000))
        .map(r => str(r.roleid).toLowerCase()).filter(id => GUID_RE.test(id));
      if (copies.indexOf(x.objectId) < 0) {
        copies.push(x.objectId);
      }
      for (const part of chunks(copies, 25)) {
        const filter = enc(part.map(id => `roleid eq ${id}`).join(' or '));
        const [users, teams] = await Promise.all([
          svc.raw<IPage>(`systemuserrolescollection?$select=systemuserroleid&$filter=${filter}&$top=1`, 1),
          svc.raw<IPage>(`teamrolescollection?$select=teamroleid&$filter=${filter}&$top=1`, 1)
        ]);
        if ((users.value || []).length || (teams.value || []).length) {
          block(`Sicherheitsrolle „${x.name}“ ist ${(users.value || []).length ? 'Benutzern' : 'Teams'} zugewiesen – sie gäbe ihnen Zugriff; bitte manuell.`);
          return;
        }
      }
    } catch (e) {
      block(`Zuweisungen der Sicherheitsrolle „${x.name}“ nicht prüfbar: ${errText(e)}`);
    }
  });
}

/**
 * Model-driven Apps: Starts erfasst das CoE nicht. Zulassen nur, wenn alle Tabellen der App mitgelöscht werden
 * (dann zeigt deren Datenstand die Nutzung); sonst bzw. wenn nicht lesbar → sperren.
 */
async function appModuleChecks(svc: DataverseService, apps: IComp[], deletedTableIds: { [metadataId: string]: boolean }, comps: IComp[],
  block: (t: string) => void, warn: (t: string) => void): Promise<void> {
  const known: { [id: string]: string } = {};
  comps.filter(x => x.type === 1).forEach(x => { known[x.objectId] = x.name; });
  await pool(apps, 3, async x => {
    if (!x.uniqueId || !GUID_RE.test(x.uniqueId)) {
      block(`Nutzung der Model-driven App „${x.name}“ nicht prüfbar (Kennung der App unbekannt).`);
      return;
    }
    try {
      const rows = await svc.query('appmodulecomponents', ['objectid', 'componenttype'], `_appmoduleidunique_value eq ${x.uniqueId} and componenttype eq 1`, 1000);
      const tableIds = rows.map(r => str(r.objectid).toLowerCase()).filter(id => GUID_RE.test(id)).filter((v, i, a) => a.indexOf(v) === i);
      if (!tableIds.length) {
        block(`Nutzung der Model-driven App „${x.name}“ nicht prüfbar (keine Tabellen der App lesbar).`);
        return;
      }
      const staying = tableIds.filter(id => !deletedTableIds[id]);
      if (!staying.length) {
        warn(`Model-driven App „${x.name}“: Starts erfasst das CoE nicht – geprüft wurde der Datenstand ihrer Tabellen (alle werden mitgelöscht).`);
        return;
      }
      const labels: string[] = [];
      for (const id of staying.slice(0, 3)) {
        if (known[id]) {
          labels.push(known[id]);
          continue;
        }
        const m = await svc.raw<IRecord>(`EntityDefinitions(${id})?$select=LogicalName`).catch(() => undefined);
        labels.push(m && str(m.LogicalName) ? str(m.LogicalName) : `${id.slice(0, 8)}…`);
      }
      block(`Nutzung der Model-driven App „${x.name}“ nicht prüfbar (arbeitet auf der bleibenden Tabelle ${labels.map(l => `„${l}“`).join(', ')}${staying.length > 3 ? ' …' : ''}) – bitte manuell.`);
    } catch (e) {
      block(`Nutzung der Model-driven App „${x.name}“ nicht prüfbar: ${errText(e)}`);
    }
  });
}

/**
 * Datenverlust in Tabellen, die gelöscht werden: Anzahl > 0 → Bestätigung; Anzahl unbekannt → sperren.
 * RetrieveTotalRecordCount ist eine Momentaufnahme (bis zu 24 h alt): meldet sie 0, obwohl die Tabelle Datensätze hat, wird live gezählt
 * („mind. 5.000“ ab der Zählgrenze); lässt sich auch live nichts zählen → sperren.
 */
async function tableDataLoss(svc: DataverseService, tables: IComp[], plan: IPurgePlan, block: (t: string) => void): Promise<void> {
  if (!tables.length) {
    return;
  }
  const bad = tables.filter(t => !t.table || !LOGICAL_RE.test(t.table));
  if (bad.length) {
    block(`Anzahl der Datensätze nicht ermittelbar (${bad.map(t => `„${t.name}“`).join(', ')}) – nicht prüfbar.`);
    plan.records = -1;
    return;
  }
  try {
    const list = tables.map(t => `'${lit(t.table || '')}'`).join(',');
    const res = await svc.raw<{ EntityRecordCountCollection?: { Keys?: string[]; Values?: number[] } }>(`RetrieveTotalRecordCount(EntityNames=@p1)?@p1=${enc(`[${list}]`)}`);
    const keys = ((res.EntityRecordCountCollection && res.EntityRecordCountCollection.Keys) || []).map(k => String(k).toLowerCase());
    const values = (res.EntityRecordCountCollection && res.EntityRecordCountCollection.Values) || [];
    let sum = 0;
    const stale: IComp[] = [];
    tables.forEach(t => {
      const i = keys.indexOf((t.table || '').toLowerCase());
      const n = i >= 0 ? Number(values[i]) : NaN;
      if (isNaN(n) || n < 0) {
        block(`Anzahl der Datensätze der Tabelle „${t.name}“ nicht ermittelbar – nicht prüfbar.`);
        return;
      }
      if (n === 0 && t.hasRows === true) {
        // Momentaufnahme veraltet – live zählen
        stale.push(t);
        return;
      }
      if (n > 0) {
        plan.dataLoss.push({ kind: 'table', name: t.name, logical: t.table || '', count: n });
        sum += n;
      }
    });
    for (const t of stale) {
      const live = await liveCount(svc, t);
      if (!live) {
        block(`Anzahl der Datensätze der Tabelle „${t.name}“ nicht ermittelbar (Zählung veraltet) – nicht prüfbar.`);
        continue;
      }
      plan.dataLoss.push({ kind: 'table', name: t.name, logical: t.table || '', count: live.count, atLeast: live.atLeast || undefined });
      sum += live.count;
    }
    plan.records = sum;
  } catch (e) {
    plan.records = -1;
    block(`Anzahl der Datensätze (${tables.map(t => `„${t.name}“`).join(', ')}) nicht ermittelbar – nicht prüfbar: ${errText(e)}`);
  }
}

/** Datensätze einer Tabelle live zählen ($count, höchstens 5.000 – darüber „mindestens“); undefined = nicht ermittelbar */
async function liveCount(svc: DataverseService, t: IComp): Promise<{ count: number; atLeast: boolean } | undefined> {
  if (!t.entitySet || !LOGICAL_RE.test(t.entitySet) || !t.pk || !LOGICAL_RE.test(t.pk)) {
    return undefined;
  }
  try {
    const page = await svc.raw<IPage & { '@Microsoft.Dynamics.CRM.totalrecordcountlimitexceeded'?: boolean }>(`${t.entitySet}?$select=${t.pk}&$count=true`, 1);
    const counted = typeof page['@odata.count'] === 'number' ? Number(page['@odata.count']) : NaN;
    if (!(counted > 0)) {
      return undefined;
    }
    const atLeast = page['@Microsoft.Dynamics.CRM.totalrecordcountlimitexceeded'] === true || counted >= 5000;
    return { count: atLeast ? Math.max(counted, 5000) : counted, atLeast };
  } catch {
    return undefined;
  }
}

/** Verwaltete Solutions: Nutzung live, Datenstand, Datenverlust, Abhängigkeiten für die Deinstallation */
async function managedChecks(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, plan: IPurgePlan, comps: IComp[],
  recent: (iso: string) => boolean, block: (t: string) => void, warn: (t: string) => void, step: (t: string) => void): Promise<void> {
  // 1. Nicht lesbar bzw. Nutzung nicht prüfbar → sperren (alle Typen)
  comps.filter(x => x.unreadable).forEach(x => block(`Nicht prüfbar: ${x.unreadable}.`));
  const unsupported = comps.filter(x => !x.unreadable && x.unsupported).map(x => `${x.typeName} „${x.name}“`);
  if (unsupported.length) {
    block(`Enthält Komponenten, deren Nutzung das Cockpit nicht prüfen kann (bitte manuell): ${listText(unsupported)}.`);
  }

  // 2. Was die Deinstallation entfernt: benutzerdefinierte Tabellen, Spalten, Beziehungen, Schlüssel, Webressourcen, Umgebungsvariablen –
  //    außer eine andere verwaltete Solution enthält sie
  step('Mitgliedschaft in anderen verwalteten Solutions prüfen …');
  const probe = comps.filter(x => !x.unreadable && [1, 2, 3, 10, 14, 61, 380].indexOf(x.type) >= 0).map(x => x.objectId);
  const otherManaged: { [id: string]: string } = {};
  if (probe.length) {
    try {
      (await otherMemberships(svc, c.envSolutionId, probe)).forEach(r => {
        const other = r.solutionid as IRecord | undefined;
        if (other && other.ismanaged === true) {
          otherManaged[str(r.objectid).toLowerCase()] = str(other.friendlyname) || str(other.uniquename);
        }
      });
    } catch (e) {
      // im Zweifel einbeziehen: alles gilt als entfernt
      warn(`Mitgliedschaft in anderen verwalteten Solutions nicht prüfbar – alle benutzerdefinierten Komponenten gelten als entfernt (${errText(e)}).`);
    }
  }
  const tables = comps.filter(x => x.type === 1 && !x.unreadable && x.custom === true && !otherManaged[x.objectId]);
  comps.filter(x => x.type === 1 && !x.unreadable && x.custom === true && otherManaged[x.objectId])
    .forEach(x => plan.keeps.push({ name: x.name, typeName: x.typeName, reason: `auch in der verwalteten Solution „${otherManaged[x.objectId]}“` }));
  const deletedTables: { [logical: string]: boolean } = {};
  tables.forEach(t => { deletedTables[t.table || ''] = true; });
  const tableName = (logical: string): string => {
    const t = comps.filter(x => x.type === 1 && x.table === logical)[0];
    return t ? t.name : logical;
  };

  // 3. Ausführbare Webressourcen (JS, HTML …): Nutzung über Menüband, Skripte oder Links nicht prüfbar → sperren
  comps.filter(x => x.type === 61 && !x.unreadable && x.execBlock && !otherManaged[x.objectId]).forEach(x => block(x.execBlock as string));

  // 4. Benutzerdefinierte Spalten an bleibenden Tabellen: Daten (→ Datenverlust), jüngere Änderungen bzw. nicht prüfbar → sperren
  step('Spalten an bleibenden Tabellen prüfen …');
  const cols = await managedColumns(svc, comps.filter(x => x.type === 2 && !x.unreadable), deletedTables, otherManaged, usageCutoff(ctx.months), plan, block);

  // 5. Beziehungen: entfernt die Deinstallation samt Zuordnungen (N:N) bzw. Nachschlagespalte (1:N)
  const relations = managedRelationships(comps, deletedTables, otherManaged, cols.covered, tableName, plan, block);

  // 6. Alternativschlüssel an bleibenden Tabellen: Nutzung durch Integrationen (Upsert) nicht prüfbar → sperren
  await managedKeys(svc, comps, deletedTables, otherManaged, tableName, plan, block);

  // 7. Umgebungsvariablen-Werte: nur zusammen mit ihrer Definition entfernen
  const defs: { [id: string]: IComp } = {};
  comps.filter(x => x.type === 380).forEach(x => { defs[x.objectId] = x; });
  comps.filter(x => x.kind === 'envvalue' && !x.unreadable).forEach(x => {
    if (!x.parentId || !GUID_RE.test(x.parentId)) {
      block(`Nicht prüfbar: Zugehörige Umgebungsvariable des Werts „${x.name}“ unbekannt.`);
    } else if (!defs[x.parentId] || otherManaged[x.parentId]) {
      block(`Wert „${x.name}“ gehört zu einer Umgebungsvariable, die bleibt – die Deinstallation entfernte ihn trotzdem (bitte manuell).`);
    }
  });
  // Definitionen, die die Deinstallation entfernt (executePurge schreibt ihre Werte vor dem Start der Deinstallation ins Protokoll)
  const envDefs = comps.filter(x => x.type === 380 && !x.unreadable && !otherManaged[x.objectId]);
  envDefs.forEach(x => { x.kind = 'envdef'; });

  // 8. Nutzung live: Flows, Apps, Datenstand der Tabellen, die entfernt werden; Rollen-Zuweisungen; Model-driven Apps
  step('Nutzung live prüfen …');
  const used = comps.filter(x => !x.unreadable && (x.kind === 'flow' || x.kind === 'canvas'));
  await usageChecks(ctx, svc, c, used.concat(tables), recent, block, warn);
  await roleChecks(svc, comps.filter(x => x.kind === 'role' && !x.unreadable), block);
  const deletedTableIds: { [metadataId: string]: boolean } = {};
  tables.forEach(t => { deletedTableIds[t.objectId] = true; });
  await appModuleChecks(svc, comps.filter(x => x.kind === 'appmodule' && !x.unreadable), deletedTableIds, comps, block, warn);

  // 9. Abhängigkeiten für die Deinstallation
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

  // 10. Datenverlust der Tabellen (Anzahl unbekannt → sperren); feste Reihenfolge für Anzeige, Bestätigung und Hash
  await tableDataLoss(svc, tables, plan, block);
  sortDataLoss(plan);
  warn('Verwaltete Solution: Microsoft deinstalliert sie mit allen Komponenten und Daten (UninstallSolutionAsync).');
  // Anzeige: was die Deinstallation entfernt
  const shown = comps.filter(x => !x.unreadable && (x.kind === 'flow' || x.kind === 'canvas' || x.kind === 'appmodule' || x.kind === 'role'
    || tables.indexOf(x) >= 0 || cols.out.indexOf(x) >= 0 || relations.indexOf(x) >= 0 || envDefs.indexOf(x) >= 0));
  plan.deletes = shown.map(x => ({ kind: x.kind as PurgeKind, type: x.type, objectId: x.objectId, name: x.name, table: x.table, entitySet: x.entitySet }));
  // Beziehungen nie als „ohne eigene Daten“ zählen (oben geprüft bzw. Systembeziehung, die bleibt)
  const other = comps.filter(x => shown.indexOf(x) < 0 && x.type !== 3 && x.type !== 10).length;
  if (other > 0) {
    // kein „bleibt“-Eintrag: diese Komponenten entfernt die Deinstallation ebenfalls
    warn(`Außerdem entfernt Microsoft ${other === 1 ? '1 weitere Komponente' : `${other} weitere Komponenten`} dieser Solution (ohne eigene Daten), sofern keine andere Solution sie enthält.`);
  }
}

/**
 * Verwaltete Solutions: benutzerdefinierte Beziehungen, die in keiner anderen verwalteten Solution stehen, entfernt die Deinstallation.
 * N:N, bei der nicht beide Tabellen mitgehen → sperren (Zuordnungen gingen verloren). 1:N, deren Tabelle mit der Nachschlagespalte bleibt:
 * nur, wenn die Spalte als Spalte dieser Solution geprüft ist (Datenverlust/Bestätigung), sonst sperren. Typ bzw. Tabellen unbekannt → sperren.
 * Systembeziehungen entfernt die Deinstallation nicht. Liefert die Beziehungen, die entfernt werden (Anzeige).
 */
function managedRelationships(comps: IComp[], deletedTables: { [logical: string]: boolean }, otherManaged: { [id: string]: string },
  covered: { [tableColumn: string]: boolean }, tableName: (logical: string) => string, plan: IPurgePlan, block: (t: string) => void): IComp[] {
  const out: IComp[] = [];
  comps.filter(x => (x.type === 3 || x.type === 10) && !x.unreadable).forEach(x => {
    if (x.custom === false) {
      plan.keeps.push({ name: x.name, typeName: x.typeName, reason: 'Systembeziehung – entfernt die Deinstallation nicht' });
      return;
    }
    if (otherManaged[x.objectId]) {
      plan.keeps.push({ name: x.name, typeName: x.typeName, reason: `auch in der verwalteten Solution „${otherManaged[x.objectId]}“` });
      return;
    }
    const refs = x.refs || [];
    if (!x.relType || refs.length !== 2 || !refs[0] || !refs[1]) {
      block(`Nicht prüfbar: Typ bzw. Tabellen der Beziehung „${x.name}“ unbekannt.`);
      return;
    }
    if (x.relType === 'nn') {
      if (deletedTables[refs[0]] && deletedTables[refs[1]]) {
        out.push(x);
      } else if (!deletedTables[refs[0]] && !deletedTables[refs[1]]) {
        block(`Beziehung „${x.name}“ (N:N) zwischen bleibenden Tabellen („${tableName(refs[0])}“, „${tableName(refs[1])}“) – Zuordnungen gingen bei der Deinstallation `
          + 'verloren – bitte manuell prüfen.');
      } else {
        const stays = deletedTables[refs[0]] ? refs[1] : refs[0];
        block(`Beziehung „${x.name}“ (N:N) an der bleibenden Tabelle „${tableName(stays)}“ – Zuordnungen gingen bei der Deinstallation verloren – bitte manuell prüfen.`);
      }
      return;
    }
    if (deletedTables[refs[0]]) {
      // Nachschlagespalte an einer Tabelle, die mitgeht
      out.push(x);
    } else if (x.refAttr && covered[`${refs[0]}.${x.refAttr}`]) {
      // Nachschlagespalte ist als Spalte dieser Solution geprüft (Datenverlust bzw. Sperre dort)
      out.push(x);
    } else {
      block(`Nachschlagespalte ${x.refAttr ? `„${x.refAttr}“ ` : ''}der Beziehung „${x.name}“ an der bleibenden Tabelle „${tableName(refs[0])}“ nicht prüfbar `
        + '(nicht als Spalte dieser Solution erfasst) – bitte manuell.');
    }
  });
  return out;
}

/**
 * Verwaltete Solutions: Alternativschlüssel (Typ 14), die die Deinstallation entfernt. An einer bleibenden Tabelle bzw. Tabelle unbekannt → sperren
 * (Upsert-Integrationen nutzen sie, ohne dass Dataverse das als Abhängigkeit erfasst); an einer Tabelle, die mitgeht → ohne eigene Nutzung.
 */
async function managedKeys(svc: DataverseService, comps: IComp[], deletedTables: { [logical: string]: boolean }, otherManaged: { [id: string]: string },
  tableName: (logical: string) => string, plan: IPurgePlan, block: (t: string) => void): Promise<void> {
  const byComponentId: { [id: string]: IComp } = {};
  comps.forEach(x => { if (x.componentId) { byComponentId[x.componentId] = x; } });
  const keys = comps.filter(x => x.type === 14 && !x.unreadable);
  keys.filter(x => otherManaged[x.objectId])
    .forEach(x => plan.keeps.push({ name: x.name, typeName: x.typeName, reason: `auch in der verwalteten Solution „${otherManaged[x.objectId]}“` }));
  await pool(keys.filter(x => !otherManaged[x.objectId]), 3, async x => {
    const root = x.rootId ? byComponentId[x.rootId] : undefined;
    const table = x.table || (root && root !== x && root.type === 1 ? root.table || '' : '');
    if (!table || !LOGICAL_RE.test(table)) {
      block(`Alternativschlüssel „${x.name}“: Tabelle unbekannt – Nutzung durch Integrationen (Upsert) nicht prüfbar – bitte manuell.`);
      return;
    }
    try {
      const m = await svc.raw<IRecord>(`EntityDefinitions(LogicalName='${lit(table)}')/Keys(${x.objectId})?$select=LogicalName,SchemaName,EntityLogicalName,DisplayName`);
      const owner = str(m.EntityLogicalName).toLowerCase() || table;
      x.name = labelOf(m.DisplayName) || str(m.SchemaName) || str(m.LogicalName) || x.name;
      if (!deletedTables[owner]) {
        block(`Alternativschlüssel „${x.name}“ an der bleibenden Tabelle „${tableName(owner)}“ – Nutzung durch Integrationen (Upsert) nicht prüfbar – bitte manuell.`);
      }
    } catch (e) {
      block(`Alternativschlüssel „${x.name}“ (Tabelle „${tableName(table)}“) nicht prüfbar: ${errText(e)}`);
    }
  });
}

/**
 * Verwaltete Solutions: benutzerdefinierte Spalten an Tabellen, die bleiben (System- bzw. fremde Tabellen) – die Deinstallation entfernt
 * sie samt Daten. Daten vorhanden → Datenverlust (Bestätigung); Datensätze mit Wert seit dem Stichtag geändert, Anzahl unbekannt bzw. nicht
 * prüfbar → sperren. Liefert die Spalten, die entfernt werden (Anzeige), und die geprüften Spalten („tabelle.spalte“, für Nachschlagespalten).
 */
async function managedColumns(svc: DataverseService, list: IComp[], deletedTables: { [logical: string]: boolean }, otherManaged: { [id: string]: string },
  cutoff: Date, plan: IPurgePlan, block: (t: string) => void): Promise<{ out: IComp[]; covered: { [tableColumn: string]: boolean } }> {
  const out: IComp[] = [];
  const covered: { [tableColumn: string]: boolean } = {};
  const sets: { [table: string]: Promise<string> } = {};
  const setOf = (table: string): Promise<string> => {
    if (!sets[table]) {
      sets[table] = svc.raw<IRecord>(`EntityDefinitions(LogicalName='${lit(table)}')?$select=MetadataId,EntitySetName,IsCustomEntity`).then(m => str(m.EntitySetName));
    }
    return sets[table];
  };
  await pool(list, 3, async x => {
    if (!x.table) {
      block(`Nicht prüfbar: Spalte ${x.name} ist keiner Tabelle zuordenbar.`);
      return;
    }
    if (deletedTables[x.table] || otherManaged[x.objectId]) {
      // geht mit der Tabelle bzw. bleibt (andere verwaltete Solution)
      return;
    }
    let label = `${x.name} (${x.table})`;
    try {
      const m = await svc.raw<IRecord>(`EntityDefinitions(LogicalName='${lit(x.table)}')/Attributes(${x.objectId})?$select=LogicalName,IsCustomAttribute,IsManaged,DisplayName,AttributeType`);
      const logical = str(m.LogicalName).toLowerCase();
      label = `${labelOf(m.DisplayName) || logical} (${x.table})`;
      x.name = label;
      x.kind = 'column';
      if (m.IsCustomAttribute !== true) {
        // Systemspalte: bleibt
        return;
      }
      if (!LOGICAL_RE.test(logical)) {
        throw new Error('logischer Name der Spalte unbekannt');
      }
      covered[`${x.table}.${logical}`] = true;
      const set = await setOf(x.table);
      if (!set || !LOGICAL_RE.test(set)) {
        throw new Error('Entity-Set der Tabelle unbekannt');
      }
      const field = /^(lookup|customer|owner)$/i.test(str(m.AttributeType)) ? `_${logical}_value` : logical;
      out.push(x);
      const filled = await svc.raw<IPage>(`${set}?$select=${field}&$filter=${enc(`${field} ne null`)}&$count=true`, 1);
      const any = (filled.value || []).length > 0;
      const counted = typeof filled['@odata.count'] === 'number' ? Number(filled['@odata.count']) : NaN;
      if (!any && counted === 0) {
        return;
      }
      if (!(counted > 0)) {
        // Werte vorhanden bzw. Zählung fehlt/widersprüchlich → Anzahl unbekannt → sperren (nicht nur „mind. 1“ bestätigen)
        block(`Spalte „${label}“ an der bleibenden Tabelle: Anzahl der Datensätze mit Wert nicht ermittelbar – nicht prüfbar.`);
        return;
      }
      const changed = await svc.raw<IPage>(`${set}?$select=${field}&$filter=${enc(`${field} ne null and modifiedon ge ${cutoff.toISOString()}`)}&$top=1`, 1);
      if ((changed.value || []).length) {
        block(`Spalte „${label}“ an der bleibenden Tabelle: Datensätze mit Wert in dieser Spalte wurden seit ${day(cutoff.toISOString())} geändert.`);
        return;
      }
      const atLeast = counted >= 5000;
      plan.dataLoss.push({ kind: 'column', name: label, logical: `${x.table}.${logical}`, count: atLeast ? Math.max(counted, 5000) : counted, atLeast: atLeast || undefined });
    } catch (e) {
      block(`Spalte „${label}“ an der bleibenden Tabelle – Nutzung nicht prüfbar: ${errText(e)}`);
    }
  });
  return { out, covered };
}

// ---------------------------------------------------------------------------------------------------------------
// Ausführung
// ---------------------------------------------------------------------------------------------------------------

export interface IPurgeOutcome {
  status: 'Erledigt' | 'Fehler' | 'Abgelehnt';
  /** Text für die Anzeige (Ergebnisliste, Tooltip, CSV) – vollständig, nie gekürzt */
  text: string;
  /**
   * Fassung fürs Aktionsprotokoll (höchstens PROTOCOL_TEXT_MAX Zeichen, Wichtiges zuerst, jeder Teil einzeln begrenzt).
   * Fehlt sie (z. B. „Abgelehnt“ vor dem Löschen), gilt text (gekürzt).
   */
  logText?: string;
  deleted: string[];
  remaining: string[];
  connections: string[];
  coeUpdated: boolean;
  /** Löschen bzw. Deinstallation begonnen – bei „Fehler“ kann ein Teil schon gelöscht bzw. ausgeschaltet sein (Stand im Environment prüfen) */
  touched?: boolean;
  /** bei der Ausführung bereits gelöscht – das Cockpit hat nichts entfernt (nur das CoE-Inventar nachgezogen) */
  alreadyGone?: boolean;
}

export interface IPurgeRun {
  reason: string;
  /** Abfrageintervall der Deinstallation (Webpart 5 s) */
  pollMs: number;
  maxMs?: number;
  onProgress: (text: string) => void;
  /** für das Löschen nicht mehr verwendeter Verbindungen (eigener Protokolleintrag je Verbindung) */
  runDeps?: IRunDeps;
  /** Die Person hat den Datenverlust dieser Solution ausdrücklich bestätigt */
  dataLossConfirmed?: boolean;
  /**
   * Werte der Umgebungsvariablen dauerhaft sichern, bevor etwas gelöscht bzw. deinstalliert wird (Webpart: Zwischenstand im
   * Protokolleintrag „In Arbeit“). Scheitert das, läuft das Löschen trotzdem weiter – das Ergebnis nennt es.
   */
  onEnvValues?: (text: string) => Promise<void>;
}

const wait = (ms: number): Promise<void> => new Promise(resolve => setTimeout(resolve, ms));

/**
 * Führt einen Plan aus: zuerst die Vorschau neu berechnen (Hash muss gleich sein), Werte der Umgebungsvariablen lesen und vor dem ersten
 * Lösch- bzw. Deinstallationsschritt ins Protokoll schreiben, dann löschen bzw. deinstallieren, danach das CoE nachziehen und Verbindungen
 * der gelöschten Verbindungsreferenzen prüfen (nur ungenutzte löschen) – bei einem Abbruch die Verbindungen, deren Verbindungsreferenzen
 * schon gelöscht sind (ein erneuter Start sieht sie nicht mehr).
 */
export async function executePurge(ctx: IPurgeContext, approved: IPurgePlan, run: IPurgeRun): Promise<IPurgeOutcome> {
  const c = approved.candidate;
  const out: IPurgeOutcome = { status: 'Fehler', text: '', deleted: [], remaining: [], connections: [], coeUpdated: false };
  run.onProgress('Live-Prüfung wird wiederholt …');
  const fresh = await previewPurge(ctx, c, t => run.onProgress(t));
  if (fresh.state === 'gone') {
    out.alreadyGone = true;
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
  if (fresh.dataLoss.length && !run.dataLossConfirmed) {
    out.status = 'Abgelehnt';
    out.text = `Nicht gelöscht – Datenverlust nicht bestätigt: ${dataLossText(fresh)}.`;
    return out;
  }
  const svc = ctx.env(c.envUrl);
  // Umgebungsvariablen: Werte vor dem Löschen lesen (Wiederherstellung von Hand; Geheimnisse ohne Wert) – der Teil passt immer ins Protokoll
  const envDefs = fresh.deletes.filter(d => d.kind === 'envdef');
  if (envDefs.length) {
    run.onProgress('Werte der Umgebungsvariablen werden gesichert …');
  }
  const env = envDefs.length ? await envVarText(svc, envDefs) : { full: '', log: '' };
  const envText = clip(env.log, ENV_TEXT_MAX);
  // … und vor dem ersten Lösch- bzw. Deinstallationsschritt dauerhaft ins Protokoll (Fenster geschlossen, Absturz, lange Deinstallation)
  const envRead = envText.indexOf(ENV_PREFIX) === 0;
  let envSaved = false;
  let envNote = '';
  if (envText && run.onEnvValues) {
    try {
      await run.onEnvValues(envText);
      envSaved = envRead;
    } catch {
      // kein Abbruch (die Werte stehen im Ergebnis)
      envNote = envRead ? 'Werte der Umgebungsvariablen konnten vorab nicht ins Protokoll geschrieben werden – sie stehen nur in diesem Ergebnis.' : '';
    }
  }
  const deletedIds: string[] = [];
  // ab hier ändern die Aufrufe das Environment – auch ein gescheiterter Aufruf kann schon gewirkt haben (Zeitüberschreitung)
  out.touched = true;
  if (c.managed) {
    await uninstall(svc, c, fresh, run, out, envSaved);
  } else {
    await deleteUnmanaged(ctx, svc, c, fresh, run, out, deletedIds);
  }
  const done = out.status === 'Erledigt';
  if (done) {
    out.coeUpdated = await markCoeDeleted(ctx.coe, c.coeId);
    // Verbindungen der gelöschten Verbindungsreferenzen: nur löschen, wenn sie nirgends sonst verwendet werden
    await purgeConnections(ctx, c, fresh.connections, run, out, `Verbindung der gelöschten Solution „${c.displayName}“`);
  } else if (!c.managed) {
    // Abbruch: Verbindungen, deren Verbindungsreferenzen schon gelöscht sind, kennt ein erneuter Start nicht mehr – jetzt genauso prüfen
    // (scheiterte nur die Solution selbst, sind das alle). Verwaltete Deinstallation gescheitert: Zustand unklar – keine Prüfung.
    await purgeConnections(ctx, c, fresh.connections.filter(x => x.referenceIds.length > 0 && x.referenceIds.every(id => deletedIds.indexOf(id) >= 0)), run, out,
      `Verbindung einer bereits gelöschten Verbindungsreferenz der teilweise gelöschten Solution „${c.displayName}“`);
  }
  composeTexts(c, fresh, out, done, [env.full, envNote].filter(Boolean).join(' '), [envText, envNote].filter(Boolean).join(' '));
  return out;
}

/**
 * Verbindungen gelöschter Verbindungsreferenzen live prüfen (verifyConnections mit der aktuellen Frist): löschen nur, wenn ungenutzt
 * (eigener Protokolleintrag je Verbindung), sonst „Verbindung behalten: … (Grund)“. Gleich im Erfolgs- und im Abbruchpfad.
 */
async function purgeConnections(ctx: IPurgeContext, c: ISolCandidate, conns: IPurgeConnection[], run: IPurgeRun, out: IPurgeOutcome,
  origin: string): Promise<void> {
  if (!conns.length) {
    return;
  }
  run.onProgress('Verbindungen prüfen …');
  let verdicts: IConnVerdict[] = [];
  let problem = '';
  try {
    verdicts = await verifyConnections(ctx.factory, ctx.coe, { envId: c.envId, url: c.envUrl, displayName: c.envName, coeId: c.envCoeId },
      conns.map(x => x.name), ctx.months);
  } catch (e) {
    problem = errText(e);
  }
  for (const conn of conns) {
    const v = verdicts.filter(x => x.name === conn.name)[0];
    if (problem || !v) {
      out.connections.push(`Verbindung behalten: ${conn.name} (Prüfung nicht möglich${problem ? `: ${problem}` : ''})`);
    } else if (v.missing) {
      // ohne Punkt – composeTexts verbindet die Einträge mit „; “ und setzt den Punkt ans Ende
      out.connections.push(`Verbindung ${v.displayName || conn.name} gibt es nicht mehr`);
    } else if (v.status !== 'unused') {
      out.connections.push(`Verbindung behalten: ${v.displayName || conn.name} (${v.reasons.join(', ') || v.status})`);
    } else if (!run.runDeps) {
      out.connections.push(`Verbindung behalten: ${v.displayName || conn.name} (Löschen hier nicht möglich)`);
    } else {
      try {
        const r = await runLoggedAction(connectionDeleteRequest({ name: v.name, connector: v.connector || conn.connector, displayName: v.displayName, envId: c.envId },
          `${run.reason} (${origin})`), run.runDeps, { skipTokenRefresh: true });
        out.connections.push(r.status === 'Erledigt' ? `Verbindung gelöscht: ${v.displayName || conn.name}` : `Verbindung behalten: ${v.displayName || conn.name} (${r.status}: ${r.result})`);
      } catch (e) {
        out.connections.push(`Verbindung behalten: ${v.displayName || conn.name} (${errText(e)})`);
      }
    }
  }
}

/**
 * Ergebnistexte zusammensetzen. Vorher steht in out.text (Anzeige) bzw. out.logText (Protokoll) bei einem Fehler der Kopf aus uninstall bzw.
 * deleteUnmanaged (Ursache, Hinweis zum erneuten Start, „Noch vorhanden“).
 *  - Anzeige (out.text): vollständig, nie gekürzt – Kopf, Datenverlust, Umgebungsvariablen (alle, je Wert höchstens 200 Zeichen),
 *    Verbindungen, CoE, „Bleibt“, „Gelöscht“.
 *  - Protokoll (out.logText, höchstens PROTOCOL_TEXT_MAX) nach Wichtigkeit, jeder Teil einzeln begrenzt (die Pflichtteile passen immer):
 *    1. Kopf (höchstens LOG_HEAD_MAX), 2. „Datenverlust bestätigt“ (LOG_LOSS_MAX), 3. Umgebungsvariablen (ENV_TEXT_MAX + Hinweis),
 *    4. im verbleibenden Platz Verbindungen, CoE-Hinweis, „Bleibt“, zuletzt „Gelöscht“ (gekürzt mit „… und n weitere“).
 */
function composeTexts(c: ISolCandidate, plan: IPurgePlan, out: IPurgeOutcome, done: boolean, envPart: string, envLog: string): void {
  const head = done ? (c.managed ? 'Verwaltete Solution deinstalliert.' : 'Solution samt Inhalt gelöscht.') : out.text;
  const headLog = done ? head : clip(out.logText || out.text, LOG_HEAD_MAX);
  const loss = dataLossItems(plan);
  const keep = done ? plan.keeps.map(k => `${k.typeName} „${k.name}“ (${k.reason})`) : [];
  const coe = !done ? '' : out.coeUpdated ? 'CoE-Inventar nachgezogen.' : 'CoE-Inventar nicht nachgezogen (keine Schreibrechte) – der nächste CoE-Lauf erkennt die Löschung.';
  // „Gelöscht“: nur nicht verwaltet (verwaltet entfernt Microsoft den Inhalt aus der Vorschau); die lange Liste immer zuletzt
  const delPrefix = 'Gelöscht: ';
  const delEnd = done ? '; danach die Solution selbst.' : '.';
  const delEmpty = `${delPrefix}${done ? 'kein Inhalt' : 'nichts'}${delEnd}`;
  const deleted = c.managed ? '' : out.deleted.length ? `${delPrefix}${out.deleted.join(', ')}${delEnd}` : delEmpty;
  out.text = [
    head,
    loss.length ? `Datenverlust bestätigt: ${loss.join(', ')}.` : '',
    envPart,
    out.connections.length ? `${out.connections.join('; ')}.` : '',
    coe,
    keep.length ? `Bleibt: ${keep.join(', ')}.` : '',
    deleted
  ].filter(Boolean).join(' ');
  let log = [headLog, fitList('Datenverlust bestätigt: ', loss, LOG_LOSS_MAX), envLog].filter(Boolean).join(' ');
  const room = (): number => PROTOCOL_TEXT_MAX - log.length - 1;
  const add = (part: string): void => {
    if (part && part.length <= room()) {
      log = log ? `${log} ${part}` : part;
    }
  };
  add(fitList('', out.connections.map(x => logError(x)), room(), '.', '; '));
  add(coe);
  add(fitList('Bleibt: ', keep, room()));
  if (!c.managed) {
    add(out.deleted.length ? fitList(delPrefix, out.deleted, room(), delEnd) : delEmpty);
  }
  out.logText = log.slice(0, PROTOCOL_TEXT_MAX);
}

/** Kopf eines Fehlers: Anzeige mit der vollständigen Meldung, Protokoll mit gekürzter (eine Zeile, höchstens LOG_ERROR_MAX Zeichen) */
function failHead(out: IPurgeOutcome, lead: string, message: string, tail: string = ''): void {
  out.text = [`${lead}: ${message}`, tail].filter(Boolean).join(' ');
  out.logText = [`${lead}: ${logError(message)}`, tail].filter(Boolean).join(' ');
}

/**
 * Umgebungsvariablen, die gelöscht bzw. deinstalliert werden: Schemaname, Standardwert und aktueller Wert.
 * full: alle Variablen, je Wert höchstens ENV_VALUE_STEPS[0] Zeichen (Anzeige, Tooltip, CSV – nie gekürzt).
 * log: Fassung für das Protokoll (höchstens ENV_TEXT_MAX Zeichen). Werte stufenweise kürzer (ENV_VALUE_STEPS); passt es dann noch nicht, so viele Variablen vollständig wie möglich und
 * die übrigen nur mit Schemanamen („weitere ohne Wert (Text zu lang): …“) – erst wenn selbst die Namen nicht passen „… und n weitere“.
 * Geheimnisse (und Variablen unbekannten Typs) ohne Wert. Nicht lesbar → Hinweis mit gekürzter Fehlermeldung, kein Abbruch.
 */
async function envVarText(svc: DataverseService, defs: IPurgeComponent[]): Promise<{ full: string; log: string }> {
  try {
    const ids = defs.map(d => d.objectId.toLowerCase()).filter(id => GUID_RE.test(id));
    let rows: IRecord[] = [];
    let values: IRecord[] = [];
    for (const part of chunks(ids, 25)) {
      rows = rows.concat(await svc.query('environmentvariabledefinitions', ['environmentvariabledefinitionid', 'schemaname', 'defaultvalue', 'type'],
        part.map(id => `environmentvariabledefinitionid eq ${id}`).join(' or '), 100));
      values = values.concat(await svc.query('environmentvariablevalues', ['environmentvariablevalueid', 'value', '_environmentvariabledefinitionid_value'],
        part.map(id => `_environmentvariabledefinitionid_value eq ${id}`).join(' or '), 500));
    }
    const rowOf = (d: IPurgeComponent): IRecord | undefined => rows.filter(x => str(x.environmentvariabledefinitionid).toLowerCase() === d.objectId.toLowerCase())[0];
    const schemaOf = (d: IPurgeComponent): string => {
      const r = rowOf(d);
      return (r && str(r.schemaname)) || d.name;
    };
    const entry = (d: IPurgeComponent, valueMax: number): string => {
      const r = rowOf(d);
      if (!r) {
        return `${d.name}: nicht lesbar`;
      }
      const quote = (v: unknown): string => (str(v) ? `„${clip(str(v), valueMax + 1)}“` : '(leer)');
      const schema = schemaOf(d);
      const type = r.type === null || r.type === undefined || r.type === '' ? NaN : Number(r.type);
      if (type === ENV_SECRET_TYPE) {
        return `${schema} (Geheimnis): Wert nicht protokolliert (Geheimnis)`;
      }
      if (isNaN(type)) {
        return `${schema}: Typ unbekannt – Wert nicht protokolliert`;
      }
      const id = d.objectId.toLowerCase();
      const current = values.filter(v => str(v._environmentvariabledefinitionid_value).toLowerCase() === id);
      return `${schema}: Standardwert ${quote(r.defaultvalue)}, aktueller Wert ${current.length ? current.map(v => quote(v.value)).join(' / ') : '(keiner)'}`;
    };
    const full = `${ENV_PREFIX}${defs.map(d => entry(d, ENV_VALUE_STEPS[0])).join('; ')}.`;
    // 1. je Wert kürzer, bis alle Variablen vollständig passen
    for (const max of ENV_VALUE_STEPS) {
      const text = `${ENV_PREFIX}${defs.map(d => entry(d, max)).join('; ')}.`;
      if (text.length <= ENV_TEXT_MAX) {
        return { full, log: text };
      }
    }
    // 2. so viele Variablen vollständig (kürzeste Stufe) wie möglich, die übrigen nur mit Schemanamen – keine Variable fehlt namenlos
    const short = defs.map(d => entry(d, ENV_VALUE_STEPS[ENV_VALUE_STEPS.length - 1]));
    const names = defs.map(schemaOf);
    const rest = 'weitere ohne Wert (Text zu lang): ';
    // Längen aufsummieren statt je Versuch neu zusammensetzen (linear)
    const headLen: number[] = [0];
    short.forEach((x, i) => headLen.push(headLen[i] + x.length + 2));
    const tailLen: number[] = [];
    tailLen[names.length] = 0;
    for (let i = names.length - 1; i >= 0; i--) {
      tailLen[i] = tailLen[i + 1] + names[i].length + (i < names.length - 1 ? 2 : 0);
    }
    for (let n = short.length - 1; n >= 0; n--) {
      if (ENV_PREFIX.length + headLen[n] + rest.length + tailLen[n] + 1 <= ENV_TEXT_MAX) {
        return { full, log: `${ENV_PREFIX}${short.slice(0, n).map(x => `${x}; `).join('')}${rest}${names.slice(n).join(', ')}.` };
      }
    }
    // 3. selbst die Namensliste passt nicht: Namen, solange sie passen, dann „… und n weitere“
    return { full, log: `${ENV_PREFIX}${fitList(rest, names, ENV_TEXT_MAX - ENV_PREFIX.length)}` };
  } catch (e) {
    // Fehlermeldung bereinigen und kürzen (z. B. HTML-Fehlerseite eines Gateways) – der Teil darf das Protokoll nicht verdrängen
    const t = `Umgebungsvariablen: Werte nicht lesbar (${logError(errText(e))}).`;
    return { full: t, log: t };
  }
}

async function uninstall(svc: DataverseService, c: ISolCandidate, plan: IPurgePlan, run: IPurgeRun, out: IPurgeOutcome, envSaved: boolean): Promise<void> {
  run.onProgress('Deinstallation wird gestartet …');
  let opId = '';
  try {
    const res = await svc.post<{ AsyncOperationId?: string }>('UninstallSolutionAsync', { SolutionUniqueName: c.uniqueName });
    opId = str(res.AsyncOperationId);
  } catch (e) {
    failHead(out, 'Deinstallation nicht gestartet', errText(e));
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
        failHead(out, `Stand der Deinstallation nicht lesbar (Auftrag ${opId} läuft bei Microsoft weiter)`, errText(e));
        return;
      }
      continue;
    }
    const status = Number(op.statuscode);
    const minutes = Math.floor((Date.now() - started) / 60000);
    const seconds = Math.floor(((Date.now() - started) % 60000) / 1000);
    run.onProgress(`Deinstallation läuft (${minutes}:${String(seconds).padStart(2, '0')}) – das Schließen des Fensters bricht Microsofts Auftrag nicht ab`
      + `${envSaved ? '; die Werte der Umgebungsvariablen stehen bereits im Protokoll' : ''}.`);
    if (status === 30) {
      break;
    }
    if (status === 31 || status === 32 || Number(op.statecode) === 3) {
      failHead(out, 'Deinstallation fehlgeschlagen', str(op.friendlymessage) || str(op.message) || `Status ${status}`);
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

/** Fehler eines Löschschritts mit Einstufung: transient = ein erneuter Start kann voraussichtlich fortsetzen */
class PurgeStepError extends Error {
  constructor(message: string, public transient: boolean) {
    super(message);
    Object.setPrototypeOf(this, PurgeStepError.prototype);
  }
}

/**
 * Vorübergehender Fehler (Drosselung, Serverfehler, Netzwerk, Zeitüberschreitung) – ein erneuter Start kann dann fortsetzen;
 * eine Ablehnung (z. B. Abhängigkeit) bzw. ein sonstiger Fehler nicht (im Zweifel kein Versprechen „setzt fort“).
 */
function transient(e: unknown): boolean {
  if (e instanceof PurgeStepError) {
    return e.transient;
  }
  if (e instanceof DataverseError) {
    return e.status === 429 || e.status >= 500 || e.status === 0;
  }
  if (e instanceof DirectActionError) {
    return e.kind === 'failed' && (/^(429|5\d\d):/.test(e.message) || /nicht erreichbar/.test(e.message));
  }
  // nur Netzwerk- und Zeitüberschreitungsfehler (fetch: TypeError, Abbruch: AbortError, withTimeout: „Zeitüberschreitung“)
  const name = e instanceof Error ? e.name : '';
  return e instanceof TypeError || name === 'AbortError' || /Zeitüberschreitung|timeout|timed out/i.test(errText(e));
}

/**
 * Nicht verwaltet: Komponenten in Plan-Reihenfolge löschen, danach die Solution selbst. deletedIds sammelt die objectIds der erfolgreich
 * gelöschten Komponenten (Abbruch: Verbindungen schon gelöschter Verbindungsreferenzen prüfen). Bei einem Fehler steht in out.text bzw.
 * out.logText der Kopf mit dem Wichtigen zuerst: Ursache, Hinweis zum erneuten Start, „Noch vorhanden“ (die Liste „Gelöscht“ setzt
 * composeTexts ans Ende).
 */
async function deleteUnmanaged(ctx: IPurgeContext, svc: DataverseService, c: ISolCandidate, plan: IPurgePlan, run: IPurgeRun, out: IPurgeOutcome,
  deletedIds: string[]): Promise<void> {
  const total = plan.deletes.length;
  const resume = (e: unknown): string => (transient(e)
    ? 'Ein erneuter Start (mit neuer Live-Vorschau) kann mit dem Rest fortsetzen.'
    : 'Ein erneuter Start würde voraussichtlich an derselben Stelle scheitern – bitte im Environment prüfen bzw. manuell entfernen.');
  for (let i = 0; i < plan.deletes.length; i++) {
    const d = plan.deletes[i];
    const label = `${KIND_LABEL[d.kind][0]} „${d.name}“`;
    run.onProgress(`Wird gelöscht (${i + 1} von ${total}): ${label}`);
    // ausgeschaltet, aber nicht gelöscht: das sagen statt „erneuter Start kann fortsetzen“ – das Ausschalten ändert den Flow (Änderungsdatum
    // heute), eine neue Live-Vorschau sperrt ihn deshalb
    let switchedOff = '';
    try {
      if (d.kind === 'flow' && d.on) {
        await svc.update('workflows', d.objectId, { statecode: 0, statuscode: 1 });
        switchedOff = `${label} ist jetzt ausgeschaltet, aber nicht gelöscht – eine neue Live-Vorschau sperrt ihn wegen dieser Änderung; `
          + 'bitte im Environment manuell löschen oder wieder einschalten.';
      }
      if (d.kind === 'canvas') {
        await deleteCanvas(ctx, svc, c, d);
      } else if (d.kind === 'column') {
        await svc.remove(`EntityDefinitions(${d.tableId})/Attributes`, d.objectId);
      } else {
        const set = SET_OF[d.kind];
        if (!set) {
          throw new PurgeStepError(`kein Löschweg für ${KIND_LABEL[d.kind][0]}`, false);
        }
        await svc.remove(set, d.objectId);
      }
      out.deleted.push(label);
      deletedIds.push(d.objectId);
    } catch (e) {
      out.remaining = plan.deletes.slice(i).map(x => `${KIND_LABEL[x.kind][0]} „${x.name}“`);
      const lead = `Teilweise gelöscht – angehalten bei ${label}`;
      const next = switchedOff || resume(e);
      out.text = `${lead}: ${sentence(errText(e))} ${next} Noch vorhanden: ${out.remaining.join(', ')} und die Solution selbst.`;
      const base = `${clip(lead, 200)}: ${sentence(logError(errText(e)))} ${clip(next, 400)}`;
      out.logText = [base, fitList('Noch vorhanden: ', out.remaining.map(x => clip(x, 120)), LOG_HEAD_MAX - base.length - 1, ' und die Solution selbst.')]
        .filter(Boolean).join(' ');
      return;
    }
  }
  run.onProgress('Die Solution selbst wird gelöscht …');
  try {
    await svc.remove('solutions', c.envSolutionId);
  } catch (e) {
    out.remaining = ['Solution-Container'];
    out.text = `Inhalt gelöscht, die Solution selbst aber nicht: ${sentence(errText(e))} ${resume(e)}`;
    out.logText = `Inhalt gelöscht, die Solution selbst aber nicht: ${sentence(logError(errText(e)))} ${resume(e)}`;
    return;
  }
  out.status = 'Erledigt';
}

/**
 * Canvas App: zuerst über Dataverse, falls abgelehnt über die Power-Apps-Verwaltung. Danach Gegenprobe in Dataverse –
 * „nicht gefunden“ der Verwaltung gilt nur als gelöscht, wenn die App auch in Dataverse fehlt.
 * Steht die App danach noch in Dataverse: hat die Verwaltung gelöscht, zieht Dataverse nur nach (vorübergehend); meldete die Verwaltung
 * „nicht gefunden“, ist das nur vorübergehend, wenn die Dataverse-Ablehnung selbst vorübergehend war (429, 5xx, Netzwerk).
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
  let adminDeleted = false;
  try {
    await adminRequest(() => ctx.factory.getClient(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'DELETE',
      `${POWERAPPS_ADMIN}/${encodeURIComponent(c.envId)}/apps/${encodeURIComponent(d.objectId)}?api-version=2016-11-01`);
    adminDeleted = true;
  } catch (e) {
    if (!(e instanceof DirectActionError && e.kind === 'notFound')) {
      throw e;
    }
  }
  const still = await svc.raw<IPage>(`canvasapps?$select=canvasappid&$filter=${enc(`canvasappid eq ${d.objectId}`)}&$top=1`);
  if ((still.value || []).length) {
    throw adminDeleted
      ? new PurgeStepError(`Die App ist noch vorhanden – die Power-Apps-Verwaltung hat sie gelöscht, Dataverse zieht noch nach (Dataverse: ${errText(first)})`, true)
      : new PurgeStepError(`Die App ist noch vorhanden – Dataverse lehnt das Löschen ab, die Power-Apps-Verwaltung kennt sie nicht (Dataverse: ${errText(first)})`, transient(first));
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
