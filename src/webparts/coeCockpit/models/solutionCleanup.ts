import { DataverseService } from '../services/DataverseService';
import { IRecord } from './ITableConfig';
import { envSolutionId } from './actions';
import { FLOW_LAST_RUN, SYSTEM_SOLUTIONS } from './orphans';

export { FLOW_LAST_RUN };
import { ICoeEnv, loadCoeEnvs, normEnv } from './pipelineHosts';
import { INACTIVE_MONTH_OPTIONS, MAX_INACTIVE_MONTHS } from './settings';

/**
 * „Solutions ohne gültigen Besitzer“: Kandidaten aus dem CoE-Inventar – Solutions (verwaltet und nicht verwaltet), deren Ersteller
 * unbekannt, gelöscht oder deaktiviert ist bzw. deren eingetragener Besitzer ungültig ist, und wie lange sie laut CoE nicht genutzt wurden.
 * Je Grund eine eigene OData-Abfrage (eq-Bedingungen auf dem Navigationspfad zum Maker – nie „ne“ auf Navigationspfaden),
 * zusammengeführt je Solution. Ein gültiger eingetragener Besitzer schlägt einen ungültigen Ersteller.
 * System-, Microsoft- und CoE-Solutions schließt schon die Abfrage aus (sonst verbrauchen sie bei vielen Environments das Kontingent);
 * die Seiten sind stabil sortiert. Ersteller bzw. Besitzer als Dienstprinzipal sperren (das CoE stuft sie oft fälschlich als ungültig ein).
 * Die Nutzung ist eine Einschätzung aus dem CoE (bis zu ~7 Tage alt) – vor dem Löschen prüft solutionPurge.ts alles live
 * (auch den Ersteller im Environment). App-Starts gelten nur ab dem Zeitpunkt als bekannt, ab dem das CoE sie lückenlos erfasst
 * (Abdeckungsprüfung in Abschnitten zu 7 Tagen für die jüngsten 24 Monate, davor 30 Tage – eine Audit-Log-Lücke verschiebt diesen Zeitpunkt).
 */
export const SOLUTION_CLEANUP_KEY = 'solutioncleanup';

/** Neutrale Container im Environment: Default (enthält alles) und Active */
export const DEFAULT_SOLUTION_ID = 'fd140aaf-4df4-11dd-bd17-0019b9312238';
export const ACTIVE_SOLUTION_ID = 'fd140aae-4df4-11dd-bd17-0019b9312238';
export const CDS_DEFAULT_NAME = 'Common Data Services Default Solution';
const CDS_DEFAULT_PUBLISHER = 'CDS Default Publisher';

export type SolReason = 'nocreator' | 'creatordeleted' | 'creatordisabled' | 'ownerinvalid';
export const SOL_REASONS: SolReason[] = ['nocreator', 'creatordeleted', 'creatordisabled', 'ownerinvalid'];
export const REASON_LABEL: { [r in SolReason]: string } = {
  nocreator: 'Ersteller im CoE nicht erfasst',
  creatordeleted: 'Maker gelöscht / nicht mehr in Entra',
  creatordisabled: 'Maker deaktiviert',
  ownerinvalid: 'Eingetragener Besitzer ungültig'
};
export const REASON_SHORT: { [r in SolReason]: string } = {
  nocreator: 'Ersteller nicht erfasst',
  creatordeleted: 'Maker gelöscht',
  creatordisabled: 'Maker deaktiviert',
  ownerinvalid: 'Besitzer ungültig'
};

export type SolUsage = 'unused' | 'recent' | 'unclear';
export const USAGE_LABEL: { [u in SolUsage]: string } = { unused: 'Ungenutzt', recent: 'Kürzlich genutzt', unclear: 'Nutzung unklar' };

export interface IMakerRef {
  id: string;
  name: string;
  upn: string;
  /** null = unbekannt (gilt als gültig) */
  enabled: boolean | null;
  orphaned: boolean;
  servicePrincipal: boolean;
}

export interface ISolApp { id: string; name: string; modified: string; launched: string; modelDriven: boolean }
/** lastRun: „Flow Last Run On“ laut CoE (admin_flowlastrunon, vom Betrieb befüllt) – '' = nicht erfasst bzw. Spalte fehlt */
export interface ISolFlow { id: string; name: string; modified: string; state: string; lastRun: string }

/**
 * Flow-Läufe laut CoE („Flow Last Run On“, admin_flowlastrunon – die Spalte befüllt ein eigener Ablauf, nicht das CoE Starter Kit selbst):
 * ob und ab wann sie lückenlos erfasst sind. Ein eingeschalteter Flow ohne Lauf im Zeitraum gilt nur dann als ungenutzt, wenn die Spalte
 * existiert, im Tenant aktuell und seit Beginn des Zeitraums lückenlos befüllt ist, im Environment des Flows aktuell befüllt wird (jüngster
 * Wert höchstens RUN_STALE_DAYS alt) und für den Flow selbst ein Wert vor dem Zeitraum steht (leer = nicht belegt, nie „nicht gelaufen“).
 */
export interface IFlowRunsInfo {
  /** gibt es die Spalte im CoE? */
  column: boolean;
  /** beim Laden geprüft? false = kein Kandidat mit laut CoE eingeschaltetem Flow (Erfassung dann unbekannt) */
  checked: boolean;
  /** werden Flow-Läufe (aktuell) erfasst? undefined = nicht prüfbar bzw. nicht geprüft */
  tracked: boolean | undefined;
  /** ab hier lückenlos erfasst (ältester erfasster Lauf bzw. Ende der jüngsten Lücke, ISO); '' = unbekannt */
  since: string;
  /** jüngster erfasster Lauf je geprüftem Environment (CoE-ID, klein); '' = im Environment kein Wert */
  envNewest: { [envCoeId: string]: string };
  /** Environments, deren jüngster Wert nicht lesbar war (CoE-ID, klein → Fehlertext) */
  envFailed: { [envCoeId: string]: string };
}

/** Leere Erfassung (Spalte vorhanden bzw. nicht) – nichts geprüft */
export const noRunsInfo = (column: boolean): IFlowRunsInfo => ({ column, checked: false, tracked: undefined, since: '', envNewest: {}, envFailed: {} });

const hasKey = (o: { [k: string]: string }, k: string): boolean => Object.prototype.hasOwnProperty.call(o, k);
/** Obergrenze für „jüngster erfasster Wert“ (morgen) – spätere Werte sind unplausibel und zählen für die Aktualität nicht */
const plausibleMax = (): string => new Date(Date.now() + 86400000).toISOString();


export interface ISolCandidate {
  /** Primärschlüssel im CoE */
  coeId: string;
  /** ID der Solution im Environment (für Live-Abfragen und das Protokoll) */
  envSolutionId: string;
  uniqueName: string;
  displayName: string;
  publisher: string;
  managed: boolean;
  /** CoE-ID des Environments */
  envCoeId: string;
  envName: string;
  /** Power-Platform-Environment-ID */
  envId: string;
  /** Dataverse-URL ohne Schrägstrich am Ende ('' = unbekannt) */
  envUrl: string;
  reasons: SolReason[];
  creator?: IMakerRef;
  /** „ehemals …“ – Anzeigename des Erstellers laut CoE (admin_solutioncreatordisplayname) */
  creatorFormer: string;
  owner?: IMakerRef;
  /** Hinweise (auswählbar, aber beachten): Dienstprinzipal, Ersteller unbekannt */
  warnings: string[];
  modifiedOn: string;
  installedOn: string;
  createdOn: string;
  apps: ISolApp[];
  flows: ISolFlow[];
  /** Inhalt laut CoE nicht (vollständig) lesbar */
  contentProblem: string;
  /** Warum sich die Solution nicht bearbeiten lässt (z. B. Environment unbekannt) – unabhängig von der Nutzung */
  blocked: string;
  /** Kurzform des Sperrgrunds (Hinweiszeile „n nicht bearbeitbar (…)“) */
  blockedShort?: string;
  record: IRecord;
}

export interface IUsageResult {
  usage: SolUsage;
  text: string;
  /** jüngste bekannte Nutzung (ISO) */
  lastUsed: string;
  /** was zuletzt geschah, z. B. App „X“ gestartet */
  lastWhat: string;
  /** Zusatzhinweis (z. B. Model-driven App: Nutzung prüft erst die Live-Vorschau) */
  hint?: string;
  /** Bei „Nutzung unklar“: der Grund als Schlüssel (Aufschlüsselung über den Kacheln) */
  unclearKind?: UnclearKind;
}

/** Gründe für „Nutzung unklar“ – in der Reihenfolge, in der evaluateUsage sie prüft */
export type UnclearKind = 'content' | 'flowOn' | 'runsUnchecked' | 'runs' | 'runsCoverage' | 'runsEnv' | 'runsEmpty' | 'launches' | 'coverage' | 'managed' | 'nodate';
export const UNCLEAR_ORDER: UnclearKind[] = ['content', 'flowOn', 'runsUnchecked', 'runs', 'runsCoverage', 'runsEnv', 'runsEmpty', 'launches', 'coverage', 'managed', 'nodate'];
export const UNCLEAR_LABEL: { [k in UnclearKind]: string } = {
  content: 'Inhalt laut CoE nicht (vollständig) lesbar',
  flowOn: 'Flow eingeschaltet, Spalte „Flow Last Run On“ fehlt im CoE',
  runs: 'Flow eingeschaltet, „Flow Last Run On“ nicht (aktuell) befüllt',
  runsCoverage: 'Flow eingeschaltet, Flow-Läufe zu kurz lückenlos erfasst',
  runsUnchecked: 'Flow eingeschaltet, Flow-Läufe beim Laden nicht geprüft',
  runsEnv: 'Flow eingeschaltet, „Flow Last Run On“ im Environment nicht aktuell befüllt',
  runsEmpty: 'Flow eingeschaltet, „Flow Last Run On“ für den Flow leer',
  launches: 'App-Starts im CoE nicht (aktuell) erfasst',
  coverage: 'App-Starts zu kurz lückenlos erfasst',
  managed: 'verwaltet, ohne Apps/Flows laut CoE',
  nodate: 'kein Änderungsdatum im CoE'
};

export interface ISolCleanupData {
  items: ISolCandidate[];
  /** ausgeblendete System-/Microsoft-/CoE-Solutions */
  hidden: number;
  hiddenNames: string[];
  /** wegen gültigem eingetragenem Besitzer nicht aufgenommen */
  ownerOverrides: number;
  warnings: string[];
  truncated: boolean;
  /** werden App-Starts im CoE (aktuell) erfasst? undefined = nicht prüfbar; false auch bei veralteter Audit-Log-Synchronisierung */
  launchesTracked: boolean | undefined;
  /** ab hier sind App-Starts lückenlos erfasst (ältester erfasster Start bzw. Ende der jüngsten Audit-Log-Lücke, ISO); '' = unbekannt */
  launchesSince: string;
  /** Flow-Läufe laut „Flow Last Run On“ (Spalte, Erfassung, Abdeckung je Environment) */
  runs: IFlowRunsInfo;
  /** Solutions in Environments, die das CoE nicht (mehr) kennt – nicht in der Liste und nicht in den Kacheln */
  envMissing: number;
  envMissingNames: string[];
  /** gibt es die Spalte „Solution Owner“ (CoE ab 4.4.8)? */
  ownerColumn: boolean;
  loadedAt: Date;
}

const str = (v: unknown): string => (v === null || v === undefined ? '' : String(v));
/** Ist der jüngste erfasste App-Start älter, gilt die Audit-Log-Synchronisierung des CoE als veraltet */
export const LAUNCH_STALE_DAYS = 14;
/** Ist der jüngste erfasste Flow-Lauf („Flow Last Run On“) älter, gilt dessen Befüllung als veraltet */
export const RUN_STALE_DAYS = 14;
/** Eingeschaltet laut CoE (admin_flowstate) */
export const flowStarted = (state: string): boolean => /^started$/i.test(state || '');
/**
 * Abdeckungsprüfung der App-Starts: Abschnittslänge (Tage) in den jüngsten COVERAGE_FINE_MONTHS Monaten (größte wählbare Frist) bzw. davor,
 * und gleichzeitige Abfragen (nur $top=1). Kürzere Abschnitte erkennen auch Ausfälle, die über eine Abschnittsgrenze reichen.
 */
const COVERAGE_DAYS_FINE = 7;
const COVERAGE_DAYS = 30;
const COVERAGE_FINE_MONTHS = INACTIVE_MONTH_OPTIONS.reduce((m, x) => Math.max(m, x), 0);
const COVERAGE_POOL = 8;
/**
 * Ende der Abdeckungsprüfung: heute − 2 Tage (Puffer für die Verzögerung der Audit-Log-Synchronisierung). Bis heute − LAUNCH_STALE_DAYS
 * reichte nicht: ein kürzlich beendeter Ausfall von bis zu ~3 Wochen bliebe sonst unerkannt.
 */
const COVERAGE_END_DAYS = 2;
const DAY_MS = 86400000;
/** Höchstzahl Apps bzw. Flows je Solution, die aus dem CoE gelesen werden (darüber: „Nutzung unklar“) */
const CONTENT_MAX = 5000;
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Stichtag: heute minus N Monate */
export function usageCutoff(months: number, now: Date = new Date()): Date {
  const d = new Date(now.getTime());
  d.setMonth(d.getMonth() - months);
  return d;
}

/**
 * Warum eine Solution nie Kandidat ist (System, Microsoft, CDS-Standard, CoE-Kit, Default/Active/Basic) – undefined = darf Kandidat sein.
 * Gilt auch für die Live-Prüfung vor dem Löschen.
 */
export function protectedSolution(uniqueName: string, displayName: string, publisher: string): string | undefined {
  const u = (uniqueName || '').trim();
  const d = (displayName || '').trim().toLowerCase();
  const p = (publisher || '').trim();
  if (!u) {
    return 'Name der Solution unbekannt';
  }
  if (SYSTEM_SOLUTIONS.test(u) || /^(msdyn|msft|mspp|adx)/i.test(u)) {
    return 'System- bzw. Microsoft-Solution';
  }
  if (/^microsoft/i.test(p)) {
    return 'Herausgeber Microsoft';
  }
  if (d === CDS_DEFAULT_NAME.toLowerCase() || (p.toLowerCase() === CDS_DEFAULT_PUBLISHER.toLowerCase() && /^cr[0-9a-f]{3,8}$/i.test(u))) {
    return 'Standard-Solution „Common Data Services Default Solution“';
  }
  if (/^centerofexcellence/i.test(u) || /^coecockpitaktionen$/i.test(u)) {
    return 'Solution des CoE Starter Kits bzw. des Cockpits';
  }
  return undefined;
}

function makerOf(v: unknown): IMakerRef | undefined {
  if (!v || typeof v !== 'object') {
    return undefined;
  }
  const m = v as IRecord;
  const enabled = m.admin_accountenabled === true ? true : m.admin_accountenabled === false ? false : null;
  return {
    id: str(m.admin_makerid).toLowerCase(),
    name: str(m.admin_displayname),
    upn: str(m.admin_userprincipalname),
    enabled,
    orphaned: m.admin_makerisorphaned === true,
    servicePrincipal: m.admin_userisserviceprinciple === true
  };
}

/** Maker ungültig: gelöscht (nicht mehr in Entra) oder deaktiviert. accountenabled = null gilt als unbekannt (gültig). */
export function makerInvalid(m: IMakerRef | undefined): boolean {
  return !!m && (m.orphaned || m.enabled === false);
}

interface IPage { value?: IRecord[]; '@odata.nextLink'?: string }

/** Alle Seiten einer Abfrage (raw folgt dem nextLink) bis max. */
async function fetchPages(service: DataverseService, path: string, max: number): Promise<{ rows: IRecord[]; truncated: boolean }> {
  let url: string | undefined = path;
  const rows: IRecord[] = [];
  while (url && rows.length < max) {
    const page: IPage = await service.raw<IPage>(url, Math.max(1, Math.min(5000, max)));
    (page.value || []).forEach(r => rows.push(r));
    url = page['@odata.nextLink'];
    // Folgeseiten nur vom selben Host abrufen (das Token geht nie an einen anderen Host)
    if (url && url.toLowerCase().indexOf(`${service.baseUrl.toLowerCase()}/`) !== 0) {
      throw new Error('Die Folgeseite verweist auf einen anderen Host – abgebrochen.');
    }
  }
  return { rows: rows.slice(0, max), truncated: !!url || rows.length > max };
}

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

const errText = (e: unknown): string => (e instanceof Error ? e.message : String(e));

/** Kandidaten aus dem CoE laden (wenige, gebündelte Abfragen – je Grund eine, dazu der Inhalt in Blöcken). */
export async function loadSolutionCandidates(service: DataverseService, maxRecords: number, onProgress?: (text: string) => void): Promise<ISolCleanupData> {
  const warnings: string[] = [];
  let flowAttrsError = '';
  const [solAttrs, makerAttrs, flowAttrs] = await Promise.all([service.getAttributes('admin_solution'), service.getAttributes('admin_maker'),
    // nur für „Flow Last Run On“ – nicht lesbar = Spalte gilt als fehlend (eingeschaltete Flows bleiben „Nutzung unklar“)
    service.getAttributes('admin_flow').catch((e: unknown) => { flowAttrsError = errText(e); return []; })]);
  const runsColumn = flowAttrs.some(a => a.logicalName.toLowerCase() === FLOW_LAST_RUN);
  const solHas: { [n: string]: boolean } = {};
  solAttrs.forEach(a => { solHas[a.logicalName.toLowerCase()] = true; });
  const makerHas: { [n: string]: boolean } = {};
  makerAttrs.forEach(a => { makerHas[a.logicalName.toLowerCase()] = true; });
  const ownerColumn = !!solHas.admin_solutionowner;
  const orphanColumn = !!makerHas.admin_makerisorphaned;

  // Spalten klein halten; was es in dieser CoE-Version nicht gibt, weglassen
  const select = ['admin_solutionid', 'admin_name', '_admin_solutionenvironment_value', '_admin_solutioncreator_value', 'admin_solutionismanaged']
    .concat(['admin_solutiondisplayname', 'admin_solutionpublisher', 'admin_solutionenvtguid', 'admin_solutionenvtobjectguidstring',
      'admin_solutionmodifiedon', 'admin_solutioninstalledon', 'admin_solutioncreatedon', 'admin_solutioncreatordisplayname'].filter(f => solHas[f]))
    .concat(ownerColumn ? ['_admin_solutionowner_value'] : []);
  const makerSel = ['admin_makerid', 'admin_displayname', 'admin_userprincipalname', 'admin_accountenabled', 'admin_makerisorphaned', 'admin_userisserviceprinciple']
    .filter(f => f === 'admin_makerid' || makerHas[f]).join(',');
  const expand = [`admin_SolutionCreator($select=${makerSel})`].concat(ownerColumn ? [`admin_SolutionOwner($select=${makerSel})`] : []).join(',');
  // System-, Microsoft- und CoE-Solutions schon in der Abfrage ausschließen (sonst füllen sie bei vielen Environments das Kontingent)
  const excluded = ['msdyn', 'msft', 'mspp', 'adx', 'CenterofExcellence'].map(p => `not startswith(admin_name,'${p}')`)
    .concat(['Default', 'Active', 'Basic', 'System', 'crmservicesolution', 'CoECockpitAktionen'].map(n => `admin_name ne '${n}'`));
  if (solHas.admin_solutionpublisher) {
    excluded.push("(admin_solutionpublisher eq null or not startswith(admin_solutionpublisher,'Microsoft'))");
  }
  if (solHas.admin_solutiondisplayname) {
    excluded.push(`(admin_solutiondisplayname eq null or admin_solutiondisplayname ne '${CDS_DEFAULT_NAME}')`);
  }
  const base = ['statecode eq 0 and admin_solutiondeleted ne true'].concat(excluded).join(' and ');
  // stabile Seiten: gleiche Reihenfolge bei jedem Laden (ältere Solutions zuerst)
  const orderBy = (solHas.admin_solutionmodifiedon ? 'admin_solutionmodifiedon asc,' : '') + 'admin_solutionid asc';
  const path = (filter: string): string => `admin_solutions?$select=${select.join(',')}&$filter=${encodeURIComponent(`${base} and ${filter}`)}`
    + `&$orderby=${encodeURIComponent(orderBy)}&$expand=${expand}`;

  const queries: { reason: SolReason; filter: string; optional: boolean }[] = [
    { reason: 'nocreator', filter: '_admin_solutioncreator_value eq null', optional: false },
    { reason: 'creatordisabled', filter: 'admin_SolutionCreator/admin_accountenabled eq false', optional: false }
  ];
  if (orphanColumn) {
    queries.push({ reason: 'creatordeleted', filter: 'admin_SolutionCreator/admin_makerisorphaned eq true', optional: false });
  } else {
    warnings.push('Die CoE-Spalte „Maker is Orphaned“ fehlt (ältere CoE-Version) – gelöschte Maker werden nur erkannt, wenn ihr Konto als deaktiviert gilt.');
  }
  if (ownerColumn) {
    queries.push({
      reason: 'ownerinvalid', optional: true,
      filter: orphanColumn ? '(admin_SolutionOwner/admin_makerisorphaned eq true or admin_SolutionOwner/admin_accountenabled eq false)'
        : 'admin_SolutionOwner/admin_accountenabled eq false'
    });
  }
  if (onProgress) {
    onProgress('Kandidaten werden aus dem CoE gelesen …');
  }
  const results = await Promise.all(queries.map(q => fetchPages(service, path(q.filter), maxRecords).then(
    r => ({ q, r, error: '' }),
    (e: unknown) => {
      if (!q.optional) {
        throw e;
      }
      return { q, r: { rows: [] as IRecord[], truncated: false }, error: errText(e) };
    })));
  let truncated = false;
  const byId: { [id: string]: { row: IRecord; reasons: SolReason[] } } = {};
  const order: string[] = [];
  results.forEach(({ q, r, error }) => {
    if (error) {
      warnings.push(`Abfrage „${REASON_LABEL[q.reason]}“ nicht möglich: ${error}`);
    }
    truncated = truncated || r.truncated;
    r.rows.forEach(row => {
      const id = str(row.admin_solutionid).toLowerCase();
      if (!id) {
        return;
      }
      if (!byId[id]) {
        byId[id] = { row, reasons: [] };
        order.push(id);
      }
      if (byId[id].reasons.indexOf(q.reason) < 0) {
        byId[id].reasons.push(q.reason);
      }
    });
  });

  // Environments (URL, Power-Platform-ID)
  let envs: ICoeEnv[] = [];
  let envsLoaded = false;
  try {
    envs = await loadCoeEnvs(service);
    envsLoaded = true;
  } catch (e) {
    warnings.push(`Environments konnten nicht gelesen werden – Löschen ist erst nach dem Neuladen möglich: ${errText(e)}`);
  }
  const spnColumn = !!makerHas.admin_userisserviceprinciple;
  if (!spnColumn) {
    warnings.push('Die CoE-Spalte „User is Service Principle“ fehlt – Ersteller ohne Benutzerprinzipalnamen (UPN) gelten als möglicher Dienstprinzipal und sind gesperrt.');
  }
  const envBy: { [id: string]: ICoeEnv } = {};
  envs.forEach(e => { envBy[normEnv(e.coeId)] = e; });

  let hidden = 0;
  const hiddenNames: string[] = [];
  let ownerOverrides = 0;
  let envMissing = 0;
  const envMissingNames: string[] = [];
  const items: ISolCandidate[] = [];
  order.forEach(id => {
    const { row } = byId[id];
    const uniqueName = str(row.admin_name);
    const displayName = str(row.admin_solutiondisplayname) || uniqueName;
    const publisher = str(row.admin_solutionpublisher);
    if (protectedSolution(uniqueName, str(row.admin_solutiondisplayname), publisher)) {
      hidden++;
      if (hiddenNames.length < 12 && hiddenNames.indexOf(displayName) < 0) {
        hiddenNames.push(displayName);
      }
      return;
    }
    const creator = makerOf(row.admin_SolutionCreator);
    const owner = makerOf(row.admin_SolutionOwner);
    const ownerSet = ownerColumn && !!str(row._admin_solutionowner_value);
    // Gültiger eingetragener Besitzer schlägt ungültigen Ersteller; Besitzer gesetzt, aber nicht lesbar → im Zweifel kein Kandidat
    if (ownerSet && (!owner || !makerInvalid(owner))) {
      ownerOverrides++;
      return;
    }
    // Gründe aus den Daten bestätigen (und ergänzen) – nicht nur aus der Abfrage übernehmen
    const reasons: SolReason[] = [];
    const add = (r: SolReason, cond: boolean): void => { if (cond && reasons.indexOf(r) < 0) { reasons.push(r); } };
    add('nocreator', !str(row._admin_solutioncreator_value));
    add('creatordeleted', !!creator && creator.orphaned);
    add('creatordisabled', !!creator && creator.enabled === false);
    add('ownerinvalid', ownerSet && makerInvalid(owner));
    if (!reasons.length) {
      // Abfrage und Daten widersprechen sich (z. B. inzwischen wieder gültig) – im Zweifel kein Kandidat
      return;
    }
    const envCoeId = str(row._admin_solutionenvironment_value).toLowerCase();
    const env = envBy[normEnv(envCoeId)];
    if (!env && envsLoaded) {
      // Environment gibt es laut CoE nicht (mehr) – nicht als Kandidat zählen, separat ausweisen
      envMissing++;
      if (envMissingNames.length < 12 && envMissingNames.indexOf(displayName) < 0) {
        envMissingNames.push(displayName);
      }
      return;
    }
    const envUrl = env ? str(env.url).replace(/\/+$/, '') : '';
    const solId = envSolutionId(row);
    const warn: string[] = [];
    // Dienstprinzipal (Anwendungsbenutzer) zählt als gültiger Besitzer – das CoE stuft ihn oft fälschlich als gelöscht bzw. deaktiviert ein
    const spn = (m: IMakerRef | undefined): boolean => !!m && (m.servicePrincipal || (!spnColumn && !m.upn));
    const spnBlocked = spn(creator) || (ownerSet && spn(owner));
    if (!str(row._admin_solutioncreator_value)) {
      const former = str(row.admin_solutioncreatordisplayname);
      warn.push(`Ersteller im CoE nicht erfasst${former ? ` (ehemals ${former})` : ''} – das CoE trägt fehlende Ersteller nicht nach. `
        + 'Löschbar nur, wenn die Live-Vorschau im Environment einen echten, deaktivierten Benutzer als Ersteller findet.');
    }
    let blocked = '';
    let blockedShort = '';
    if (spnBlocked) {
      blocked = 'Ersteller bzw. Besitzer ist ein Dienstprinzipal/Anwendungsbenutzer – zählt als gültiger Besitzer, nicht bearbeitbar.';
      blockedShort = 'Dienstprinzipal';
    } else if (!env) {
      // nur hier ohne gelesene Environment-Liste (bei gelesener Liste ist die Solution oben als „Environment unbekannt“ ausgewiesen)
      blocked = envsLoaded ? 'Environment im CoE nicht gefunden (gelöscht?) – nicht bearbeitbar.' : 'Environments konnten nicht gelesen werden – bitte neu laden.';
      blockedShort = envsLoaded ? 'Environment unbekannt' : 'Environments nicht lesbar';
    } else if (!envUrl) {
      blocked = 'Für das Environment ist im CoE keine Dataverse-URL erfasst – nicht bearbeitbar.';
      blockedShort = 'ohne Dataverse-URL';
    } else if (!solId || !GUID_RE.test(solId)) {
      blocked = 'Die ID der Solution im Environment ist im CoE nicht erfasst – nicht bearbeitbar.';
      blockedShort = 'Solution-ID fehlt';
    }
    items.push({
      coeId: id, envSolutionId: solId, uniqueName, displayName, publisher, managed: row.admin_solutionismanaged === true,
      envCoeId, envName: (env && env.displayName) || str(row['_admin_solutionenvironment_value@OData.Community.Display.V1.FormattedValue']) || '(unbekannt)',
      envId: env ? env.name : '', envUrl, reasons, creator, creatorFormer: str(row.admin_solutioncreatordisplayname), owner: ownerSet ? owner : undefined,
      warnings: warn, modifiedOn: str(row.admin_solutionmodifiedon), installedOn: str(row.admin_solutioninstalledon), createdOn: str(row.admin_solutioncreatedon),
      apps: [], flows: [], contentProblem: '', blocked, blockedShort: blockedShort || undefined, record: { ...row, __envurl: envUrl }
    });
  });
  if (!solHas.admin_solutionmodifiedon && !solHas.admin_solutioninstalledon) {
    warnings.push('Die CoE-Spalten „Solution Modified On“/„Installed On“ fehlen – die Nutzung der Solutions lässt sich nur über Apps und Flows einschätzen.');
  }

  // Inhalt laut CoE (Apps, Flows) – gebündelt je 20 Solutions über die N:N-Beziehungen
  const chunks: ISolCandidate[][] = [];
  for (let i = 0; i < items.length; i += 20) {
    chunks.push(items.slice(i, i + 20));
  }
  let doneChunks = 0;
  await pool(chunks, 4, async chunk => {
    const filter = chunk.map(c => `admin_solutionid eq ${c.coeId}`).join(' or ');
    const url = `admin_solutions?$select=admin_solutionid&$filter=${encodeURIComponent(filter)}`
      + '&$expand=admin_PPSolution_Apps($select=admin_appid,admin_displayname,admin_appmodifiedon,admin_applastlaunchedon,admin_powerappstype),'
      + `admin_PPSolution_Flow($select=admin_flowid,admin_displayname,admin_flowmodifiedon,admin_flowstate${runsColumn ? `,${FLOW_LAST_RUN}` : ''})`;
    try {
      const res = await fetchPages(service, url, 5000);
      const rows: { [id: string]: IRecord } = {};
      res.rows.forEach(r => { rows[str(r.admin_solutionid).toLowerCase()] = r; });
      // Dataverse liefert die erweiterten Beziehungen bei Abfragen mehrerer Datensätze oft nur teilweise (oder leer) und daneben
      // „<Beziehung>@odata.nextLink“ – diesem Link folgen, statt die Solution als „Inhalt nicht vollständig gelesen“ (unklar) zu werten
      await pool(chunk, 3, async c => {
        const r = rows[c.coeId];
        if (!r) {
          c.contentProblem = 'Inhalt laut CoE nicht lesbar.';
          return;
        }
        try {
          const [apps, flows] = await Promise.all([
            service.completeNested(r, 'admin_PPSolution_Apps', 'admin_appid', CONTENT_MAX),
            service.completeNested(r, 'admin_PPSolution_Flow', 'admin_flowid', CONTENT_MAX)
          ]);
          if (apps.truncated || flows.truncated) {
            c.contentProblem = `Mehr als ${CONTENT_MAX} Apps bzw. Flows – Inhalt laut CoE nicht vollständig gelesen.`;
          }
          c.apps = apps.rows.map(a => ({
            id: str(a.admin_appid).toLowerCase(), name: str(a.admin_displayname), modified: str(a.admin_appmodifiedon),
            launched: str(a.admin_applastlaunchedon), modelDriven: str(a.admin_powerappstype) === '597910001'
          }));
          c.flows = flows.rows.map(f => ({
            id: str(f.admin_flowid).toLowerCase(), name: str(f.admin_displayname), modified: str(f.admin_flowmodifiedon), state: str(f.admin_flowstate),
            lastRun: runsColumn ? str(f[FLOW_LAST_RUN]) : ''
          }));
        } catch (e) {
          c.contentProblem = `Inhalt laut CoE nicht vollständig lesbar: ${errText(e)}`;
        }
      });
    } catch (e) {
      chunk.forEach(c => { c.contentProblem = `Inhalt laut CoE nicht lesbar: ${errText(e)}`; });
    }
    doneChunks++;
    if (onProgress) {
      onProgress(`Inhalt laut CoE … ${doneChunks} von ${chunks.length}`);
    }
  });

  // Erfassung prüfen – App-Starts (Audit-Log) und Flow-Läufe („Flow Last Run On“) gleichzeitig
  const runsNeeded = items.some(c => !c.contentProblem && c.flows.some(f => flowStarted(f.state)));
  if (onProgress) {
    onProgress(runsNeeded ? 'Erfassung der App-Starts und Flow-Läufe wird geprüft …' : 'Erfassung der App-Starts wird geprüft …');
  }
  const [launches, runs] = await Promise.all([
    launchTracking(service),
    runsNeeded ? runTracking(service, runsColumn, flowAttrsError, items) : Promise.resolve({ info: noRunsInfo(runsColumn), warnings: [] as string[] })
  ]);
  launches.warnings.concat(runs.warnings).forEach(w => warnings.push(w));
  return {
    items, hidden, hiddenNames, ownerOverrides, warnings, truncated, launchesTracked: launches.tracked, launchesSince: launches.since, runs: runs.info,
    envMissing, envMissingNames, ownerColumn, loadedAt: new Date()
  };
}

const dayText = (iso: string): string => new Date(iso).toLocaleDateString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' });

/** Jüngster und ältester Wert einer Datumsspalte (nur Zeilen mit Wert) */
async function newestOldest(service: DataverseService, entitySet: string, field: string): Promise<{ newest: string; oldest: string }> {
  // Werte in der Zukunft (Fehler der Befüllung, Platzhalter) zählen nicht – sonst wirkte die Erfassung für immer aktuell
  const probe = (dir: string): Promise<IPage> => service.raw<IPage>(`${entitySet}?$select=${field}&$filter=${encodeURIComponent(`${field} ne null and ${field} le ${plausibleMax()}`)}`
    + `&$orderby=${encodeURIComponent(`${field} ${dir}`)}&$top=1`, 1);
  const [newest, oldest] = await Promise.all([probe('desc'), probe('asc')]);
  return { newest: str(((newest.value || [])[0] || {})[field]), oldest: str(((oldest.value || [])[0] || {})[field]) };
}

/**
 * Werden App-Starts im CoE (aktuell) erfasst? Jüngster Start zeigt, ob die Audit-Log-Synchronisierung läuft, ältester, ab wann Starts bekannt sind;
 * Lücken in der Erfassung (z. B. Audit-Log-Flow monatelang ausgefallen): App-Starts gelten erst ab dem Ende der jüngsten Lücke als bekannt.
 */
async function launchTracking(service: DataverseService): Promise<{ tracked: boolean | undefined; since: string; warnings: string[] }> {
  const warnings: string[] = [];
  let tracked: boolean | undefined;
  let since = '';
  try {
    const p = await newestOldest(service, 'admin_apps', 'admin_applastlaunchedon');
    since = p.oldest;
    if (!p.newest || isNaN(Date.parse(p.newest))) {
      tracked = false;
      warnings.push('Das CoE erfasst keine App-Starts (Audit-Log-Synchronisierung aus?) – Solutions mit Apps gelten als „Nutzung unklar“.');
    } else if (Date.now() - Date.parse(p.newest) > LAUNCH_STALE_DAYS * DAY_MS) {
      tracked = false;
      warnings.push(`Audit-Log-Sync veraltet: Der jüngste im CoE erfasste App-Start ist vom ${dayText(p.newest)} `
        + `(älter als ${LAUNCH_STALE_DAYS} Tage) – Solutions mit Apps gelten als „Nutzung unklar“.`);
    } else {
      tracked = true;
    }
  } catch (e) {
    tracked = undefined;
    warnings.push(`Ob das CoE App-Starts erfasst, ist nicht prüfbar – Solutions mit Apps gelten als „Nutzung unklar“: ${errText(e)}`);
  }
  if (tracked === true && since && !isNaN(Date.parse(since))) {
    const cov = await coverage(service, 'admin_apps', 'admin_appid', 'admin_applastlaunchedon', since);
    if (cov.error) {
      tracked = undefined;
      warnings.push(`Ob das CoE App-Starts lückenlos erfasst, ist nicht prüfbar – Solutions mit Apps gelten als „Nutzung unklar“: ${cov.error}`);
    } else if (cov.safeFrom) {
      since = cov.safeFrom;
      warnings.push(`Audit-Log-Lücke: zwischen ${dayText(cov.gapStart)} und ${dayText(cov.gapEnd)} keine App-Starts erfasst – App-Starts gelten erst ab `
        + `${dayText(cov.safeFrom)} als lückenlos. Solutions mit Apps, deren Frist in diese Zeit reicht, gelten als „Nutzung unklar“.`);
    }
  }
  return { tracked, since, warnings };
}

/**
 * Flow-Läufe laut „Flow Last Run On“ – wie die App-Starts: jüngster Wert (wird die Spalte aktuell befüllt?), ältester (ab wann), Lücken
 * (Abschnitte ohne Wert) und dazu je Environment mit eingeschalteten Flows der jüngste erfasste Lauf (wird die Spalte dort befüllt?).
 * Nur nötig, wenn ein Kandidat einen eingeschalteten Flow enthält.
 */
async function runTracking(service: DataverseService, column: boolean, attrsError: string, items: ISolCandidate[]): Promise<{ info: IFlowRunsInfo; warnings: string[] }> {
  const warnings: string[] = [];
  const info: IFlowRunsInfo = noRunsInfo(column);
  info.checked = true;
  if (!column) {
    warnings.push(attrsError
      ? `Spalten der CoE-Tabelle „Flow“ nicht lesbar – eingeschaltete Flows gelten als „Nutzung unklar“: ${attrsError}`
      : 'Die CoE-Spalte „Flow Last Run On“ (admin_flowlastrunon) fehlt – eingeschaltete Flows gelten als „Nutzung unklar“.');
    return { info, warnings };
  }
  try {
    const p = await newestOldest(service, 'admin_flows', FLOW_LAST_RUN);
    info.since = p.oldest;
    if (!p.newest || isNaN(Date.parse(p.newest))) {
      info.tracked = false;
      warnings.push('„Flow Last Run On“ ist im CoE leer – eingeschaltete Flows gelten als „Nutzung unklar“.');
    } else if (Date.now() - Date.parse(p.newest) > RUN_STALE_DAYS * DAY_MS) {
      info.tracked = false;
      warnings.push(`„Flow Last Run On“ veraltet: Der jüngste erfasste Flow-Lauf ist vom ${dayText(p.newest)} (älter als ${RUN_STALE_DAYS} Tage) – `
        + 'eingeschaltete Flows gelten als „Nutzung unklar“.');
    } else {
      info.tracked = true;
    }
  } catch (e) {
    warnings.push(`Ob das CoE Flow-Läufe („Flow Last Run On“) erfasst, ist nicht prüfbar – eingeschaltete Flows gelten als „Nutzung unklar“: ${errText(e)}`);
    return { info, warnings };
  }
  if (info.tracked !== true || !info.since || isNaN(Date.parse(info.since))) {
    return { info, warnings };
  }
  const envIds: string[] = [];
  items.forEach(c => {
    const env = (c.envCoeId || '').toLowerCase();
    if (!c.contentProblem && c.flows.some(f => flowStarted(f.state)) && GUID_RE.test(env) && envIds.indexOf(env) < 0) {
      envIds.push(env);
    }
  });
  let envErrors = 0;
  let envError = '';
  const [cov] = await Promise.all([
    coverage(service, 'admin_flows', 'admin_flowid', FLOW_LAST_RUN, info.since),
    pool(envIds, COVERAGE_POOL, async env => {
      try {
        info.envNewest[env] = await envNewestRun(service, env);
      } catch (e) {
        envErrors++;
        envError = envError || errText(e);
        info.envFailed[env] = errText(e);
      }
    })
  ]);
  if (cov.error) {
    info.tracked = undefined;
    warnings.push(`Ob das CoE Flow-Läufe lückenlos erfasst, ist nicht prüfbar – eingeschaltete Flows gelten als „Nutzung unklar“: ${cov.error}`);
  } else if (cov.safeFrom) {
    info.since = cov.safeFrom;
    warnings.push(`Lücke bei „Flow Last Run On“: zwischen ${dayText(cov.gapStart)} und ${dayText(cov.gapEnd)} keine Flow-Läufe erfasst – Flow-Läufe gelten erst ab `
      + `${dayText(cov.safeFrom)} als lückenlos. Solutions mit eingeschalteten Flows, deren Frist in diese Zeit reicht, gelten als „Nutzung unklar“.`);
  }
  if (envErrors) {
    warnings.push(`Jüngster Flow-Lauf für ${envErrors} Environment(s) nicht lesbar – eingeschaltete Flows dort gelten als „Nutzung unklar“: ${envError}`);
  }
  return { info, warnings };
}

/** Jüngster „Flow Last Run On“ eines Environments laut CoE ('' = keiner); wirft, wenn nicht lesbar. Auch für die Live-Vorschau. */
export async function envNewestRun(service: DataverseService, envCoeId: string): Promise<string> {
  const filter = `_admin_flowenvironment_value eq ${envCoeId} and ${FLOW_LAST_RUN} ne null and ${FLOW_LAST_RUN} le ${plausibleMax()}`;
  const page = await service.raw<IPage>(`admin_flows?$select=${FLOW_LAST_RUN}&$filter=${encodeURIComponent(filter)}`
    + `&$orderby=${encodeURIComponent(`${FLOW_LAST_RUN} desc`)}&$top=1`, 1);
  const v = str(((page.value || [])[0] || {})[FLOW_LAST_RUN]);
  return v && !isNaN(Date.parse(v)) ? v : '';
}

/**
 * Abdeckung einer „zuletzt …“-Datumsspalte im CoE (App-Starts, Flow-Läufe): von max(ältester Wert, heute − größte zulässige Frist) bis heute − COVERAGE_END_DAYS in Abschnitten
 * zu 7 Tagen für die jüngsten 24 Monate (größte wählbare Frist), davor zu 30 Tagen (rückwärts ab dem jüngsten Ende gebildet; ein Rest am
 * Anfang, kürzer als sein Abschnitt, wird mit dem nächsten zusammengelegt, damit kein sehr kurzer Abschnitt eine scheinbare Lücke meldet)
 * je eine Abfrage „gibt es eine Zeile mit einem Wert in diesem Abschnitt?“. Leere Abschnitte = Lücke. Ergebnis ist die jüngste Lücke:
 * gapStart/gapEnd = die leeren Abschnitte (für den Hinweis), safeFrom = Ende des ersten belegten Abschnitts danach – die Lücke kann bis in
 * diesen Abschnitt hineinreichen, erst danach ist die Erfassung sicher lückenlos.
 * Grenze: erkannt wird nur ein Ausfall, der mindestens einen ganzen Abschnitt leer lässt – in den jüngsten 24 Monaten Ausfälle unter etwa
 * zwei Wochen nicht sicher, davor unter etwa zwei Monaten; die letzten zwei Tage werden nicht geprüft (in sehr kleinen Tenants kann
 * umgekehrt eine ruhige Woche als Lücke erscheinen; das macht Solutions mit Apps bzw. eingeschalteten Flows nur „Nutzung unklar“).
 * Unabhängig von der eingestellten Frist (kein Neuladen bei geänderter Frist). Eine nicht lesbare Abfrage → error (nicht prüfbar).
 */
async function coverage(service: DataverseService, entitySet: string, idField: string, field: string, since: string, now: Date = new Date())
  : Promise<{ gapStart: string; gapEnd: string; safeFrom: string; error: string }> {
  const none = { gapStart: '', gapEnd: '', safeFrom: '', error: '' };
  const from = Math.max(Date.parse(since), usageCutoff(MAX_INACTIVE_MONTHS, now).getTime());
  const to = now.getTime() - COVERAGE_END_DAYS * DAY_MS;
  // jüngste 24 Monate in 7-Tage-Abschnitten, davor 30 Tage
  const fineFrom = usageCutoff(COVERAGE_FINE_MONTHS, now).getTime();
  const sections: { a: number; b: number; len: number; empty?: boolean }[] = [];
  for (let b = to; b > from;) {
    const len = (b > fineFrom ? COVERAGE_DAYS_FINE : COVERAGE_DAYS) * DAY_MS;
    sections.unshift({ a: Math.max(from, b - len), b, len });
    b -= len;
  }
  if (sections.length > 1 && sections[0].b - sections[0].a < sections[0].len) {
    // Rest am Anfang kürzer als sein Abschnitt → mit dem nächsten Abschnitt zusammenlegen
    sections[1].a = sections[0].a;
    sections.shift();
  }
  let error = '';
  await pool(sections, COVERAGE_POOL, async s => {
    if (error) {
      return;
    }
    try {
      const filter = `${field} ge ${new Date(s.a).toISOString()} and ${field} lt ${new Date(s.b).toISOString()}`;
      const page = await service.raw<IPage>(`${entitySet}?$select=${idField}&$filter=${encodeURIComponent(filter)}&$top=1`, 1);
      s.empty = !(page.value || []).length;
    } catch (e) {
      error = errText(e);
    }
  });
  if (error) {
    return { gapStart: '', gapEnd: '', safeFrom: '', error };
  }
  let i = sections.length - 1;
  while (i >= 0 && !sections[i].empty) {
    i--;
  }
  if (i < 0) {
    return none;
  }
  const end = sections[i].b;
  // Erst nach dem belegten Abschnitt hinter der Lücke gilt die Erfassung als sicher (die Lücke kann hineinreichen); jüngster Abschnitt leer → bis „heute − 2 Tage“
  const safeFrom = i + 1 < sections.length ? sections[i + 1].b : end;
  while (i > 0 && sections[i - 1].empty) {
    i--;
  }
  return { gapStart: new Date(sections[i].a).toISOString(), gapEnd: new Date(end).toISOString(), safeFrom: new Date(safeFrom).toISOString(), error: '' };
}

const later = (a: string, b: string): boolean => !!a && (!b || Date.parse(a) > Date.parse(b));

/**
 * Nutzung einschätzen (aus dem CoE): zuletzt genutzt = jüngstes von Solution geändert/installiert, App geändert/gestartet, Flow geändert/gelaufen
 * („Flow Last Run On“). Kürzlich genutzt schlägt alles; sonst „unklar“, wenn der Inhalt nicht lesbar ist, ein eingeschalteter Flow nicht
 * belegbar ruht (Spalte fehlt, nicht aktuell bzw. nicht lange genug lückenlos befüllt, im Environment keine Läufe erfasst), App-Starts nicht
 * (aktuell bzw. nicht lange genug) erfasst werden, eine verwaltete Solution laut CoE weder Apps noch Flows enthält oder kein Datum vorliegt;
 * sonst „ungenutzt“. Model-driven Apps: Starts erfasst das CoE nicht – ihre Nutzung prüft die Live-Vorschau über ihre Tabellen (Hinweis).
 * runs fehlt = Flow-Läufe unbekannt (eingeschaltete Flows → „unklar“ wie vor 1.24.1).
 */
export function evaluateUsage(c: ISolCandidate, months: number, launchesTracked: boolean | undefined, now: Date = new Date(), launchesSince: string = '',
  runs?: IFlowRunsInfo): IUsageResult {
  const cut = usageCutoff(months, now).getTime();
  let last = '';
  let what = '';
  const consider = (d: string, w: string): void => {
    if (d && !isNaN(Date.parse(d)) && later(d, last)) {
      last = d;
      what = w;
    }
  };
  consider(c.modifiedOn, 'Solution geändert');
  consider(c.installedOn, 'Solution installiert');
  if (!c.modifiedOn && !c.installedOn) {
    consider(c.createdOn, 'Solution erstellt');
  }
  c.apps.forEach(a => {
    consider(a.modified, `App „${a.name}“ geändert`);
    consider(a.launched, `App „${a.name}“ gestartet`);
  });
  c.flows.forEach(f => {
    consider(f.modified, `Flow „${f.name}“ geändert`);
    consider(f.lastRun, `Flow „${f.name}“ gelaufen`);
  });
  const fmt = (iso: string): string => new Date(iso).toLocaleDateString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' });
  const day = last ? fmt(last) : '';
  const hints: string[] = c.apps.some(a => a.modelDriven) ? ['Nutzung der Model-driven App wird in der Live-Vorschau über ihre Tabellen geprüft.'] : [];
  const hintOf = (): string | undefined => (hints.length ? hints.join(' ') : undefined);
  if (last && Date.parse(last) >= cut) {
    return { usage: 'recent', text: `Zuletzt genutzt am ${day} (${what})`, lastUsed: last, lastWhat: what, hint: hintOf() };
  }
  const canvas = c.apps.some(a => !a.modelDriven);
  const sinceOk = !!launchesSince && !isNaN(Date.parse(launchesSince)) && Date.parse(launchesSince) <= cut;
  const on = c.flows.filter(f => flowStarted(f.state));
  // eingeschaltete Flows: Erfassung im Tenant und im Environment belegt? Dann noch je Flow ein Wert (leer = nicht belegt, nie „nicht gelaufen“)
  const empty = on.filter(f => !f.lastRun || isNaN(Date.parse(f.lastRun)));
  const flowIssue = on.length ? runsIssue(on[0].name, runs, c.envCoeId, cut, months, fmt, now.getTime()) || (empty.length ? {
    kind: 'runsEmpty' as UnclearKind,
    text: `Flow „${empty[0].name}“ ist eingeschaltet, „Flow Last Run On“ ist für ihn leer – nicht erfasst oder nie gelaufen, nicht belegbar.`
  } : undefined) : undefined;
  let unclear = '';
  let kind: UnclearKind | undefined;
  if (c.contentProblem) {
    unclear = c.contentProblem;
    kind = 'content';
  } else if (flowIssue) {
    unclear = flowIssue.text;
    kind = flowIssue.kind;
  } else if (canvas && launchesTracked !== true) {
    unclear = 'App-Starts werden im CoE nicht (aktuell) erfasst.';
    kind = 'launches';
  } else if (canvas && !sinceOk) {
    unclear = `App-Starts erst seit ${launchesSince && !isNaN(Date.parse(launchesSince)) ? fmt(launchesSince) : 'unbekannt'} lückenlos erfasst – kürzer als ${months} Monate.`;
    kind = 'coverage';
  } else if (c.managed && !c.apps.length && !c.flows.length) {
    unclear = 'Inhalt ohne Apps/Flows laut CoE – Nutzung nicht ableitbar.';
    kind = 'managed';
  } else if (!last) {
    unclear = 'Kein Änderungsdatum im CoE.';
    kind = 'nodate';
  }
  if (unclear) {
    return { usage: 'unclear', text: `Nutzung unklar: ${unclear}`, lastUsed: last, lastWhat: what, hint: hintOf(), unclearKind: kind };
  }
  if (on.length) {
    const names = on.slice(0, 3).map(f => `„${f.name}“`).join(', ') + (on.length > 3 ? ` und ${on.length - 3} weitere` : '');
    const ran = on.map(f => f.lastRun).sort().slice(-1)[0];
    hints.push(`Eingeschaltet: ${on.length === 1 ? 'Flow' : 'Flows'} ${names} – laut „Flow Last Run On“ seit ${fmt(new Date(cut).toISOString())} nicht gelaufen`
      + ` (zuletzt ${fmt(ran)}). Die Live-Vorschau liest „Flow Last Run On“ erneut und prüft den Ausführungsverlauf (Power Automate) und den Laufverlauf im Environment; `
      + `${c.managed ? 'die Deinstallation entfernt sie.' : 'beim Löschen werden sie zuerst ausgeschaltet.'}`);
  }
  return { usage: 'unused', text: `Seit > ${months} Monaten ungenutzt (zuletzt ${day}: ${what})`, lastUsed: last, lastWhat: what, hint: hintOf() };
}

/**
 * Warum ein eingeschalteter Flow ohne Lauf im Zeitraum trotzdem „Nutzung unklar“ ist – undefined = Erfassung belegt („Flow Last Run On“
 * vorhanden, im Tenant aktuell und seit Beginn des Zeitraums lückenlos befüllt, im Environment des Flows aktuell befüllt). Den Wert des Flows
 * selbst prüfen evaluateUsage bzw. die Live-Vorschau (solutionPurge) danach. Grenze: Ein früherer, inzwischen behobener Ausfall der Befüllung
 * nur in einem Environment ist nicht erkennbar (die Lückenprüfung läuft tenantweit) – die Live-Vorschau liest deshalb zusätzlich den
 * Laufverlauf im Environment.
 */
export function runsIssue(flowName: string, runs: IFlowRunsInfo | undefined, envCoeId: string, cut: number, months: number,
  fmt: (iso: string) => string = dayText, now: number = Date.now()): { kind: UnclearKind; text: string; reason: string } | undefined {
  const f = `Flow „${flowName}“ ist eingeschaltet`;
  // reason = Grund ohne den Flow (für die Live-Vorschau, die ihn je Flow voranstellt)
  const r = (kind: UnclearKind, reason: string): { kind: UnclearKind; text: string; reason: string } => ({ kind, text: `${f} – ${reason}`, reason });
  if (!runs || !runs.column) {
    return r('flowOn', 'Läufe erfasst das CoE nicht (Spalte „Flow Last Run On“ fehlt).');
  }
  if (!runs.checked) {
    return r('runsUnchecked', 'Flow-Läufe wurden beim Laden nicht geprüft (laut CoE war kein Flow eingeschaltet; CoE-Daten bis ~7 Tage alt).');
  }
  if (runs.tracked !== true) {
    return r('runs', '„Flow Last Run On“ wird im CoE nicht (aktuell) befüllt bzw. ist nicht prüfbar.');
  }
  if (!runs.since || isNaN(Date.parse(runs.since)) || Date.parse(runs.since) > cut) {
    return r('runsCoverage', `Flow-Läufe erst seit ${runs.since && !isNaN(Date.parse(runs.since)) ? fmt(runs.since) : 'unbekannt'} lückenlos erfasst – kürzer als ${months} Monate.`);
  }
  const env = (envCoeId || '').toLowerCase();
  if (runs.envFailed[env]) {
    return r('runsEnv', `jüngster „Flow Last Run On“ im Environment nicht lesbar: ${runs.envFailed[env]}`);
  }
  if (!hasKey(runs.envNewest, env)) {
    return r('runsUnchecked', 'Flow-Läufe dieses Environments wurden beim Laden nicht geprüft (bitte neu laden).');
  }
  const newest = runs.envNewest[env];
  if (!newest || isNaN(Date.parse(newest)) || now - Date.parse(newest) > RUN_STALE_DAYS * DAY_MS) {
    return r('runsEnv', `im Environment ist ${newest && !isNaN(Date.parse(newest)) ? `der jüngste „Flow Last Run On“ vom ${fmt(newest)} (älter als ${RUN_STALE_DAYS} Tage)`
      : 'kein „Flow Last Run On“ erfasst'} – wird die Spalte dort (noch) befüllt?`);
  }
  if (Date.parse(newest) > now + DAY_MS) {
    // Abfragen filtern solche Werte aus; ein Wert aus älteren Daten (ohne Filter) zählt nicht als Beleg für aktuelle Befüllung
    return r('runsEnv', `der jüngste „Flow Last Run On“ im Environment (${fmt(newest)}) liegt in der Zukunft – Befüllung fehlerhaft?`);
  }
  return undefined;
}

/** Anzeige des Erstellers: Name/UPN bzw. „ehemals …“ / „unbekannt“ */
export function creatorLabel(c: ISolCandidate): string {
  if (c.creator) {
    return c.creator.name || c.creator.upn || 'unbekannt';
  }
  return c.creatorFormer ? `ehemals ${c.creatorFormer}` : 'unbekannt';
}
