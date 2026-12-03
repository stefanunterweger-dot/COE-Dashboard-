import { DataverseService } from '../services/DataverseService';
import { IRecord } from './ITableConfig';
import { envSolutionId } from './actions';
import { SYSTEM_SOLUTIONS } from './orphans';
import { ICoeEnv, loadCoeEnvs, normEnv } from './pipelineHosts';

/**
 * „Solutions ohne gültigen Besitzer“: Kandidaten aus dem CoE-Inventar – Solutions (verwaltet und nicht verwaltet), deren Ersteller
 * unbekannt, gelöscht oder deaktiviert ist bzw. deren eingetragener Besitzer ungültig ist, und wie lange sie laut CoE nicht genutzt wurden.
 * Je Grund eine eigene OData-Abfrage (eq-Bedingungen auf dem Navigationspfad zum Maker – nie „ne“ auf Navigationspfaden),
 * zusammengeführt je Solution. Ein gültiger eingetragener Besitzer schlägt einen ungültigen Ersteller.
 * Die Nutzung ist eine Einschätzung aus dem CoE (bis zu ~7 Tage alt) – vor dem Löschen prüft solutionPurge.ts alles live.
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
  nocreator: 'Kein Besitzer (Ersteller unbekannt)',
  creatordeleted: 'Maker gelöscht / nicht mehr in Entra',
  creatordisabled: 'Maker deaktiviert',
  ownerinvalid: 'Eingetragener Besitzer ungültig'
};
export const REASON_SHORT: { [r in SolReason]: string } = {
  nocreator: 'Ersteller unbekannt',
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
export interface ISolFlow { id: string; name: string; modified: string; state: string }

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
  record: IRecord;
}

export interface IUsageResult {
  usage: SolUsage;
  text: string;
  /** jüngste bekannte Nutzung (ISO) */
  lastUsed: string;
  /** was zuletzt geschah, z. B. App „X“ gestartet */
  lastWhat: string;
}

export interface ISolCleanupData {
  items: ISolCandidate[];
  /** ausgeblendete System-/Microsoft-/CoE-Solutions */
  hidden: number;
  hiddenNames: string[];
  /** wegen gültigem eingetragenem Besitzer nicht aufgenommen */
  ownerOverrides: number;
  warnings: string[];
  truncated: boolean;
  /** werden App-Starts im CoE erfasst? undefined = nicht prüfbar */
  launchesTracked: boolean | undefined;
  /** gibt es die Spalte „Solution Owner“ (CoE ab 4.4.8)? */
  ownerColumn: boolean;
  loadedAt: Date;
}

const str = (v: unknown): string => (v === null || v === undefined ? '' : String(v));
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
  const [solAttrs, makerAttrs] = await Promise.all([service.getAttributes('admin_solution'), service.getAttributes('admin_maker')]);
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
  const base = 'statecode eq 0 and admin_solutiondeleted ne true';
  const path = (filter: string): string => `admin_solutions?$select=${select.join(',')}&$filter=${encodeURIComponent(`${base} and ${filter}`)}&$expand=${expand}`;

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
  try {
    envs = await loadCoeEnvs(service);
  } catch (e) {
    warnings.push(`Environments konnten nicht gelesen werden – Löschen ist erst nach dem Neuladen möglich: ${errText(e)}`);
  }
  const envBy: { [id: string]: ICoeEnv } = {};
  envs.forEach(e => { envBy[normEnv(e.coeId)] = e; });

  let hidden = 0;
  const hiddenNames: string[] = [];
  let ownerOverrides = 0;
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
    const envUrl = env ? str(env.url).replace(/\/+$/, '') : '';
    const solId = envSolutionId(row);
    const warn: string[] = [];
    if (creator && creator.servicePrincipal) {
      warn.push('Ersteller ist ein Dienstprinzipal – das CoE stuft diese oft fälschlich als gelöscht bzw. deaktiviert ein (bekannter Fehler im CoE Starter Kit).');
    }
    if (!str(row._admin_solutioncreator_value)) {
      const former = str(row.admin_solutioncreatordisplayname);
      warn.push(former ? `Ersteller im CoE unbekannt (ehemals ${former}) – das CoE trägt fehlende Ersteller nicht nach.` : 'Ersteller im CoE unbekannt – das CoE trägt fehlende Ersteller nicht nach.');
    }
    let blocked = '';
    if (!env) {
      blocked = 'Environment im CoE nicht gefunden (gelöscht?) – nicht bearbeitbar.';
    } else if (!envUrl) {
      blocked = 'Für das Environment ist im CoE keine Dataverse-URL erfasst – nicht bearbeitbar.';
    } else if (!solId || !GUID_RE.test(solId)) {
      blocked = 'Die ID der Solution im Environment ist im CoE nicht erfasst – nicht bearbeitbar.';
    }
    items.push({
      coeId: id, envSolutionId: solId, uniqueName, displayName, publisher, managed: row.admin_solutionismanaged === true,
      envCoeId, envName: (env && env.displayName) || str(row['_admin_solutionenvironment_value@OData.Community.Display.V1.FormattedValue']) || '(unbekannt)',
      envId: env ? env.name : '', envUrl, reasons, creator, creatorFormer: str(row.admin_solutioncreatordisplayname), owner: ownerSet ? owner : undefined,
      warnings: warn, modifiedOn: str(row.admin_solutionmodifiedon), installedOn: str(row.admin_solutioninstalledon), createdOn: str(row.admin_solutioncreatedon),
      apps: [], flows: [], contentProblem: '', blocked, record: { ...row, __envurl: envUrl }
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
      + 'admin_PPSolution_Flow($select=admin_flowid,admin_displayname,admin_flowmodifiedon,admin_flowstate)';
    try {
      const res = await service.raw<IPage>(url, 100);
      const rows: { [id: string]: IRecord } = {};
      (res.value || []).forEach(r => { rows[str(r.admin_solutionid).toLowerCase()] = r; });
      chunk.forEach(c => {
        const r = rows[c.coeId];
        if (!r) {
          c.contentProblem = 'Inhalt laut CoE nicht lesbar.';
          return;
        }
        if (r['admin_PPSolution_Apps@odata.nextLink'] || r['admin_PPSolution_Flow@odata.nextLink']) {
          c.contentProblem = 'Sehr viele Apps/Flows – Inhalt laut CoE nicht vollständig gelesen.';
        }
        c.apps = ((r.admin_PPSolution_Apps || []) as IRecord[]).map(a => ({
          id: str(a.admin_appid).toLowerCase(), name: str(a.admin_displayname), modified: str(a.admin_appmodifiedon),
          launched: str(a.admin_applastlaunchedon), modelDriven: str(a.admin_powerappstype) === '597910001'
        }));
        c.flows = ((r.admin_PPSolution_Flow || []) as IRecord[]).map(f => ({
          id: str(f.admin_flowid).toLowerCase(), name: str(f.admin_displayname), modified: str(f.admin_flowmodifiedon), state: str(f.admin_flowstate)
        }));
      });
    } catch (e) {
      chunk.forEach(c => { c.contentProblem = `Inhalt laut CoE nicht lesbar: ${errText(e)}`; });
    }
    doneChunks++;
    if (onProgress) {
      onProgress(`Inhalt laut CoE … ${doneChunks} von ${chunks.length}`);
    }
  });

  // Werden App-Starts im CoE überhaupt erfasst? (sonst hieße „kein Start“ nichts)
  let launchesTracked: boolean | undefined;
  try {
    const probe = await service.raw<IPage>(`admin_apps?$select=admin_appid&$filter=${encodeURIComponent('admin_applastlaunchedon ne null')}&$top=1`, 1);
    launchesTracked = (probe.value || []).length > 0;
  } catch (e) {
    launchesTracked = undefined;
    warnings.push(`Ob das CoE App-Starts erfasst, ist nicht prüfbar – Solutions mit Apps gelten als „Nutzung unklar“: ${errText(e)}`);
  }
  if (launchesTracked === false) {
    warnings.push('Das CoE erfasst keine App-Starts (Audit-Log-Synchronisierung aus?) – Solutions mit Apps gelten als „Nutzung unklar“.');
  }
  return { items, hidden, hiddenNames, ownerOverrides, warnings, truncated, launchesTracked, ownerColumn, loadedAt: new Date() };
}

const later = (a: string, b: string): boolean => !!a && (!b || Date.parse(a) > Date.parse(b));

/**
 * Nutzung einschätzen (aus dem CoE): zuletzt genutzt = jüngstes von Solution geändert/installiert, App geändert/gestartet, Flow geändert.
 * Kürzlich genutzt schlägt alles; sonst „unklar“, wenn ein Flow eingeschaltet ist, App-Starts nicht erfasst werden, der Inhalt nicht
 * lesbar ist oder kein Datum vorliegt; sonst „ungenutzt“.
 */
export function evaluateUsage(c: ISolCandidate, months: number, launchesTracked: boolean | undefined, now: Date = new Date()): IUsageResult {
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
  c.flows.forEach(f => consider(f.modified, `Flow „${f.name}“ geändert`));
  const day = last ? new Date(last).toLocaleDateString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' }) : '';
  if (last && Date.parse(last) >= cut) {
    return { usage: 'recent', text: `Zuletzt genutzt am ${day} (${what})`, lastUsed: last, lastWhat: what };
  }
  const on = c.flows.filter(f => /^started$/i.test(f.state))[0];
  let unclear = '';
  if (c.contentProblem) {
    unclear = c.contentProblem;
  } else if (on) {
    unclear = `Flow „${on.name}“ ist eingeschaltet – Läufe erfasst das CoE nicht.`;
  } else if (c.apps.some(a => !a.modelDriven) && launchesTracked !== true) {
    unclear = 'App-Starts werden im CoE nicht erfasst.';
  } else if (!last) {
    unclear = 'Kein Änderungsdatum im CoE.';
  }
  if (unclear) {
    return { usage: 'unclear', text: `Nutzung unklar: ${unclear}`, lastUsed: last, lastWhat: what };
  }
  return { usage: 'unused', text: `Seit > ${months} Monaten ungenutzt (zuletzt ${day}: ${what})`, lastUsed: last, lastWhat: what };
}

/** Anzeige des Erstellers: Name/UPN bzw. „ehemals …“ / „unbekannt“ */
export function creatorLabel(c: ISolCandidate): string {
  if (c.creator) {
    return c.creator.name || c.creator.upn || 'unbekannt';
  }
  return c.creatorFormer ? `ehemals ${c.creatorFormer}` : 'unbekannt';
}
