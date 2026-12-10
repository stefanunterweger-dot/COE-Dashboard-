import { DataverseError, DataverseService } from '../services/DataverseService';
import { StorageType } from './storage';

/**
 * „Was verbraucht den Speicher?“ – Analyse eines Environments live in seinem Dataverse (auf Abruf, je Environment).
 * Microsoft bietet keine öffentliche Schnittstelle für die Größe je Tabelle in MB (das Admin Center zeigt sie nur in seiner
 * Oberfläche). Das Cockpit ermittelt deshalb, was sich zuverlässig messen lässt:
 *  - Datensätze je Tabelle (RetrieveTotalRecordCount, Momentaufnahme von Microsoft, bis zu 24 h alt)
 *  - Dateigrößen (Notizen-Anhänge, E-Mail-Anhänge, Datei-/Bildspalten) als Summe der gespeicherten Bytes
 *  - Log: Überwachung (Audit) und Plug-in-Ablaufverfolgung
 * Die Zeilenzahl ist ein Näherungswert für den Datenbank-Anteil (breite Tabellen brauchen je Zeile mehr Platz).
 * Lesen braucht in diesem Environment Leserechte auf alle Tabellen – praktisch die Rolle „Systemadministrator“.
 */

export interface ITableUsage {
  logical: string;
  name: string;
  /** Datensätze laut Microsoft (Momentaufnahme) */
  count: number;
  /** In welcher Kapazität die Tabelle zählt */
  kind: StorageType;
  /** Hinweis zum Aufräumen (bekannte Systemtabellen) */
  hint?: string;
  custom: boolean;
}

export interface IFileUsage {
  /** Anzeigename, z. B. „Notizen-Anhänge“ */
  label: string;
  logical: string;
  count?: number;
  /** Summe der Dateigrößen in Bytes; undefined = nicht ermittelbar */
  bytes?: number;
  /** Warum keine Summe (z. B. mehr als 50.000 Einträge) */
  note?: string;
}

export interface IBigFile { name: string; bytes: number; table: string; created?: string }

export interface IAuditTable { objectTypeCode: string; count: number }

export interface IStorageAnalysis {
  tables: ITableUsage[];
  /** Summe aller gezählten Datensätze */
  totalRows: number;
  /** Tabellen, deren Anzahl nicht ermittelbar war */
  unknown: string[];
  /** Tabellen ohne Leserecht für dich (auch Systemadministratoren fehlt auf manche Systemtabellen das Recht) */
  denied: string[];
  files: IFileUsage[];
  bigFiles: IBigFile[];
  /** Überwachung (Audit) – Anzahl gesamt (undefined = nicht ermittelbar), atLeast = Zählgrenze erreicht */
  audit?: { count: number; atLeast: boolean };
  /** Audit je Tabelle (nur bis 50.000 Einträge möglich) */
  auditByTable: IAuditTable[];
  auditNote?: string;
  problems: string[];
  checkedAt: Date;
}

/** Kein Zugriff auf das Environment (Rolle fehlt, kein Benutzer) – die Ansicht bietet „Mich als Systemadministrator hinzufügen“ an */
export class StorageAccessError extends Error {
  constructor(message: string, public detail?: string) {
    super(message);
    Object.setPrototypeOf(this, StorageAccessError.prototype);
  }
}

/** Tabellen in der Log-Kapazität */
const LOG_TABLES: { [logical: string]: string } = {
  audit: 'Überwachungsprotokoll: alte Einträge im Admin Center löschen (Einstellungen → Überwachung → Protokolle löschen) bzw. Aufbewahrung verkürzen.',
  plugintracelog: 'Plug-in-Ablaufverfolgung: Protokollierung auf „Aus“ bzw. „Ausnahme“ stellen, alte Einträge per Massenlöschung entfernen.'
};

/** Anzeigenamen der Log-Tabellen, falls die Metadaten sie nicht liefern */
const LOG_NAMES: { [logical: string]: string } = { audit: 'Überwachung', plugintracelog: 'Plug-in-Ablaufverfolgung' };

/** Bekannte Systemtabellen, die oft unbemerkt wachsen – mit Aufräum-Hinweis */
const HINTS: { [logical: string]: string } = {
  asyncoperation: 'Systemaufträge: abgeschlossene und abgebrochene per Massenlöschung entfernen (Einstellungen → Datenverwaltung → Massenlöschung).',
  workflowlog: 'Prozessprotokolle: per Massenlöschung entfernen, für Hintergrund-Workflows „Protokolle erfolgreicher Ausführungen automatisch löschen“ einschalten.',
  bulkdeletefailure: 'Fehler früherer Massenlöschungen – kann gelöscht werden.',
  duplicaterecord: 'Ergebnisse der Duplikaterkennung – alte Aufträge löschen.',
  importlog: 'Importprotokolle – alte Importe unter Datenverwaltung → Importe löschen.',
  importdata: 'Importdaten – alte Importe unter Datenverwaltung → Importe löschen.',
  importfile: 'Importdateien – alte Importe löschen.',
  principalobjectaccess: 'Freigaben einzelner Datensätze (POA) – wächst durch Teilen; bereinigt sich teils selbst.',
  activitypointer: 'Aktivitäten (E-Mails, Termine, Aufgaben …) – Summe aller Aktivitätstypen.',
  email: 'E-Mails – mit Server-Synchronisierung wächst die Tabelle schnell; Anhänge zählen zur Datei-Kapazität.',
  annotation: 'Notizen – Anhänge zählen zur Datei-Kapazität (siehe „Dateien“).',
  activitymimeattachment: 'E-Mail-Anhänge – zählen zur Datei-Kapazität (siehe „Dateien“).',
  flowsession: 'Ausführungen von Desktop-Flows – Aufbewahrung im Admin Center begrenzen.',
  flowlog: 'Protokolle von Desktop-Flows – Aufbewahrung begrenzen.',
  flowrun: 'Ausführungsverlauf der Cloud-Flows (Dataverse) – Aufbewahrung im Admin Center begrenzen (Standard 28 Tage).',
  subscriptiontrackingdeletedobject: 'Nachverfolgung gelöschter Datensätze für Outlook/Offline-Synchronisierung – leert sich selbst.',
  msdyn_aievent: 'AI-Builder-Ereignisse – wachsen mit jeder Vorhersage.',
  webresource: 'Webressourcen (Solutions).'
};

/** Datei-Kapazität: Anhänge und Datei-/Bildspalten */
const FILE_SOURCES: { label: string; logical: string; set: string; sizeField: string; filter?: string; nameField: string }[] = [
  { label: 'Notizen-Anhänge', logical: 'annotation', set: 'annotations', sizeField: 'filesize', filter: 'isdocument eq true', nameField: 'filename' },
  { label: 'E-Mail-Anhänge', logical: 'activitymimeattachment', set: 'activitymimeattachments', sizeField: 'filesize', nameField: 'filename' },
  { label: 'Datei- und Bildspalten', logical: 'fileattachment', set: 'fileattachments', sizeField: 'filesizeinbytes', nameField: 'filename' }
];

/** Summe aller Aktivitätstypen – nicht in „Datensätze gesamt“ */
export const ACTIVITY_SUM = 'activitypointer';

const LOGICAL_RE = /^[a-z][a-z0-9_]{0,63}$/i;
/** Namen je Abfrage (URL-Länge) */
export const COUNT_BATCH = 40;
/** Gleichzeitige Abfragen in einem Environment */
const PARALLEL = 4;

interface IEntityDef { LogicalName?: string; EntitySetName?: string; DisplayName?: { UserLocalizedLabel?: { Label?: string } }; IsCustomEntity?: boolean; TableType?: string; IsPrivate?: boolean }
interface ICountResult { EntityRecordCountCollection?: { Keys?: string[]; Values?: number[] } }

function errText(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}

/** 401/403 oder „not a member of the organization“ → kein Zugriff (Rolle fehlt) */
export function isAccessError(e: unknown): boolean {
  const status = e instanceof DataverseError ? e.status : 0;
  return status === 401 || status === 403 || /not a member of the organization|missing prv\w+ privilege|principal user .* is missing/i.test(errText(e));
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

async function countBatch(svc: DataverseService, names: string[]): Promise<{ [logical: string]: number }> {
  const list = names.map(n => `'${n}'`).join(',');
  const res = await svc.raw<ICountResult>(`RetrieveTotalRecordCount(EntityNames=@p1)?@p1=${encodeURIComponent(`[${list}]`)}`);
  const keys = ((res.EntityRecordCountCollection && res.EntityRecordCountCollection.Keys) || []).map(k => String(k).toLowerCase());
  const values = (res.EntityRecordCountCollection && res.EntityRecordCountCollection.Values) || [];
  const out: { [logical: string]: number } = {};
  keys.forEach((k, i) => {
    const n = Number(values[i]);
    if (isFinite(n) && n >= 0) {
      out[k] = n;
    }
  });
  return out;
}

/** Rolle „Systemadministrator“ (Vorlagen-ID, in jedem Environment gleich) */
const SYSADMIN_TEMPLATE = '627090ff-40a3-4053-8790-584edc5be201';

interface IRoleRow { _roletemplateid_value?: string }

/** Ergebnis der Rollenprüfung: ja / nein / Rollen nicht lesbar (fehlendes Recht) / Abfrage gescheitert (Drosselung, Zeitüberschreitung …) */
export type AdminCheck = 'yes' | 'no' | 'denied' | 'error';

/** Hat die angemeldete Person im Environment die Rolle „Systemadministrator“ (direkt oder über ein Team)? */
export async function isSystemAdministrator(svc: DataverseService): Promise<AdminCheck> {
  try {
    const me = await svc.raw<{ UserId?: string }>('WhoAmI');
    const id = String(me.UserId || '');
    if (!/^[0-9a-f-]{36}$/i.test(id)) {
      return 'error';
    }
    const hasSa = (rows: IRoleRow[] | undefined): boolean => (rows || []).some(r => String(r._roletemplateid_value || '').toLowerCase() === SYSADMIN_TEMPLATE);
    const direct = await svc.raw<{ value?: IRoleRow[] }>(`systemusers(${id})/systemuserroles_association?$select=_roletemplateid_value`);
    if (hasSa(direct.value)) {
      return 'yes';
    }
    const teams = await svc.raw<{ value?: { teamroles_association?: IRoleRow[] }[] }>(
      `teams?$select=teamid&$filter=${encodeURIComponent(`teammembership_association/any(u:u/systemuserid eq ${id})`)}`
      + '&$expand=teamroles_association($select=_roletemplateid_value)');
    return (teams.value || []).some(t => hasSa(t.teamroles_association)) ? 'yes' : 'no';
  } catch (e) {
    return isAccessError(e) ? 'denied' : 'error';
  }
}

/** Ergebnis der Zählung */
interface ICountAllResult { counts: { [logical: string]: number }; admin?: AdminCheck }

/**
 * Datensätze je Tabelle, in zwei Durchgängen:
 * 1) Gruppen zu 40 zählen. Lehnt Dataverse eine Gruppe ab, weil eine Tabelle nicht zählbar ist (400/404), wird sie halbiert, bis
 *    die fehlerhafte Tabelle allein steht. Gruppen mit fehlendem Leserecht (401/403) werden zunächst nur gemerkt.
 * 2) Gab es solche Gruppen: Ist die Person Systemadministrator (auch diesen fehlt auf einzelne Systemtabellen das Leserecht),
 *    werden die Gruppen halbiert, bis die gesperrte Tabelle allein steht – die übrigen werden gezählt. Fehlt die Rolle, gilt
 *    „kein Zugriff“ (mit „Mich als Systemadministrator hinzufügen“). Sind die eigenen Rollen nicht lesbar (fehlendes Recht – ein
 *    Systemadministrator darf sie lesen), gilt „kein Zugriff“, wenn mehr als die Hälfte der Gruppen gesperrt ist oder nichts zählbar
 *    war; sonst wird halbiert. Scheitert die Rollenabfrage aus anderem Grund (Drosselung …), wird ebenfalls halbiert.
 */
async function countAll(svc: DataverseService, names: string[], unknown: string[], denied: string[],
  onProgress?: (done: number, total: number) => void): Promise<ICountAllResult> {
  const out: { [logical: string]: number } = {};
  // Probe: Wer nicht einmal die Benutzertabelle zählen darf, hat im Environment keine Rolle – dann sofort „kein Zugriff“.
  // Andere Fehler hier ignorieren – die Gruppen unten zählen sie mit.
  try {
    await countBatch(svc, ['systemuser']);
  } catch (e) {
    if (isAccessError(e)) {
      throw e;
    }
  }
  const batches: string[][] = [];
  for (let i = 0; i < names.length; i += COUNT_BATCH) {
    batches.push(names.slice(i, i + COUNT_BATCH));
  }
  const deniedBatches: string[][] = [];
  let firstDenied: unknown;
  let done = 0;
  /** Aufteilungen wegen fehlender Leserechte (Durchgang 2) – begrenzt */
  let deniedSplits = 0;
  const MAX_DENIED_SPLITS = 120;
  const run = async (batch: string[], splitDenied: boolean): Promise<void> => {
    try {
      const r = await countBatch(svc, batch);
      Object.keys(r).forEach(k => { out[k] = r[k]; });
    } catch (e) {
      if (isAccessError(e)) {
        if (firstDenied === undefined) {
          firstDenied = e;
        }
        if (!splitDenied) {
          deniedBatches.push(batch);
          return;
        }
        if (batch.length === 1) {
          denied.push(batch[0]);
          return;
        }
        if (deniedSplits >= MAX_DENIED_SPLITS) {
          // nicht weiter geprüft – nicht als „gesperrt“ behaupten
          batch.forEach(n => unknown.push(n));
          return;
        }
        deniedSplits++;
        const h = Math.ceil(batch.length / 2);
        await run(batch.slice(0, h), true);
        await run(batch.slice(h), true);
        return;
      }
      // Nur eine abgelehnte Anfrage (400/404: eine Tabelle ohne Zählung) lohnt das Aufteilen – bei Server- oder Netzfehlern
      // (bereits wiederholt) wären es bei Hunderten Tabellen Tausende weitere Abfragen
      const status = e instanceof DataverseError ? e.status : 0;
      if (batch.length === 1 || (status !== 400 && status !== 404)) {
        batch.forEach(n => unknown.push(n));
        return;
      }
      const half = Math.ceil(batch.length / 2);
      await run(batch.slice(0, half), splitDenied);
      await run(batch.slice(half), splitDenied);
    }
  };
  const report = (): void => {
    if (onProgress) {
      onProgress(Math.min(done, names.length), names.length);
    }
  };
  await pool(batches, PARALLEL, async b => {
    const before = deniedBatches.length;
    await run(b, false);
    // gesperrte Gruppen erst im zweiten Durchgang als erledigt zählen
    if (deniedBatches.length === before) {
      done += b.length;
      report();
    }
  });
  if (!deniedBatches.length) {
    return { counts: out };
  }
  const admin = await isSystemAdministrator(svc);
  if (admin === 'no' || (admin === 'denied' && (Object.keys(out).length === 0 || deniedBatches.length > batches.length / 2))) {
    throw firstDenied;
  }
  await pool(deniedBatches, PARALLEL, async b => {
    await run(b, true);
    done += b.length;
    report();
  });
  // Auch nach dem Aufteilen nichts zählbar und die Rolle nicht bestätigt → kein Zugriff
  if (Object.keys(out).length === 0 && admin !== 'yes') {
    throw firstDenied;
  }
  return { counts: out, admin };
}

/** Summe der Dateigrößen per Aggregat (Dataverse rechnet nur bis 50.000 Einträge) */
async function fileUsage(svc: DataverseService, src: typeof FILE_SOURCES[0], count: number | undefined): Promise<IFileUsage> {
  const usage: IFileUsage = { label: src.label, logical: src.logical, count };
  // 0 Datensätze in der Tabelle heißt auch 0 Dateien
  if (count === 0) {
    usage.bytes = 0;
    return usage;
  }
  try {
    const apply = `${src.filter ? `filter(${src.filter})/` : ''}aggregate(${src.sizeField} with sum as total,$count as n)`;
    const res = await svc.raw<{ value?: { total?: number; n?: number }[] }>(`${src.set}?$apply=${encodeURIComponent(apply)}`);
    const row = (res.value || [])[0] || {};
    usage.bytes = Number(row.total) || 0;
    if (typeof row.n === 'number') {
      usage.count = row.n;
    }
  } catch (e) {
    if (src.filter) {
      // die Zählung umfasst die ganze Tabelle (bei Notizen auch reine Textnotizen) – keine Anzahl der Dateien
      usage.count = undefined;
    }
    if (isAccessError(e)) {
      usage.note = 'Keine Leseberechtigung.';
    } else if (/AggregateQueryRecordLimit|50000|50,000|aggregate/i.test(errText(e))) {
      usage.note = 'Mehr als 50.000 Einträge – Dataverse summiert so viele nicht; Größe nur im Admin Center.';
    } else {
      usage.note = `Nicht ermittelbar (${errText(e)}).`;
    }
  }
  return usage;
}

/** Größte Dateien (Notizen-Anhänge) */
async function bigFiles(svc: DataverseService): Promise<IBigFile[]> {
  const res = await svc.raw<{ value?: { filename?: string; filesize?: number; objecttypecode?: string; createdon?: string }[] }>(
    `annotations?$select=filename,filesize,objecttypecode,createdon&$filter=${encodeURIComponent('isdocument eq true and filesize ne null')}&$orderby=filesize desc&$top=10`);
  return (res.value || []).filter(x => Number(x.filesize) > 0).map(x => ({ name: x.filename || '(ohne Namen)', bytes: Number(x.filesize), table: String(x.objecttypecode || ''), created: x.createdon }));
}

/** Audit: Anzahl gesamt (mit Zählgrenze) und – wenn wenige – je Tabelle */
async function auditUsage(svc: DataverseService, counted: number | undefined, out: IStorageAnalysis): Promise<void> {
  if (counted !== undefined) {
    out.audit = { count: counted, atLeast: false };
  } else {
    try {
      const res = await svc.raw<{ '@odata.count'?: number; '@Microsoft.Dynamics.CRM.totalrecordcountlimitexceeded'?: boolean }>('audits?$select=auditid&$count=true&$top=1');
      const n = Number(res['@odata.count']);
      if (isFinite(n)) {
        // $count zählt höchstens 5.000 – bei 5.000 und mehr ist es eine Untergrenze
        out.audit = { count: n, atLeast: !!res['@Microsoft.Dynamics.CRM.totalrecordcountlimitexceeded'] || n >= 5000 };
      }
    } catch (e) {
      out.auditNote = isAccessError(e) ? 'Überwachungsprotokoll nicht lesbar (Rolle fehlt).' : `Überwachungsprotokoll nicht lesbar (${errText(e)}).`;
      return;
    }
  }
  if (out.audit && out.audit.count === 0) {
    return;
  }
  try {
    const res = await svc.raw<{ value?: { objecttypecode?: string; n?: number }[] }>(`audits?$apply=${encodeURIComponent('groupby((objecttypecode),aggregate($count as n))')}`);
    out.auditByTable = (res.value || []).map(x => ({ objectTypeCode: String(x.objecttypecode || ''), count: Number(x.n) || 0 }))
      .filter(x => x.count > 0).sort((a, b) => b.count - a.count).slice(0, 15);
  } catch (e) {
    out.auditNote = /AggregateQueryRecordLimit|50000|50,000|aggregate/i.test(errText(e))
      ? 'Mehr als 50.000 Überwachungseinträge – eine Aufteilung je Tabelle rechnet Dataverse nicht; im Admin Center unter Überwachung einsehen bzw. löschen.'
      : `Aufteilung je Tabelle nicht ermittelbar (${errText(e)}).`;
  }
}

/** Analyse eines Environments. Wirft StorageAccessError, wenn die angemeldete Person dort nicht lesen darf. */
export async function analyzeEnvironmentStorage(svc: DataverseService, onProgress?: (done: number, total: number) => void): Promise<IStorageAnalysis> {
  const out: IStorageAnalysis = { tables: [], totalRows: 0, unknown: [], denied: [], files: [], bigFiles: [], auditByTable: [], problems: [], checkedAt: new Date() };
  let defs: IEntityDef[];
  const readDefs = (fields: string): Promise<IEntityDef[]> => svc.raw<{ value?: IEntityDef[] }>(
    `EntityDefinitions?$select=${fields}&$filter=${encodeURIComponent('IsPrivate eq false')}`).then(r => r.value || []);
  try {
    try {
      defs = await readDefs('LogicalName,EntitySetName,DisplayName,IsCustomEntity,TableType,IsPrivate');
    } catch (e) {
      // ältere Versionen kennen „TableType“ nicht – dann ohne (virtuelle Tabellen scheitern dann beim Zählen einzeln)
      if (!(e instanceof DataverseError && e.status === 400)) {
        throw e;
      }
      defs = await readDefs('LogicalName,EntitySetName,DisplayName,IsCustomEntity,IsPrivate');
    }
  } catch (e) {
    if (isAccessError(e)) {
      throw new StorageAccessError('Kein Zugriff auf dieses Environment. Für die Analyse brauchst du dort Leserechte auf alle Tabellen – praktisch die Rolle „Systemadministrator“.', errText(e));
    }
    throw e;
  }
  // Virtuelle Tabellen liegen nicht in Dataverse (elastische schon – sie zählen zur Datenbank-Kapazität)
  const tables = defs.filter(d => !!d.LogicalName && LOGICAL_RE.test(String(d.LogicalName)) && !/^virtual$/i.test(String(d.TableType || '')));
  const byLogical: { [l: string]: IEntityDef } = {};
  tables.forEach(d => { byLogical[String(d.LogicalName).toLowerCase()] = d; });
  const names = Object.keys(byLogical).concat(Object.keys(LOG_TABLES).filter(l => !byLogical[l])).sort();

  let counts: { [logical: string]: number };
  let admin: AdminCheck | undefined;
  try {
    const res = await countAll(svc, names, out.unknown, out.denied, onProgress);
    counts = res.counts;
    admin = res.admin;
  } catch (e) {
    if (isAccessError(e)) {
      throw new StorageAccessError('Kein Zugriff auf die Tabellen dieses Environments. Für die Analyse brauchst du dort die Rolle „Systemadministrator“.', errText(e));
    }
    throw e;
  }

  Object.keys(counts).forEach(l => {
    const n = counts[l];
    if (!(n > 0)) {
      return;
    }
    const d = byLogical[l];
    const label = d && d.DisplayName && d.DisplayName.UserLocalizedLabel && d.DisplayName.UserLocalizedLabel.Label;
    out.tables.push({
      logical: l,
      name: label || LOG_NAMES[l] || l,
      count: n,
      kind: LOG_TABLES[l] ? 'Log' : 'Database',
      hint: LOG_TABLES[l] || HINTS[l],
      custom: !!(d && d.IsCustomEntity)
    });
    // activitypointer ist die Summe aller Aktivitäten (E-Mail, Aufgabe …), die einzeln gezählt werden – nicht doppelt summieren
    if (!LOG_TABLES[l] && l !== ACTIVITY_SUM) {
      out.totalRows += n;
    }
  });
  out.tables.sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));

  await Promise.all([
    Promise.all(FILE_SOURCES.map(src => fileUsage(svc, src, counts[src.logical]))).then(f => { out.files = f; }),
    bigFiles(svc).then(b => { out.bigFiles = b; }, e => { out.problems.push(`Größte Dateien nicht ermittelbar (${errText(e)}).`); }),
    auditUsage(svc, counts.audit, out)
  ]);
  // Audit wird notfalls direkt gezählt – dann kein Problem
  const missing = out.unknown.filter(l => !(l === 'audit' && out.audit));
  if (out.denied.length) {
    const d = out.denied.slice().sort();
    out.problems.push(`${d.length} ${d.length === 1 ? 'Tabelle darfst' : 'Tabellen darfst'} du nicht lesen`
      + (admin === 'yes' ? ' – auch Systemadministratoren fehlt auf manche Systemtabellen das Leserecht' : ' (fehlendes Leserecht)')
      + `; sie fehlen in der Summe (${d.slice(0, 5).join(', ')}${d.length > 5 ? ' …' : ''}).`);
  }
  if (missing.length) {
    out.problems.push(`${missing.length} ${missing.length === 1 ? 'Tabelle ließ' : 'Tabellen ließen'} sich nicht zählen (${missing.slice(0, 5).join(', ')}${missing.length > 5 ? ' …' : ''}).`);
  }
  return out;
}

/** Bytes lesbar (KB/MB/GB) */
export function formatBytes(bytes: number | undefined): string {
  if (bytes === undefined) {
    return '–';
  }
  const units = ['Bytes', 'KB', 'MB', 'GB', 'TB'];
  let v = bytes;
  let i = 0;
  while (v >= 1024 && i < units.length - 1) {
    v /= 1024;
    i++;
  }
  return `${new Intl.NumberFormat('de-AT', { maximumFractionDigits: i === 0 ? 0 : 1 }).format(v)} ${units[i]}`;
}
