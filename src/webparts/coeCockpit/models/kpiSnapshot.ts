import { DataverseService, ICountResult } from '../services/DataverseService';
import { PowerPlatformApiService } from '../services/PowerPlatformApiService';
import { dayKey, KpiField, KpiHistoryError, KpiHistoryService, KpiValues } from '../services/KpiHistoryService';
import { ITableConfig } from './ITableConfig';
import { getDefaultTables } from './defaultTables';
import { withMsAppsHidden } from './msApps';
import { loadStorage } from './storage';

/**
 * Tägliche Momentaufnahme der Übersicht-Kennzahlen („Verlauf der Kennzahlen“). Einmal je Tag und Browser (localStorage),
 * zusätzlich prüft der Dienst, ob es den Tag schon gibt (dann werden nur leere Felder ergänzt).
 * Gezählt wird immer mit den Standard-Definitionen des Cockpits (Microsoft-Standard-Apps ausgeblendet) – unabhängig von
 * eigenen Filtern oder Umschaltern einer Cockpit-Seite, damit alle Seiten dieselbe Reihe schreiben.
 * Unvollständige Zahlen (Zählgrenze erreicht, Fehler) werden nicht gespeichert.
 */
const LOCK_PREFIX = 'coe-cockpit:kpi-day:';
/** So oft je Tag und Browser versuchen, fehlende Werte zu ergänzen (z. B. nach Drosselung) */
const MAX_TRIES = 3;

export interface IKpiCountDef {
  field: KpiField;
  table: ITableConfig;
  extra?: string;
}

/** Feste Zähl-Definitionen. gov: Filter für Handlungsbedarf (wie die Übersicht). */
export function kpiCountDefs(gov: { orphanApps: string; orphanFlows: string; suspended: string; unused: string; guests: string }): IKpiCountDef[] {
  const base = withMsAppsHidden(getDefaultTables().filter(t => !t.environmentUrl && !t.virtual), true);
  const by = (l: string): ITableConfig | undefined => base.filter(t => t.logicalName === l)[0];
  const defs: [KpiField, string, string?][] = [
    ['Apps', 'admin_app'], ['Flows', 'admin_flow'], ['Environments', 'admin_environment'], ['Makers', 'admin_maker'],
    ['Bots', 'admin_pva'], ['Connectors', 'admin_connector'], ['DesktopFlows', 'admin_rpa'], ['PowerPages', 'admin_portal'],
    ['OrphanApps', 'admin_app', gov.orphanApps], ['OrphanFlows', 'admin_flow', gov.orphanFlows], ['SuspendedFlows', 'admin_flow', gov.suspended],
    ['UnusedApps', 'admin_app', gov.unused], ['Guests', 'admin_maker', gov.guests]
  ];
  const out: IKpiCountDef[] = [];
  defs.forEach(([field, logical, extra]) => {
    const table = by(logical);
    if (table) {
      out.push({ field, table, extra });
    }
  });
  return out;
}

function lockKey(history: KpiHistoryService): string {
  return LOCK_PREFIX + history.webUrl.toLowerCase();
}

/** Gespeicherter Stand: „yyyy-mm-dd“ = erledigt, „yyyy-mm-dd#n“ = n Versuche mit fehlenden Werten. */
function readLock(history: KpiHistoryService): { done: boolean; tries: number } {
  try {
    const v = window.localStorage.getItem(lockKey(history)) || '';
    const day = dayKey();
    if (v === day) {
      return { done: true, tries: 0 };
    }
    const m = /^(\d{4}-\d{2}-\d{2})#(\d+)$/.exec(v);
    return { done: false, tries: m && m[1] === day ? Number(m[2]) : 0 };
  } catch {
    return { done: false, tries: 0 };
  }
}

function writeLock(history: KpiHistoryService, value: string): void {
  try {
    window.localStorage.setItem(lockKey(history), value);
  } catch {
    // ohne localStorage: der Dienst verhindert doppelte Einträge trotzdem
  }
}

export function snapshotDoneToday(history: KpiHistoryService): boolean {
  const l = readLock(history);
  return l.done || l.tries >= MAX_TRIES;
}

function exact(r: ICountResult): number | undefined {
  return !r.atLeast && typeof r.value === 'number' ? r.value : undefined;
}

/**
 * Zählungen mit den festen Definitionen. Fehler und „mindestens“ (Zählgrenze) bleiben leer; failed = Felder mit Fehler
 * (ein neuer Versuch kann helfen) – „mindestens“ ist endgültig und kein Grund für einen neuen Versuch.
 */
async function countSnapshot(service: DataverseService, defs: IKpiCountDef[]): Promise<{ values: KpiValues; failed: KpiField[] }> {
  const values: KpiValues = {};
  const failed: KpiField[] = [];
  await Promise.all(defs.map(d => service.getCountWithBase(d.table, d.extra).then(r => {
    const v = exact(r);
    if (v !== undefined) {
      values[d.field] = v;
    }
  }, () => { failed.push(d.field); })));
  return { values, failed };
}

const STORAGE_FIELDS: { [t: string]: [KpiField, KpiField] } = { Database: ['DbUsedMb', 'DbTotalMb'], File: ['FileUsedMb', 'FileTotalMb'], Log: ['LogUsedMb', 'LogTotalMb'] };

/**
 * Speicher: nur der Tenant-Verbrauch live aus der Power Platform API – eine Messart, damit die Kurve nicht zwischen
 * zwei Quellen springt. Ohne API (oder ohne Werte) bleibt Speicher leer, nie 0.
 */
async function storageValues(service: DataverseService, ppApi: PowerPlatformApiService): Promise<{ values: KpiValues; retry: boolean }> {
  const st = await loadStorage(service, ppApi);
  const out: KpiValues = {};
  // ohne Berechtigung/Zustimmung ändert ein neuer Versuch nichts; Drosselung oder Fehler schon
  const retry = !!st.tenantProblem && (st.tenantProblemKind === 'throttled' || st.tenantProblemKind === 'failed');
  st.tenant.forEach(t => {
    const m = STORAGE_FIELDS[t.type];
    if (m && typeof t.used === 'number') {
      out[m[0]] = t.used;
      if (typeof t.total === 'number') {
        out[m[1]] = t.total;
      }
    }
  });
  return { values: out, retry };
}

/**
 * Heute schon gespeichert? Sonst zählen und speichern. Ergebnis: 'saved' oder 'skipped' (heute schon erledigt / nichts Neues);
 * Fehler beim Schreiben als Exception. Als erledigt gilt der Tag erst, wenn alle Werte da sind – sonst bis zu drei Versuche je Browser.
 */
export async function recordKpiSnapshot(history: KpiHistoryService, service: DataverseService, ppApi: PowerPlatformApiService | undefined,
  defs: IKpiCountDef[], by: string): Promise<'saved' | 'skipped'> {
  const lock = readLock(history);
  if (lock.done || lock.tries >= MAX_TRIES) {
    return 'skipped';
  }
  const [counts, storage] = await Promise.all([
    countSnapshot(service, defs),
    ppApi ? storageValues(service, ppApi).catch(() => ({ values: {} as KpiValues, retry: true })) : Promise.resolve({ values: {} as KpiValues, retry: false })
  ]);
  const values: KpiValues = { ...counts.values, ...storage.values };
  // erledigt, wenn kein Wert fehlt, den ein neuer Versuch bringen könnte
  const complete = !counts.failed.length && !storage.retry;
  const retryLock = `${dayKey()}#${lock.tries + 1}`;
  let wrote: boolean;
  try {
    wrote = await history.saveToday(values, by);
  } catch (e) {
    // ohne Schreibrecht: heute nicht mehr versuchen (sonst zählt jeder Besucher bei jedem Laden neu); sonst als Versuch zählen
    writeLock(history, e instanceof KpiHistoryError && (e.status === 401 || e.status === 403) ? dayKey() : retryLock);
    throw e;
  }
  writeLock(history, complete ? dayKey() : retryLock);
  return wrote ? 'saved' : 'skipped';
}
