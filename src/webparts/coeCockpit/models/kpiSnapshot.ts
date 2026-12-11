import { DataverseService, ICountResult } from '../services/DataverseService';
import { PowerPlatformApiService } from '../services/PowerPlatformApiService';
import { dayKey, KpiField, KpiHistoryService, KpiValues } from '../services/KpiHistoryService';
import { loadStorage } from './storage';

/**
 * Tägliche Momentaufnahme der Übersicht-Kennzahlen („Verlauf der Kennzahlen“). Einmal je Tag und Browser (localStorage),
 * zusätzlich prüft der Dienst, ob es den Tag schon gibt (dann werden nur leere Felder ergänzt).
 * Unvollständige Zahlen (Zählgrenze erreicht, Fehler) werden nicht gespeichert.
 */
const LOCK_PREFIX = 'coe-cockpit:kpi-day:';

/** Schlüssel der Übersicht → Spalte der Liste */
export const COUNT_FIELDS: { [key: string]: KpiField } = {
  apps: 'Apps', flows: 'Flows', envs: 'Environments', makers: 'Makers', bots: 'Bots', connectors: 'Connectors', rpa: 'DesktopFlows', pages: 'PowerPages',
  orphanApps: 'OrphanApps', orphanFlows: 'OrphanFlows', suspended: 'SuspendedFlows', unused: 'UnusedApps', guests: 'Guests'
};

function lockKey(history: KpiHistoryService): string {
  return LOCK_PREFIX + history.webUrl.toLowerCase();
}

export function snapshotDoneToday(history: KpiHistoryService): boolean {
  try {
    return window.localStorage.getItem(lockKey(history)) === dayKey();
  } catch {
    return false;
  }
}

function markDone(history: KpiHistoryService): void {
  try {
    window.localStorage.setItem(lockKey(history), dayKey());
  } catch {
    // ohne localStorage: der Dienst verhindert doppelte Einträge trotzdem
  }
}

/** Werte aus fertig geladenen Zählungen (nur vollständige). */
export function countValues(sections: { [key: string]: { status: string; data?: ICountResult } }): KpiValues {
  const out: KpiValues = {};
  Object.keys(sections).forEach(k => {
    const f = COUNT_FIELDS[k];
    const s = sections[k];
    if (f && s && s.status === 'ready' && s.data && !s.data.atLeast && typeof s.data.value === 'number') {
      out[f] = s.data.value;
    }
  });
  return out;
}

/** Speicher: Tenant-Verbrauch live (Power Platform API), sonst Summe je Environment aus dem CoE. */
async function storageValues(service: DataverseService, ppApi: PowerPlatformApiService | undefined): Promise<KpiValues> {
  const st = await loadStorage(service, ppApi);
  const out: KpiValues = {};
  const map: { [t: string]: [KpiField, KpiField] } = { Database: ['DbUsedMb', 'DbTotalMb'], File: ['FileUsedMb', 'FileTotalMb'], Log: ['LogUsedMb', 'LogTotalMb'] };
  if (st.tenant.length && st.tenant.every(t => typeof t.used === 'number')) {
    st.tenant.forEach(t => {
      const m = map[t.type];
      if (m) {
        out[m[0]] = t.used;
        if (typeof t.total === 'number') {
          out[m[1]] = t.total;
        }
      }
    });
  } else if (!st.envProblem && st.envs.length) {
    out.DbUsedMb = st.envs.reduce((s, e) => s + (e.db || 0), 0);
    out.FileUsedMb = st.envs.reduce((s, e) => s + (e.file || 0), 0);
    out.LogUsedMb = st.envs.reduce((s, e) => s + (e.log || 0), 0);
  }
  return out;
}

/**
 * Heute schon gespeichert? Sonst speichern. Ergebnis: 'saved', 'skipped' (heute schon erledigt) oder Fehlertext (Exception).
 */
export async function recordKpiSnapshot(history: KpiHistoryService, service: DataverseService, ppApi: PowerPlatformApiService | undefined,
  counts: KpiValues, by: string): Promise<'saved' | 'skipped'> {
  if (snapshotDoneToday(history)) {
    return 'skipped';
  }
  let values: KpiValues = { ...counts };
  try {
    values = { ...values, ...await storageValues(service, ppApi) };
  } catch {
    // Speicher nicht lesbar – Kennzahlen trotzdem speichern
  }
  const wrote = await history.saveToday(values, by);
  markDone(history);
  return wrote ? 'saved' : 'skipped';
}
