import { DataverseService } from '../services/DataverseService';
import { IRecord } from './ITableConfig';
import { inBatches, IStopToken } from './devEnvironments';
import { usageCutoff } from './solutionCleanup';
import { loadStorage } from './storage';
import { displayValue } from '../utils/format';

/**
 * „Leere Environments“: Environments ohne Apps, Flows, Agents, Desktop Flows und Power Pages (laut CoE) –
 * Kandidaten zum Aufräumen. Default- und Teams-Environments sind ausgenommen (lassen sich nicht bzw. nur mit dem Team löschen).
 * Nichts wird automatisch gelöscht: Die Ansicht öffnet das Environment, dort steht die vorhandene Lösch-Aktion zur Verfügung.
 * Achtung: Ein Environment mit Dataverse kann eigene Tabellen und Daten enthalten, die das CoE nicht zählt – deshalb wird der
 * Dataverse-Speicher mit angezeigt.
 */
export type EmptyState = 'candidate' | 'young' | 'active' | 'unknownActivity';

export interface IEmptyEnv {
  /** CoE-ID (admin_environmentid, klein) */
  id: string;
  /** Power-Platform-ID (admin_environmentname) */
  envId: string;
  name: string;
  type: string;
  maker: string;
  created: string;
  /** Letzte Aktivität laut CoE (leer = unbekannt) */
  lastActivity: string;
  /** Dataverse-Speicher in MB (undefined = unbekannt) */
  storageMb?: number;
  state: EmptyState;
}

export interface IEmptyEnvData {
  items: IEmptyEnv[];
  /** geprüfte Environments (ohne Default/Teams) */
  checked: number;
  /** ausgenommen (Default, Teams) */
  excluded: number;
  /** nicht sicher prüfbar (Zählung fehlgeschlagen) – nicht in der Liste */
  unknown: number;
  warnings: string[];
  loadedAt: Date;
  truncated: boolean;
}

export const EMPTY_STATE_LABEL: { [s in EmptyState]: string } = {
  candidate: 'Leer und inaktiv',
  young: 'Leer, aber jung',
  active: 'Leer, aber aktiv',
  unknownActivity: 'Leer, Aktivität unbekannt'
};

const SOURCES: { label: string; table: string; envField: string; filter: string }[] = [
  { label: 'Apps', table: 'admin_app', envField: '_admin_appenvironment_value', filter: 'admin_appdeleted ne true' },
  { label: 'Flows', table: 'admin_flow', envField: '_admin_flowenvironment_value', filter: 'admin_flowdeleted ne true' },
  { label: 'Agents', table: 'admin_pva', envField: '_admin_pvaenvironment_value', filter: 'admin_pvadeleted ne true' },
  { label: 'Desktop Flows', table: 'admin_rpa', envField: '_admin_desktopflowenvironment_value', filter: 'statecode eq 0' },
  { label: 'Power Pages', table: 'admin_portal', envField: '_admin_portalenvironment_value', filter: 'statecode eq 0' }
];

const MAX_ENVS = 5000;

/**
 * Alle Apps zählen – auch Microsoft-Standard-Apps und Apps von SYSTEM (die Einstellung „Microsoft-Standard-Apps ausblenden“ gilt hier
 * bewusst nicht): ein Environment mit Dynamics-Apps ist nicht leer.
 */
export async function loadEmptyEnvironments(service: DataverseService, inactiveMonths: number,
  onProgress?: (text: string) => void, stop?: IStopToken): Promise<IEmptyEnvData> {
  const warnings: string[] = [];
  onProgress && onProgress('Environments laden …');
  const envRes = await service.getRecords({
    key: '_emptyenvs', title: 'Environments', logicalName: 'admin_environment', icon: 'Globe', strictFilter: true,
    filter: 'statecode eq 0 and admin_environmentdeleted ne true and admin_excusefrominventory ne true',
    columns: [
      { field: 'admin_displayname', label: 'Environment', type: 'title' },
      { field: 'admin_environmentname', label: 'ID', type: 'text' },
      { field: 'admin_environmentsku', label: 'Typ', type: 'text' },
      { field: '_admin_maker_value', label: 'Ersteller', type: 'person' },
      { field: 'admin_environmentcreatedon', label: 'Erstellt', type: 'date' },
      { field: 'admin_environmentlastactivityon', label: 'Letzte Aktivität', type: 'date' }
    ]
  }, MAX_ENVS);
  const raw = (r: IRecord, f: string): string => String(r[f] === null || r[f] === undefined ? '' : r[f]);
  const all = envRes.records;
  const relevant = all.filter(r => !/^(default|teams)$/i.test(raw(r, 'admin_environmentsku')));
  const excluded = all.length - relevant.length;
  // Schrittweise eingrenzen: nur Environments ohne Treffer in der vorigen Quelle weiter prüfen
  let open = relevant.map(r => raw(r, 'admin_environmentid').toLowerCase()).filter(id => !!id);
  const unknown: { [id: string]: boolean } = {};
  for (let i = 0; i < SOURCES.length && open.length; i++) {
    const s = SOURCES[i];
    onProgress && onProgress(`${s.label} je Environment zählen (${open.length} Environments) …`);
    const hit: { [id: string]: boolean } = {};
    const filter = s.filter;
    let failed = '';
    await inBatches(open, async ids => {
      try {
        const counts = await service.getGroupedCounts(s.table, s.envField, `(${filter}) and (${ids.map(id => `${s.envField} eq ${id}`).join(' or ')})`);
        Object.keys(counts).forEach(k => { if (counts[k] > 0) { hit[k.toLowerCase()] = true; } });
      } catch (e) {
        ids.forEach(id => { unknown[id] = true; });
        failed = failed || (e instanceof Error ? e.message : String(e));
      }
    }, stop);
    if (stop && stop.stopped) {
      throw new Error('Abgebrochen');
    }
    if (failed) {
      warnings.push(`${s.label} konnten nicht für alle Environments gezählt werden (${failed}) – betroffene Environments sind nicht in der Liste.`);
    }
    open = open.filter(id => !hit[id] && !unknown[id]);
  }
  // Dataverse-Speicher (ohne Power Platform API – nur CoE-Kapazitätsdaten)
  const storage: { [id: string]: number } = {};
  if (open.length) {
    onProgress && onProgress('Dataverse-Speicher lesen …');
    try {
      const st = await loadStorage(service, undefined);
      // nur Environments mit Kapazitäts-Eintrag im CoE – ohne Eintrag ist der Speicher unbekannt, nicht 0
      if (!st.envTruncated) {
        st.envs.forEach(e => { if (e.hasCapacity) { storage[e.id] = (e.db || 0) + (e.file || 0) + (e.log || 0); } });
      } else {
        warnings.push('Dataverse-Speicher: zu viele Kapazitäts-Einträge im CoE – Speicher wird nicht angezeigt.');
      }
      if (st.envProblem) {
        warnings.push(`Dataverse-Speicher nicht vollständig lesbar (${st.envProblem}).`);
      }
    } catch (e) {
      warnings.push(`Dataverse-Speicher nicht lesbar (${e instanceof Error ? e.message : String(e)}).`);
    }
  }
  const cutoff = usageCutoff(inactiveMonths).toISOString();
  const isOpen: { [id: string]: boolean } = {};
  open.forEach(id => { isOpen[id] = true; });
  const items: IEmptyEnv[] = relevant.filter(r => isOpen[raw(r, 'admin_environmentid').toLowerCase()]).map(r => {
    const id = raw(r, 'admin_environmentid').toLowerCase();
    const created = raw(r, 'admin_environmentcreatedon');
    const last = raw(r, 'admin_environmentlastactivityon');
    // ohne bekannte letzte Aktivität keine Aussage „inaktiv“ (Spalte fehlt in älteren CoE-Versionen oder ist leer)
    const state: EmptyState = created && created > cutoff ? 'young' : !last ? 'unknownActivity' : last > cutoff ? 'active' : 'candidate';
    return {
      id,
      envId: raw(r, 'admin_environmentname'),
      name: displayValue(r, 'admin_displayname') || raw(r, 'admin_environmentname'),
      type: displayValue(r, 'admin_environmentsku'),
      maker: displayValue(r, '_admin_maker_value'),
      created,
      lastActivity: last,
      storageMb: Object.prototype.hasOwnProperty.call(storage, id) ? storage[id] : undefined,
      state
    };
  });
  if (all.length && !all.some(r => !!raw(r, 'admin_environmentlastactivityon'))) {
    warnings.push('Die letzte Aktivität der Environments ist im CoE nicht gefüllt (Spalte „Environment Last Activity On“ fehlt oder wird nicht synchronisiert) – '
      + 'deshalb kann kein leeres Environment als „inaktiv“ eingestuft werden.');
  }
  return {
    items, checked: relevant.length, excluded, unknown: Object.keys(unknown).length,
    warnings: envRes.warnings.concat(warnings), loadedAt: new Date(), truncated: envRes.truncated
  };
}
