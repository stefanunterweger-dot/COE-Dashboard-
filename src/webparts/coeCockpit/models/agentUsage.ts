import { DataverseService } from '../services/DataverseService';
import { PowerPlatformApiService } from '../services/PowerPlatformApiService';
import { IRecord } from './ITableConfig';
import { inBatches, IStopToken } from './devEnvironments';
import { loadAgentCredits } from './copilotCredits';
import { displayValue } from '../utils/format';

/**
 * „Agents ohne Nutzung“ (Knopf in der Tabelle Agents): Copilot-Studio-Agents ohne Unterhaltungen im gewählten Zeitraum.
 * Nutzung aus der CoE-Tabelle „PVA Bot Usage“ (admin_pvabotusage, Unterhaltungen je Agent und Tag) – das alte Feld
 * „Last Launched On“ füllt das CoE nicht mehr. Zusätzlich (optional) der Copilot-Credits-Verbrauch je Agent im laufenden Monat
 * aus der Power Platform API. Nichts wird automatisch gelöscht.
 */
export type AgentState = 'unused' | 'used' | 'young' | 'unknown';

export interface IAgentUsageRow {
  /** CoE-ID (admin_pvaid, klein) */
  id: string;
  name: string;
  environment: string;
  /** CoE-ID des Environments (klein) */
  environmentId: string;
  owner: string;
  status: string;
  created: string;
  /** letzte Unterhaltung (leer = keine bekannt) */
  lastConversation: string;
  /** Unterhaltungen im Zeitraum (undefined = unbekannt) */
  conversations?: number;
  /** Copilot Credits im laufenden Monat (undefined = nicht ermittelt) */
  credits?: number;
  state: AgentState;
}

export interface IAgentUsageData {
  rows: IAgentUsageRow[];
  days: number;
  /** false = Tabelle „PVA Bot Usage“ fehlt (ältere CoE-Version) – Nutzung nicht ermittelbar */
  usageTable: boolean;
  /** Credits je Agent geladen */
  creditsLoaded: boolean;
  creditsTotal: number;
  warnings: string[];
  loadedAt: Date;
  truncated: boolean;
}

export const AGENT_STATE_LABEL: { [s in AgentState]: string } = {
  unused: 'Ohne Nutzung',
  used: 'Genutzt',
  young: 'Neu',
  unknown: 'Nicht prüfbar'
};

const USAGE_TABLE = 'admin_pvabotusage';
const USAGE_BOT = '_admin_pvabot_value';
const MAX_BOTS = 20000;

function isoDay(d: Date): string {
  return d.toISOString().slice(0, 10);
}

export async function loadAgentUsage(service: DataverseService, ppApi: PowerPlatformApiService | undefined, days: number,
  onProgress?: (text: string) => void, stop?: IStopToken): Promise<IAgentUsageData> {
  const warnings: string[] = [];
  onProgress && onProgress('Agents laden …');
  const res = await service.getRecords({
    key: '_agentusage', title: 'Agents', logicalName: 'admin_pva', icon: 'Robot', strictFilter: true,
    filter: 'statecode eq 0 and admin_pvadeleted ne true',
    columns: [
      { field: 'admin_name', label: 'Agent', type: 'title' },
      { field: '_admin_pvaenvironment_value', label: 'Environment', type: 'text' },
      { field: '_admin_pvaowner_value', label: 'Besitzer', type: 'person' },
      { field: 'admin_pvastate', label: 'Status', type: 'text' },
      { field: 'admin_pvacreatedon', label: 'Erstellt', type: 'date' },
      { field: 'createdon', label: 'Im CoE seit', type: 'date' },
      { field: 'admin_botid', label: 'Bot-ID', type: 'text' }
    ]
  }, MAX_BOTS);
  const raw = (r: IRecord, f: string): string => String(r[f] === null || r[f] === undefined ? '' : r[f]);
  const bots = res.records;
  const ids = bots.map(r => raw(r, 'admin_pvaid').toLowerCase()).filter(x => !!x);

  // Nutzung: Unterhaltungen im Zeitraum (Summe) und letzte Unterhaltung überhaupt – je 25 Agents eine Abfrage
  let usageTable = true;
  try {
    await service.getEntityMeta(USAGE_TABLE);
  } catch {
    usageTable = false;
    warnings.push('Die CoE-Tabelle „PVA Bot Usage“ (admin_pvabotusage) gibt es in diesem CoE nicht – Nutzung nicht ermittelbar. Bitte das CoE Starter Kit aktualisieren.');
  }
  const conv: { [id: string]: number } = {};
  const last: { [id: string]: string } = {};
  const unknown: { [id: string]: boolean } = {};
  const now = new Date();
  const from = new Date(now.getTime() - days * 86400000);
  if (usageTable && ids.length) {
    onProgress && onProgress(`Unterhaltungen je Agent zählen (${ids.length} Agents) …`);
    let failed = '';
    let lastFailed = '';
    await inBatches(ids, async part => {
      const byBot = `(${part.map(id => `${USAGE_BOT} eq ${id}`).join(' or ')})`;
      try {
        const sums = await service.getGroupedCounts(USAGE_TABLE, USAGE_BOT, `${byBot} and admin_date ge ${isoDay(from)}`, 'admin_conversations');
        Object.keys(sums).forEach(k => { conv[k.toLowerCase()] = sums[k]; });
      } catch (e) {
        part.forEach(id => { unknown[id] = true; });
        failed = failed || (e instanceof Error ? e.message : String(e));
        return;
      }
      // letzte Unterhaltung: nur Zusatzinfo – schlägt sie fehl, bleibt die Einstufung trotzdem gültig
      try {
        const max = await service.getGroupedMax(USAGE_TABLE, USAGE_BOT, `${byBot} and admin_conversations gt 0`, 'admin_date');
        Object.keys(max).forEach(k => { last[k.toLowerCase()] = max[k]; });
      } catch (e) {
        lastFailed = lastFailed || (e instanceof Error ? e.message : String(e));
      }
    }, stop);
    if (stop && stop.stopped) {
      throw new Error('Abgebrochen');
    }
    if (failed) {
      warnings.push(`Nutzung konnte nicht für alle Agents ermittelt werden (${failed}) – diese stehen auf „Nicht prüfbar“.`);
    }
    if (lastFailed) {
      warnings.push(`Letzte Unterhaltung nicht für alle Agents lesbar (${lastFailed}).`);
    }
  }

  // Copilot Credits je Agent (laufender Monat) – optional, nur mit Power Platform API
  const credits: { [id: string]: number } = {};
  let creditsLoaded = false;
  let creditsTotal = 0;
  if (ppApi) {
    onProgress && onProgress('Copilot Credits je Agent lesen …');
    try {
      const c = await loadAgentCredits(ppApi);
      c.agents.forEach(a => {
        credits[a.resourceId] = (credits[a.resourceId] || 0) + a.consumed;
        creditsTotal += a.consumed;
      });
      creditsLoaded = !c.truncated;
      if (c.truncated) {
        warnings.push('Copilot Credits je Agent unvollständig (zu viele Einträge) – Werte werden nicht angezeigt.');
      }
    } catch (e) {
      warnings.push(`Copilot Credits je Agent nicht lesbar (${e instanceof Error ? e.message : String(e)}).`);
    }
  }

  // Lassen sich die Credits überhaupt Agents zuordnen? Wenn Verbrauch da ist, aber kein einziger Agent passt, sind die IDs
  // im CoE anders als in der API – dann „unbekannt“ statt 0 für alle.
  const matchedAny = bots.some(r => credits[raw(r, 'admin_pvaid').toLowerCase()] !== undefined || (!!raw(r, 'admin_botid') && credits[raw(r, 'admin_botid').toLowerCase()] !== undefined));
  if (creditsLoaded && creditsTotal > 0 && !matchedAny) {
    creditsLoaded = false;
    warnings.push('Copilot Credits ließen sich keinem Agent aus dem CoE zuordnen (andere IDs) – Credits je Agent werden nicht angezeigt.');
  }
  const fromIso = from.toISOString();
  const rows: IAgentUsageRow[] = bots.map(r => {
    const id = raw(r, 'admin_pvaid').toLowerCase();
    const botId = raw(r, 'admin_botid').toLowerCase();
    const created = raw(r, 'admin_pvacreatedon') || raw(r, 'createdon');
    const matched = credits[id] !== undefined ? credits[id] : botId && credits[botId] !== undefined ? credits[botId] : undefined;
    // angezeigt nur, wenn die Credits vollständig und zuordenbar sind – sonst wäre eine Teilsumme wie ein Monatswert
    const cr = creditsLoaded ? matched || 0 : undefined;
    const n = !usageTable || unknown[id] ? undefined : conv[id] || 0;
    let state: AgentState;
    if ((n || 0) > 0 || (matched || 0) > 0) {
      state = 'used';
    } else if (created && created > fromIso) {
      state = 'young';
    } else if (n === undefined) {
      state = 'unknown';
    } else {
      state = 'unused';
    }
    return {
      id,
      name: displayValue(r, 'admin_name') || id,
      environment: displayValue(r, '_admin_pvaenvironment_value'),
      environmentId: raw(r, '_admin_pvaenvironment_value').toLowerCase(),
      owner: displayValue(r, '_admin_pvaowner_value'),
      status: displayValue(r, 'admin_pvastate'),
      created,
      lastConversation: last[id] || '',
      conversations: n,
      credits: cr,
      state
    };
  });
  return { rows, days, usageTable, creditsLoaded, creditsTotal, warnings: res.warnings.concat(warnings), loadedAt: new Date(), truncated: res.truncated };
}
