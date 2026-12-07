import { IRecord, ITableConfig } from './ITableConfig';
import { DataverseService } from '../services/DataverseService';
import { displayValue, rawValue } from '../utils/format';

/** Spalte „Flow Last Run On“ im CoE (admin_flow) – befüllt ein eigener Ablauf, nicht das CoE Starter Kit selbst */
export const FLOW_LAST_RUN = 'admin_flowlastrunon';

/**
 * Verwaiste Ressourcen aus dem CoE: Apps und Flows, deren Besitzer laut CoE nicht mehr im Unternehmen ist
 * („App is Orphaned“ / „Flow is Orphaned“ = Yes), dazu nicht verwaltete Solutions, deren Ersteller laut CoE nicht mehr
 * aktiv ist (Maker „Account Enabled“ = Nein). Grundlage für Neuzuweisen, Deaktivieren und Löschen im Cockpit.
 */
export const ORPHANS_KEY = 'orphans';

export interface IOrphan {
  /** eindeutiger Schlüssel (Typ + CoE-ID) */
  key: string;
  type: 'app' | 'flow' | 'solution';
  logicalName: 'admin_app' | 'admin_flow' | 'admin_solution';
  record: IRecord;
  name: string;
  environment: string;
  /** CoE-ID des Environments (für den Filter) */
  environmentId: string;
  /** ehemaliger Besitzer */
  ownerId: string;
  ownerName: string;
  /** App: zuletzt gestartet; Flow: zuletzt gelaufen („Flow Last Run On“, falls vorhanden) bzw. geändert – das jüngere */
  last: string;
  /** Was „last“ ist (Tooltip), z. B. „gelaufen“ bzw. „geändert“ */
  lastWhat?: string;
  inSolution: boolean | undefined;
  /** Flow: Status (Aktiv, Angehalten, Gesperrt) */
  state: string;
  /** Grund, warum sich der Eintrag nicht neu zuweisen lässt (z. B. modellgesteuerte App) */
  blocked?: string;
}

/** Modellgesteuerte Apps: im CoE ohne Power-Apps-App-ID – Besitzerwechsel über die Admin-API geht nicht. */
const MODEL_DRIVEN = '597910001';

const APP_TABLE: ITableConfig = {
  key: '_orphan_apps', title: 'Verwaiste Apps', logicalName: 'admin_app', icon: 'AppIconDefault', strictFilter: true,
  filter: "statecode eq 0 and admin_appdeleted ne true and cr5d5_appisorphaned eq 'Yes'",
  columns: [
    { field: 'admin_displayname', label: 'App', type: 'title' },
    { field: '_admin_appowner_value', label: 'Besitzer', type: 'person' },
    { field: '_admin_appenvironment_value', label: 'Environment', type: 'text' },
    { field: 'admin_appenvironmentid', label: 'Environment-ID', type: 'text' },
    { field: 'admin_applastlaunchedon', label: 'Zuletzt gestartet', type: 'date' },
    { field: 'admin_appmodifiedon', label: 'Geändert', type: 'date' },
    { field: 'admin_issolutionapp', label: 'In Solution', type: 'boolean' },
    { field: 'admin_appsharedusers', label: 'Freigegeben (User)', type: 'number' },
    { field: 'admin_powerappstype', label: 'App-Typ', type: 'choice' },
    // für Deaktivieren (Quarantäne) und „Löschen erst nach Quarantäne“
    { field: 'admin_appisquarantined', label: 'In Quarantäne', type: 'boolean' },
    { field: 'admin_quarantineapp', label: 'Quarantäne', type: 'boolean' }
  ]
};
/** Spalten, die ältere CoE-Versionen nicht haben – ihr Fehlen ist kein Hinweis wert. */
const OPTIONAL = ['admin_appisquarantined', 'admin_quarantineapp', 'admin_solutiondisplayname', 'admin_solutionenvtguid', 'admin_solutionenvtobjectguidstring',
  'admin_solutionmodifiedon', 'admin_solutioninstalledon'];

const SOLUTION_TABLE: ITableConfig = {
  key: '_orphan_solutions', title: 'Verwaiste Solutions', logicalName: 'admin_solution', icon: 'Package', strictFilter: true,
  filter: 'admin_solutiondeleted ne true and admin_solutionismanaged eq false',
  columns: [
    { field: 'admin_name', label: 'Name', type: 'title' },
    { field: 'admin_solutiondisplayname', label: 'Anzeigename', type: 'text' },
    { field: '_admin_solutioncreator_value', label: 'Ersteller', type: 'person' },
    { field: '_admin_solutionenvironment_value', label: 'Environment', type: 'text' },
    { field: 'admin_solutionpublisher', label: 'Herausgeber', type: 'text' },
    { field: 'admin_solutionismanaged', label: 'Verwaltet', type: 'boolean' },
    { field: 'admin_solutionenvtguid', label: 'Solution-ID', type: 'text' },
    { field: 'admin_solutionenvtobjectguidstring', label: 'Solution-Objekt', type: 'text' },
    // echte Änderung der Solution im Environment – nicht „modifiedon“ der CoE-Zeile (die ändert jeder Inventarlauf)
    { field: 'admin_solutionmodifiedon', label: 'Geändert', type: 'date' },
    { field: 'admin_solutioninstalledon', label: 'Installiert', type: 'date' }
  ]
};
const DEPARTED_TABLE: ITableConfig = {
  key: '_orphan_departed', title: 'Ausgeschiedene Maker', logicalName: 'admin_maker', icon: 'People', strictFilter: true,
  filter: 'admin_accountenabled eq false',
  columns: [{ field: 'admin_displayname', label: 'Name', type: 'title' }]
};
const ENV_URLS: ITableConfig = {
  key: '_orphan_envurls', title: 'Environments', logicalName: 'admin_environment', icon: 'Globe', strictFilter: true,
  filter: 'admin_environmentdeleted ne true',
  columns: [{ field: 'admin_displayname', label: 'Name', type: 'title' }, { field: 'admin_environmentcdsinstanceurl', label: 'Dataverse', type: 'url' }]
};
/** System- und Microsoft-Solutions gehören zu keinem Maker – nie als verwaist zeigen. */
export const SYSTEM_SOLUTIONS = /^(default|active|basic|system|crmservicesolution)$|^msdyn|^msft/i;

const FLOW_TABLE: ITableConfig = {
  key: '_orphan_flows', title: 'Verwaiste Flows', logicalName: 'admin_flow', icon: 'Flow', strictFilter: true,
  filter: "statecode eq 0 and admin_flowdeleted ne true and cr5d5_flowisorphaned eq 'Yes'",
  columns: [
    { field: 'admin_displayname', label: 'Flow', type: 'title' },
    { field: '_admin_derivedowner_value', label: 'Besitzer', type: 'person' },
    { field: '_admin_flowcreator_value', label: 'Ersteller', type: 'person' },
    { field: '_admin_flowenvironment_value', label: 'Environment', type: 'text' },
    { field: 'admin_flowenvironmentid', label: 'Environment-ID', type: 'text' },
    { field: 'admin_flowidstring', label: 'Flow-ID', type: 'text' },
    { field: 'admin_flowstate', label: 'Status', type: 'status' },
    { field: 'admin_flowmodifiedon', label: 'Geändert', type: 'date' },
    { field: 'admin_issolutionflow', label: 'In Solution', type: 'boolean' }
  ]
};

/** Flow: jüngeres von „zuletzt gelaufen“ und „geändert“ */
function flowLast(ran: string, modified: string): { last: string; lastWhat: string } {
  const r = ran && !isNaN(Date.parse(ran)) ? Date.parse(ran) : NaN;
  const m = modified && !isNaN(Date.parse(modified)) ? Date.parse(modified) : NaN;
  if (!isNaN(r) && (isNaN(m) || r >= m)) {
    return { last: ran, lastWhat: 'zuletzt gelaufen („Flow Last Run On“)' };
  }
  return { last: isNaN(m) ? '' : modified, lastWhat: isNaN(m) ? '' : 'zuletzt geändert' };
}

export interface IOrphanData { items: IOrphan[]; warnings: string[]; truncated: boolean; loadedAt: Date }

const bool = (v: unknown): boolean | undefined => (v === true ? true : v === false ? false : undefined);

export async function loadOrphans(service: DataverseService, maxRecords: number): Promise<IOrphanData> {
  // Solutions-Teil gleich mitstarten (nicht erst nach Apps/Flows) – Fehler dort sind nur ein Hinweis
  const solutionPhase = Promise.all([
    service.getRecords(DEPARTED_TABLE, maxRecords), service.getRecords(SOLUTION_TABLE, maxRecords), service.getRecords(ENV_URLS, maxRecords)
  ]).then(r => ({ r, error: undefined as unknown }), (error: unknown) => ({ r: undefined, error }));
  // „Flow Last Run On“ nur mitlesen, wenn es die Spalte gibt (sonst Hinweis „Spalte übersprungen“ bei jedem Laden)
  const runsColumn = await service.getAttributes('admin_flow').then(a => a.some(x => x.logicalName.toLowerCase() === FLOW_LAST_RUN), () => false);
  const flowTable: ITableConfig = runsColumn
    ? { ...FLOW_TABLE, columns: FLOW_TABLE.columns.concat([{ field: FLOW_LAST_RUN, label: 'Zuletzt gelaufen', type: 'date' }]) } : FLOW_TABLE;
  const [apps, flows] = await Promise.all([service.getRecords(APP_TABLE, maxRecords), service.getRecords(flowTable, maxRecords)]);
  const items: IOrphan[] = [];
  apps.records.forEach(r => {
    const owner = rawValue(r, '_admin_appowner_value');
    items.push({
      key: `app:${rawValue(r, apps.meta.primaryId)}`, type: 'app', logicalName: 'admin_app', record: r,
      name: displayValue(r, 'admin_displayname'), environment: displayValue(r, '_admin_appenvironment_value'),
      environmentId: rawValue(r, '_admin_appenvironment_value').toLowerCase(),
      ownerId: owner.toLowerCase(), ownerName: displayValue(r, '_admin_appowner_value') || (owner ? `Objekt-ID ${owner}` : 'Unbekannt'),
      last: rawValue(r, 'admin_applastlaunchedon'), inSolution: bool(r.admin_issolutionapp), state: '',
      blocked: rawValue(r, 'admin_powerappstype') === MODEL_DRIVEN
        ? 'Modellgesteuerte App – Zugriff über Sicherheitsrollen im Environment, nicht über einen Besitzer.' : undefined
    });
  });
  flows.records.forEach(r => {
    const owner = rawValue(r, '_admin_derivedowner_value') || rawValue(r, '_admin_flowcreator_value');
    const ownerName = displayValue(r, '_admin_derivedowner_value') || displayValue(r, '_admin_flowcreator_value');
    items.push({
      key: `flow:${rawValue(r, flows.meta.primaryId)}`, type: 'flow', logicalName: 'admin_flow', record: r,
      name: displayValue(r, 'admin_displayname'), environment: displayValue(r, '_admin_flowenvironment_value'),
      environmentId: rawValue(r, '_admin_flowenvironment_value').toLowerCase(),
      ownerId: owner.toLowerCase(), ownerName: ownerName || (owner ? `Objekt-ID ${owner}` : 'Unbekannt'),
      ...flowLast(rawValue(r, FLOW_LAST_RUN), rawValue(r, 'admin_flowmodifiedon')), inSolution: bool(r.admin_issolutionflow), state: displayValue(r, 'admin_flowstate')
    });
  });
  const warnings = apps.warnings.concat(flows.warnings);
  let truncated = apps.truncated || flows.truncated;
  // Solutions: nicht verwaltet, Ersteller laut CoE nicht mehr aktiv (Fehler hier = nur ein Hinweis, Apps/Flows bleiben)
  try {
    const phase = await solutionPhase;
    if (!phase.r) {
      throw phase.error;
    }
    const [departed, solutions, envs] = phase.r;
    const gone: { [id: string]: string } = {};
    departed.records.forEach(m => { gone[rawValue(m, departed.meta.primaryId).toLowerCase()] = displayValue(m, 'admin_displayname'); });
    const urls: { [id: string]: string } = {};
    envs.records.forEach(e => { urls[rawValue(e, envs.meta.primaryId).toLowerCase()] = rawValue(e, 'admin_environmentcdsinstanceurl').replace(/\/+$/, ''); });
    solutions.records.forEach(r => {
      const owner = rawValue(r, '_admin_solutioncreator_value').toLowerCase();
      if (!owner || gone[owner] === undefined || SYSTEM_SOLUTIONS.test(rawValue(r, 'admin_name')) || /^microsoft/i.test(rawValue(r, 'admin_solutionpublisher'))) {
        return;
      }
      const envId = rawValue(r, '_admin_solutionenvironment_value').toLowerCase();
      // Dataverse-URL des Environments – „Solution löschen“ braucht sie (wie beim Öffnen einer Solution im Cockpit)
      const record: IRecord = { ...r, __envurl: urls[envId] || '' };
      items.push({
        key: `solution:${rawValue(r, solutions.meta.primaryId)}`, type: 'solution', logicalName: 'admin_solution', record,
        name: displayValue(r, 'admin_solutiondisplayname') || displayValue(r, 'admin_name'), environment: displayValue(r, '_admin_solutionenvironment_value'),
        environmentId: envId, ownerId: owner,
        ownerName: displayValue(r, '_admin_solutioncreator_value') || gone[owner] || `Objekt-ID ${owner}`,
        last: rawValue(r, 'admin_solutionmodifiedon') || rawValue(r, 'admin_solutioninstalledon'), inSolution: undefined, state: ''
      });
    });
    warnings.push(...departed.warnings, ...solutions.warnings, ...envs.warnings);
    truncated = truncated || departed.truncated || solutions.truncated;
  } catch (e) {
    warnings.push(`Verwaiste Solutions konnten nicht ermittelt werden: ${e instanceof Error ? e.message : String(e)}`);
  }
  return {
    items,
    warnings: warnings.filter(w => !OPTIONAL.some(f => w.indexOf(`„${f}“`) >= 0)).filter((w, i, a) => a.indexOf(w) === i),
    truncated,
    loadedAt: new Date()
  };
}
