/* Simulierte Speicheranalyse je Environment (1.26.0): Tabellenliste (EntityDefinitions mit TableType), RetrieveTotalRecordCount,
   Summen der Dateianhänge ($apply aggregate), größte Notizen-Anhänge und Überwachung (audits). Keine Zufallszahlen – alles fest.
   Fälle:
   - „Marketing Kampagnen“ (contoso-mkt): ohne Rolle (403), bis „Mich als Systemadministrator hinzufügen“ (applyAdminRole) gelaufen ist.
   - „Vertrieb Produktion“ (contoso-sales): mehr als 50.000 E-Mail-Anhänge (Aggregat scheitert) und mehr als 50.000 Überwachungseinträge.
   - In allen Environments: eine Tabelle ohne Zählung („msdyn_brokencount“) – die Gruppe wird halbiert, die übrigen werden gezählt;
     eine virtuelle Tabelle (darf nicht gezählt werden) und eine elastische (wird gezählt); eine Systemtabelle ohne Leserecht auch
     für Systemadministratoren („msdyn_kein_leserecht“, 403 „missing prvRead…“) – die übrigen werden trotzdem gezählt.
   Rollenprüfung (WhoAmI, systemuserroles_association, Team-Rollen): Standard „Systemadministrator“; per Testhilfe role[host]
   = 'basic' (nur Basic User → „Kein Zugriff“), 'unknown' (Rollen nicht lesbar, 403) oder 'error' (Rollenabfrage scheitert, 503).
   Testhilfe: window.__coeStorageMock = { calls: string[], deny?: string[] (Hosts zusätzlich ohne Rolle), failCount?: boolean (jede Zählung 500),
   role?: { [host]: 'basic' | 'unknown' | 'error' } } */
import { COE_HOST, DATABASES } from './data';
import type { IMockResponse } from './odata';

interface IStorageMockWindow {
  __coeStorageMock?: { calls: string[]; deny?: string[]; failCount?: boolean; role?: { [host: string]: 'basic' | 'unknown' | 'error' } };
  __coeAdminCalls?: { method: string; url: string }[];
}
const w = window as unknown as IStorageMockWindow;

const DENIED_HOST = 'contoso-mkt.crm4.dynamics.com';
const BIG_HOST = 'contoso-sales.crm4.dynamics.com';
const BROKEN = 'msdyn_brokencount';
const NO_READ = 'msdyn_kein_leserecht';

/** Systemtabellen mit festen Grundmengen (je Environment skaliert) */
const SYSTEM: { logical: string; set: string; label: string; base: number; custom?: boolean; type?: string }[] = [
  { logical: 'asyncoperation', set: 'asyncoperations', label: 'Systemauftrag', base: 184000 },
  { logical: 'workflowlog', set: 'workflowlogs', label: 'Prozessprotokoll', base: 96500 },
  { logical: 'email', set: 'emails', label: 'E-Mail', base: 41200 },
  { logical: 'activitypointer', set: 'activitypointers', label: 'Aktivität', base: 58900 },
  { logical: 'annotation', set: 'annotations', label: 'Notiz', base: 12400 },
  { logical: 'activitymimeattachment', set: 'activitymimeattachments', label: 'Anlage', base: 9300 },
  { logical: 'fileattachment', set: 'fileattachments', label: 'FileAttachment', base: 820 },
  { logical: 'principalobjectaccess', set: 'principalobjectaccessset', label: 'PrincipalObjectAccess', base: 27600 },
  { logical: 'flowrun', set: 'flowruns', label: 'Flowausführung', base: 15400 },
  { logical: 'contact', set: 'contacts', label: 'Kontakt', base: 6400 },
  { logical: 'account', set: 'accounts', label: 'Firma', base: 1900 },
  { logical: 'systemuser', set: 'systemusers', label: 'Benutzer', base: 420 },
  { logical: 'webresource', set: 'webresourceset', label: 'Webressource', base: 2100 },
  { logical: 'audit', set: 'audits', label: 'Überwachung', base: 38000 },
  { logical: 'plugintracelog', set: 'plugintracelogs', label: 'Plug-In-Ablaufverfolgungsprotokoll', base: 5100 },
  { logical: 'cr7a1_reiseantrag', set: 'cr7a1_reiseantrags', label: 'Reiseantrag', base: 3300, custom: true },
  { logical: 'cr7a1_messwert', set: 'cr7a1_messwerts', label: 'Messwert', base: 71000, custom: true },
  { logical: 'emptytable', set: 'emptytables', label: 'Leere Tabelle', base: 0 },
  { logical: BROKEN, set: 'msdyn_brokencounts', label: 'Ohne Zählung', base: 10 },
  { logical: NO_READ, set: 'msdyn_kein_leserechts', label: 'Ohne Leserecht', base: 10 },
  { logical: 'cr7a1_extern', set: 'cr7a1_externs', label: 'Externe Daten (virtuell)', base: 999999, custom: true, type: 'Virtual' },
  { logical: 'cr7a1_telemetrie', set: 'cr7a1_telemetries', label: 'Telemetrie (elastisch)', base: 52000, custom: true, type: 'Elastic' }
];

/** Faktor je Environment (fest aus dem Hostnamen) */
function factor(host: string): number {
  let h = 7;
  for (let i = 0; i < host.length; i++) {
    h = (h * 31 + host.charCodeAt(i)) % 1000;
  }
  return host === BIG_HOST ? 4 : 0.3 + (h % 10) / 10;
}

function count(host: string, logical: string): number {
  const s = SYSTEM.filter(x => x.logical === logical)[0];
  if (s) {
    return Math.round(s.base * factor(host));
  }
  const d = DATABASES.filter(x => x.host.toLowerCase() === host)[0];
  const t = d && d.tables[logical];
  return t ? t.rows.length : 0;
}

function envIdOf(host: string): string {
  const coe = DATABASES.filter(x => x.host === COE_HOST)[0];
  const rows = (coe && coe.tables.admin_environment && coe.tables.admin_environment.rows) || [];
  const row = rows.filter(r => String(r.admin_environmentcdsinstanceurl || '').toLowerCase().indexOf(`//${host}`) >= 0)[0];
  return row ? String(row.admin_environmentname || '') : '';
}

function denied(host: string): boolean {
  const extra = ((w.__coeStorageMock && w.__coeStorageMock.deny) || []).map(h => h.toLowerCase());
  if (host !== DENIED_HOST && extra.indexOf(host) < 0) {
    return false;
  }
  const env = envIdOf(host).toLowerCase();
  return !(env && (w.__coeAdminCalls || []).some(c => /\/user\/applyAdminRole$/i.test(c.url.split('?')[0]) && c.url.toLowerCase().indexOf(`/environments/${env}/`) >= 0));
}

function respond(status: number, body: unknown): IMockResponse {
  const text = JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: { get: (name: string) => (/^retry-after$/i.test(name) ? '0' : /^content-type$/i.test(name) ? 'application/json' : null) },
    json: () => Promise.resolve(JSON.parse(text)),
    text: () => Promise.resolve(text)
  } as unknown as IMockResponse;
}

const later = (r: IMockResponse): Promise<IMockResponse> => new Promise(resolve => setTimeout(() => resolve(r), 120));
const AGG_LIMIT = { error: { code: '0x8004E023', message: 'AggregateQueryRecordLimit exceeded. Cannot perform this operation.' } };

/** Hosts, deren Tabellenliste die Analyse gelesen hat – nur dort beantwortet dieses Modul die Zählung */
const scanned: { [host: string]: boolean } = {};

/** undefined = nicht zuständig */
export function mockStorageAnalysis(method: string, url: string): Promise<IMockResponse> | undefined {
  if (method !== 'GET') {
    return undefined;
  }
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return undefined;
  }
  if (!/^\/api\/data\/v9\.2\//.test(u.pathname)) {
    return undefined;
  }
  const host = u.hostname.toLowerCase();
  const path = decodeURIComponent(u.pathname.replace(/^\/api\/data\/v9\.2\//, ''));
  const select = u.searchParams.get('$select') || '';
  const apply = u.searchParams.get('$apply') || '';
  const isDefs = path === 'EntityDefinitions' && /TableType/.test(select);
  const isRoles = scanned[host] && (path === 'WhoAmI' || /^systemusers\([^)]+\)\/systemuserroles_association$/.test(path)
    || (path === 'teams' && /teamroles_association/.test(u.searchParams.get('$expand') || '')));
  if (isRoles) {
    if (w.__coeStorageMock) {
      w.__coeStorageMock.calls.push(`${host} ${path}`);
    }
    const role = w.__coeStorageMock && w.__coeStorageMock.role ? w.__coeStorageMock.role[host] : undefined;
    if (path === 'WhoAmI') {
      return later(respond(200, { UserId: '5d7e2c1a-9b3f-4e8d-a6c2-1f0e9d8c7b6a', BusinessUnitId: '1b2c3d4e-0000-0000-0000-000000000001' }));
    }
    if (role === 'error') {
      return later(respond(503, { error: { code: '0x80072321', message: 'Simulierte Drosselung (Vorschau-Test)' } }));
    }
    if (role === 'unknown') {
      return later(respond(403, { error: { code: '0x80040220', message: 'Principal user is missing prvReadRole privilege.' } }));
    }
    if (path === 'teams') {
      return later(respond(200, { value: [] }));
    }
    const tpl = role === 'basic' ? 'd58407f2-48d5-e711-a82c-000d3a37c848' : '627090ff-40a3-4053-8790-584edc5be201';
    return later(respond(200, { value: [{ _roletemplateid_value: tpl }] }));
  }
  const isAnalysis = isDefs || (scanned[host] && (/^RetrieveTotalRecordCount\(/i.test(path) || (/^(annotations|activitymimeattachments|fileattachments)$/.test(path) && (!!apply || /filesize/.test(select)))
    || path === 'audits'));
  if (!isAnalysis) {
    return undefined;
  }
  if (w.__coeStorageMock) {
    w.__coeStorageMock.calls.push(`${host} ${path}${u.search ? decodeURIComponent(u.search) : ''}`);
  }
  if (denied(host)) {
    return later(respond(403, { error: { code: '0x80072560', message: 'The user is not a member of the organization.' } }));
  }
  if (isDefs) {
    scanned[host] = true;
    const d = DATABASES.filter(x => x.host.toLowerCase() === host)[0];
    const own = d ? Object.keys(d.tables).filter(k => !SYSTEM.some(s => s.logical === k)).map(k => d.tables[k]) : [];
    return later(respond(200, {
      value: SYSTEM.filter(s => s.logical !== 'audit').map(s => ({
        LogicalName: s.logical, EntitySetName: s.set, DisplayName: { UserLocalizedLabel: { Label: s.label } }, IsCustomEntity: !!s.custom, TableType: s.type || 'Standard', IsPrivate: false
      })).concat(own.map(t => ({
        LogicalName: t.logicalName, EntitySetName: t.entitySet, DisplayName: { UserLocalizedLabel: { Label: t.displayName } }, IsCustomEntity: /^(admin_|cr)/.test(t.logicalName), TableType: 'Standard', IsPrivate: false
      })))
    }));
  }
  if (/^RetrieveTotalRecordCount\(/i.test(path)) {
    const names = ((u.searchParams.get('@p1') || '').match(/'([^']+)'/g) || []).map(x => x.replace(/'/g, '').toLowerCase());
    if (w.__coeStorageMock && w.__coeStorageMock.failCount) {
      return later(respond(500, { error: { code: '0x80040216', message: 'Simulierter Serverfehler (Vorschau-Test)' } }));
    }
    if (names.some(n => n === NO_READ)) {
      return later(respond(403, { error: { code: '0x80040220', message: `Principal user (Id=…, type=8, roleCount=1) is missing prvReadmsdyn_kein_leserecht privilege (Id=…) on OTC=10999 for entity 'msdyn_kein_leserecht'.` } }));
    }
    if (names.some(n => n === BROKEN || n === 'cr7a1_extern')) {
      return later(respond(400, { error: { code: '0x80040203', message: `RetrieveTotalRecordCount is not supported for one of the entities.` } }));
    }
    return later(respond(200, { EntityRecordCountCollection: { Count: names.length, IsReadOnly: false, Keys: names, Values: names.map(n => count(host, n)) } }));
  }
  if (path === 'audits') {
    if (apply) {
      if (host === BIG_HOST) {
        return later(respond(400, AGG_LIMIT));
      }
      const total = count(host, 'audit');
      const parts = [['contact', 0.42], ['account', 0.21], ['systemuser', 0.17], ['cr7a1_reiseantrag', 0.12], ['email', 0.08]];
      return later(respond(200, { value: parts.map(p => ({ objecttypecode: p[0], n: Math.round(total * Number(p[1])) })) }));
    }
    return later(respond(200, { '@odata.count': count(host, 'audit'), value: [] }));
  }
  if (apply) {
    if (path === 'activitymimeattachments' && host === BIG_HOST) {
      return later(respond(400, AGG_LIMIT));
    }
    const n = count(host, path === 'annotations' ? 'annotation' : path === 'activitymimeattachments' ? 'activitymimeattachment' : 'fileattachment');
    const docs = path === 'annotations' ? Math.round(n * 0.35) : n;
    const avg = path === 'annotations' ? 420000 : path === 'activitymimeattachments' ? 180000 : 1250000;
    return later(respond(200, { value: [{ total: docs * avg, n: docs }] }));
  }
  // größte Notizen-Anhänge
  const names = ['Vertrag_2019_Scan.pdf', 'Projektvideo_Kickoff.mp4', 'Export_Kunden_voll.xlsx', 'Handbuch_alt.pdf', 'Fotos_Baustelle.zip'];
  return later(respond(200, {
    value: names.map((name, i) => ({ filename: name, filesize: Math.round((120 - i * 21) * 1024 * 1024 * factor(host)), objecttypecode: i % 2 ? 'contact' : 'account', createdon: `202${i}-0${i + 2}-15T08:00:00Z` }))
  }));
}
