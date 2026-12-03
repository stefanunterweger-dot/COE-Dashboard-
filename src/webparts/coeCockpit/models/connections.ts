import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IActionRequest } from './actions';
import { loadCoeEnvs, normEnv } from './pipelineHosts';
import { browserCacheGet, browserCacheSet } from './premiumLicensing';
import { DataverseError, DataverseService, normalizeDataverseUrl } from '../services/DataverseService';
import { adminRequest, DirectActionError, FLOW_RESOURCE, POWERAPPS_RESOURCE } from '../services/DirectActionService';

/**
 * Verbindungen (Connections) der Environments – live über die Admin-Schnittstellen, mit Nutzungsprüfung.
 *
 * Je Environment:
 *  1. Verbindungen (Power-Apps-Admin, alle Seiten)
 *  2. Apps (Power-Apps-Admin): Canvas-Apps verweisen nur auf Connectors – zur Laufzeit nutzt jede Person ihre eigene Verbindung.
 *     Verwendet eine App den Connector, gilt jede Verbindung dieses Connectors im Environment als verwendet.
 *  3. Flows (Power-Automate-Admin): Liste, dann je Flow die Verbindungen (connectionReferences). Bei großen Environments
 *     wählt das CoE vor, welche Flows einzeln abgerufen werden müssen.
 *  4. Dataverse des Environments: Tabelle „Verbindungsreferenz“ (Solution-Flows, Copilot Studio, AI Builder, virtuelle Tabellen,
 *     Desktop-Flows) – nur mit organisationsweiter Leseberechtigung vollständig.
 *
 * Grundsatz: Als „nicht mehr genutzt“ (löschbar) gilt nur, was nachweislich nirgends verwendet wird. Jede unvollständige oder
 * nicht lesbare Teilprüfung macht die betroffenen Verbindungen „nicht prüfbar“ – die lassen sich nie löschen.
 */
export const CONNECTIONS_KEY = 'connections';

/** Environment, dessen Verbindungen geprüft werden. */
export interface IConnEnvRef {
  /** Power-Platform-Environment-ID (Name in den Admin-APIs, z. B. „Default-<Tenant>“ oder GUID) */
  envId: string;
  /** Dataverse-URL („“ = ohne Dataverse) */
  url: string;
  displayName: string;
  /** CoE-ID (admin_environmentid) zum Öffnen – optional */
  coeId?: string;
}

/**
 * Nutzung einer Verbindung:
 * unused = nirgends verwendet und älter als die Frist; used = in Flow/App/Solution verwendet;
 * recent = nirgends verwendet, aber jünger als die Frist; unknown = nicht sicher prüfbar (nie löschbar).
 */
export type ConnUsage = 'unused' | 'used' | 'recent' | 'unknown';

/** Ergebnis der Prüfung einer Verbindung. */
export interface IConnVerdict {
  /** Name der Verbindung (= connectionid in Verbindungsreferenzen) */
  name: string;
  /** Connector, z. B. „shared_office365“ (letzter Teil von properties.apiId, klein) */
  connector: string;
  displayName: string;
  status: ConnUsage;
  /** Lesbare Gründe, z. B. „Flow „Monatsbericht““, „Verbindungsreferenz cr_sp“, „Dataverse-Rolle fehlt“ */
  reasons: string[];
  /** Verbindung gibt es im Environment nicht (mehr) */
  missing?: boolean;
}

/** Eine Verbindung mit allem, was die Ansicht zeigt. */
export interface IConnRow extends IConnVerdict {
  /** Eindeutig über alle Environments: „<Environment>|<Name>“ (klein) */
  key: string;
  envId: string;
  envName: string;
  coeEnvId?: string;
  createdBy: string;
  createdByUpn: string;
  /** ISO-Zeitpunkte laut Microsoft (leer = unbekannt) */
  created: string;
  modified: string;
  /** Zustand laut Microsoft: „Connected“, „Error“ … */
  state: string;
  /** Fehlermeldung bei Zustand „Error“ */
  stateText: string;
}

/** Ergebnis der Prüfung eines Environments. */
export interface IConnScan {
  env: IConnEnvRef;
  /** Zeitpunkt der Prüfung (ms) */
  at: number;
  /** Frist „Monate ohne Nutzung“, mit der eingestuft wurde */
  months: number;
  rows: IConnRow[];
  /** Hinweise zum Environment (z. B. „Dataverse: keine Leseberechtigung“) */
  notes: string[];
}

/** Grenzen der Prüfung (große Tenants: wenige, gezielte Aufrufe; was darüber liegt, gilt als nicht prüfbar). */
export const CONN_LIMITS = {
  /** Einträge je Seite der Verbindungs-Liste ($top) */
  connTop: 1000,
  /** Einträge je Seite der App-Liste ($top) */
  appTop: 250,
  /** Höchstzahl Seiten je Liste (Verbindungen / Apps / Flows) */
  connPages: 50,
  appPages: 100,
  flowPages: 200,
  /** Apps ohne Verbindungsangaben in der Liste: höchstens so viele Einzelabrufe je Environment */
  appSingleGets: 100,
  /** Bis zu so vielen Flows wird jeder Flow einzeln geprüft */
  detailAll: 300,
  /** Höchstzahl Einzelabrufe von Flows je Environment und Lauf */
  detailMax: 2000,
  /** Gleichzeitige Einzelabrufe je Environment */
  detailParallel: 4,
  /** Gleichzeitig geprüfte Environments („Alle Environments“) */
  envParallel: 4
};

const POWERAPPS_ADMIN = 'https://api.powerapps.com/providers/Microsoft.PowerApps/scopes/admin/environments';
const FLOW_ADMIN = 'https://api.flow.microsoft.com/providers/Microsoft.ProcessSimple/scopes/admin/environments';
const V2016 = 'api-version=2016-11-01';
const POWERAPPS_HOST = /^https:\/\/api\.powerapps\.com\//i;
const FLOW_HOST = /^https:\/\/api\.flow\.microsoft\.com\//i;
const LOGICFLOWS = 'shared_logicflows';
/** Höchstdauer je Dataverse-Anfrage (gesperrte oder schlafende Environments sollen die Prüfung nicht aufhalten) */
const DATAVERSE_TIMEOUT_MS = 45000;
const DV_NO_RIGHTS = 'Dataverse: keine organisationsweite Leseberechtigung auf Verbindungsreferenzen (z. B. „Mich als Systemadministrator hinzufügen“ im Admin Center)';

const lc = (v: unknown): string => String(v === undefined || v === null ? '' : v).trim().toLowerCase();
const errText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
/** Letzter Pfadteil, z. B. aus „/providers/Microsoft.PowerApps/apis/shared_office365“ → „shared_office365“ */
const lastSeg = (v: unknown): string => String(v === undefined || v === null ? '' : v).split('/').filter(x => !!x).pop() || '';
/** Connector vergleichbar machen (CoE-Listen enthalten Namen mit oder ohne „shared_“) */
const normConn = (c: string): string => lc(c).replace(/^shared_/, '');
const dateText = (ms: number): string => new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' }).format(new Date(ms));

/** Prüfung wurde abgebrochen (Stopp) – das Ergebnis wird verworfen. */
export class ConnScanStopped extends Error {
  constructor() {
    super('Prüfung abgebrochen.');
    Object.setPrototypeOf(this, ConnScanStopped.prototype);
  }
}

export interface IScanControl { stop: boolean }

// ---------------------------------------------------------------------------------------------------------------
// Admin-Schnittstellen
// ---------------------------------------------------------------------------------------------------------------

let clientCache: { factory: AadHttpClientFactory; map: { [resource: string]: Promise<AadHttpClient> } } | undefined;

function clientFor(factory: AadHttpClientFactory, resource: string): () => Promise<AadHttpClient> {
  if (!clientCache || clientCache.factory !== factory) {
    clientCache = { factory, map: {} };
  }
  const cache = clientCache;
  return () => {
    if (!cache.map[resource]) {
      const p = factory.getClient(resource);
      cache.map[resource] = p;
      p.catch(() => { delete cache.map[resource]; });
    }
    return cache.map[resource];
  };
}

async function getJson<T>(factory: AadHttpClientFactory, resource: string, url: string): Promise<T> {
  const text = await adminRequest(clientFor(factory, resource), resource, 'GET', url);
  return (text ? JSON.parse(text) : {}) as T;
}

interface IPaged<T> { items: T[]; complete: boolean; why: string }

/**
 * Alle Seiten einer Liste (nextLink / @odata.nextLink). Nicht sicher vollständig (Seitenlimit, fremder Server, unerwartete Antwort,
 * volle Seite ohne Folgeseite) = complete false. Fehler beim Abruf werden weitergereicht.
 */
async function getPaged<T>(factory: AadHttpClientFactory, resource: string, url: string, host: RegExp, maxPages: number, top: number,
  ctl: IScanControl): Promise<IPaged<T>> {
  const items: T[] = [];
  let next = url;
  for (let n = 0; next; n++) {
    if (ctl.stop) {
      throw new ConnScanStopped();
    }
    if (n >= maxPages) {
      return { items, complete: false, why: `mehr als ${maxPages} Seiten` };
    }
    if (!host.test(next)) {
      return { items, complete: false, why: 'Folgeseite auf einem unerwarteten Server' };
    }
    const page = await getJson<{ value?: T[]; nextLink?: string; '@odata.nextLink'?: string }>(factory, resource, next);
    if (!page || !Array.isArray(page.value)) {
      return { items, complete: false, why: 'unerwartete Antwort' };
    }
    page.value.forEach(v => items.push(v));
    next = String(page.nextLink || page['@odata.nextLink'] || '');
    if (!next && top > 0 && page.value.length >= top) {
      // Microsoft dokumentiert kein Blättern: eine volle Seite ohne Folgeseite kann abgeschnitten sein
      return { items, complete: false, why: `volle Seite (${top}) ohne Folgeseite` };
    }
  }
  return { items, complete: true, why: '' };
}

/** fn für alle Einträge, höchstens size gleichzeitig; Stopp bricht ab (wirft ConnScanStopped). */
async function pool<T>(items: T[], size: number, fn: (item: T) => Promise<void>, ctl: IScanControl): Promise<void> {
  let next = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length && !ctl.stop) {
      await fn(items[next++]);
    }
  };
  const workers: Promise<void>[] = [];
  for (let w = 0; w < Math.min(size, items.length); w++) {
    workers.push(worker());
  }
  await Promise.all(workers);
  if (ctl.stop) {
    throw new ConnScanStopped();
  }
}

interface IRawConnection {
  name?: string;
  properties?: {
    apiId?: string;
    displayName?: string;
    statuses?: { status?: string; error?: { code?: string; message?: string } }[];
    createdBy?: { displayName?: string; email?: string; userPrincipalName?: string };
    createdTime?: string;
    lastModifiedTime?: string;
  };
}
interface IRawRef { id?: string }
interface IRawApp { name?: string; properties?: { displayName?: string; appType?: string; connectionReferences?: { [k: string]: IRawRef } | IRawRef[] | null } }
interface IRawFlowRef {
  connectionName?: string; id?: string; apiId?: string; displayName?: string; source?: string; runtimeSource?: string;
  connectionReferenceLogicalName?: string; connection?: { name?: string; connectionReferenceLogicalName?: string }; api?: { name?: string };
}
interface IRawFlow { name?: string; properties?: { displayName?: string; lastModifiedTime?: string; state?: string; connectionReferences?: { [k: string]: IRawFlowRef } | IRawFlowRef[] | null } }

function valuesOf<T>(v: { [k: string]: T } | T[] | null | undefined): T[] | undefined {
  if (Array.isArray(v)) {
    return v;
  }
  if (v && typeof v === 'object') {
    return Object.keys(v).map(k => v[k]);
  }
  return undefined;
}

// ---------------------------------------------------------------------------------------------------------------
// Teilprüfungen
// ---------------------------------------------------------------------------------------------------------------

/** Verwendung je Verbindungsname: Flows und Verbindungsreferenzen */
interface INameUse { flows: string[]; refs: string[] }

interface IAppUsage { connectors: { [connector: string]: number }; blind: string }

/** Apps des Environments → verwendete Connectors (mit Anzahl Apps). */
async function appUsage(factory: AadHttpClientFactory, envSeg: string, ctl: IScanControl): Promise<IAppUsage> {
  const connectors: { [connector: string]: number } = {};
  let list: IPaged<IRawApp>;
  try {
    list = await getPaged<IRawApp>(factory, POWERAPPS_RESOURCE, `${POWERAPPS_ADMIN}/${envSeg}/apps?${V2016}&$top=${CONN_LIMITS.appTop}`, POWERAPPS_HOST,
      CONN_LIMITS.appPages, CONN_LIMITS.appTop, ctl);
  } catch (e) {
    if (e instanceof ConnScanStopped) {
      throw e;
    }
    return { connectors, blind: `Apps nicht lesbar (${errText(e)})` };
  }
  if (!list.complete) {
    return { connectors, blind: `Liste der Apps unvollständig (${list.why})` };
  }
  const add = (refs: IRawRef[]): void => {
    const seen: { [c: string]: true } = {};
    refs.forEach(r => {
      const c = lc(lastSeg(r && r.id));
      if (c && !seen[c]) {
        seen[c] = true;
        connectors[c] = (connectors[c] || 0) + 1;
      }
    });
  };
  const modelDriven = (a: IRawApp | undefined): boolean => !!a && !!a.properties && /model/i.test(String(a.properties.appType || ''));
  const missing: IRawApp[] = [];
  list.items.forEach(a => {
    const refs = valuesOf(a.properties && a.properties.connectionReferences);
    if (refs) {
      add(refs);
    } else if (!modelDriven(a)) {
      missing.push(a);
    }
  });
  if (missing.length > CONN_LIMITS.appSingleGets) {
    return { connectors, blind: `${missing.length} Apps ohne Verbindungsangaben – zu viele für Einzelabrufe` };
  }
  const unreadable: string[] = [];
  await pool(missing, CONN_LIMITS.detailParallel, async a => {
    const label = String((a.properties && a.properties.displayName) || a.name || '');
    try {
      const full = await getJson<IRawApp>(factory, POWERAPPS_RESOURCE, `${POWERAPPS_ADMIN}/${envSeg}/apps/${encodeURIComponent(String(a.name || ''))}?${V2016}`);
      const refs = valuesOf(full && full.properties && full.properties.connectionReferences);
      if (refs) {
        add(refs);
      } else if (!modelDriven(full)) {
        unreadable.push(label);
      }
    } catch (e) {
      // inzwischen gelöscht = keine Verwendung; alles andere: unbekannt
      if (!(e instanceof DirectActionError && e.kind === 'notFound')) {
        unreadable.push(label);
      }
    }
  }, ctl);
  return {
    connectors,
    blind: unreadable.length ? `Verbindungsangaben von ${unreadable.length} App(s) nicht lesbar (z. B. „${unreadable[0]}“)` : ''
  };
}

interface IFlowList { flows: IRawFlow[]; blind: string }

/** Flows des Environments (Liste ohne Verbindungen). */
async function flowList(factory: AadHttpClientFactory, envSeg: string, ctl: IScanControl): Promise<IFlowList> {
  const load = (url: string): Promise<IPaged<IRawFlow>> => getPaged<IRawFlow>(factory, FLOW_RESOURCE, url, FLOW_HOST, CONN_LIMITS.flowPages, 0, ctl);
  let list: IPaged<IRawFlow>;
  try {
    list = await load(`${FLOW_ADMIN}/${envSeg}/v2/flows?${V2016}`).catch((e: unknown) => {
      if (e instanceof DirectActionError && e.kind === 'notFound') {
        return load(`${FLOW_ADMIN}/${envSeg}/flows?${V2016}`);
      }
      throw e;
    });
  } catch (e) {
    if (e instanceof ConnScanStopped) {
      throw e;
    }
    return { flows: [], blind: `Flows nicht lesbar (${errText(e)})` };
  }
  if (!list.complete) {
    return { flows: list.items, blind: `Liste der Flows unvollständig (${list.why})` };
  }
  return { flows: list.items.filter(f => !!f && !!f.name), blind: '' };
}

interface IDataverseUse {
  /** connectionid (klein) → logische Namen der Verbindungsreferenzen */
  names: { [connection: string]: string[] };
  /** logischer Name (klein) → connectionid */
  logical: { [logicalName: string]: string };
  blind: string;
  /** Environment ohne Dataverse – Schritt entfällt */
  skipped: boolean;
}

/** Verbindungsreferenzen im Dataverse des Environments (nur mit organisationsweiter Leseberechtigung vollständig). */
async function dataverseUse(factory: AadHttpClientFactory, env: IConnEnvRef): Promise<IDataverseUse> {
  const out: IDataverseUse = { names: {}, logical: {}, blind: '', skipped: false };
  const url = normalizeDataverseUrl(env.url);
  if (!url) {
    out.skipped = true;
    return out;
  }
  const svc = new DataverseService(factory, url, 1, DATAVERSE_TIMEOUT_MS);
  try {
    const me = await svc.whoAmI();
    if (!me || !me.UserId) {
      out.blind = 'Dataverse: angemeldete Person nicht ermittelbar';
      return out;
    }
    // Verbindungsreferenzen gehören einzelnen Benutzern: mit geringerer Reichweite fehlen Zeilen – das sähe fälschlich „ungenutzt“ aus
    const priv = await svc.raw<{ RolePrivileges?: { Depth?: string | number }[] }>(
      `systemusers(${me.UserId})/Microsoft.Dynamics.CRM.RetrieveUserPrivilegeByPrivilegeName(PrivilegeName='prvReadconnectionreference')`);
    const depths = (priv && priv.RolePrivileges ? priv.RolePrivileges : []).map(p => String(p.Depth === undefined || p.Depth === null ? '' : p.Depth).trim());
    if (!depths.some(d => lc(d) === 'global' || d === '3')) {
      out.blind = depths.length ? `${DV_NO_RIGHTS} – vorhandene Reichweite: ${depths.join(', ')}` : DV_NO_RIGHTS;
      return out;
    }
    const res = await svc.queryAll('connectionreferences', ['connectionreferenceid', 'connectionreferencelogicalname', 'connectionid', 'connectorid'],
      'connectionid ne null', 50000);
    if (res.truncated) {
      out.blind = 'Dataverse: mehr als 50.000 Verbindungsreferenzen – nicht vollständig gelesen';
      return out;
    }
    res.records.forEach(r => {
      const id = lc(lastSeg(r.connectionid));
      const logical = String(r.connectionreferencelogicalname || r.connectionreferenceid || '');
      if (id) {
        (out.names[id] = out.names[id] || []).push(logical);
        if (logical) {
          out.logical[lc(logical)] = id;
        }
      }
    });
  } catch (e) {
    const status = e instanceof DataverseError ? e.status : 0;
    out.blind = status === 401 || status === 403 ? DV_NO_RIGHTS : `Dataverse nicht erreichbar (${errText(e)})`;
  }
  return out;
}

interface ICoeFlowInfo { conns: string[] | undefined; modified: number }

/** CoE-Inventar der Flows eines Environments (Vorauswahl für große Environments) – undefined, wenn nicht (vollständig) lesbar. */
async function coeFlowIndex(coe: DataverseService, envId: string): Promise<{ [flow: string]: ICoeFlowInfo } | undefined> {
  try {
    // Nur Connector-Namen, die das CoE kennt (admin_connectors) – andere Schreibweisen (z. B. Anzeigenamen) machen die Liste unbrauchbar
    const labels = await connectorLabels(coe);
    const known: { [connector: string]: true } = {};
    Object.keys(labels).forEach(c => { known[normConn(c)] = true; });
    if (!Object.keys(known).length) {
      return undefined;
    }
    const lit = envId.replace(/'/g, "''");
    const res = await coe.queryAll('admin_flows', ['admin_flowid', 'admin_flowidstring', 'admin_flowconnections', 'admin_flowmodifiedon'],
      `admin_flowenvironmentid eq '${lit}' and admin_flowdeleted ne true`, 100000);
    if (res.truncated) {
      return undefined;
    }
    const map: { [flow: string]: ICoeFlowInfo } = {};
    res.records.forEach(r => {
      const raw = String(r.admin_flowconnections || '').trim();
      const tokens = raw ? raw.split(',').map(t => t.trim()).filter(t => !!t) : [];
      // leer oder keine bekannten Connector-Namen (z. B. Anzeigenamen) = Liste unbrauchbar → Flow einzeln prüfen
      const usable = tokens.length > 0 && tokens.every(t => /^[A-Za-z0-9_.-]+$/.test(t) && !!known[normConn(t)]);
      const info: ICoeFlowInfo = { conns: usable ? tokens.map(normConn) : undefined, modified: Date.parse(String(r.admin_flowmodifiedon || '')) };
      [r.admin_flowidstring, r.admin_flowid].forEach(id => { if (id) { map[lc(id)] = info; } });
    });
    return map;
  } catch {
    return undefined;
  }
}

// ---------------------------------------------------------------------------------------------------------------
// Prüfung eines Environments
// ---------------------------------------------------------------------------------------------------------------

export interface IScanOptions {
  /** Nur diese Verbindungen einstufen (Prüfung direkt vor dem Löschen) */
  names?: string[];
  ctl?: IScanControl;
  onProgress?: (text: string) => void;
}

function toRow(env: IConnEnvRef, c: IRawConnection): IConnRow {
  const p = c.properties || {};
  const statuses = Array.isArray(p.statuses) ? p.statuses : [];
  const err = statuses.filter(s => lc(s && s.status) === 'error')[0];
  const by = p.createdBy || {};
  const name = String(c.name || '');
  return {
    key: `${normEnv(env.envId)}|${lc(name)}`,
    name,
    connector: lc(lastSeg(p.apiId)),
    displayName: String(p.displayName || name),
    status: 'unknown',
    reasons: [],
    envId: env.envId,
    envName: env.displayName || env.envId,
    coeEnvId: env.coeId,
    createdBy: String(by.displayName || by.email || by.userPrincipalName || ''),
    createdByUpn: String(by.userPrincipalName || by.email || ''),
    created: String(p.createdTime || ''),
    modified: String(p.lastModifiedTime || ''),
    state: err ? 'Error' : String((statuses[0] && statuses[0].status) || ''),
    stateText: err && err.error ? String(err.error.message || err.error.code || '') : ''
  };
}

const unknownAll = (rows: IConnRow[], reason: string): IConnRow[] => rows.map(r => ({ ...r, status: 'unknown' as ConnUsage, reasons: [reason] }));

function listText(names: string[], max: number = 3): string {
  const u = names.filter((n, i) => names.indexOf(n) === i);
  return u.slice(0, max).map(n => `„${n}“`).join(', ') + (u.length > max ? ` +${u.length - max}` : '');
}

/**
 * Verbindungen eines Environments laden und einstufen (ohne Zwischenspeicher). Wirft, wenn die Liste der Verbindungen nicht
 * lesbar ist (z. B. Rolle nicht aktiv) oder abgebrochen wurde (ConnScanStopped).
 */
export async function scanEnvironment(factory: AadHttpClientFactory, coe: DataverseService | undefined, env: IConnEnvRef, inactiveMonths: number,
  opts: IScanOptions = {}): Promise<IConnScan> {
  const ctl = opts.ctl || { stop: false };
  const progress = (t: string): void => { if (opts.onProgress) { opts.onProgress(t); } };
  const envSeg = encodeURIComponent(env.envId);
  const scan: IConnScan = { env, at: Date.now(), months: inactiveMonths, rows: [], notes: [] };

  // 1. Verbindungen
  progress('Verbindungen werden gelesen …');
  const list = await getPaged<IRawConnection>(factory, POWERAPPS_RESOURCE, `${POWERAPPS_ADMIN}/${envSeg}/connections?${V2016}&$top=${CONN_LIMITS.connTop}`,
    POWERAPPS_HOST, CONN_LIMITS.connPages, CONN_LIMITS.connTop, ctl);
  const all = list.items.filter(c => !!c && !!c.name).map(c => toRow(env, c));
  const focus: { [name: string]: true } | undefined = opts.names ? {} : undefined;
  (opts.names || []).forEach(n => { focus![lc(n)] = true; });
  const subject = focus ? all.filter(r => focus[lc(r.name)]) : all;
  if (!list.complete) {
    const why = `Liste der Verbindungen unvollständig (${list.why}) – nicht sicher prüfbar`;
    scan.notes.push(why);
    scan.rows = unknownAll(subject, why);
    return scan;
  }
  if (!subject.length) {
    return scan;
  }

  // 2. Apps, Flows (Liste) und Verbindungsreferenzen – gleichzeitig
  progress('Apps, Flows und Verbindungsreferenzen werden gelesen …');
  const [apps, flows, dv] = await Promise.all([appUsage(factory, envSeg, ctl), flowList(factory, envSeg, ctl), dataverseUse(factory, env)]);
  if (ctl.stop) {
    throw new ConnScanStopped();
  }
  const names: { [name: string]: INameUse } = {};
  const useOf = (n: string): INameUse => { const k = lc(lastSeg(n)); return (names[k] = names[k] || { flows: [], refs: [] }); };
  Object.keys(dv.names).forEach(n => { dv.names[n].forEach(l => useOf(n).refs.push(l)); });
  const invoker: { [connector: string]: string[] } = {};
  /** Connector → Grund, warum dessen Verbindungen nicht sicher prüfbar sind ('*' = alle) */
  const unresolved: { [connector: string]: string } = {};
  const blind = [apps.blind, flows.blind, dv.blind].filter(b => !!b);

  // 3. Flows einzeln: nur, solange noch Verbindungen offen sind (nicht schon über App-Connector oder Verbindungsreferenz entschieden)
  const open = subject.filter(r => !names[lc(r.name)] && !apps.connectors[r.connector] && r.connector !== LOGICFLOWS);
  let checked = 0;
  if (!blind.length && open.length && flows.flows.length) {
    let fetch: IRawFlow[] = flows.flows;
    let known: { [flow: string]: ICoeFlowInfo } | undefined;
    if (flows.flows.length > CONN_LIMITS.detailAll) {
      // Große Environments: das CoE wählt vor – unbekannte, ohne Connector-Liste, mit Connector einer offenen Verbindung, seit dem Sync geändert
      progress(`${flows.flows.length} Flows – Vorauswahl über das CoE …`);
      known = coe ? await coeFlowIndex(coe, env.envId) : undefined;
      const openConn: { [c: string]: true } = {};
      open.forEach(r => { openConn[normConn(r.connector)] = true; });
      const unclear: IRawFlow[] = [];
      const byConn: { [c: string]: IRawFlow[] } = {};
      flows.flows.forEach(f => {
        const info = known && known[lc(f.name)];
        const live = Date.parse(String((f.properties && f.properties.lastModifiedTime) || ''));
        if (!info || !info.conns || isNaN(live) || isNaN(info.modified) || live > info.modified + 1000) {
          unclear.push(f);
          return;
        }
        info.conns.forEach(c => { if (openConn[c]) { (byConn[c] = byConn[c] || []).push(f); } });
      });
      if (unclear.length > CONN_LIMITS.detailMax) {
        unresolved['*'] = `Zu viele Flows ohne verwertbare CoE-Angaben (${unclear.length}, höchstens ${CONN_LIMITS.detailMax} Einzelabrufe) – nicht sicher prüfbar`;
        fetch = [];
      } else {
        const chosen: { [flow: string]: true } = {};
        fetch = unclear.slice();
        unclear.forEach(f => { chosen[lc(f.name)] = true; });
        Object.keys(byConn).sort((a, b) => byConn[a].length - byConn[b].length).forEach(c => {
          const add = byConn[c].filter(f => !chosen[lc(f.name)]);
          if (fetch.length + add.length > CONN_LIMITS.detailMax) {
            unresolved[c] = `Zu viele Flows mit diesem Connector (höchstens ${CONN_LIMITS.detailMax} Einzelabrufe) – nicht sicher prüfbar`;
            return;
          }
          add.forEach(f => { chosen[lc(f.name)] = true; fetch.push(f); });
        });
      }
    }
    const unreadable: string[] = [];
    /** Flow nicht lesbar: laut CoE betroffene Connectors bzw. (ohne CoE-Angabe) das ganze Environment „nicht prüfbar“ */
    const notReadable = (f: IRawFlow, flowName: string, why: string): void => {
      const info = known && known[lc(f.name)];
      if (info && info.conns) {
        info.conns.forEach(c => { unresolved[c] = `Flow „${flowName}“ nicht lesbar (${why})`; });
      } else {
        unreadable.push(flowName);
      }
    };
    // Sind alle offenen Verbindungen schon als verwendet erkannt, ändern weitere Flows nichts mehr („verwendet“ geht vor) – Aufrufe sparen
    const settled = (): boolean => open.every(r => !!names[lc(r.name)] || !!invoker[normConn(r.connector)]);
    await pool(fetch, CONN_LIMITS.detailParallel, async f => {
      if (settled()) {
        checked++;
        return;
      }
      const flowName = String((f.properties && f.properties.displayName) || f.name || '');
      let detail: IRawFlow;
      try {
        detail = await getJson<IRawFlow>(factory, FLOW_RESOURCE, `${FLOW_ADMIN}/${envSeg}/flows/${encodeURIComponent(String(f.name || ''))}?${V2016}`);
      } catch (e) {
        if (e instanceof DirectActionError && e.kind === 'notFound') {
          return; // inzwischen gelöscht
        }
        notReadable(f, flowName, errText(e));
        return;
      } finally {
        checked++;
        if (checked % 10 === 0 || checked === fetch.length) {
          progress(`Flows werden geprüft: ${checked} von ${fetch.length}`);
        }
      }
      const refs = valuesOf(detail && detail.properties && detail.properties.connectionReferences);
      if (!refs) {
        // ohne Angabe der Verbindungen lässt sich nichts ausschließen
        notReadable(f, flowName, 'keine Verbindungsangaben');
        return;
      }
      refs.forEach(ref => {
        if (!ref) {
          return;
        }
        const connector = normConn(lastSeg(ref.id || ref.apiId || (ref.api && ref.api.name) || ''));
        const cname = String(ref.connectionName || (ref.connection && ref.connection.name) || '');
        const logical = String(ref.connectionReferenceLogicalName || (ref.connection && ref.connection.connectionReferenceLogicalName) || '');
        const source = lc(ref.runtimeSource || ref.source);
        if (source === 'invoker') {
          // „Von Ausführenden bereitgestellt“: jede Person nutzt ihre eigene Verbindung dieses Connectors
          (invoker[connector] = invoker[connector] || []).push(flowName);
        }
        if (cname) {
          useOf(cname).flows.push(flowName);
        } else if (logical) {
          const id = dv.logical[lc(logical)];
          if (id) {
            useOf(id).flows.push(flowName);
          } else {
            unresolved[connector || '*'] = `Flow „${flowName}“ nutzt die Verbindungsreferenz ${logical}, die nicht aufgelöst werden konnte`;
          }
        } else if (source !== 'invoker') {
          unresolved[connector || '*'] = `Flow „${flowName}“: Verbindung nicht erkennbar`;
        }
      });
    }, ctl);
    if (unreadable.length) {
      blind.push(`${unreadable.length} Flow(s) nicht lesbar (z. B. „${unreadable[0]}“)`);
    }
  }

  // 4. Einstufen
  const cutoff = new Date();
  cutoff.setMonth(cutoff.getMonth() - inactiveMonths);
  scan.rows = subject.map(r => {
    const use = names[lc(r.name)];
    const appCount = apps.connectors[r.connector] || 0;
    const inv = invoker[normConn(r.connector)];
    const why = unresolved['*'] || unresolved[normConn(r.connector)];
    let status: ConnUsage;
    const reasons: string[] = [];
    if (use && (use.flows.length || use.refs.length)) {
      status = 'used';
      if (use.flows.length) {
        reasons.push(`Flow ${listText(use.flows)}`);
      }
      use.refs.filter((x, i) => use.refs.indexOf(x) === i).slice(0, 3).forEach(l => reasons.push(`Verbindungsreferenz ${l}`));
    } else if (appCount) {
      status = 'used';
      reasons.push(`Connector wird in ${appCount} App(s) dieses Environments verwendet – Apps nutzen die Verbindung der jeweiligen Benutzer`);
    } else if (inv) {
      status = 'used';
      reasons.push(`Flow ${listText(inv)} nutzt Verbindungen der Ausführenden (dieser Connector)`);
    } else if (r.connector === LOGICFLOWS) {
      status = 'unknown';
      reasons.push('Verknüpfung App → Flow – nicht sicher prüfbar');
    } else if (blind.length || why) {
      status = 'unknown';
      blind.forEach(b => reasons.push(b));
      if (why) {
        reasons.push(why);
      }
    } else {
      const times = [Date.parse(r.created), Date.parse(r.modified)].filter(t => !isNaN(t));
      if (!times.length) {
        status = 'unknown';
        reasons.push('Erstell- und Änderungsdatum fehlen – nicht sicher prüfbar');
      } else {
        const last = times.reduce((m, t) => Math.max(m, t), 0);
        if (last > cutoff.getTime()) {
          status = 'recent';
          reasons.push(`Nirgends verwendet, aber zuletzt geändert am ${dateText(last)} (jünger als ${inactiveMonths} Monate)`);
        } else {
          status = 'unused';
          reasons.push('In keinem Flow, keiner App und keiner Verbindungsreferenz verwendet');
        }
      }
    }
    return { ...r, status, reasons };
  });
  blind.forEach(b => scan.notes.push(b));
  if (dv.skipped) {
    scan.notes.push('Ohne Dataverse – keine Verbindungsreferenzen zu prüfen');
  }
  return scan;
}

/**
 * Prüft die genannten Verbindungen eines Environments frisch (ohne Cache), so wie unmittelbar vor dem Löschen.
 * Unbekannte Namen kommen mit missing = true zurück. Nie „unused“, wenn eine Teilprüfung unvollständig war.
 * coe = CoE-Dataverse (Vorfilter für große Environments).
 */
export async function verifyConnections(
  factory: AadHttpClientFactory, coe: DataverseService, env: IConnEnvRef, names: string[], inactiveMonths: number
): Promise<IConnVerdict[]> {
  const wanted = names.filter(n => !!n);
  if (!wanted.length) {
    return [];
  }
  const scan = await scanEnvironment(factory, coe, env, inactiveMonths, { names: wanted });
  const byName: { [name: string]: IConnRow } = {};
  scan.rows.forEach(r => { byName[lc(r.name)] = r; });
  const incomplete = scan.notes.filter(n => /^Liste der Verbindungen unvollständig/.test(n))[0];
  return wanted.map(n => {
    const r = byName[lc(n)];
    if (r) {
      return { name: r.name, connector: r.connector, displayName: r.displayName, status: r.status, reasons: r.reasons };
    }
    return incomplete
      ? { name: n, connector: '', displayName: n, status: 'unknown' as ConnUsage, reasons: [incomplete] }
      : { name: n, connector: '', displayName: n, status: 'unknown' as ConnUsage, reasons: ['Die Verbindung gibt es im Environment nicht (mehr).'], missing: true };
  });
}

/** Auftrag „Verbindung löschen“ (direkt über die Admin-API, siehe DirectActionService „conndelete“). */
export function connectionDeleteRequest(
  c: { name: string; connector: string; displayName: string; envId: string }, reason: string
): IActionRequest {
  return {
    action: 'conndelete',
    resourceType: 'connection',
    resourceId: c.name,
    coeRecordId: '',
    resourceName: c.displayName || c.name,
    environmentId: c.envId,
    targetName: c.connector,
    reason,
    param: { connector: c.connector, connection: c.name }
  };
}

// ---------------------------------------------------------------------------------------------------------------
// Environments, Connector-Namen, Zwischenspeicher
// ---------------------------------------------------------------------------------------------------------------

/** CoE-Environments (ohne gelöschte), alphabetisch. */
export function loadConnEnvs(service: DataverseService): Promise<IConnEnvRef[]> {
  return loadCoeEnvs(service).then(envs => envs
    .filter(e => !!e.name)
    .map(e => ({ envId: e.name, url: e.url, displayName: e.displayName || e.name, coeId: e.coeId }))
    .sort((a, b) => a.displayName.localeCompare(b.displayName, 'de')));
}

let labelCache: { service: DataverseService; at: number; p: Promise<{ [connector: string]: string }> } | undefined;

/** Anzeigenamen der Connectors aus dem CoE („shared_office365“ → „Office 365 Outlook“); Fehler = leer. */
export function connectorLabels(service: DataverseService): Promise<{ [connector: string]: string }> {
  if (!labelCache || labelCache.service !== service || Date.now() - labelCache.at > 10 * 60000) {
    const p = service.query('admin_connectors', ['admin_name', 'admin_displayname'], undefined, 5000).then(rows => {
      const map: { [connector: string]: string } = {};
      rows.forEach(r => { if (r.admin_name) { map[lc(r.admin_name)] = String(r.admin_displayname || r.admin_name); } });
      return map;
    }, () => {
      // Fehler nicht zwischenspeichern – beim nächsten Mal neu versuchen
      if (labelCache && labelCache.p === p) {
        labelCache = undefined;
      }
      return {};
    });
    labelCache = { service, at: Date.now(), p };
  }
  return labelCache.p;
}

/** Anzeige darf aus dem Zwischenspeicher kommen: im Modul 15 Minuten, im Browser (IndexedDB, je Person) 6 Stunden. Löschen prüft immer frisch. */
const MODULE_TTL = 15 * 60000;
const BROWSER_TTL = 6 * 3600000;
let memCache: { [key: string]: IConnScan } = {};
let running: { [key: string]: { p: Promise<IConnScan>; ctl: IScanControl; months: number } } = {};
/** Zähler je Environment: nach dem Verwerfen (Löschen) darf eine noch laufende Prüfung den Zwischenspeicher nicht wieder füllen */
let epochs: { [key: string]: number } = {};
const cacheKey = (envId: string): string => `conn:${normEnv(envId)}`;

export function resetConnectionsCache(): void {
  memCache = {};
  running = {};
  epochs = {};
  labelCache = undefined;
}

/** Zwischengespeicherte Prüfung eines Environments (passend zur Frist) – undefined, wenn keine oder zu alt. */
export async function cachedScan(envId: string, inactiveMonths: number): Promise<IConnScan | undefined> {
  const key = cacheKey(envId);
  const mem = memCache[key];
  if (mem && mem.months === inactiveMonths && Date.now() - mem.at < MODULE_TTL) {
    return mem;
  }
  const stored = await browserCacheGet<IConnScan | null>(key).catch(() => undefined);
  const v = stored && stored.value;
  if (v && Array.isArray(v.rows) && v.months === inactiveMonths && Date.now() - v.at < BROWSER_TTL) {
    memCache[key] = v;
    return v;
  }
  return undefined;
}

/** Environment prüfen und das Ergebnis zwischenspeichern; läuft für dasselbe Environment schon eine Prüfung, wird sie mitbenutzt. */
export function scanAndCache(factory: AadHttpClientFactory, coe: DataverseService, env: IConnEnvRef, inactiveMonths: number,
  opts: { ctl?: IScanControl; onProgress?: (text: string) => void } = {}): Promise<IConnScan> {
  const key = cacheKey(env.envId);
  const current = running[key];
  // Eine angehaltene Prüfung (oder eine mit anderer Frist) nicht mitbenutzen – sie endet mit „abgebrochen“
  if (!current || current.ctl.stop || current.months !== inactiveMonths) {
    const ctl = opts.ctl || { stop: false };
    const epoch = epochs[key] || 0;
    const p = scanEnvironment(factory, coe, env, inactiveMonths, { ctl, onProgress: opts.onProgress }).then(scan => {
      if ((epochs[key] || 0) === epoch) {
        memCache[key] = scan;
        browserCacheSet(key, scan).catch(() => undefined);
      }
      return scan;
    });
    const entry = { p, ctl, months: inactiveMonths };
    running[key] = entry;
    const clear = (): void => { if (running[key] === entry) { delete running[key]; } };
    p.then(clear, clear);
    return p;
  }
  return current.p;
}

/** Zwischenspeicher eines Environments verwerfen (nach dem Löschen). */
export function dropConnectionCache(envId: string): void {
  const key = cacheKey(envId);
  epochs[key] = (epochs[key] || 0) + 1;
  delete memCache[key];
  delete running[key];
  browserCacheSet(key, null).catch(() => undefined);
}
