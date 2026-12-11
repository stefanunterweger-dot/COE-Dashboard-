import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IActionRequest } from './actions';
import { loadCoeEnvs, normEnv } from './pipelineHosts';
import { browserCacheGet, browserCacheSet } from './premiumLicensing';
import { DataverseError, DataverseService, normalizeDataverseUrl } from '../services/DataverseService';
import { adminRequest, DirectActionError, FLOW_RESOURCE, IAdminRequestHooks, POWERAPPS_RESOURCE } from '../services/DirectActionService';

/**
 * Verbindungen (Connections) der Environments – live über die Admin-Schnittstellen, mit Nutzungsprüfung.
 *
 * Je Environment:
 *  1. Verbindungen (Power-Apps-Admin, alle Seiten)
 *  2. Apps (Power-Apps-Admin): Canvas-Apps verweisen nur auf Connectors – zur Laufzeit nutzt jede Person ihre eigene Verbindung.
 *     Verwendet eine App den Connector, gilt jede Verbindung dieses Connectors im Environment als verwendet.
 *  3. Flows (Power-Automate-Admin): Liste, dann je Flow die Verbindungen (connectionReferences). Bei großen Environments
 *     wählt das CoE vor, welche Flows einzeln abgerufen werden müssen (nur mit nachweislich aktueller CoE-Angabe).
 *  4. Dataverse des Environments (Adresse live über die Verwaltungsschnittstelle, nicht aus dem CoE): Tabelle „Verbindungsreferenz“
 *     (Solution-Flows, Copilot Studio, AI Builder, virtuelle Tabellen, Desktop-Flows) – nur mit organisationsweiter Leseberechtigung
 *     vollständig. Referenzen ohne feste Verbindung und Copilot-Agenten (nutzen Verbindungen der Benutzer) machen die Verbindungen des
 *     jeweiligen Connectors „nicht prüfbar“. Agenten und ihre Zuordnung zu Verbindungsreferenzen zählen nur mit organisationsweiter
 *     Leseberechtigung (sonst sähe Dataverse „keine Agenten“ bzw. „keine Zuordnung“) – ohne sie gelten alle Connectoren der Referenzen.
 *
 * Ein Flow bzw. eine App, die in der Liste steht, aber im Einzelabruf nicht gefunden wird (404), gilt nicht als „inzwischen gelöscht“,
 * sondern als nicht lesbar: ein 404 direkt nach dem Auflisten ist eher ein Routing- oder Dienstproblem als ein Beweis.
 *
 * Grundsatz: Als „nicht mehr genutzt“ (löschbar) gilt nur, was nachweislich nirgends verwendet wird. Jede unvollständige oder
 * nicht lesbare Teilprüfung macht die betroffenen Verbindungen „nicht prüfbar“ – die lassen sich nie löschen.
 */
export const CONNECTIONS_KEY = 'connections';

/** Environment, dessen Verbindungen geprüft werden. */
export interface IConnEnvRef {
  /** Power-Platform-Environment-ID (Name in den Admin-APIs, z. B. „Default-<Tenant>“ oder GUID) */
  envId: string;
  /** Dataverse-URL laut CoE („“ = ohne Dataverse laut CoE) – maßgeblich ist die Live-Angabe der Verwaltungsschnittstelle */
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
  /** Mail-Adresse laut Microsoft (kann vom Anmeldenamen abweichen; fehlt bei älteren Prüfergebnissen) */
  createdByMail?: string;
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
  /** Zeitpunkt der Prüfung (ms, Beginn) */
  at: number;
  /** Frist „Monate ohne Nutzung“, mit der eingestuft wurde (die Ansicht stuft bei geänderter Frist lokal neu ein, siehe reclassify) */
  months: number;
  rows: IConnRow[];
  /** Hinweise zum Environment (z. B. „Dataverse: keine Leseberechtigung“) */
  notes: string[];
  /** Gelesene Flows (nur bei vollständig gelesener Flow-Liste) und davon einzeln abgerufene */
  flowsRead?: number;
  flowsFetched?: number;
  /** Stand der Prüfregeln (ältere Zwischenspeicher-Ergebnisse werden nicht mehr angezeigt) */
  rules?: number;
}

/** Stand der Prüfregeln – erhöhen, wenn sich die Einstufung ändert (verwirft ältere Zwischenspeicher-Ergebnisse) */
const SCAN_RULES = 4;

/** Grenzen der Prüfung (große Tenants: wenige, gezielte Aufrufe; was darüber liegt, gilt als nicht prüfbar). */
export const CONN_LIMITS = {
  /** Einträge je Seite der Verbindungs-Liste ($top) */
  connTop: 1000,
  /** Einträge je Seite der App-Liste ($top) */
  appTop: 250,
  /** Einträge je Seite der Flow-Liste ($top) */
  flowTop: 250,
  /** Höchstzahl Seiten je Liste (Verbindungen / Apps / Flows – 200 × 250 = 50.000 Flows je Environment) */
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

/**
 * Höchstzahl gleichzeitiger Aufrufe je Admin-Host – über alle Environments und Prüfungen dieses Browserfensters
 * (Microsoft drosselt je Person und Dienst, nicht je Environment).
 */
export const HOST_PARALLEL: { [family: string]: number } = { flow: 6, powerapps: 8, bap: 4 };

const POWERAPPS_BASE = 'api.powerapps.com';
const FLOW_BASE = 'api.flow.microsoft.com';
const POWERAPPS_ADMIN = `https://${POWERAPPS_BASE}/providers/Microsoft.PowerApps/scopes/admin/environments`;
const FLOW_ADMIN = `https://${FLOW_BASE}/providers/Microsoft.ProcessSimple/scopes/admin/environments`;
/** Verwaltungsschnittstelle der Environments (BAP) – Token wie die Power-Apps-Verwaltung (wie DirectActionService) */
const BAP_ENVIRONMENTS = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments';
const V2016 = 'api-version=2016-11-01';
const LOGICFLOWS = 'shared_logicflows';
/** Höchstdauer je Dataverse-Anfrage (gesperrte oder schlafende Environments sollen die Prüfung nicht aufhalten) */
const DATAVERSE_TIMEOUT_MS = 45000;
const DV_NO_RIGHTS = 'Dataverse: keine organisationsweite Leseberechtigung auf Verbindungsreferenzen (z. B. „Mich als Systemadministrator hinzufügen“ im Admin Center)';
const AGENTS_UNKNOWN = 'Copilot-Agenten im Environment können Verbindungen der Benutzer nutzen – nicht sicher prüfbar';
/** Agenten nur eingeschränkt lesbar (Reichweite) – der Grund folgt in Klammern */
const AGENTS_PARTIAL = 'Copilot-Agenten nicht vollständig lesbar';

const lc = (v: unknown): string => String(v === undefined || v === null ? '' : v).trim().toLowerCase();
const errText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
/** Letzter Pfadteil, z. B. aus „/providers/Microsoft.PowerApps/apis/shared_office365“ → „shared_office365“ */
const lastSeg = (v: unknown): string => String(v === undefined || v === null ? '' : v).split('/').filter(x => !!x).pop() || '';
/** Connector vergleichbar machen (CoE-Listen enthalten Namen mit oder ohne „shared_“) */
const normConn = (c: string): string => lc(c).replace(/^shared_/, '');
const dateText = (ms: number): string => new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' }).format(new Date(ms));
const sleep = (ms: number): Promise<void> => new Promise(resolve => setTimeout(resolve, ms));

/** Prüfung wurde abgebrochen (Stopp) – das Ergebnis wird verworfen. */
export class ConnScanStopped extends Error {
  constructor() {
    super('Prüfung abgebrochen.');
    Object.setPrototypeOf(this, ConnScanStopped.prototype);
  }
}

export interface IScanControl { stop: boolean }

/**
 * Wartet auf p, endet aber sofort mit ConnScanStopped, sobald ctl.stop gesetzt ist (Prüfung alle 150 ms). Laufende Abrufe lassen sich
 * nicht abbrechen – die Prüfung startet danach keine neuen mehr, ihr Ergebnis wird verworfen (es wird also nichts gelöscht).
 */
export function stoppable<T>(p: Promise<T>, ctl: IScanControl): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    let done = false;
    const finish = (): boolean => {
      if (done) {
        return false;
      }
      done = true;
      clearInterval(timer);
      return true;
    };
    const timer = setInterval(() => {
      if (ctl.stop && finish()) {
        reject(new ConnScanStopped());
      }
    }, 150);
    p.then(v => { if (finish()) { resolve(v); } }, (e: unknown) => { if (finish()) { reject(e); } });
  });
}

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

/** Liegt die Adresse auf dem Host base bzw. einer Unterdomain davon (z. B. emea.api.flow.microsoft.com), https, Standard-Port? */
function onHost(url: string, base: string): boolean {
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return false;
  }
  const h = u.hostname.toLowerCase();
  return u.protocol === 'https:' && (u.port === '' || u.port === '443') && (h === base || h.slice(-(base.length + 1)) === `.${base}`);
}

/** Gemeinsame Begrenzung je Host: belegte Plätze, Wartende, gemeinsame Pause nach Drosselung (Zeitpunkt in ms) */
interface IHostGate { active: number; waiting: (() => void)[]; pauseUntil: number }
const gates: { [family: string]: IHostGate } = {};

/**
 * Hooks für adminRequest: höchstens HOST_PARALLEL Aufrufe je Host gleichzeitig; nach 429/503 warten alle Aufrufe dieses Hosts bis
 * „Retry-After“ (gemeinsame Pause statt gleichzeitiger Wiederholungen aller Worker); Stopp bricht das Warten ab.
 */
function hostHooks(url: string, ctl: IScanControl): IAdminRequestHooks {
  const family = onHost(url, FLOW_BASE) ? 'flow' : onHost(url, POWERAPPS_BASE) ? 'powerapps' : 'bap';
  if (!gates[family]) {
    gates[family] = { active: 0, waiting: [], pauseUntil: 0 };
  }
  const g = gates[family];
  const max = HOST_PARALLEL[family] || 4;
  const release = (): void => {
    g.active--;
    // alle Wartenden wecken – wer keinen Platz bekommt, stellt sich wieder an
    const w = g.waiting;
    g.waiting = [];
    w.forEach(f => f());
  };
  return {
    acquire: async () => {
      for (;;) {
        if (ctl.stop) {
          throw new ConnScanStopped();
        }
        const pause = g.pauseUntil - Date.now();
        if (pause > 0) {
          await sleep(Math.min(pause, 250));
        } else if (g.active < max) {
          g.active++;
          let done = false;
          return () => {
            if (!done) {
              done = true;
              release();
            }
          };
        } else {
          await new Promise<void>(resolve => { g.waiting.push(resolve); });
        }
      }
    },
    onThrottle: ms => { g.pauseUntil = Math.max(g.pauseUntil, Date.now() + ms); },
    stopped: () => ctl.stop
  };
}

async function getJson<T>(factory: AadHttpClientFactory, resource: string, url: string, ctl: IScanControl): Promise<T> {
  let text: string;
  try {
    text = await adminRequest(clientFor(factory, resource), resource, 'GET', url, undefined, hostHooks(url, ctl));
  } catch (e) {
    if (ctl.stop) {
      throw new ConnScanStopped();
    }
    throw e;
  }
  return (text ? JSON.parse(text) : {}) as T;
}

interface IPaged<T> { items: T[]; complete: boolean; why: string }

/**
 * Alle Seiten einer Liste (nextLink / @odata.nextLink). Nicht sicher vollständig (Seitenlimit, fremder Server, unerwartete Antwort,
 * volle Seite ohne Folgeseite) = complete false. Fehler beim Abruf werden weitergereicht. Folgeseiten nur auf base bzw. dessen
 * Unterdomains (regionale Hosts), https, Standard-Port – sonst ginge das Token an einen fremden Server.
 */
async function getPaged<T>(factory: AadHttpClientFactory, resource: string, url: string, base: string, maxPages: number, top: number,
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
    if (!onHost(next, base)) {
      return { items, complete: false, why: 'Folgeseite auf einem unerwarteten Server' };
    }
    const page = await getJson<{ value?: T[]; nextLink?: string; '@odata.nextLink'?: string }>(factory, resource, next, ctl);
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
    list = await getPaged<IRawApp>(factory, POWERAPPS_RESOURCE, `${POWERAPPS_ADMIN}/${envSeg}/apps?${V2016}&$top=${CONN_LIMITS.appTop}`, POWERAPPS_BASE,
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
      const full = await getJson<IRawApp>(factory, POWERAPPS_RESOURCE, `${POWERAPPS_ADMIN}/${envSeg}/apps/${encodeURIComponent(String(a.name || ''))}?${V2016}`, ctl);
      const refs = valuesOf(full && full.properties && full.properties.connectionReferences);
      if (refs) {
        add(refs);
      } else if (!modelDriven(full)) {
        unreadable.push(label);
      }
    } catch (e) {
      if (e instanceof ConnScanStopped) {
        return; // pool wirft nach dem Stopp
      }
      // Jeder Fehler – auch 404: die App stand Sekunden vorher in der Liste, „nicht gefunden“ ist kein Beweis für „gelöscht“
      unreadable.push(label);
    }
  }, ctl);
  return {
    connectors,
    blind: unreadable.length ? `Verbindungsangaben von ${unreadable.length} App(s) nicht lesbar (z. B. „${unreadable[0]}“)` : ''
  };
}

interface IFlowList { flows: IRawFlow[]; blind: string }

/** Flows des Environments (Liste ohne Verbindungen; $top = CONN_LIMITS.flowTop, damit „volle Seite ohne Folgeseite“ erkennbar ist). */
async function flowList(factory: AadHttpClientFactory, envSeg: string, ctl: IScanControl): Promise<IFlowList> {
  const top = CONN_LIMITS.flowTop;
  const load = (url: string): Promise<IPaged<IRawFlow>> => getPaged<IRawFlow>(factory, FLOW_RESOURCE, url, FLOW_BASE, CONN_LIMITS.flowPages, top, ctl);
  let list: IPaged<IRawFlow>;
  try {
    list = await load(`${FLOW_ADMIN}/${envSeg}/v2/flows?${V2016}&$top=${top}`).catch((e: unknown) => {
      if (e instanceof DirectActionError && e.kind === 'notFound') {
        return load(`${FLOW_ADMIN}/${envSeg}/flows?${V2016}&$top=${top}`);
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

interface ILiveDataverse {
  /** Dataverse-Adresse laut Microsoft („“ = ohne Dataverse bzw. nicht prüfbar) */
  url: string;
  /** Environment hat laut Microsoft kein Dataverse */
  skipped: boolean;
  /** nicht prüfbar (Grund) */
  blind: string;
  /** Hinweis, z. B. abweichende Adresse im CoE */
  note: string;
}

/**
 * Dataverse des Environments live über die Verwaltungsschnittstelle (properties.linkedEnvironmentMetadata.instanceUrl) – die Adresse
 * im CoE kann fehlen (Dataverse nachträglich hinzugefügt, Sync ausstehend) oder veraltet sein (umbenannt). „Ohne Dataverse“ nur, wenn die
 * Antwort lesbar ist und keine Datenbank nennt; sonst „nicht prüfbar“.
 */
async function liveDataverse(factory: AadHttpClientFactory, env: IConnEnvRef, ctl: IScanControl): Promise<ILiveDataverse> {
  interface IMeta { instanceUrl?: string; resourceId?: string; uniqueName?: string; domainName?: string; instanceApiUrl?: string; instanceState?: string; version?: string }
  let p: { environmentSku?: string; isDefault?: boolean; linkedEnvironmentMetadata?: IMeta } | undefined;
  try {
    const raw = await getJson<{ properties?: typeof p }>(factory, POWERAPPS_RESOURCE,
      `${BAP_ENVIRONMENTS}/${encodeURIComponent(env.envId)}?api-version=2021-04-01`, ctl);
    p = raw && typeof raw === 'object' ? raw.properties : undefined;
  } catch (e) {
    if (e instanceof ConnScanStopped) {
      throw e;
    }
    return { url: '', skipped: false, blind: `Dataverse-Status nicht live prüfbar (${errText(e)})`, note: '' };
  }
  // wie DirectActionService.liveEnvironment: ohne Typ (bzw. Default-Kennzeichen) keine lesbaren Daten
  if (!p || typeof p !== 'object' || (!p.environmentSku && p.isDefault !== true)) {
    return { url: '', skipped: false, blind: 'Dataverse-Status nicht live prüfbar (keine lesbaren Environment-Daten)', note: '' };
  }
  const meta: IMeta = p.linkedEnvironmentMetadata && typeof p.linkedEnvironmentMetadata === 'object' ? p.linkedEnvironmentMetadata : {};
  const live = normalizeDataverseUrl(String(meta.instanceUrl || ''));
  if (!live) {
    const dbHint = [meta.resourceId, meta.uniqueName, meta.domainName, meta.instanceApiUrl, meta.instanceState, meta.version].some(v => !!String(v || '').trim());
    return dbHint
      ? { url: '', skipped: false, blind: 'Dataverse-Status nicht live prüfbar (Datenbank laut Microsoft vorhanden, aber ohne Adresse – z. B. noch in Bereitstellung)', note: '' }
      : { url: '', skipped: true, blind: '', note: '' };
  }
  const coeUrl = normalizeDataverseUrl(env.url);
  const note = !coeUrl ? `Dataverse laut Microsoft vorhanden (${live}), im CoE ohne Adresse – live geprüft`
    : lc(coeUrl) !== lc(live) ? `Dataverse-Adresse laut Microsoft ${live} (im CoE ${coeUrl}) – geprüft wurde die Live-Adresse` : '';
  return { url: live, skipped: false, blind: '', note };
}

interface IDataverseUse {
  /** connectionid (klein) → logische Namen der Verbindungsreferenzen */
  names: { [connection: string]: string[] };
  /** logischer Name (klein) → connectionid */
  logical: { [logicalName: string]: string };
  /** Connector (ohne „shared_“, '*' = alle) → Grund, warum dessen Verbindungen über Dataverse nicht sicher prüfbar sind */
  connectorUnknown: { [connector: string]: string };
  blind: string;
  /** Environment ohne Dataverse – Schritt entfällt */
  skipped: boolean;
  notes: string[];
}

/** Copilot-Agenten im Environment: present/none; missing = Tabelle „bot“ fehlt (404, keine Agenten); error = nicht lesbar (why). */
interface IAgents { state: 'present' | 'none' | 'missing' | 'error'; why: string }

async function agentsIn(svc: DataverseService): Promise<IAgents> {
  try {
    const r = await svc.raw<{ value?: unknown[] }>('bots?$select=botid&$top=1');
    return r && Array.isArray(r.value) ? { state: r.value.length > 0 ? 'present' : 'none', why: '' } : { state: 'error', why: 'unerwartete Antwort' };
  } catch (e) {
    if (e instanceof DataverseError && e.status === 404) {
      return { state: 'missing', why: '' };
    }
    return { state: 'error', why: errText(e) };
  }
}

/** Reichweiten eines Leserechts der angemeldeten Person (z. B. „Basic“, „Global“); global = organisationsweit (Global bzw. 3). */
interface IPrivilegeDepth { global: boolean; depths: string[] }

/**
 * Reichweite eines Privilegs der angemeldeten Person (RetrieveUserPrivilegeByPrivilegeName). Mit geringerer als organisationsweiter
 * Reichweite antwortet Dataverse nicht mit 403, sondern liefert nur die eigenen Zeilen bzw. die des Geschäftsbereichs – „leer“ hieße dann
 * nicht „keine“. Fehler werden weitergereicht.
 */
async function privilegeDepth(svc: DataverseService, userId: string, privilege: string): Promise<IPrivilegeDepth> {
  const priv = await svc.raw<{ RolePrivileges?: { Depth?: string | number }[] }>(
    `systemusers(${userId})/Microsoft.Dynamics.CRM.RetrieveUserPrivilegeByPrivilegeName(PrivilegeName='${privilege}')`);
  const list = priv && Array.isArray(priv.RolePrivileges) ? priv.RolePrivileges : [];
  const depths = list.map(p => String(!p || p.Depth === undefined || p.Depth === null ? '' : p.Depth).trim()).filter(d => !!d);
  return { global: depths.some(d => lc(d) === 'global' || d === '3'), depths: depths.filter((d, i) => depths.indexOf(d) === i) };
}

/** Verbindungsreferenzen im Dataverse des Environments (nur mit organisationsweiter Leseberechtigung vollständig). */
async function dataverseUse(factory: AadHttpClientFactory, env: IConnEnvRef, ctl: IScanControl): Promise<IDataverseUse> {
  const out: IDataverseUse = { names: {}, logical: {}, connectorUnknown: {}, blind: '', skipped: false, notes: [] };
  const live = await liveDataverse(factory, env, ctl);
  if (live.note) {
    out.notes.push(live.note);
  }
  if (live.blind) {
    out.blind = live.blind;
    return out;
  }
  if (live.skipped) {
    out.skipped = true;
    return out;
  }
  const svc = new DataverseService(factory, live.url, 1, DATAVERSE_TIMEOUT_MS);
  try {
    const me = await svc.whoAmI();
    if (!me || !me.UserId) {
      out.blind = 'Dataverse: angemeldete Person nicht ermittelbar';
      return out;
    }
    // Verbindungsreferenzen gehören einzelnen Benutzern: mit geringerer Reichweite fehlen Zeilen – das sähe fälschlich „ungenutzt“ aus
    const refReach = await privilegeDepth(svc, me.UserId, 'prvReadconnectionreference');
    if (!refReach.global) {
      out.blind = refReach.depths.length ? `${DV_NO_RIGHTS} – vorhandene Reichweite: ${refReach.depths.join(', ')}` : DV_NO_RIGHTS;
      return out;
    }
    // alle Verbindungsreferenzen – auch ohne feste Verbindung (zur Laufzeit gebunden, z. B. Copilot-Agenten mit Benutzer-Anmeldung);
    // dazu die Agenten und die Reichweite des Leserechts auf Agenten (nicht ermittelbar = eingeschränkt)
    const [res, agents, botReach] = await Promise.all([
      svc.queryAll('connectionreferences', ['connectionreferenceid', 'connectionreferencelogicalname', 'connectionid', 'connectorid'], undefined, 50000),
      agentsIn(svc),
      privilegeDepth(svc, me.UserId, 'prvReadbot').catch((e: unknown) => errText(e))
    ]);
    if (res.truncated) {
      out.blind = 'Dataverse: mehr als 50.000 Verbindungsreferenzen – nicht vollständig gelesen';
      return out;
    }
    const refConnectors: { [connector: string]: true } = {};
    res.records.forEach(r => {
      const id = lc(lastSeg(r.connectionid));
      const logical = String(r.connectionreferencelogicalname || r.connectionreferenceid || '');
      const connector = normConn(lastSeg(r.connectorid));
      refConnectors[connector || '*'] = true;
      if (id) {
        (out.names[id] = out.names[id] || []).push(logical);
        if (logical) {
          out.logical[lc(logical)] = id;
        }
      } else if (!out.connectorUnknown[connector || '*']) {
        out.connectorUnknown[connector || '*'] = `Verbindungsreferenz ${logical} ohne feste Verbindung – Connector-Ebene, nicht sicher prüfbar`;
      }
    });
    const markConnectors = (connectors: string[], reason: string): void => {
      connectors.forEach(c => {
        if (!out.connectorUnknown[c]) {
          out.connectorUnknown[c] = reason;
        }
      });
    };
    if (agents.state === 'error') {
      out.blind = `Copilot-Agenten im Environment nicht lesbar (${agents.why}) – Verbindungen der Benutzer nicht sicher prüfbar`;
      return out;
    }
    if (agents.state === 'missing') {
      return out; // Tabelle „bot“ gibt es im Environment nicht – keine Agenten
    }
    // Agenten mit Benutzer-Anmeldung arbeiten mit eigenen Verbindungen jeder Person (in keiner Referenz, keinem Flow, keiner App).
    // Ohne organisationsweite Leseberechtigung auf Agenten liefert Dataverse nur eigene Agenten bzw. die des Geschäftsbereichs: „keine
    // Agenten“ ist dann nicht sicher – wie „Agenten vorhanden, Zuordnung unbekannt“ behandeln. Verbindungsreferenzen sind organisationsweit
    // gelesen und nennen damit alle Connectoren der Agenten – das Environment wird deshalb nicht ganz „nicht prüfbar“.
    const partial = typeof botReach === 'string' ? `Reichweite nicht ermittelbar: ${botReach}`
      : !botReach.global ? `Reichweite ${botReach.depths.length ? botReach.depths.join(', ') : 'keine'}` : '';
    if (partial) {
      const why = `${AGENTS_PARTIAL} (${partial}) – Verbindungen der Benutzer nicht sicher prüfbar`;
      markConnectors(Object.keys(refConnectors), why);
      out.notes.push(`${why} (betrifft alle Connectoren aus Verbindungsreferenzen; organisationsweites Leserecht auf Copilot-Agenten fehlt)`);
      return out;
    }
    if (agents.state === 'present') {
      // Genau zuordenbar nur über die Beziehung Agent-Komponente ↔ Verbindungsreferenz – und nur mit organisationsweiter Leseberechtigung
      // auf Agent-Komponenten (sonst filtert Dataverse fremde Komponenten still weg). Ein leeres Ergebnis heißt nicht „kein Connector“:
      // dann wie ohne Zuordnung alle Connectoren der Verbindungsreferenzen.
      const [m, compGlobal] = await Promise.all([
        svc.queryAll('connectionreferences', ['connectionreferenceid', 'connectorid'], 'botcomponent_connectionreference/any(b:b.botcomponentid ne null)', 50000)
          .then(x => (x.truncated ? undefined : x.records.map(r => normConn(lastSeg(r.connectorid)) || '*')), () => undefined),
        privilegeDepth(svc, me.UserId, 'prvReadbotcomponent').then(d => d.global, () => false)
      ]);
      const mapped = compGlobal && m && m.length > 0 ? m : undefined;
      markConnectors(mapped || Object.keys(refConnectors), mapped ? `${AGENTS_UNKNOWN} (Connector in Verbindungsreferenzen von Agenten)` : AGENTS_UNKNOWN);
    }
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
    createdByMail: String(by.email || ''),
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
 * Einstufung einer nirgends verwendeten Verbindung nach Alter (jüngeres von Erstell- und Änderungsdatum) gegen die Frist
 * „Monate ohne Nutzung“ – undefined ohne lesbares Datum.
 */
function byAge(r: { created: string; modified: string }, months: number): { status: ConnUsage; reasons: string[] } | undefined {
  const times = [Date.parse(r.created), Date.parse(r.modified)].filter(t => !isNaN(t));
  if (!times.length) {
    return undefined;
  }
  const cutoff = new Date();
  cutoff.setMonth(cutoff.getMonth() - months);
  const last = times.reduce((m, t) => Math.max(m, t), 0);
  return last > cutoff.getTime()
    ? { status: 'recent', reasons: [`Nirgends verwendet, aber zuletzt geändert am ${dateText(last)} (jünger als ${months} Monate)`] }
    : { status: 'unused', reasons: ['In keinem Flow, keiner App und keiner Verbindungsreferenz verwendet'] };
}

/**
 * Zeile mit einer anderen Frist „Monate ohne Nutzung“ neu einstufen (ohne neue Prüfung): nur „nicht mehr genutzt“ und „ungenutzt, jung“
 * hängen von der Frist ab – alles andere bleibt. Vor dem Löschen prüft verifyConnections ohnehin frisch mit der aktuellen Frist.
 */
export function reclassify(row: IConnRow, months: number): IConnRow {
  if (row.status !== 'recent' && row.status !== 'unused') {
    return row;
  }
  const v = byAge(row, months);
  if (!v || (v.status === row.status && v.reasons[0] === row.reasons[0])) {
    return row;
  }
  return { ...row, status: v.status, reasons: v.reasons };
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
  const scan: IConnScan = { env, at: Date.now(), months: inactiveMonths, rows: [], notes: [], rules: SCAN_RULES };

  // 1. Verbindungen
  progress('Verbindungen werden gelesen …');
  const list = await getPaged<IRawConnection>(factory, POWERAPPS_RESOURCE, `${POWERAPPS_ADMIN}/${envSeg}/connections?${V2016}&$top=${CONN_LIMITS.connTop}`,
    POWERAPPS_BASE, CONN_LIMITS.connPages, CONN_LIMITS.connTop, ctl);
  // Dieselbe Verbindung kann beim Blättern mehrfach geliefert werden – nur einmal führen (sonst doppelte Zeilen und Zählungen)
  const seen: { [key: string]: true } = {};
  const all = list.items.filter(c => !!c && !!c.name).map(c => toRow(env, c)).filter(r => (seen[r.key] ? false : (seen[r.key] = true)));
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
  const [apps, flows, dv] = await Promise.all([appUsage(factory, envSeg, ctl), flowList(factory, envSeg, ctl), dataverseUse(factory, env, ctl)]);
  if (ctl.stop) {
    throw new ConnScanStopped();
  }
  const names: { [name: string]: INameUse } = {};
  const useOf = (n: string): INameUse => { const k = lc(lastSeg(n)); return (names[k] = names[k] || { flows: [], refs: [] }); };
  Object.keys(dv.names).forEach(n => { dv.names[n].forEach(l => useOf(n).refs.push(l)); });
  const invoker: { [connector: string]: string[] } = {};
  /** Connector → Grund, warum dessen Verbindungen nicht sicher prüfbar sind ('*' = alle) */
  const unresolved: { [connector: string]: string } = {};
  // Dataverse: Referenzen ohne feste Verbindung bzw. Copilot-Agenten (Verbindungen der Benutzer) – Connector-Ebene
  Object.keys(dv.connectorUnknown).forEach(c => { unresolved[c] = dv.connectorUnknown[c]; });
  const blind = [apps.blind, flows.blind, dv.blind].filter(b => !!b);

  // 3. Flows einzeln: nur, solange noch Verbindungen offen sind (nicht schon über App-Connector oder Verbindungsreferenz entschieden)
  const open = subject.filter(r => !names[lc(r.name)] && !apps.connectors[r.connector] && r.connector !== LOGICFLOWS);
  let checked = 0;
  let fetched = 0;
  if (!blind.length && open.length && flows.flows.length) {
    let fetch: IRawFlow[] = flows.flows;
    let known: { [flow: string]: ICoeFlowInfo } | undefined;
    /** Flows mit CoE-Connector-Liste, die seit dem CoE-Sync geändert wurden bzw. nicht vergleichbar sind – ihre CoE-Liste gilt nicht */
    const stale: { [flow: string]: true } = {};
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
          if (info && info.conns) {
            stale[lc(f.name)] = true;
          }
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
    /**
     * Flow nicht lesbar: nur bei nachweislich aktueller CoE-Angabe die dort genannten Connectors „nicht prüfbar“; ohne bzw. mit überholter
     * CoE-Angabe (seit dem Sync geändert – ein neu eingebauter Connector stünde nicht darin) das ganze Environment.
     */
    const notReadable = (f: IRawFlow, flowName: string, why: string): void => {
      const info = known && known[lc(f.name)];
      if (info && info.conns && !stale[lc(f.name)]) {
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
        fetched++;
        detail = await getJson<IRawFlow>(factory, FLOW_RESOURCE, `${FLOW_ADMIN}/${envSeg}/flows/${encodeURIComponent(String(f.name || ''))}?${V2016}`, ctl);
      } catch (e) {
        if (e instanceof ConnScanStopped) {
          return; // pool wirft nach dem Stopp
        }
        // Jeder Fehler – auch 404: der Flow stand Sekunden vorher in der Liste, „nicht gefunden“ ist kein Beweis für „gelöscht“
        // (z. B. Routing- oder Environment-Fehler). Es gilt die Regel für nicht lesbare Flows (eingegrenzt nur mit aktueller CoE-Angabe).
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
  if (!flows.blind) {
    scan.flowsRead = flows.flows.length;
    scan.flowsFetched = fetched;
  }

  // 4. Einstufen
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
      const v = byAge(r, inactiveMonths);
      status = v ? v.status : 'unknown';
      (v ? v.reasons : ['Erstell- und Änderungsdatum fehlen – nicht sicher prüfbar']).forEach(t => reasons.push(t));
    }
    return { ...r, status, reasons };
  });
  dv.notes.forEach(n => scan.notes.push(n));
  blind.forEach(b => scan.notes.push(b));
  if (dv.skipped) {
    scan.notes.push('Ohne Dataverse (laut Microsoft) – keine Verbindungsreferenzen zu prüfen');
  }
  return scan;
}

/**
 * Prüft die genannten Verbindungen eines Environments frisch (ohne Cache), so wie unmittelbar vor dem Löschen.
 * Unbekannte Namen kommen mit missing = true zurück. Nie „unused“, wenn eine Teilprüfung unvollständig war.
 * coe = CoE-Dataverse (Vorfilter für große Environments); ctl = Stopp (wirft dann ConnScanStopped).
 */
export async function verifyConnections(
  factory: AadHttpClientFactory, coe: DataverseService, env: IConnEnvRef, names: string[], inactiveMonths: number, ctl?: IScanControl
): Promise<IConnVerdict[]> {
  const wanted = names.filter(n => !!n);
  if (!wanted.length) {
    return [];
  }
  const scan = await scanEnvironment(factory, coe, env, inactiveMonths, { names: wanted, ctl });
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
  const seen: { [envId: string]: true } = {};
  return loadCoeEnvs(service).then(envs => envs
    .filter(e => !!e.name)
    // dasselbe Environment kann im CoE mehrfach stehen – nur einmal prüfen und zählen
    .filter(e => (seen[normEnv(e.name)] ? false : (seen[normEnv(e.name)] = true)))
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
let running: { [key: string]: { p: Promise<IConnScan>; ctl: IScanControl } } = {};
/** Zähler je Environment: nach dem Verwerfen (Löschen) darf eine noch laufende Prüfung den Zwischenspeicher nicht wieder füllen */
let epochs: { [key: string]: number } = {};
const cacheKey = (envId: string): string => `conn:${normEnv(envId)}`;

export function resetConnectionsCache(): void {
  if (job) {
    job.ctl.stop = true;
  }
  job = undefined;
  memCache = {};
  running = {};
  epochs = {};
  droppedAt = {};
  failures = {};
  freshAt = {};
  paused = {};
  lastRole = undefined;
  labelCache = undefined;
}

/**
 * Zwischengespeicherte Prüfung eines Environments – undefined, wenn keine oder zu alt. Gilt für jede Frist: die Ansicht stuft mit
 * reclassify lokal neu ein (die Frist entscheidet nur zwischen „nicht mehr genutzt“ und „ungenutzt, jung“).
 */
export async function cachedScan(envId: string): Promise<IConnScan | undefined> {
  const key = cacheKey(envId);
  const mem = memCache[key];
  if (mem && mem.rules === SCAN_RULES && Date.now() - mem.at < MODULE_TTL) {
    return mem;
  }
  const stored = await browserCacheGet<IConnScan | null>(key).catch(() => undefined);
  const v = stored && stored.value;
  if (v && v.rules === SCAN_RULES && Array.isArray(v.rows) && Array.isArray(v.notes) && Date.now() - v.at < BROWSER_TTL) {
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
  // Eine angehaltene Prüfung nicht mitbenutzen – sie endet mit „abgebrochen“ (eine andere Frist stört nicht: die Ansicht stuft neu ein)
  if (!current || current.ctl.stop) {
    const ctl = opts.ctl || { stop: false };
    const epoch = epochs[key] || 0;
    const p = scanEnvironment(factory, coe, env, inactiveMonths, { ctl, onProgress: opts.onProgress }).then(scan => {
      if ((epochs[key] || 0) === epoch) {
        memCache[key] = scan;
        browserCacheSet(key, scan).catch(() => undefined);
      }
      return scan;
    });
    const entry = { p, ctl };
    running[key] = entry;
    const clear = (): void => { if (running[key] === entry) { delete running[key]; } };
    p.then(clear, clear);
    return p;
  }
  return current.p;
}

/** Zwischenspeicher eines Environments verwerfen (nach dem Löschen). Vorher begonnene Prüfungen gelten danach als veraltet. */
export function dropConnectionCache(envId: string): void {
  const key = cacheKey(envId);
  epochs[key] = (epochs[key] || 0) + 1;
  droppedAt[key] = Date.now();
  delete memCache[key];
  delete running[key];
  delete failures[key];
  browserCacheSet(key, null).catch(() => undefined);
}

// ---------------------------------------------------------------------------------------------------------------
// Prüflauf eines Umfangs (ein Environment oder alle). Er gehört dem Modul, nicht der Ansicht: Wer „Verbindungen“ verlässt und
// zurückkommt, hängt sich an den laufenden Prüflauf an – nichts wird doppelt abgefragt, halb geprüfte Environments gehen nicht
// verloren. Anhalten nur über „Abbrechen“, „Aktualisieren“, einen anderen Umfang oder ohne aktive Admin-Rolle.
// ---------------------------------------------------------------------------------------------------------------

/** Fehlgeschlagene Prüfung eines Environments: wird so lange nicht automatisch wiederholt („Aktualisieren“ versucht es sofort) */
export const CONN_FAILURE_TTL = 15 * 60000;
/** Zeitpunkt der letzten Löschung je Environment */
let droppedAt: { [key: string]: number } = {};
/** Letzter Fehler je Environment (nur automatische Wiederholung bremsen) */
let failures: { [key: string]: { at: number; text: string } } = {};
/** In dieser Sitzung von einem Prüflauf frisch geprüfte Ergebnisse (Zeitpunkt) – gelten in der Anzeige nicht als „zwischengespeichert“ */
let freshAt: { [key: string]: number } = {};
/** Admin-Rolle beim letzten Start – ein Wechsel lässt gemerkte Fehler verfallen (sie kamen oft von der fehlenden Rolle) */
let lastRole: boolean | undefined;
/** Umfänge, deren Prüfung die Person abgebrochen hat: beim nächsten Öffnen nicht von selbst weiterprüfen (bis „Offene prüfen“/„Aktualisieren“) */
let paused: { [scope: string]: true } = {};

/** Abbruch durch die Person für diesen Umfang merken bzw. aufheben. */
export function pauseConnScope(scope: string, on: boolean): void {
  if (on) {
    paused[scope] = true;
  } else {
    delete paused[scope];
  }
}

/** Hat die Person die Prüfung dieses Umfangs abgebrochen? */
export function connScopePaused(scope: string): boolean {
  return !!paused[scope];
}

export interface IConnJobState {
  /** Umfang (Environment-ID oder „alle“) */
  scope: string;
  /** Environments, die dieser Lauf live prüft, und davon fertig */
  total: number;
  done: number;
  /** Fortschritt bei nur einem Environment */
  text: string;
  running: boolean;
}

/** Ereignis eines Prüflaufs: Ergebnis bzw. Fehler eines Environments; ohne envId nur Fortschritt */
export interface IConnJobEvent {
  envId?: string;
  scan?: IConnScan;
  error?: string;
}

interface IConnJob extends IConnJobState {
  ctl: IScanControl;
}

let job: IConnJob | undefined;
let listeners: Array<(ev: IConnJobEvent) => void> = [];

function emit(ev: IConnJobEvent): void {
  listeners.slice().forEach(l => {
    try {
      l(ev);
    } catch {
      // eine fehlerhafte Ansicht stoppt den Prüflauf nicht
    }
  });
}

/** Ergebnis vor der letzten Löschung in seinem Environment begonnen (veraltet)? */
export function scanOutdated(scan: IConnScan): boolean {
  return (droppedAt[cacheKey(scan.env.envId)] || 0) > scan.at;
}

/** Ergebnis stammt aus einem Prüflauf dieser Sitzung (nicht aus dem Zwischenspeicher eines früheren Besuchs)? */
export function scanIsFresh(scan: IConnScan): boolean {
  return freshAt[cacheKey(scan.env.envId)] === scan.at;
}

/** Hat ein Prüflauf dieser Sitzung inzwischen ein neueres Ergebnis geliefert (der gelesene Zwischenspeicher-Stand ist überholt)? */
export function scanSuperseded(scan: IConnScan): boolean {
  return (freshAt[cacheKey(scan.env.envId)] || 0) > scan.at;
}

/** Nur Modulspeicher, ohne IndexedDB (synchron): Ergebnisse, die ein Prüflauf fertig hat, während die Ansicht noch den Browser-Speicher las. */
export function memScanNow(envId: string): IConnScan | undefined {
  const mem = memCache[cacheKey(envId)];
  return mem && mem.rules === SCAN_RULES && Date.now() - mem.at < MODULE_TTL ? mem : undefined;
}

/** Gemerkter Fehler eines Environments (jünger als CONN_FAILURE_TTL), sonst undefined. */
export function connScanFailure(envId: string): string | undefined {
  const f = failures[cacheKey(envId)];
  return f && Date.now() - f.at < CONN_FAILURE_TTL ? f.text : undefined;
}

/** Gemerkte Fehler verwerfen (alle bzw. die genannten Environments). */
export function clearConnFailures(envIds?: string[]): void {
  if (!envIds) {
    failures = {};
    return;
  }
  envIds.forEach(id => { delete failures[cacheKey(id)]; });
}

/** Admin-Rolle melden: ändert sie sich, verfallen gemerkte Fehler. */
export function noteConnRole(active: boolean): void {
  if (lastRole !== undefined && lastRole !== active) {
    failures = {};
  }
  lastRole = active;
}

/** Stand des aktuellen Prüflaufs (auch eines beendeten) – undefined, wenn es keinen gibt. */
export function connJobState(): IConnJobState | undefined {
  return job ? { scope: job.scope, total: job.total, done: job.done, text: job.text, running: job.running } : undefined;
}

/** Läuft gerade ein Prüflauf für diesen Umfang? */
export function connJobRunning(scope: string): boolean {
  return !!job && job.running && job.scope === scope;
}

/** Prüflauf anhalten (Ergebnisse fertiger Environments bleiben im Zwischenspeicher). */
export function stopConnJob(): void {
  if (job && job.running) {
    job.ctl.stop = true;
    job.running = false;
    emit({});
  }
}

/** Ereignisse der Prüfläufe abonnieren; Rückgabe meldet ab (hält den Lauf nicht an). */
export function watchConnJob(fn: (ev: IConnJobEvent) => void): () => void {
  listeners.push(fn);
  return () => { listeners = listeners.filter(l => l !== fn); };
}

/** Neuen Prüflauf starten (ein laufender wird angehalten). Fertige Environments landen im Zwischenspeicher und als Ereignis. */
export function startConnJob(factory: AadHttpClientFactory, coe: DataverseService, scope: string, need: IConnEnvRef[], inactiveMonths: number): void {
  if (job) {
    job.ctl.stop = true;
    job.running = false;
  }
  const ctl: IScanControl = { stop: false };
  const mine: IConnJob = { scope, total: need.length, done: 0, text: need.length === 1 ? 'Verbindungen werden gelesen …' : '', running: need.length > 0, ctl };
  job = mine;
  const current = (): boolean => job === mine && !ctl.stop;
  emit({});
  if (!need.length) {
    return;
  }
  const single = need.length === 1;
  pool(need, CONN_LIMITS.envParallel, async e => {
    const key = cacheKey(e.envId);
    try {
      const scan = await scanAndCache(factory, coe, e, inactiveMonths, {
        ctl,
        onProgress: single ? t => { if (current()) { mine.text = t; emit({}); } } : undefined
      });
      // vor einer Löschung begonnene Prüfung: verwerfen (die Zeilen wurden inzwischen lokal entfernt bzw. frisch geprüft)
      if (current() && !scanOutdated(scan)) {
        delete failures[key];
        freshAt[key] = scan.at;
        emit({ envId: e.envId, scan });
      }
    } catch (err) {
      if (current() && !(err instanceof ConnScanStopped)) {
        const text = err instanceof Error && err.message ? err.message : String(err);
        failures[key] = { at: Date.now(), text };
        emit({ envId: e.envId, error: text });
      }
    } finally {
      if (current()) {
        mine.done++;
        emit({});
      }
    }
  }, ctl).then(() => undefined, () => undefined).then(() => {
    if (job === mine && mine.running) {
      mine.running = false;
      emit({});
    }
  });
}
