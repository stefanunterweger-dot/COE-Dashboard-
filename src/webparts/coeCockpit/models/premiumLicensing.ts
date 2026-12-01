import { MSGraphClientFactory, MSGraphClientV3 } from '@microsoft/sp-http';
import { IRecord } from './ITableConfig';
import { DataverseService } from '../services/DataverseService';
import { chooseManagedAttribute, environmentAttributes, managedValue } from './devEnvironments';
import { displayValue, formatNumber, rawValue } from '../utils/format';
import { graphGate, graphGet, graphHold, graphStatusOf, isAuthFailure, isTransient, LOW_PRIORITY, retryAfterFrom, waitAfterError } from '../utils/graphThrottle';

/**
 * „Betroffen ab Februar 2027“: Ab Februar 2027 öffnet eine App in einem Managed Environment nur noch für Personen mit
 * passender Premium-Lizenz (Power Apps Premium, Power Automate Premium oder Dynamics 365 Enterprise mit Power-Apps-Rechten).
 * Quelle: Microsoft Learn „Licensing requirements for managed environments“.
 *
 * Ermittelt werden ALLE Berechtigten der Apps in Managed Environments (Besitzer, Mitbesitzer, Benutzer, Mitglieder
 * freigegebener Gruppen) und – live über Microsoft Graph – ihre Lizenzen. Dazu, wer die App in den letzten 30 Tagen
 * geöffnet hat (CoE-Audit-Log).
 *
 * Ablauf (Tenant-Größe: Hunderte Environments, Zehntausende Personen): Alles, was nicht voneinander abhängt, läuft
 * parallel – Audit-Log, Pay-as-you-go und das Verzeichnis (Lizenz-SKUs + alle Benutzer) starten sofort, Apps und
 * Berechtigungen werden in Paketen parallel geladen (der Dataverse-Begrenzer je Host deckelt), Gruppen per Graph-$batch.
 */
export const PREMIUM_KEY = 'premium-2027';
export const PREMIUM_INFO_URL = 'https://learn.microsoft.com/en-us/power-platform/admin/managed-environment-licensing';
/** Microsoft nennt „ab Februar 2027“ (kein genauer Tag) – für den Countdown der 1. Februar. */
export const PREMIUM_DEADLINE = new Date(2027, 1, 1);
export const USAGE_DAYS = 30;
const CHUNK = 15;
const GRAPH_BATCH = 20;
const BATCH_RETRIES = 3;
const APP_LIMIT = 50000;
const ROLE_LIMIT = 100000;
/** Parallele Pakete für Apps, Berechtigungen und Nachschlagen im CoE (der Dataverse-Begrenzer je Host gilt zusätzlich). */
const DV_POOL = 6;
const PRINCIPAL_CHUNK = 25;
/** Ab so vielen Berechtigten wird die Tabelle „Power Platform Users“ einmal ganz gelesen statt in Paketen nachgeschlagen. */
const PRINCIPAL_FULL_TABLE = 2000;
const PRINCIPAL_TABLE_LIMIT = 500000;
/** Ab so vielen zu prüfenden Personen: Lizenzen aus dem Verzeichnis (subscribedSkus + alle Benutzer) statt je Person. */
const BULK_LICENSE_MIN = 1000;
const USER_PAGE_LIMIT = 500;
const GROUP_BATCH = 20;
/** Parallele $batch-Anfragen beim Auflösen der Gruppen – das Graph-Kontingent teilen sich alle SPFx-Lösungen des Tenants */
const GROUP_POOL = 2;
/** Parallele $batch-Anfragen bei der Lizenzprüfung je Person */
const LICENSE_POOL = 2;
/** Wiederholungen einer Verzeichnisseite (zusätzlich zu den Wiederholungen des Graph-SDK) */
const PAGE_RETRIES = 3;
/** Seiten (à 999 Mitglieder) je Gruppe – darüber wird gewarnt statt still abgeschnitten. */
const GROUP_PAGE_LIMIT = 300;

/** Service-Pläne, die laut Microsoft für Apps in Managed Environments genügen (Graph: servicePlanName). */
export const QUALIFYING_PLANS: { [plan: string]: 'premium' | 'trial' } = {
  POWERAPPS_PER_USER: 'premium', POWERAPPS_PER_USER_GCC: 'premium', POWERAPPS_P2: 'premium',
  FLOW_PER_USER: 'premium', FLOW_PER_USER_GCC: 'premium', FLOW_P2: 'premium', POWER_AUTOMATE_ATTENDED_RPA: 'premium',
  POWERAPPS_DYN_APPS: 'premium', POWERAPPS_DYN_P2: 'premium', FLOW_DYN_APPS: 'premium', FLOW_DYN_P2: 'premium',
  // Testversionen (Power Apps Plan 2 Trial). Nicht „FLOW_P2_VIRAL“: das ist „Power Automate Free“ (SKU FLOW_FREE) – keine Premium-Lizenz.
  POWERAPPS_P2_VIRAL: 'trial', FLOW_P2_VIRAL_REAL: 'trial'
};
/** Pro-App-Lizenzen (benutzerbezogen, deckt nur einzelne Apps). */
const PER_APP_PLANS = ['POWERAPPS_PER_APP', 'POWERAPPS_PER_APP_NEW', 'POWERAPPS_PER_APP_IW'];

const SKU_NAMES: { [sku: string]: string } = {
  POWERAPPS_PER_USER: 'Power Apps Premium', POWERAUTOMATE_ATTENDED_RPA: 'Power Automate Premium', FLOW_PER_USER: 'Power Automate pro Benutzer',
  POWERAPPS_VIRAL: 'Power Apps Plan 2 (Testversion)', POWERAPPS_DEV: 'Power Apps Developer Plan', FLOW_FREE: 'Power Automate Free',
  POWERAPPS_PER_APP: 'Power Apps pro App', POWERAPPS_PER_APP_NEW: 'Power Apps pro App',
  SPE_E3: 'Microsoft 365 E3', SPE_E5: 'Microsoft 365 E5', SPE_F1: 'Microsoft 365 F3', ENTERPRISEPACK: 'Office 365 E3', ENTERPRISEPREMIUM: 'Office 365 E5',
  STANDARDPACK: 'Office 365 E1', DESKLESSPACK: 'Office 365 F3', SPB: 'Microsoft 365 Business Premium', O365_BUSINESS_PREMIUM: 'Microsoft 365 Business Standard',
  POWER_BI_STANDARD: 'Power BI (kostenlos)', POWER_BI_PRO: 'Power BI Pro', DYN365_TEAM_MEMBERS: 'Dynamics 365 Team Members',
  DYN365_ENTERPRISE_SALES: 'Dynamics 365 Sales Enterprise', DYN365_ENTERPRISE_CUSTOMER_SERVICE: 'Dynamics 365 Customer Service Enterprise',
  DYN365_ENTERPRISE_PLAN1: 'Dynamics 365 Customer Engagement Plan', Microsoft_Teams_Premium: 'Teams Premium', TEAMS_EXPLORATORY: 'Teams Exploratory',
  Microsoft_365_Copilot: 'Microsoft 365 Copilot', Microsoft_Copilot_Studio_Viral_Trial: 'Copilot Studio (Testversion)',
  POWERAUTOMATE_UNATTENDED_RPA: 'Power Automate Process', POWER_BI_PREMIUM_PER_USER: 'Power BI Premium pro Benutzer',
  EMS: 'Enterprise Mobility + Security E3', EMSPREMIUM: 'Enterprise Mobility + Security E5', AAD_PREMIUM: 'Microsoft Entra ID P1', AAD_PREMIUM_P2: 'Microsoft Entra ID P2',
  VISIOCLIENT: 'Visio Plan 2', PROJECTPROFESSIONAL: 'Project Plan 3', PROJECTPREMIUM: 'Project Plan 5', SPE_F3: 'Microsoft 365 F3',
  O365_BUSINESS_ESSENTIALS: 'Microsoft 365 Business Basic', SMB_BUSINESS_PREMIUM: 'Microsoft 365 Business Premium', FLOW_FREE_ALL: 'Power Automate Free',
  CCIBOTS_PRIVPREV_VIRAL: 'Copilot Studio (Testversion)', DYN365_ENTERPRISE_P1_IW: 'Dynamics 365 P1 (Testversion)', MCOEV: 'Teams Phone',
  POWERAPPS_P2: 'Power Apps Plan 2', POWERAPPS_P1: 'Power Apps Plan 1', FLOW_P2: 'Power Automate Plan 2', FLOW_P1: 'Power Automate Plan 1',
  WINDOWS_STORE: 'Windows Store for Business', RIGHTSMANAGEMENT_ADHOC: 'Rights Management Adhoc', STREAM: 'Microsoft Stream (Testversion)'
};

export function skuName(sku: string): string {
  return SKU_NAMES[sku] || sku.replace(/_/g, ' ');
}

export type LicenseStatus = 'premium' | 'trial' | 'perApp' | 'none' | 'notfound' | 'unknown';

export const LICENSE_LABEL: { [k in LicenseStatus]: string } = {
  premium: 'Premium vorhanden',
  trial: 'Nur Testversion',
  perApp: 'Nur Pro-App-Lizenz',
  none: 'Ohne Premium-Lizenz',
  notfound: 'Konto nicht gefunden',
  unknown: 'Nicht geprüft'
};

/** Wie ist die Person berechtigt? (Einträge aus Gruppen sind je Gruppe und App EIN gemeinsames Objekt.) */
export interface IAccess { appId: string; role: string; via: string }

export interface IPremiumUser {
  /** Entra-Objekt-ID (falls bekannt) */
  id: string;
  upn: string;
  name: string;
  guest: boolean;
  access: IAccess[];
  /** App-Starts in den letzten 30 Tagen (alle Apps in Managed Environments) */
  launches: number;
  launchedApps: string[];
  license: LicenseStatus;
  licenses: string[];
}

export interface IPremiumApp {
  id: string;
  name: string;
  envId: string;
  envName: string;
  owner: string;
  tenantShared: boolean;
  /** Anzahl verschiedener Berechtigter */
  userCount: number;
  unlicensed: number;
  launches: number;
}

export interface IPremiumEnv {
  id: string;
  name: string;
  type: string;
  apps: number;
  /** Anzahl verschiedener Berechtigter */
  userCount: number;
  unlicensed: number;
  /** über Pay-as-you-go (Power Apps) abgedeckt – dann braucht niemand eine eigene Lizenz */
  payGo?: string;
}

export interface IPremiumData {
  envs: IPremiumEnv[];
  apps: IPremiumApp[];
  users: IPremiumUser[];
  /** nicht aufgelöste Gruppen (Mitglieder nicht lesbar) */
  unresolvedGroups: { id: string; name: string; size?: number }[];
  licenseState: 'ok' | 'consent' | 'forbidden' | 'error';
  licenseProblem?: string;
  groupState: 'ok' | 'forbidden' | 'none';
  usageAvailable: boolean;
  managedField: string;
  warnings: string[];
  loadedAt: Date;
  /** true = Pay-as-you-go-Abrechnungspläne nicht lesbar (z. B. ohne aktive Admin-Rolle) – nach einer Rollenaktivierung neu auswerten */
  payGoMissing?: boolean;
  /** Admin-Rolle war bei der Auswertung aktiv */
  payGoRole?: boolean;
}

export interface IPremiumOptions {
  managedField: string;
  onProgress?: (text: string) => void;
  /** Umgebungen mit Pay-as-you-go für Power Apps (envId → Planname), optional */
  payGo?: () => Promise<{ [envId: string]: string }>;
  /** Hinweise aus payGo (z. B. Liste abgeschnitten) – werden nach dem Abruf in die Warnungen übernommen */
  payGoWarnings?: string[];
  /** Admin-Rolle bei Start der Auswertung aktiv (wird im Ergebnis vermerkt) */
  roleActive?: boolean;
}

// ---------------------------------------------------------------------------------------------------------------
// Browser-Zwischenspeicher: IndexedDB (bleibt über das Neuladen der Seite erhalten), Rückfall Modulspeicher.
// Wird auch von „Lizenzen je Benutzer“ genutzt. Jeder Zugriff ist abgesichert – ohne IndexedDB (privates Fenster,
// gesperrte Website-Daten) bleibt nur der Modulspeicher.
// ---------------------------------------------------------------------------------------------------------------
const IDB_NAME = 'coe-cockpit-cache';
const IDB_STORE = 'entries';
let memoryCache: { [key: string]: { at: number; value: unknown } } = {};
let dbPromise: Promise<IDBDatabase | undefined> | undefined;
/**
 * Angemeldete Person – Teil jedes Schlüssels: Lizenzdaten einer Person dürfen nie bei einer anderen Anmeldung im selben
 * Browser erscheinen (die andere Person hat vielleicht gar keine Leserechte). Ohne gesetzte Person wird nichts gespeichert.
 */
let cacheUser = '';
export function setBrowserCacheUser(user: string): void {
  cacheUser = String(user || '').trim().toLowerCase();
}
const scoped = (key: string): string => `${cacheUser}|${key}`;

/** Zwischenspeicher leeren (Modulspeicher und IndexedDB) – z. B. in der Vorschau nach dem Umschalten von Berechtigungen. */
export function browserCacheClear(): Promise<void> {
  memoryCache = {};
  return openCacheDb().then(db => new Promise<void>(resolve => {
    if (!db) {
      resolve();
      return;
    }
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
      tx.onabort = () => resolve();
      tx.objectStore(IDB_STORE).clear();
    } catch {
      resolve();
    }
  }), () => undefined);
}

function openCacheDb(): Promise<IDBDatabase | undefined> {
  if (!dbPromise) {
    dbPromise = new Promise<IDBDatabase | undefined>(resolve => {
      let settled = false;
      const finish = (db?: IDBDatabase): void => {
        if (!settled) {
          settled = true;
          resolve(db);
        }
      };
      try {
        const idb = typeof window !== 'undefined' ? window.indexedDB : undefined;
        if (!idb) {
          finish(undefined);
          return;
        }
        const req = idb.open(IDB_NAME, 1);
        req.onupgradeneeded = () => {
          try {
            if (!req.result.objectStoreNames.contains(IDB_STORE)) {
              req.result.createObjectStore(IDB_STORE);
            }
          } catch {
            // Speicher nicht anlegbar – dann nur Modulspeicher
          }
        };
        req.onsuccess = () => {
          const db = req.result;
          db.onversionchange = () => { try { db.close(); } catch { /* egal */ } };
          finish(db);
        };
        req.onerror = () => finish(undefined);
        req.onblocked = () => finish(undefined);
        // Manche Browser antworten in privaten Fenstern nie
        window.setTimeout(() => finish(undefined), 3000);
      } catch {
        finish(undefined);
      }
    });
  }
  return dbPromise;
}

/** Eintrag aus dem Browser-Zwischenspeicher (mit Zeitpunkt des Speicherns) – undefined, wenn keiner da oder nicht lesbar. */
export function browserCacheGet<T>(rawKey: string): Promise<{ at: number; value: T } | undefined> {
  if (!cacheUser) {
    return Promise.resolve(undefined);
  }
  const key = scoped(rawKey);
  const mem = memoryCache[key];
  if (mem) {
    return Promise.resolve(mem as { at: number; value: T });
  }
  return openCacheDb().then(db => new Promise<{ at: number; value: T } | undefined>(resolve => {
    if (!db) {
      resolve(undefined);
      return;
    }
    try {
      const req = db.transaction(IDB_STORE, 'readonly').objectStore(IDB_STORE).get(key);
      req.onsuccess = () => {
        const v = req.result as { at?: number; value?: T } | undefined;
        if (v && typeof v.at === 'number' && v.value !== undefined) {
          const entry = { at: v.at, value: v.value };
          memoryCache[key] = entry;
          resolve(entry);
        } else {
          resolve(undefined);
        }
      };
      req.onerror = () => resolve(undefined);
    } catch {
      resolve(undefined);
    }
  }), () => undefined);
}

/** Im Browser-Zwischenspeicher ablegen (Fehler werden ignoriert – dann bleibt der Modulspeicher). */
export function browserCacheSet(rawKey: string, value: unknown): Promise<void> {
  if (!cacheUser) {
    return Promise.resolve();
  }
  const key = scoped(rawKey);
  const entry = { at: Date.now(), value };
  memoryCache[key] = entry;
  return openCacheDb().then(db => new Promise<void>(resolve => {
    if (!db) {
      resolve();
      return;
    }
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
      tx.onabort = () => resolve();
      tx.objectStore(IDB_STORE).put(entry, key);
    } catch {
      resolve();
    }
  }), () => undefined);
}

/** Letztes Ergebnis von „Betroffen ab Februar 2027“ je CoE und Managed-Spalte. */
export function premiumCacheKey(baseUrl: string, managedField: string): string {
  return `premium|${baseUrl.toLowerCase()}|${managedField}`;
}

// ---------------------------------------------------------------------------------------------------------------

function lc(v: unknown): string {
  return String(v === null || v === undefined ? '' : v).toLowerCase();
}

function chunks<T>(a: T[], n: number): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < a.length; i += n) {
    out.push(a.slice(i, i + n));
  }
  return out;
}

/** fn für alle Einträge mit höchstens size gleichzeitig; beim ersten Fehler werden keine neuen Einträge mehr begonnen. */
async function pool<T>(items: T[], size: number, fn: (item: T) => Promise<void>, ctl?: { stop: boolean }): Promise<void> {
  let i = 0;
  let failed = false;
  const worker = async (): Promise<void> => {
    while (i < items.length && !failed && !(ctl && ctl.stop)) {
      const item = items[i++];
      try {
        await fn(item);
      } catch (e) {
        failed = true;
        throw e;
      }
    }
  };
  const workers: Promise<void>[] = [];
  for (let k = 0; k < Math.min(size, items.length); k++) {
    workers.push(worker());
  }
  await Promise.all(workers);
}

function sleep(ms: number): Promise<void> {
  return new Promise<void>(resolve => setTimeout(resolve, ms));
}

interface IGraphErr { statusCode?: number; code?: string; message?: string }

/** Wartezeit aus „Retry-After“ einer $batch-Einzelantwort, sonst 2, 4, 8 s; höchstens 180 s (wie das Graph-SDK). */
function retryAfterMs(headers: { [h: string]: string } | undefined, attempt: number): number {
  return retryAfterFrom(headers, attempt);
}

/**
 * Lädt je Gruppe von Environments; wird das Zeilenlimit erreicht, wird die Gruppe Environment für Environment
 * neu geladen. Bleibt ein einzelnes Environment abgeschnitten, gibt es eine Warnung.
 */
async function loadComplete(part: string[], load: (ids: string[]) => Promise<{ records: IRecord[]; truncated: boolean }>,
  what: string, warnings: string[], take: (records: IRecord[]) => void): Promise<void> {
  const res = await load(part);
  if (!res.truncated) {
    take(res.records);
    return;
  }
  if (part.length === 1) {
    warnings.push(`${what}: In einem Environment gibt es mehr Einträge als ausgewertet werden können – die Zahlen sind unvollständig.`);
    take(res.records);
    return;
  }
  for (let i = 0; i < part.length; i++) {
    await loadComplete([part[i]], load, what, warnings, take);
  }
}

function errorText(e: unknown): string {
  return (typeof e === 'object' && e !== null && (e as IGraphErr).message) || String(e);
}

/** Lizenzstatus aus den licenseDetails einer Person. */
export function classifyLicenses(details: { skuPartNumber?: string; servicePlans?: { servicePlanName?: string; provisioningStatus?: string }[] }[]): { status: LicenseStatus; names: string[] } {
  let best: LicenseStatus = 'none';
  const names: string[] = [];
  const seen: { [name: string]: boolean } = {};
  details.forEach(d => {
    if (d.skuPartNumber) {
      const n = skuName(d.skuPartNumber);
      if (!seen[n]) {
        seen[n] = true;
        names.push(n);
      }
    }
    (d.servicePlans || []).forEach(p => {
      const name = String(p.servicePlanName || '').toUpperCase();
      const active = !p.provisioningStatus || /^(success|pendingactivation|pendingprovisioning)$/i.test(p.provisioningStatus);
      if (!active) {
        return;
      }
      const q = QUALIFYING_PLANS[name];
      if (q === 'premium') {
        best = 'premium';
      } else if (q === 'trial' && best !== 'premium') {
        best = 'trial';
      } else if (PER_APP_PLANS.indexOf(name) >= 0 && best === 'none') {
        best = 'perApp';
      }
    });
  });
  return { status: best, names };
}

// ---------- Verzeichnis: Lizenz-SKUs (subscribedSkus) + alle Benutzer mit zugewiesenen Lizenzen ----------
interface ISubscribedSku { skuId?: string; skuPartNumber?: string; servicePlans?: { servicePlanId?: string; servicePlanName?: string }[] }
interface IDirUser { id?: string; userPrincipalName?: string; assignedLicenses?: { skuId?: string; disabledPlans?: string[] }[] }
interface IDirectory {
  skus: { [skuId: string]: { part: string; plans: { id: string; name: string }[] } };
  byId: { [id: string]: IDirUser };
  byUpn: { [upn: string]: IDirUser };
  /** alle Benutzer gelesen – wer fehlt, hat kein Konto („Konto nicht gefunden“) */
  complete: boolean;
  /** unvollständig wegen eines Fehlers: Statuscode (0 = keine Antwort) und Meldung */
  failStatus?: number;
  failMessage?: string;
}

/**
 * Liest einmal /subscribedSkus (Service-Pläne je SKU) und alle Benutzer mit assignedLicenses (Seiten à 999).
 * Ohne subscribedSkus (Berechtigung fehlt) undefined – dann wird je Person geprüft. ctl.stop bricht nach der laufenden Seite ab.
 */
async function loadDirectory(graph: MSGraphClientV3, ctl: { stop: boolean; users: number; done: boolean; onPage: () => void }): Promise<IDirectory | undefined> {
  const failed = (e: unknown): IDirectory => ({ skus: {}, byId: {}, byUpn: {}, complete: false, failStatus: graphStatusOf(e), failMessage: (e as IGraphErr).message || String(e) });
  let skuRes: { value?: ISubscribedSku[] };
  try {
    skuRes = await graphGet(() => graph.api('/subscribedSkus').version('v1.0').get() as Promise<{ value?: ISubscribedSku[] }>, { retries: PAGE_RETRIES, stopped: () => ctl.stop });
  } catch (e) {
    if (e && (e as { stopped?: boolean }).stopped) {
      return { skus: {}, byId: {}, byUpn: {}, complete: false };
    }
    // gedrosselt, Dienst gestört oder Anmeldung/Zustimmung fehlt: unvollständig (keine Einzelprüfung bei vielen Personen);
    // sonst fehlt die Berechtigung für subscribedSkus („Organization.Read.All“) – dann wird je Person geprüft
    return isTransient(graphStatusOf(e)) || isAuthFailure(e) ? failed(e) : undefined;
  }
  const dir: IDirectory = { skus: {}, byId: {}, byUpn: {}, complete: false };
  (skuRes.value || []).forEach(s => {
    const id = lc(s.skuId);
    if (id) {
      dir.skus[id] = { part: String(s.skuPartNumber || ''), plans: (s.servicePlans || []).map(p => ({ id: lc(p.servicePlanId), name: String(p.servicePlanName || '') })) };
    }
  });
  let url: string | undefined = '/users?$select=id,userPrincipalName,assignedLicenses&$top=999';
  for (let n = 0; url && n < USER_PAGE_LIMIT && !ctl.stop; n++) {
    let page: { value?: IDirUser[]; '@odata.nextLink'?: string };
    // Seite bei Drosselung bzw. Serverfehlern erneut lesen (gemeinsame Pause) – nicht auf Einzelprüfungen ausweichen
    try {
      const pageUrl = url;
      page = await graphGet(() => graph.api(pageUrl).version('v1.0').get() as Promise<{ value?: IDirUser[]; '@odata.nextLink'?: string }>,
        { retries: PAGE_RETRIES, stopped: () => ctl.stop });
    } catch (e) {
      if (!(e && (e as { stopped?: boolean }).stopped)) {
        dir.failStatus = graphStatusOf(e);
        dir.failMessage = (e as IGraphErr).message || String(e);
      }
      return dir; // unvollständig – siehe Lizenzprüfung (keine Einzelprüfung bei vielen Personen)
    }
    const value = page.value || [];
    for (let i = 0; i < value.length; i++) {
      const u = value[i];
      if (u.id) {
        dir.byId[lc(u.id)] = u;
      }
      if (u.userPrincipalName) {
        dir.byUpn[lc(u.userPrincipalName)] = u;
      }
    }
    ctl.users += value.length;
    ctl.onPage();
    url = page['@odata.nextLink'];
  }
  dir.complete = !url && !ctl.stop;
  return dir;
}

interface IMember { id?: string; userPrincipalName?: string; displayName?: string; mail?: string }
interface IBatchResponse { id: string; status: number; headers?: { [h: string]: string }; body?: { value?: unknown[]; '@odata.nextLink'?: string; error?: { message?: string } } }

/** Folgelink für eine $batch-Einzelanfrage: relativ zur Graph-Version. */
function batchUrl(next: string): string {
  return next.replace(/^https:\/\/[^/]+\/v1\.0/i, '');
}

export async function loadPremiumImpact(service: DataverseService, graphFactory: MSGraphClientFactory | undefined, opts: IPremiumOptions): Promise<IPremiumData> {
  const dirCtl = { stop: false, users: 0, done: false, onPage: () => { /* wird gesetzt */ } };
  /** Ende des Laufs (Erfolg oder Abbruch): Rollen-Pakete und Audit-Zeiträume nicht weiter laden */
  const runCtl = { stop: false };
  try {
    return await loadImpact(service, graphFactory, opts, dirCtl, runCtl);
  } finally {
    runCtl.stop = true;
    dirCtl.stop = true; // Verzeichnis im Hintergrund nicht weiterlesen (Fehler oder nicht mehr gebraucht)
  }
}

async function loadImpact(service: DataverseService, graphFactory: MSGraphClientFactory | undefined, opts: IPremiumOptions,
  dirCtl: { stop: boolean; users: number; done: boolean; onPage: () => void }, runCtl: { stop: boolean }): Promise<IPremiumData> {
  const warnings: string[] = [];
  // Fortschritt: aktueller Schritt plus parallel laufende Teile
  let stage = '';
  const bg: { auditDone: number; auditTotal: number } = { auditDone: 0, auditTotal: 0 };
  const report = (): void => {
    if (!opts.onProgress) {
      return;
    }
    const extra: string[] = [];
    if (bg.auditTotal) {
      extra.push(`App-Starts: ${formatNumber(bg.auditDone)} von ${formatNumber(bg.auditTotal)} Zeiträumen`);
    }
    if (dirCtl.users && !dirCtl.stop && !dirCtl.done) {
      extra.push(`${formatNumber(dirCtl.users)} Benutzerkonten gelesen`);
    }
    opts.onProgress(extra.length ? `${stage} (parallel: ${extra.join(' · ')})` : stage);
  };
  dirCtl.onPage = report;
  const progress = (t: string): void => {
    stage = t;
    report();
  };

  // ---------- Sofort und parallel: Graph-Client, Verzeichnis, Audit-Log, Pay-as-you-go ----------
  const lic: { state: IPremiumData['licenseState']; problem?: string } = { state: 'ok' };
  const graphP: Promise<MSGraphClientV3 | undefined> = graphFactory
    ? graphFactory.getClient('3').then(g => g as MSGraphClientV3, (e: Error) => {
      lic.state = 'consent';
      lic.problem = e && e.message ? e.message : String(e);
      return undefined;
    })
    : Promise.resolve(undefined);
  if (!graphFactory) {
    lic.state = 'error';
    lic.problem = 'Microsoft Graph ist nicht verfügbar.';
  }
  // Verzeichnis vorsorglich laden: bei vielen Personen viel schneller als licenseDetails je Person
  const dirP: Promise<IDirectory | undefined> = graphP
    .then(g => (g ? loadDirectory(g, dirCtl) : undefined))
    .then(d => { dirCtl.done = true; return d; }, () => { dirCtl.done = true; return undefined; });
  const since = new Date(Date.now() - USAGE_DAYS * 86400000).toISOString();
  // Zeitraum: bei mehr als 50.000 Einträgen wird er aufgeteilt (vollständige Zählung statt Stichprobe)
  const pairsP: Promise<{ pairs?: { a: string; b: string; n: number }[]; error?: string }> = service.getGroupedPairs(
    'admin_auditlog', 'admin_userupn', '_admin_applookup_value', "admin_operation eq 'LaunchPowerApp'",
    { field: 'admin_creationtime', from: new Date(since), to: new Date(Date.now() + 86400000) },
    (done, total) => { bg.auditDone = done; bg.auditTotal = total; report(); }, runCtl
  ).then(pairs => ({ pairs }), (e: Error) => ({ error: e && e.message ? e.message : String(e) }));
  // „Verweigert“ (401/403) heißt hier: Rolle fehlt – nur dann lohnt nach einer Rollenaktivierung eine Neuauswertung;
  // andere Fehler (Freigabe fehlt, Drosselung, Dienst gestört) werden mit ihrer eigenen Meldung genannt
  let payGoMissing = false;
  let payGoProblem = '';
  const payGoP: Promise<{ [envId: string]: string }> = opts.payGo
    ? opts.payGo().catch((e: unknown) => {
      const err = (e || {}) as { kind?: string; status?: number; message?: string };
      if (err.kind === 'forbidden' || err.status === 401 || err.status === 403) {
        payGoMissing = true;
      } else {
        payGoProblem = err.message || String(e);
      }
      return {};
    })
    : Promise.resolve({});

  // ---------- 1. Managed Environments (gleiche Spalte wie „Betroffen ab 15.12.“) ----------
  progress('Managed Environments werden ermittelt …');
  const attrs = await environmentAttributes(service);
  const managedAttr = chooseManagedAttribute(attrs, opts.managedField);
  if (!managedAttr) {
    throw new Error('Im CoE-Inventar gibt es keine Spalte für den Managed-Status (Webpart-Einstellungen → Betroffen ab 15.12. → Spalte mit dem Managed-Status).');
  }
  const typeField = attrs.some(a => a.logicalName === 'admin_environmentsku') ? 'admin_environmentsku' : 'admin_environmenttype';
  const envRes = await service.queryAll('admin_environments', ['admin_environmentid', 'admin_displayname', typeField, managedAttr.selectName], 'admin_environmentdeleted ne true', 50000);
  if (envRes.truncated) {
    warnings.push('Mehr als 50.000 Environments im CoE – nur die ersten 50.000 wurden ausgewertet, die Zahlen sind unvollständig.');
  }
  const envById: { [id: string]: IRecord } = {};
  envRes.records.forEach(r => {
    if (managedValue(r, managedAttr.selectName) === true) {
      envById[lc(r.admin_environmentid)] = r;
    }
  });
  const envIds = Object.keys(envById);
  const envChunks = chunks(envIds, CHUNK);

  // ---------- 2. + 3. Apps und Berechtigungen – beide je Env-Paket, parallel ----------
  let chunksDone = 0;
  const chunkProgress = (): void => progress(`${formatNumber(envIds.length)} Managed Environments: Apps und Berechtigungen werden geladen … ${formatNumber(chunksDone)} von ${formatNumber(envChunks.length * 2)} Paketen`);
  chunkProgress();

  const apps: { [id: string]: IPremiumApp } = {};
  let sharedColumn = true; // admin_appsharedwithtenant gibt es nicht in jeder CoE-Version
  const appCols = ['admin_appid', 'admin_displayname', '_admin_appenvironment_value', '_admin_appowner_value'];
  const loadApps = async (part: string[]): Promise<{ records: IRecord[]; truncated: boolean }> => {
    const filter = `admin_appdeleted ne true and (${part.map(id => `_admin_appenvironment_value eq ${id}`).join(' or ')})`;
    if (sharedColumn) {
      try {
        return await service.queryAll('admin_apps', appCols.concat(['admin_appsharedwithtenant']), filter, APP_LIMIT);
      } catch (e) {
        // nur bei fehlender Spalte ohne sie wiederholen – nicht bei Drosselung oder Serverfehlern (doppelte Last)
        if (!/admin_appsharedwithtenant/i.test(errorText(e))) {
          throw e;
        }
        sharedColumn = false;
      }
    }
    return service.queryAll('admin_apps', appCols, filter, APP_LIMIT);
  };
  const takeApps = (records: IRecord[]): void => {
    records.forEach(r => {
      const id = lc(r.admin_appid);
      const envId = lc(r._admin_appenvironment_value);
      apps[id] = {
        id, name: displayValue(r, 'admin_displayname') || id, envId,
        envName: envById[envId] ? displayValue(envById[envId], 'admin_displayname') : displayValue(r, '_admin_appenvironment_value'),
        owner: displayValue(r, '_admin_appowner_value'), tenantShared: r.admin_appsharedwithtenant === true,
        userCount: 0, unlicensed: 0, launches: 0
      };
    });
  };

  // Berechtigungen gleich kompakt ablegen (Rohdatensätze nicht aufheben)
  const ROLE: { [k: string]: string } = { owner: 'Besitzer', canedit: 'Mitbesitzer', canview: 'Benutzer', canviewwithshare: 'Benutzer' };
  const roles: { app: string; pid: string; role: string }[] = [];
  const roleName: { [pid: string]: string } = {}; // Anzeigename des Berechtigten laut Rollen-Datensatz (falls nicht nachschlagbar)
  let roleChunksFailed = 0;
  let roleError = '';
  const loadRoles = (part: string[]): Promise<{ records: IRecord[]; truncated: boolean }> => service.queryAll('admin_powerplatformuserroles',
    ['_admin_app_value', '_admin_powerplatformuser_value', 'admin_rolename'],
    `statecode eq 0 and _admin_app_value ne null and (${part.map(id => `_admin_environment_value eq ${id}`).join(' or ')})`, ROLE_LIMIT);
  const takeRoles = (records: IRecord[]): void => {
    for (let i = 0; i < records.length; i++) {
      const r = records[i];
      const pid = lc(r._admin_powerplatformuser_value);
      if (pid && roleName[pid] === undefined) {
        roleName[pid] = displayValue(r, '_admin_powerplatformuser_value');
      }
      roles.push({ app: lc(r._admin_app_value), pid, role: ROLE[lc(r.admin_rolename)] || String(r.admin_rolename || 'Benutzer') });
    }
  };

  await Promise.all([
    pool(envChunks, DV_POOL, async part => {
      await loadComplete(part, loadApps, 'Apps', warnings, takeApps);
      chunksDone++;
      chunkProgress();
    }, runCtl),
    pool(envChunks, DV_POOL, async part => {
      try {
        await loadComplete(part, loadRoles, 'Berechtigungen', warnings, takeRoles);
      } catch (e) {
        // weiter mit den übrigen Paketen (früher: Abbruch – dann fehlten alle folgenden Environments)
        roleChunksFailed++;
        roleError = roleError || errorText(e);
      }
      chunksDone++;
      chunkProgress();
    }, runCtl)
  ]);
  if (roleChunksFailed) {
    warnings.push(`Berechtigungen konnten nicht vollständig geladen werden: ${roleError}`);
  }
  const appIds = Object.keys(apps);

  // ---------- 3b. Berechtigte im CoE nachschlagen (Person, Gruppe oder „gesamter Tenant“) ----------
  const seenPrincipal: { [id: string]: boolean } = {};
  const principalIds: string[] = [];
  roles.forEach(r => {
    if (r.pid && !seenPrincipal[r.pid]) {
      seenPrincipal[r.pid] = true;
      principalIds.push(r.pid);
    }
  });
  const principals: { [id: string]: IRecord } = {};
  // Nicht lesbare Berechtigte: ob Person, Gruppe oder „gesamter Tenant“, ist unbekannt – nicht als Person zählen
  const lookupFailed: { [id: string]: boolean } = {};
  let lookupError = '';
  const principalCols = ['admin_powerplatformuserid', 'admin_displayname', 'admin_type', 'admin_userprincipalname', 'admin_useremail', 'admin_userisguest', 'admin_groupsize'];
  let toLookUp = principalIds;
  // Viele Berechtigte: die ganze Tabelle einmal lesen – aber nur, wenn sie nicht viel größer ist als die Zahl der
  // Berechtigten (eine Seite à 5.000 Zeilen kostet etwa so viel wie 300 Berechtigte in Paketen bei 6 parallel)
  let wholeTable = false;
  if (principalIds.length > PRINCIPAL_FULL_TABLE) {
    const rows = await service.getCount('admin_powerplatformuser').catch(() => undefined);
    wholeTable = !!rows && (rows.atLeast ? principalIds.length > 18000 : principalIds.length * 3 > rows.value);
  }
  if (wholeTable) {
    progress(`${formatNumber(principalIds.length)} Berechtigte werden im CoE nachgeschlagen (gesamte Tabelle) …`);
    try {
      const all = await service.queryAll('admin_powerplatformusers', principalCols, undefined, PRINCIPAL_TABLE_LIMIT);
      all.records.forEach(p => {
        const id = lc(p.admin_powerplatformuserid);
        if (seenPrincipal[id]) {
          principals[id] = p;
        }
      });
      // Vollständig gelesen: wer fehlt, ist nicht im CoE (wie beim Nachschlagen in Paketen). Sonst den Rest nachschlagen.
      toLookUp = all.truncated ? principalIds.filter(id => !principals[id]) : [];
    } catch {
      toLookUp = principalIds; // Rückfall: in Paketen
    }
  }
  if (toLookUp.length) {
    const parts = chunks(toLookUp, PRINCIPAL_CHUNK);
    let partsDone = 0;
    progress(`${formatNumber(toLookUp.length)} Berechtigte werden im CoE nachgeschlagen …`);
    await pool(parts, DV_POOL, async part => {
      const rows = await service.query('admin_powerplatformusers', principalCols,
        part.map(id => `admin_powerplatformuserid eq ${id}`).join(' or '), 100).catch((e: Error) => {
          part.forEach(id => { lookupFailed[id] = true; });
          lookupError = lookupError || e.message;
          return [] as IRecord[];
        });
      rows.forEach(p => { principals[lc(p.admin_powerplatformuserid)] = p; });
      partsDone++;
      if (partsDone % 10 === 0 || partsDone === parts.length) {
        progress(`${formatNumber(toLookUp.length)} Berechtigte werden im CoE nachgeschlagen … ${formatNumber(Math.min(toLookUp.length, partsDone * PRINCIPAL_CHUNK))} erledigt`);
      }
    });
  }
  const failedPrincipals = Object.keys(lookupFailed).filter(id => !principals[id]).length;
  if (failedPrincipals) {
    warnings.push(`${failedPrincipals} Berechtigte konnten nicht aus dem CoE gelesen werden (Person, Gruppe oder gesamter Tenant unbekannt) – ` +
      `sie sind nicht mitgezählt, die Zahlen sind deshalb unvollständig. Bitte „Aktualisieren“. (${lookupError})`);
  }

  const users: { [key: string]: IPremiumUser } = {};
  const userFor = (id: string, upn: string, name: string, guest: boolean): IPremiumUser => {
    const key = (upn || id).toLowerCase();
    if (!users[key]) {
      users[key] = { id, upn, name: name || upn || id, guest, access: [], launches: 0, launchedApps: [], license: 'unknown', licenses: [] };
    } else if (!users[key].id && id) {
      users[key].id = id;
    }
    return users[key];
  };
  const groups: { [id: string]: { name: string; size?: number; apps: { appId: string; role: string }[] } } = {};
  roles.forEach(r => {
    if (!apps[r.app]) {
      return;
    }
    const p = principals[r.pid];
    if (!p && lookupFailed[r.pid]) {
      return;
    }
    const type = lc(p ? p.admin_type : '');
    if (/group/.test(type)) {
      const g = groups[r.pid] = groups[r.pid] || { name: p ? displayValue(p, 'admin_displayname') : r.pid, size: p && p.admin_groupsize ? Number(p.admin_groupsize) : undefined, apps: [] };
      g.apps.push({ appId: r.app, role: r.role });
      return;
    }
    if (/tenant/.test(type)) {
      apps[r.app].tenantShared = true;
      return;
    }
    const upn = p ? (rawValue(p, 'admin_userprincipalname') || rawValue(p, 'admin_useremail')) : '';
    const u = userFor(r.pid, upn, p ? displayValue(p, 'admin_displayname') : (roleName[r.pid] || ''), !!p && p.admin_userisguest === true);
    u.access.push({ appId: r.app, role: r.role, via: 'direkt' });
  });
  roles.length = 0; // Speicher freigeben

  // ---------- 4. Gruppen auflösen (Graph, GroupMember.Read.All) – $batch mit 20 Gruppen je Anfrage ----------
  const graph = await graphP;
  const unresolvedGroups: IPremiumData['unresolvedGroups'] = [];
  let groupState: IPremiumData['groupState'] = Object.keys(groups).length ? 'ok' : 'none';
  const groupIds = Object.keys(groups);
  if (groupIds.length) {
    progress(`Mitglieder von ${groupIds.length} Gruppe(n) werden gelesen …`);
    const failed: { [gid: string]: boolean } = {};
    const capped: string[] = [];
    if (!graph) {
      groupIds.forEach(gid => { failed[gid] = true; });
    } else {
      // Zugriffe je Gruppe einmal anlegen – alle Mitglieder teilen dieselben Objekte (spart bei großen Gruppen viel Speicher)
      const groupAccess: { [gid: string]: IAccess[] } = {};
      groupIds.forEach(gid => {
        const g = groups[gid];
        groupAccess[gid] = g.apps.map(a => ({ appId: a.appId, role: a.role, via: `Gruppe „${g.name}“` }));
      });
      const addMembers = (gid: string, members: IMember[]): void => {
        const acc = groupAccess[gid];
        for (let i = 0; i < members.length; i++) {
          const m = members[i];
          const u = userFor(lc(m.id), m.userPrincipalName || m.mail || '', m.displayName || '', /#ext#/i.test(m.userPrincipalName || ''));
          for (let k = 0; k < acc.length; k++) {
            u.access.push(acc[k]);
          }
        }
      };
      let groupsDone = 0;
      let queue: { gid: string; url: string; page: number; attempt: number }[] = groupIds.map(gid => ({
        gid, url: `/groups/${gid}/transitiveMembers/microsoft.graph.user?$select=id,userPrincipalName,displayName,mail&$top=999`, page: 0, attempt: 0
      }));
      // Runde für Runde: erste Seiten aller Gruppen, dann die Folgeseiten großer Gruppen
      while (queue.length && (groupState as IPremiumData['groupState']) !== 'forbidden') {
        const round = queue;
        queue = [];
        await pool(chunks(round, GROUP_BATCH), GROUP_POOL, async part => {
          if (groupState === 'forbidden') {
            part.forEach(r => { failed[r.gid] = true; });
            return;
          }
          let wait = 0;
          let throttled = false;
          const retry = (r: { gid: string; url: string; page: number; attempt: number }, headers?: { [h: string]: string }): void => {
            if (r.attempt < BATCH_RETRIES) {
              queue.push({ gid: r.gid, url: r.url, page: r.page, attempt: r.attempt + 1 });
              wait = Math.max(wait, retryAfterMs(headers, r.attempt));
            } else {
              failed[r.gid] = true;
            }
          };
          await graphGate();
          let res: { responses?: IBatchResponse[] };
          try {
            res = await graph.api('/$batch').version('v1.0').post({
              // niedrige Priorität: bei Drosselung zuerst abgewiesen, interaktive Abfragen anderer Lösungen kommen eher durch
              requests: part.map((r, i) => ({ id: String(i), method: 'GET', url: r.url, headers: LOW_PRIORITY }))
            }) as { responses?: IBatchResponse[] };
          } catch (e) {
            const status = graphStatusOf(e);
            if (status === 403 || status === 401) {
              groupState = 'forbidden';
              part.forEach(r => { failed[r.gid] = true; });
              return;
            }
            // ganzer Batch gedrosselt bzw. Serverfehler: alle Gruppen dieses Pakets später erneut
            part.forEach(r => retry(r));
            if (status === 429) {
              wait = Math.max(wait, waitAfterError(e, 0));
              graphHold(wait);
            }
            if (wait) {
              await sleep(wait);
            }
            return;
          }
          const answered: { [id: string]: boolean } = {};
          (res.responses || []).forEach(resp => {
            const r = part[Number(resp.id)];
            if (!r) {
              return;
            }
            answered[resp.id] = true;
            if (resp.status === 200) {
              const body = resp.body || {};
              addMembers(r.gid, (body.value || []) as IMember[]);
              const next = body['@odata.nextLink'];
              if (next && r.page + 1 < GROUP_PAGE_LIMIT) {
                queue.push({ gid: r.gid, url: batchUrl(next), page: r.page + 1, attempt: 0 });
              } else {
                if (next) {
                  capped.push(groups[r.gid].name);
                }
                groupsDone++;
              }
            } else if (resp.status === 429 || resp.status >= 500) {
              throttled = throttled || resp.status === 429;
              retry(r, resp.headers);
            } else {
              if (resp.status === 403 || resp.status === 401) {
                groupState = 'forbidden';
              }
              failed[r.gid] = true;
            }
          });
          part.forEach((r, i) => { if (!answered[String(i)]) { retry(r); } });
          // gedrosselt: ALLE Stränge pausieren (gemeinsame Pause), nicht nur dieser
          if (throttled) {
            graphHold(wait);
          }
          if (wait) {
            await sleep(wait);
          }
        });
        progress(`Mitglieder von ${groupIds.length} Gruppe(n) werden gelesen … ${formatNumber(groupsDone)} fertig`);
      }
      queue.forEach(r => { failed[r.gid] = true; });
    }
    groupIds.forEach(gid => {
      if (failed[gid]) {
        unresolvedGroups.push({ id: gid, name: groups[gid].name, size: groups[gid].size });
      }
    });
    if (capped.length) {
      warnings.push(`${capped.length} Gruppe(n) mit mehr als ${formatNumber(GROUP_PAGE_LIMIT * 999)} Mitgliedern wurden nicht vollständig gelesen (${capped.slice(0, 3).join(', ')}) – die Zahlen sind unvollständig.`);
    }
  }

  // ---------- 5. Wer hat die Apps in den letzten 30 Tagen geöffnet? (CoE-Audit-Log, läuft seit Beginn parallel) ----------
  progress('App-Starts der letzten 30 Tage werden ausgewertet …');
  let usageAvailable = false;
  const usage = await pairsP;
  if (usage.pairs) {
    usageAvailable = true;
    // Je Person einmal: Menge der freigegebenen und der geöffneten Apps (statt indexOf/some je Paar)
    const accessSet: { [key: string]: { [appId: string]: boolean } } = {};
    const launchedSet: { [key: string]: { [appId: string]: boolean } } = {};
    usage.pairs.forEach(p => {
      const app = apps[p.b];
      if (!app || !p.a) {
        return;
      }
      app.launches += p.n;
      const u = userFor('', p.a, '', false);
      const key = p.a; // = Schlüssel der Person (UPN, klein)
      u.launches += p.n;
      let launched = launchedSet[key];
      if (!launched) {
        launched = launchedSet[key] = {};
        u.launchedApps.forEach(id => { launched[id] = true; });
      }
      if (!launched[p.b]) {
        launched[p.b] = true;
        u.launchedApps.push(p.b);
      }
      let has = accessSet[key];
      if (!has) {
        has = accessSet[key] = {};
        u.access.forEach(a => { has[a.appId] = true; });
      }
      // Bei „für alle freigegeben“ sind Starts die einzige Quelle der Berechtigten
      if (!has[p.b]) {
        has[p.b] = true;
        u.access.push({ appId: p.b, role: 'Benutzer', via: app.tenantShared ? 'Organisation' : 'geöffnet' });
      }
    });
  } else {
    warnings.push(`App-Starts aus dem CoE-Audit-Log nicht verfügbar: ${usage.error || 'unbekannter Fehler'}`);
  }

  // ---------- 6. Lizenzen (Graph, User.Read.All) ----------
  const list = Object.keys(users).map(k => users[k]).filter(u => u.access.length > 0);
  if (graph && lic.state === 'ok') {
    progress(`Lizenzen von ${list.length} Personen werden geprüft …`);
    let targets = list.filter(u => !!(u.id || u.upn));
    // Viele Personen (oder Verzeichnis schon fertig): Lizenzen aus subscribedSkus + assignedLicenses ableiten
    if (targets.length > BULK_LICENSE_MIN || dirCtl.done) {
      if (!dirCtl.done) {
        progress(`Lizenzen von ${list.length} Personen werden geprüft … Verzeichnis wird gelesen`);
      }
      const dir = await dirP;
      if (dir) {
        const bySignature: { [sig: string]: { status: LicenseStatus; names: string[] } } = {};
        const fromDirectory = (u: IPremiumUser): boolean => {
          const d = (u.id && dir.byId[lc(u.id)]) || (u.upn && dir.byUpn[lc(u.upn)]) || undefined;
          if (!d) {
            if (dir.complete) {
              u.license = 'notfound';
              return true;
            }
            return false;
          }
          const assigned = d.assignedLicenses || [];
          const sig: string[] = [];
          for (let i = 0; i < assigned.length; i++) {
            const skuId = lc(assigned[i].skuId);
            if (!dir.skus[skuId]) {
              return false; // unbekannte Lizenz – einzeln prüfen
            }
            sig.push(`${skuId}:${(assigned[i].disabledPlans || []).map(lc).sort().join(',')}`);
          }
          const key = sig.join('|');
          if (!bySignature[key]) {
            // gleiche Form wie licenseDetails: Service-Pläne der SKU, abgeschaltete Pläne als „Disabled“
            bySignature[key] = classifyLicenses(assigned.map(a => {
              const sku = dir.skus[lc(a.skuId)];
              const off: { [planId: string]: boolean } = {};
              (a.disabledPlans || []).forEach(p => { off[lc(p)] = true; });
              return { skuPartNumber: sku.part, servicePlans: sku.plans.map(p => ({ servicePlanName: p.name, provisioningStatus: off[p.id] ? 'Disabled' : 'Success' })) };
            }));
          }
          u.license = bySignature[key].status;
          u.licenses = bySignature[key].names;
          return true;
        };
        targets = targets.filter(u => !fromDirectory(u));
        // Verzeichnis unvollständig (z. B. gedrosselt) und noch viele offen: NICHT auf Einzelprüfungen ausweichen –
        // das wären bis zu 60.000 Abfragen genau dann, wenn Graph ohnehin bremst
        if (!dir.complete && targets.length > BULK_LICENSE_MIN) {
          const st = dir.failStatus;
          if (st === 401 || st === 403) {
            lic.state = isAuthFailure({ message: dir.failMessage }) ? 'consent' : 'forbidden';
            lic.problem = dir.failMessage || 'Zugriff verweigert';
          } else if (st === undefined || isTransient(st)) {
            warnings.push(`${formatNumber(targets.length)} Personen nicht geprüft – das Benutzerverzeichnis ließ sich nicht vollständig lesen `
              + '(Microsoft Graph hat gebremst bzw. nicht geantwortet). „Ohne Premium“ ist deshalb zu niedrig. Bitte später „Aktualisieren“.');
          } else {
            warnings.push(`${formatNumber(targets.length)} Personen nicht geprüft – das Benutzerverzeichnis ließ sich nicht vollständig lesen `
              + `(Fehler ${st}: ${dir.failMessage || 'unbekannt'}). „Ohne Premium“ ist deshalb zu niedrig.`);
          }
          targets = [];
        }
      } else if (targets.length > BULK_LICENSE_MIN) {
        warnings.push('Lizenzübersicht (subscribedSkus) nicht lesbar – die Lizenzen werden je Person geprüft. Das dauert bei vielen Personen lange; '
          + 'Abhilfe: Berechtigung „Organization.Read.All“ freigeben (Skript Grant-CoeCockpitPermissions.ps1 -Licenses).');
      }
    } else {
      dirCtl.stop = true; // wenige Personen: einzeln prüfen, Verzeichnis nicht weiter lesen
    }
    if (targets.length) {
      await checkPerUser(graph, targets, lic, warnings, (done, total) => progress(`Lizenzen werden geprüft … ${done} von ${total}`));
    }
  } else {
    dirCtl.stop = true;
  }

  // ---------- 7. Pay-as-you-go (Power Apps) je Environment – lief seit Beginn parallel ----------
  const payGo = await payGoP;
  (opts.payGoWarnings || []).forEach(w => warnings.push(w));
  const payGoEffect = 'über Pay-as-you-go gedeckte Environments gelten hier als nicht gedeckt, „Ohne Premium“ kann zu hoch sein.';
  if (payGoMissing) {
    warnings.push(`Pay-as-you-go-Abrechnungspläne nicht lesbar – dafür ist die aktive Rolle Power Platform Administrator nötig; ${payGoEffect} `
      + (opts.roleActive ? 'Ist die Rolle gerade erst aktiviert, in 1–2 Minuten „Aktualisieren“.' : 'Nach dem Aktivieren der Rolle wird neu ausgewertet.'));
  } else if (payGoProblem) {
    warnings.push(`Pay-as-you-go-Abrechnungspläne nicht lesbar (${payGoProblem}) – ${payGoEffect}`);
  }

  // ---------- 8. Zusammenfassen: ein Durchlauf über alle Zugriffe (Stempel je App und Environment) ----------
  progress('Ergebnis wird zusammengefasst …');
  const blocked = (u: IPremiumUser): boolean => u.license === 'none' || u.license === 'perApp';
  const envAgg: { [id: string]: { apps: number; userCount: number; unlicensed: number } } = {};
  envIds.forEach(id => { envAgg[id] = { apps: 0, userCount: 0, unlicensed: 0 }; });
  appIds.forEach(a => { if (envAgg[apps[a].envId]) { envAgg[apps[a].envId].apps++; } });
  const appStamp: { [appId: string]: number } = {};
  const envStamp: { [envId: string]: number } = {};
  list.forEach((u, ui) => {
    const isBlocked = blocked(u);
    for (let i = 0; i < u.access.length; i++) {
      const app = apps[u.access[i].appId];
      if (!app || appStamp[app.id] === ui) {
        continue;
      }
      appStamp[app.id] = ui;
      app.userCount++;
      if (isBlocked && !payGo[app.envId]) {
        app.unlicensed++;
      }
      const e = envAgg[app.envId];
      if (e && envStamp[app.envId] !== ui) {
        envStamp[app.envId] = ui;
        e.userCount++;
        if (isBlocked && !payGo[app.envId]) {
          e.unlicensed++;
        }
      }
    }
  });
  const envs: IPremiumEnv[] = envIds.map(id => {
    const r = envById[id];
    return { id, name: displayValue(r, 'admin_displayname'), type: displayValue(r, typeField), apps: envAgg[id].apps, userCount: envAgg[id].userCount, unlicensed: envAgg[id].unlicensed, payGo: payGo[id] };
  });

  return {
    envs,
    apps: appIds.map(a => apps[a]),
    users: list,
    unresolvedGroups,
    licenseState: lic.state,
    payGoMissing: payGoMissing || undefined,
    payGoRole: opts.roleActive || undefined,
    licenseProblem: lic.problem,
    groupState,
    usageAvailable,
    managedField: managedAttr.displayName,
    warnings,
    loadedAt: new Date()
  };
}

/** Lizenzen je Person über licenseDetails, 20 Personen je $batch, 3 parallel (für wenige Personen bzw. als Rückfall). */
async function checkPerUser(graph: MSGraphClientV3, targets: IPremiumUser[], lic: { state: IPremiumData['licenseState']; problem?: string },
  warnings: string[], onProgress: (done: number, total: number) => void): Promise<void> {
  let done = 0;
  let unchecked = 0;
  let rejected = 0;
  await pool(chunks(targets, GRAPH_BATCH), LICENSE_POOL, async part => {
    if (lic.state !== 'ok') {
      return;
    }
    // Einzelantworten mit 429 bzw. 5xx (gedrosselt, Dienst kurz nicht verfügbar) bis zu dreimal erneut anfragen
    let todo = part;
    for (let attempt = 0; todo.length && attempt <= BATCH_RETRIES && lic.state === 'ok'; attempt++) {
      const send = todo;
      const retry: IPremiumUser[] = [];
      let wait = 0;
      let throttled = false;
      await graphGate();
      try {
        const res = await graph.api('/$batch').version('v1.0').post({
          requests: send.map((u, i) => ({ id: String(i), method: 'GET', url: `/users/${encodeURIComponent(u.id || u.upn)}/licenseDetails?$select=skuPartNumber,servicePlans`, headers: LOW_PRIORITY }))
        }) as { responses?: { id: string; status: number; headers?: { [h: string]: string }; body?: { value?: { skuPartNumber?: string; servicePlans?: { servicePlanName?: string; provisioningStatus?: string }[] }[]; error?: { message?: string } } }[] };
        const answered: { [id: string]: boolean } = {};
        (res.responses || []).forEach(r => {
          const u = send[Number(r.id)];
          if (!u) {
            return;
          }
          answered[r.id] = true;
          if (r.status === 200) {
            const c = classifyLicenses((r.body && r.body.value) || []);
            u.license = c.status;
            u.licenses = c.names;
          } else if (r.status === 404) {
            u.license = 'notfound';
          } else if (r.status === 403 || r.status === 401) {
            lic.state = 'forbidden';
            lic.problem = (r.body && r.body.error && r.body.error.message) || 'Zugriff verweigert';
          } else if (r.status === 429 || r.status >= 500) {
            // nur Drosselung und Serverfehler wiederholen – andere Fehler bleiben „nicht geprüft“ (ohne Wiederholung)
            throttled = throttled || r.status === 429;
            retry.push(u);
            wait = Math.max(wait, retryAfterMs(r.headers, attempt));
          } else {
            rejected++;
          }
        });
        send.forEach((u, i) => { if (!answered[String(i)]) { retry.push(u); } });
      } catch (e) {
        const status = graphStatusOf(e);
        if ((status === 429 || status >= 500) && attempt < BATCH_RETRIES) {
          // ganzer Batch gedrosselt bzw. Serverfehler: dieses Paket nach der Pause erneut
          send.forEach(u => retry.push(u));
          wait = Math.max(wait, waitAfterError(e, attempt));
          throttled = status === 429;
        } else {
          lic.state = isAuthFailure(e) ? 'consent' : status === 403 || status === 401 ? 'forbidden' : 'error';
          lic.problem = (e as IGraphErr).message || String(e);
          return;
        }
      }
      if (throttled) {
        graphHold(wait);
      }
      todo = retry;
      if (todo.length && attempt < BATCH_RETRIES) {
        await sleep(wait);
      }
    }
    if (lic.state === 'ok') {
      unchecked += todo.length;
    }
    done += part.length;
    onProgress(done, targets.length);
  });
  if (rejected) {
    warnings.push(`${rejected} Personen nicht geprüft (Microsoft Graph hat die Abfrage abgelehnt) – „Ohne Premium“ ist deshalb zu niedrig.`);
  }
  if (unchecked) {
    warnings.push(`${unchecked} Personen nicht geprüft (Microsoft Graph hat nicht geantwortet bzw. gedrosselt) – „Ohne Premium“ ist deshalb zu niedrig. Bitte später „Aktualisieren“.`);
  }
  if (lic.state === 'error') {
    warnings.push(`Lizenzprüfung abgebrochen: ${lic.problem || 'unbekannter Fehler'} – nicht geprüfte Personen fehlen in „Ohne Premium“. Bitte „Aktualisieren“.`);
  }
}
