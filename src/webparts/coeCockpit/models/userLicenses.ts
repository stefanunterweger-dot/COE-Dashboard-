import { MSGraphClientFactory, MSGraphClientV3 } from '@microsoft/sp-http';
import { browserCacheGet, browserCacheSet, skuName } from './premiumLicensing';
import { graphGate, graphGet, graphHold, graphStatusOf, isTransient, LOW_PRIORITY, retryAfterFrom, waitAfterError } from '../utils/graphThrottle';

/**
 * „Lizenzen je Benutzer“: live aus Microsoft Graph (nicht im CoE).
 *  - Benutzer mit zugewiesenen Lizenzen: GET /users?$select=…,assignedLicenses  (Berechtigung „User.Read.All“)
 *  - Namen und Mengen der Lizenzen: GET /subscribedSkus (gekauft/verbraucht; braucht je nach Tenant „Organization.Read.All“
 *    bzw. „LicenseAssignment.Read.All“). Geht das nicht, holt das Cockpit die Namen über „licenseDetails“ einzelner Benutzer
 *    (reicht mit „User.Read.All“) – dann ohne gekauft/verbraucht.
 * Das letzte Ergebnis bleibt im Browser (IndexedDB) und wird beim Öffnen sofort angezeigt, während neu geladen wird.
 */
export const USER_LICENSES_KEY = 'user-licenses';

export interface ISku {
  /** skuId (klein geschrieben) */
  id: string;
  /** Teilenummer, z. B. SPE_E3 */
  part: string;
  /** Anzeigename, z. B. Microsoft 365 E3 */
  name: string;
  /** gekauft (aktiv) laut subscribedSkus */
  enabled?: number;
  /** verbraucht laut subscribedSkus */
  consumed?: number;
  /** zugewiesen in den geladenen Benutzern */
  assigned: number;
}

export interface ILicUser {
  id: string;
  name: string;
  upn: string;
  department: string;
  jobTitle: string;
  enabled: boolean;
  guest: boolean;
  /** skuIds (klein) */
  skus: string[];
}

export interface IUserLicenseData {
  users: ILicUser[];
  skus: { [id: string]: ISku };
  /** Woher die Namen der Lizenzen stammen */
  skuSource: 'subscribedSkus' | 'licenseDetails' | 'ids';
  skuProblem?: string;
  truncated: boolean;
  loadedAt: Date;
  /** true = Zwischenstand: nur die Lizenzen aus subscribedSkus, Benutzer werden noch gelesen */
  partial?: boolean;
  /** true = unvollständig wegen Drosselung/Störung – wird nicht als „Stand“ im Browser gespeichert */
  degraded?: boolean;
  /** Anzahl Lizenzarten ohne Namen (nur Lizenz-ID bekannt) */
  unnamed?: number;
  /** Beginn des Ladens (ms) – ein „Aktualisieren“ danach verlangt einen neueren Stand */
  startedAt?: number;
}

export class LicenseLoadError extends Error {
  constructor(message: string, public kind: 'consent' | 'forbidden' | 'failed', public detail?: string) {
    super(message);
    Object.setPrototypeOf(this, LicenseLoadError.prototype);
  }
}

export const USER_FIELDS = 'id,displayName,userPrincipalName,mail,department,jobTitle,accountEnabled,userType,assignedLicenses';

interface IGraphError { statusCode?: number; code?: string; message?: string }

export function graphError(e: unknown, what: string): LicenseLoadError {
  const err = (e || {}) as IGraphError;
  const msg = err.message || (e instanceof Error ? e.message : String(e));
  if (/AADSTS65001|consent/i.test(msg)) {
    return new LicenseLoadError(`${what}: Microsoft Graph ist für SharePoint noch nicht freigegeben (Berechtigung „User.Read.All“, Skript -Licenses).`, 'consent', msg);
  }
  if (err.statusCode === 401 || err.statusCode === 403 || /Authorization_RequestDenied|Insufficient privileges/i.test(msg)) {
    return new LicenseLoadError(`${what}: Zugriff verweigert. Nötig ist die Berechtigung „User.Read.All“ für SharePoint (Skript -Licenses).`, 'forbidden', msg);
  }
  if (err.statusCode === 429) {
    return new LicenseLoadError(`${what}: Microsoft Graph bremst gerade (zu viele Abfragen – das Kontingent teilen sich alle SharePoint-Webparts im Tenant). `
      + 'Bitte in ein paar Minuten erneut versuchen.', 'failed', msg);
  }
  return new LicenseLoadError(`${what}: ${msg}`, 'failed', msg);
}

/** Benutzer aus Graph (Felder USER_FIELDS) in die Form der Ansicht bringen. */
export function toLicUser(u: { [k: string]: unknown }): ILicUser {
  const lic = (u.assignedLicenses || []) as { skuId?: string }[];
  return {
    id: String(u.id || ''),
    name: String(u.displayName || u.userPrincipalName || ''),
    upn: String(u.userPrincipalName || u.mail || ''),
    department: String(u.department || ''),
    jobTitle: String(u.jobTitle || ''),
    enabled: u.accountEnabled !== false,
    guest: /guest/i.test(String(u.userType || '')),
    skus: lic.map(l => String(l.skuId || '').toLowerCase()).filter(x => !!x)
  };
}

interface ISubscribedSku { skuId?: string; skuPartNumber?: string; consumedUnits?: number; prepaidUnits?: { enabled?: number } }

/** Lizenz aus subscribedSkus übernehmen (Teilenummer, gekauft, verbraucht). */
function applySubscribed(skus: { [id: string]: ISku }, list: ISubscribedSku[]): void {
  list.forEach(s => {
    const id = String(s.skuId || '').toLowerCase();
    if (!id) {
      return;
    }
    skus[id] = skus[id] || { id, part: '', name: '', assigned: 0 };
    skus[id].part = String(s.skuPartNumber || '');
    skus[id].enabled = s.prepaidUnits && typeof s.prepaidUnits.enabled === 'number' ? s.prepaidUnits.enabled : undefined;
    skus[id].consumed = typeof s.consumedUnits === 'number' ? s.consumedUnits : undefined;
  });
}

function nameSkus(skus: { [id: string]: ISku }): void {
  Object.keys(skus).forEach(id => {
    const s = skus[id];
    s.name = s.part ? skuName(s.part) : `Lizenz ${id.slice(0, 8)}`;
  });
}

const CACHE_KEY = 'user-licenses';
const store: { at: number; key: string | undefined; promise: Promise<IUserLicenseData> | undefined } = { at: 0, key: undefined, promise: undefined };

export function resetUserLicenseCache(): void {
  store.at = 0;
  store.key = undefined;
  store.promise = undefined;
}

/** Frische Lizenzdaten aus dem Modulspeicher (laufend oder höchstens 10 Minuten alt), ohne neu zu laden – sonst undefined. */
export function peekUserLicenses(reloadKey?: string): Promise<IUserLicenseData> | undefined {
  const keyChanged = reloadKey !== undefined && store.key !== undefined && reloadKey !== store.key;
  return !keyChanged && store.promise && Date.now() - store.at < 10 * 60000 ? store.promise : undefined;
}

/** Zuletzt geladene Lizenzdaten aus dem Browser (IndexedDB) – zum sofortigen Anzeigen, „Stand“ = loadedAt. */
export function readCachedUserLicenses(): Promise<{ at: number; value: IUserLicenseData } | undefined> {
  return browserCacheGet<IUserLicenseData>(CACHE_KEY).then(hit => (hit && hit.value && Array.isArray(hit.value.users) ? hit : undefined));
}

/**
 * Laden (10 Minuten zwischengespeichert). reloadKey: Zähler von „Aktualisieren“ im Cockpit – ändert er sich,
 * wird neu geladen (sonst kämen nach „Aktualisieren“ bis zu 10 Minuten alte Lizenzen).
 * onSkus: Zwischenstand mit den Lizenzen aus subscribedSkus, sobald sie da sind (die Benutzer kommen danach).
 */
export function loadUserLicenses(factory: MSGraphClientFactory, onProgress?: (users: number) => void, fresh: boolean = false, reloadKey?: string,
  onSkus?: (partial: IUserLicenseData) => void): Promise<IUserLicenseData> {
  const cached = fresh ? undefined : peekUserLicenses(reloadKey);
  if (cached) {
    return cached;
  }
  const startedAt = Date.now();
  const p = load(factory, onProgress, onSkus).then(d => { d.startedAt = startedAt; return d; });
  store.at = Date.now();
  store.key = reloadKey !== undefined ? reloadKey : store.key;
  store.promise = p;
  // nur vollständige Ergebnisse als „Stand“ merken – ein gedrosseltes bliebe sonst bis zu 60 Minuten stehen
  p.then(d => { if (!d.degraded) { browserCacheSet(CACHE_KEY, d).catch(() => undefined); } }, () => resetUserLicenseCache());
  return p;
}

async function load(factory: MSGraphClientFactory, onProgress?: (users: number) => void, onSkus?: (partial: IUserLicenseData) => void): Promise<IUserLicenseData> {
  const graph: MSGraphClientV3 = await factory.getClient('3');
  // Lizenzen (gekauft/verbraucht) parallel zur ersten Benutzerseite – unabhängig von den Benutzern
  let usersDone = false;
  const skuP: Promise<{ list?: ISubscribedSku[]; error?: unknown }> = graphGet(() => graph.api('/subscribedSkus').version('v1.0').get() as Promise<{ value?: ISubscribedSku[] }>)
    .then((res: { value?: ISubscribedSku[] }) => ({ list: res.value || [] }), (error: unknown) => ({ error }));
  if (onSkus) {
    skuP.then(r => {
      if (r.list && !usersDone) {
        const skus: { [id: string]: ISku } = {};
        applySubscribed(skus, r.list);
        nameSkus(skus);
        onSkus({ users: [], skus, skuSource: 'subscribedSkus', truncated: false, loadedAt: new Date(), partial: true });
      }
    }).catch(() => undefined);
  }

  const users: ILicUser[] = [];
  let url: string | undefined = `/users?$select=${USER_FIELDS}&$top=999`;
  let pages = 0;
  try {
    while (url && pages < 200) {
      let page: { value?: { [k: string]: unknown }[]; '@odata.nextLink'?: string };
      // bei Drosselung bzw. Serverfehlern dieselbe Seite nach der gemeinsamen Pause erneut lesen
      try {
        const pageUrl = url;
        page = await graphGet(() => graph.api(pageUrl).version('v1.0').get() as Promise<{ value?: { [k: string]: unknown }[]; '@odata.nextLink'?: string }>);
      } catch (e) {
        throw graphError(e, 'Benutzer konnten nicht gelesen werden');
      }
      const value = page.value || [];
      for (let i = 0; i < value.length; i++) {
        users.push(toLicUser(value[i]));
      }
      pages++;
      if (onProgress) {
        onProgress(users.length);
      }
      url = page['@odata.nextLink'];
    }
  } finally {
    usersDone = true;
  }
  const truncated = !!url;

  // Zugewiesen je Lizenz (dabei je Lizenz einen Beispielbenutzer merken – für den Rückfall ohne subscribedSkus)
  const skus: { [id: string]: ISku } = {};
  const sample: { [skuId: string]: string } = {};
  users.forEach(u => u.skus.forEach(id => {
    if (!skus[id]) {
      skus[id] = { id, part: '', name: '', assigned: 0 };
      sample[id] = u.id;
    }
    skus[id].assigned++;
  }));

  // Namen und Mengen: subscribedSkus, sonst licenseDetails einzelner Benutzer
  let skuSource: IUserLicenseData['skuSource'] = 'ids';
  let skuProblem: string | undefined;
  let degraded = false;
  const sub = await skuP;
  if (sub.list) {
    applySubscribed(skus, sub.list);
    skuSource = 'subscribedSkus';
  } else if (isTransient(graphStatusOf(sub.error))) {
    // gedrosselt bzw. gestört – keine Berechtigungsfrage und keine Ersatzabfragen (das wäre nur mehr Last)
    skuProblem = 'Gekaufte und freie Lizenzen gerade nicht lesbar – Microsoft Graph bremst bzw. antwortet nicht. Angezeigt werden die Lizenz-IDs; '
      + 'bitte später „Aktualisieren“.';
    degraded = true;
  } else {
    // Berechtigungshinweis bleibt immer stehen – Probleme beim Ersatzweg werden angehängt, nicht stattdessen gezeigt
    const permissionHint = 'Gekaufte und freie Lizenzen nicht lesbar: Microsoft Graph „subscribedSkus“ braucht zusätzlich „Organization.Read.All“ (Skript -Licenses). Die Namen der Lizenzen kommen aus den Lizenzdetails der Benutzer.';
    skuProblem = permissionHint;
    let transientFail = false;
    // je Lizenz einen Benutzer nehmen und dessen licenseDetails lesen (Pakete à 20, höchstens 4 gleichzeitig)
    const probe: { [userId: string]: true } = {};
    Object.keys(skus).filter(id => !skus[id].part).forEach(id => { if (sample[id]) { probe[sample[id]] = true; } });
    const ids = Object.keys(probe);
    const parts: string[][] = [];
    for (let i = 0; i < ids.length; i += 20) {
      parts.push(ids.slice(i, i + 20));
    }
    try {
      let next = 0;
      let stop = false;
      const worker = async (): Promise<void> => {
        while (!stop && next < parts.length) {
          const part = parts[next++];
          await graphGate();
          const batch = await graph.api('/$batch').version('v1.0').post({
            requests: part.map((id, n) => ({ id: String(n), method: 'GET', url: `/users/${id}/licenseDetails?$select=skuId,skuPartNumber`, headers: LOW_PRIORITY }))
          }) as { responses?: { status: number; headers?: { [h: string]: string }; body?: { value?: { skuId?: string; skuPartNumber?: string }[] } }[] };
          (batch.responses || []).forEach(r => {
            if (r.status === 200 && r.body && r.body.value) {
              r.body.value.forEach(l => {
                const id = String(l.skuId || '').toLowerCase();
                if (skus[id] && !skus[id].part) {
                  skus[id].part = String(l.skuPartNumber || '');
                }
              });
            } else if (isTransient(r.status)) {
              transientFail = true;
              if (r.status === 429) {
                graphHold(retryAfterFrom(r.headers, 1));
              }
            }
          });
        }
      };
      const workers: Promise<void>[] = [];
      for (let k = 0; k < Math.min(2, parts.length); k++) {
        // scheitert ein Paket, schickt auch der zweite Strang keine weiteren mehr
        workers.push(worker().catch((e: unknown) => { stop = true; throw e; }));
      }
      await Promise.all(workers);
      // fehlende Namen nicht still als Erfolg zählen; „ids“ nur, wenn gar kein Name ermittelt wurde
      const named = Object.keys(skus).some(id => !!skus[id].part);
      skuSource = named ? 'licenseDetails' : 'ids';
      if (Object.keys(skus).some(id => !skus[id].part)) {
        skuProblem = permissionHint + (transientFail
          ? ' Namen einzelner Lizenzen gerade nicht lesbar (Microsoft Graph bremst) – dort steht die Lizenz-ID; bitte später „Aktualisieren“.'
          : ' Namen einzelner Lizenzen nicht ermittelbar – dort steht die Lizenz-ID.');
        // nur bei Drosselung/Störung nicht als Stand speichern – ein dauerhaftes Problem würde sonst jedes Öffnen neu laden
        degraded = transientFail;
      }
    } catch (e) {
      const st = graphStatusOf(e);
      if (st === 429) {
        graphHold(waitAfterError(e, 0));
      }
      skuSource = Object.keys(skus).some(id => !!skus[id].part) ? 'licenseDetails' : 'ids';
      skuProblem = permissionHint + ' Namen der Lizenzen gerade nicht lesbar – angezeigt werden die Lizenz-IDs.';
      degraded = isTransient(st);
    }
  }
  const unnamed = Object.keys(skus).filter(id => !skus[id].part).length;
  nameSkus(skus);
  return { users, skus, skuSource, skuProblem, truncated, loadedAt: new Date(), degraded: degraded || undefined, unnamed: unnamed || undefined };
}
