import { MSGraphClientFactory, MSGraphClientV3 } from '@microsoft/sp-http';
import { DataverseService } from '../services/DataverseService';
import { daysAgoIso } from './overview';
import { skuName } from './premiumLicensing';
import { graphError, ILicUser, IUserLicenseData, loadUserLicenses, peekUserLicenses, toLicUser, USER_FIELDS } from './userLicenses';
import { graphGet, graphStatusOf, isAuthFailure, isTransient } from '../utils/graphThrottle';

/**
 * Lizenz-Optimierung: Wer hat eine Power-Platform-Premium-Lizenz (live aus Microsoft Graph), nutzt sie aber nicht?
 *  - Power Apps Premium: genutzt, wenn die Person im Zeitraum eine Premium-App gestartet hat (CoE-Audit-Log „LaunchPowerApp“,
 *    Lizenzklasse der App laut CoE).
 *  - Power Automate Premium: genutzt, wenn die Person Besitzer eines eingeschalteten Flows ist (CoE).
 * Das ist eine Näherung – sie zeigt Kandidaten zum Nachfragen, keine sichere Aussage.
 *
 * Laden: Graph (nur Inhaber der Premium-Lizenzen) und Dataverse laufen parallel. „Zuletzt gestartet“ kommt für alle mit
 * Start im Zeitraum aus derselben Zeitspanne; nur für Personen ohne Start im Zeitraum wird die lange Historie (730 Tage)
 * nachgeschlagen – eingeschränkt auf deren Benutzernamen und im Hintergrund (die Tabelle steht vorher).
 * Ergebnisse bleiben 15 Minuten im Modulspeicher (auch laufende Abfragen – Zurücknavigieren startet nichts doppelt).
 */
export const LICENSE_OPT_KEY = 'license-optimization';

export interface IPremiumSkuInfo { kind: 'apps' | 'flows'; price: number }

/** Premium-Lizenzen (Teilenummer) mit Art und Listenpreis in Euro pro Monat (anpassbar). */
export const PREMIUM_SKUS: { [part: string]: IPremiumSkuInfo } = {
  POWERAPPS_PER_USER: { kind: 'apps', price: 20 },
  POWERAPPS_P2: { kind: 'apps', price: 40 },
  POWERAPPS_P1: { kind: 'apps', price: 7 },
  POWERAUTOMATE_ATTENDED_RPA: { kind: 'flows', price: 15 },
  FLOW_PER_USER: { kind: 'flows', price: 15 },
  FLOW_P2: { kind: 'flows', price: 15 }
};

export interface IOptLicense { id: string; part: string; name: string; kind: 'apps' | 'flows'; used: boolean | undefined }

export interface IOptRow {
  user: ILicUser;
  licenses: IOptLicense[];
  /** Starts von Premium-Apps im Zeitraum */
  premiumLaunches: number;
  /** verschiedene Premium-Apps im Zeitraum */
  premiumApps: number;
  /** Starts aller Apps im Zeitraum */
  anyLaunches: number;
  /** letzter App-Start überhaupt (laut CoE) */
  lastLaunch: string;
  /** eingeschaltete Flows, deren Besitzer die Person ist */
  activeFlows: number;
  status: 'unused' | 'partial' | 'used' | 'unknown';
}

export interface IOptData {
  rows: IOptRow[];
  /** Premium-Lizenzen im Tenant (id → Name, Teilenummer) */
  skus: { id: string; part: string; name: string; kind: 'apps' | 'flows' }[];
  days: number;
  problems: string[];
  loadedAt: Date;
  /** true = „Zuletzt gestartet“ für Personen ohne Start im Zeitraum wird noch ermittelt */
  lastPending?: boolean;
}

/** „Letzter Start“: so weit zurück wird im Audit-Log gesucht. */
const LAST_START_DAYS = 730;
const ROW_LIMIT = 200000;
const CACHE_MS = 15 * 60000;
/** Benutzernamen je Abfrage der langen Historie (Länge der Adresse) */
const UPN_BLOCK = 60;
/** Lange Historie im Hintergrund: höchstens so viele Block-Abfragen gleichzeitig (über alle Läufe) – Vordergrund-Aggregate behalten Plätze */
const BG_PARALLEL = 2;
let bgActive = 0;
const bgQueue: (() => void)[] = [];
function inBackground<T>(job: () => Promise<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const start = (): void => {
      bgActive++;
      job().then(resolve, reject).then(() => {
        bgActive--;
        const next = bgQueue.shift();
        if (next) {
          next();
        }
      });
    };
    if (bgActive < BG_PARALLEL) {
      start();
    } else {
      bgQueue.push(start);
    }
  });
}
const LAUNCH_FILTER = "admin_operation eq 'LaunchPowerApp'";

type PremiumSku = IOptData['skus'][0];
interface IHolders { users: ILicUser[]; skus: PremiumSku[]; skuSource: IUserLicenseData['skuSource']; loadedAt: Date; unnamed?: number }
interface IPart<T> { value?: T; problems: string[] }

function message(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}

/** Feste Reihenfolge der Premium-Lizenzen (Chips, Preise) – unabhängig davon, woher die Liste kommt. */
function byName(a: PremiumSku, b: PremiumSku): number {
  return a.name.localeCompare(b.name, 'de') || a.part.localeCompare(b.part);
}

// ---------- Modulspeicher (15 Minuten), auch für laufende Abfragen ----------
const parts: { [key: string]: { at: number; p: Promise<unknown> } } = {};

/** Gemerkt wird nur ein Ergebnis mit Wert – Fehler werden beim nächsten Mal neu versucht. */
function cachedPart<T>(key: string, make: () => Promise<IPart<T>>): Promise<IPart<T>> {
  const hit = parts[key];
  if (hit && Date.now() - hit.at < CACHE_MS) {
    return hit.p as Promise<IPart<T>>;
  }
  const p = make();
  parts[key] = { at: Date.now(), p };
  p.then(r => { if (r.value === undefined && parts[key] && parts[key].p === p) { delete parts[key]; } },
    () => { if (parts[key] && parts[key].p === p) { delete parts[key]; } });
  return p;
}

/** Premium-Inhaber aus der vollständigen Benutzerliste („Lizenzen je Benutzer“). */
function holdersFromAll(lic: IUserLicenseData): IHolders {
  const skus = Object.keys(lic.skus).map(id => lic.skus[id]).filter(s => !!PREMIUM_SKUS[s.part])
    .map(s => ({ id: s.id, part: s.part, name: s.name, kind: PREMIUM_SKUS[s.part].kind })).sort(byName);
  const premium: { [id: string]: boolean } = {};
  skus.forEach(s => { premium[s.id] = true; });
  return { users: lic.users.filter(u => u.skus.some(id => !!premium[id])), skus, skuSource: lic.skuSource, loadedAt: lic.loadedAt, unnamed: lic.unnamed };
}

/**
 * Inhaber der Premium-Lizenzen. Ist „Lizenzen je Benutzer“ frisch geladen, von dort. Sonst über subscribedSkus und je
 * Premium-Lizenz /users?$filter=assignedLicenses/any(…) – wenige Anfragen statt aller Benutzer des Tenants.
 * Rückfall (subscribedSkus oder Filter nicht möglich): alle Benutzer laden wie bisher.
 */
async function loadHolders(factory: MSGraphClientFactory, reloadKey: string | undefined): Promise<IHolders> {
  const warm = peekUserLicenses(reloadKey);
  if (warm) {
    return holdersFromAll(await warm);
  }
  const all = async (): Promise<IHolders> => holdersFromAll(await loadUserLicenses(factory, undefined, false, reloadKey));
  let graph: MSGraphClientV3;
  try {
    graph = await factory.getClient('3');
  } catch (e) {
    throw graphError(e, 'Benutzer konnten nicht gelesen werden');
  }
  let subscribed: { skuId?: string; skuPartNumber?: string }[];
  try {
    subscribed = ((await graphGet(() => graph.api('/subscribedSkus').version('v1.0').get() as Promise<{ value?: { skuId?: string; skuPartNumber?: string }[] }>))).value || [];
  } catch (e) {
    if (isTransient(graphStatusOf(e)) || isAuthFailure(e)) {
      // gedrosselt, Serverfehler oder Anmeldung/Zustimmung fehlt: nicht alle Benutzer laden – Meldung zeigen
      throw graphError(e, 'Lizenzen konnten nicht gelesen werden');
    }
    return all(); // z. B. „Organization.Read.All“ fehlt: Rückfall über „Lizenzen je Benutzer“
  }
  const skus: PremiumSku[] = subscribed.filter(s => !!PREMIUM_SKUS[String(s.skuPartNumber || '')]).map(s => {
    const part = String(s.skuPartNumber || '');
    return { id: String(s.skuId || '').toLowerCase(), part, name: skuName(part), kind: PREMIUM_SKUS[part].kind };
  }).filter(s => !!s.id).sort(byName);
  const byId: { [id: string]: ILicUser } = {};
  /** Eine Seite lesen – bei Drosselung bzw. Serverfehlern nach der gemeinsamen Pause erneut (nicht ausweichen) */
  const getPage = (url: string, advanced: boolean): Promise<{ value?: { [k: string]: unknown }[]; '@odata.nextLink'?: string }> => graphGet(() => {
    const req = graph.api(url).version('v1.0');
    return (advanced ? req.header('ConsistencyLevel', 'eventual') : req).get() as Promise<{ value?: { [k: string]: unknown }[]; '@odata.nextLink'?: string }>;
  });
  /** Drosselung, Serverfehler, Netzfehler und fehlende Rechte: nicht auf teurere Abfragen ausweichen */
  const noFallback = (e: unknown): boolean => {
    const status = graphStatusOf(e);
    return status === 401 || status === 403 || isTransient(status);
  };
  // Scheitert ein Strang, hört auch der andere auf (das Ergebnis wäre ohnehin verworfen)
  let failed = false;
  const readAll = async (skuId: string, advanced: boolean): Promise<void> => {
    // Standardfilter; lehnt Graph ihn ab (z. B. 400), mit „ConsistencyLevel: eventual“ (erweiterte Abfrage)
    let url: string | undefined = `/users?$filter=assignedLicenses/any(x:x/skuId eq ${skuId})&$select=${USER_FIELDS}&$top=999${advanced ? '&$count=true' : ''}`;
    for (let pages = 0; url && !failed; pages++) {
      if (pages >= 200) {
        throw new Error('Zu viele Seiten');
      }
      const page = await getPage(url, advanced);
      (page.value || []).forEach(raw => {
        const u = toLicUser(raw);
        byId[u.id] = u;
      });
      url = page['@odata.nextLink'];
    }
  };
  try {
    // höchstens 2 Lizenzarten gleichzeitig (gemeinsames Graph-Kontingent aller SPFx-Lösungen)
    let next = 0;
    const worker = async (): Promise<void> => {
      try {
        while (!failed && next < skus.length) {
          const s = skus[next++];
          await readAll(s.id, false).catch((e: unknown) => {
            if (noFallback(e)) {
              throw e;
            }
            return readAll(s.id, true);
          });
        }
      } catch (e) {
        failed = true;
        throw e;
      }
    };
    await Promise.all([worker(), worker()]);
  } catch (e) {
    if (noFallback(e)) {
      // gedrosselt bzw. Serverfehler: nicht alle Benutzer laden (das wäre ein Vielfaches an Abfragen) – später erneut versuchen
      throw graphError(e, 'Benutzer konnten nicht gelesen werden');
    }
    return all();
  }
  return { users: Object.keys(byId).map(id => byId[id]), skus, skuSource: 'subscribedSkus', loadedAt: new Date() };
}

/** IDs der Premium-Apps: Optionswerte der Lizenzklasse mit „Premium“ lesen und nur diese Apps laden; sonst alle Apps. */
async function loadPremiumApps(service: DataverseService): Promise<IPart<{ ids: { [id: string]: boolean }; complete: boolean }>> {
  const problems: string[] = [];
  const truncatedText = `Mehr als ${ROW_LIMIT.toLocaleString('de-AT')} Apps im CoE – Lizenzklasse nicht vollständig, „Ungenutzt“ bei Power-Apps-Lizenzen nicht prüfbar.`;
  try {
    interface IOption { Value?: number; Label?: { UserLocalizedLabel?: { Label?: string }; LocalizedLabels?: { Label?: string }[] } }
    const meta = await service.raw<{ OptionSet?: { Options?: IOption[] }; GlobalOptionSet?: { Options?: IOption[] } }>(
      "EntityDefinitions(LogicalName='admin_app')/Attributes(LogicalName='admin_appplanclassification')/Microsoft.Dynamics.CRM.PicklistAttributeMetadata" +
      '?$select=LogicalName&$expand=OptionSet($select=Options),GlobalOptionSet($select=Options)');
    const options = ((meta.OptionSet && meta.OptionSet.Options) || []).concat((meta.GlobalOptionSet && meta.GlobalOptionSet.Options) || []);
    const values: number[] = [];
    options.forEach(o => {
      const label = (o.Label && o.Label.UserLocalizedLabel && o.Label.UserLocalizedLabel.Label)
        || (o.Label && o.Label.LocalizedLabels && o.Label.LocalizedLabels[0] && o.Label.LocalizedLabels[0].Label) || '';
      if (typeof o.Value === 'number' && /premium/i.test(label) && values.indexOf(o.Value) < 0) {
        values.push(o.Value);
      }
    });
    if (!options.length) {
      throw new Error('Keine Optionswerte');
    }
    const ids: { [id: string]: boolean } = {};
    if (!values.length) {
      return { value: { ids, complete: true }, problems };
    }
    const res = await service.queryAll('admin_apps', ['admin_appid'], `statecode eq 0 and (${values.map(v => `admin_appplanclassification eq ${v}`).join(' or ')})`, ROW_LIMIT);
    res.records.forEach(a => { ids[String(a.admin_appid || '').toLowerCase()] = true; });
    if (res.truncated) {
      problems.push(truncatedText);
    }
    return { value: { ids, complete: !res.truncated }, problems };
  } catch {
    // Rückfall: alle aktiven Apps laden und die Lizenzklasse im Browser prüfen (wie bisher)
  }
  try {
    const apps = await service.queryAll('admin_apps', ['admin_appid', 'admin_appplanclassification'], 'statecode eq 0', ROW_LIMIT);
    const ids: { [id: string]: boolean } = {};
    apps.records.forEach(a => {
      const cls = String(a['admin_appplanclassification@OData.Community.Display.V1.FormattedValue'] || a.admin_appplanclassification || '');
      if (/premium/i.test(cls)) {
        ids[String(a.admin_appid || '').toLowerCase()] = true;
      }
    });
    if (apps.truncated) {
      problems.push(truncatedText);
    }
    return { value: { ids, complete: !apps.truncated }, problems };
  } catch (e) {
    return { problems: [`Lizenzklasse der Apps nicht lesbar: ${message(e)}`] };
  }
}

/** Eingeschaltete Flows je Besitzer: eine Aggregat-Abfrage; bei sehr vielen Besitzern oder Fehler alle Flows laden (wie bisher). */
async function loadFlowCounts(service: DataverseService): Promise<IPart<{ counts: { [owner: string]: number }; complete: boolean }>> {
  const filter = "statecode eq 0 and admin_flowdeleted ne true and admin_flowstate eq 'Started'";
  try {
    const grouped = await service.getGroupedCounts('admin_flow', '_admin_derivedowner_value', filter, undefined, true);
    const keys = Object.keys(grouped);
    // 5.000 Gruppen = womöglich nur die erste Seite – dann lieber vollständig laden
    if (keys.length < 5000) {
      const counts: { [owner: string]: number } = {};
      keys.forEach(k => {
        const o = k.toLowerCase();
        if (o) {
          counts[o] = (counts[o] || 0) + grouped[k];
        }
      });
      return { value: { counts, complete: true }, problems: [] };
    }
  } catch {
    // Rückfall unten
  }
  try {
    const flows = await service.queryAll('admin_flows', ['_admin_derivedowner_value'], filter, ROW_LIMIT);
    const counts: { [owner: string]: number } = {};
    flows.records.forEach(f => {
      const o = String(f._admin_derivedowner_value || '').toLowerCase();
      if (o) {
        counts[o] = (counts[o] || 0) + 1;
      }
    });
    return {
      value: { counts, complete: !flows.truncated },
      problems: flows.truncated ? [`Mehr als ${ROW_LIMIT.toLocaleString('de-AT')} eingeschaltete Flows im CoE – „Ungenutzt“ bei Power-Automate-Lizenzen nicht prüfbar.`] : []
    };
  } catch (e) {
    return { problems: [`Flows aus dem CoE nicht lesbar: ${message(e)}`] };
  }
}

export interface IOptLoad {
  /** Tabelle (Lizenzen, Nutzung, Flows; „Zuletzt gestartet“ für alle mit Start im Zeitraum) */
  first: Promise<IOptData>;
  /** zusätzlich „Zuletzt gestartet“ aus der langen Historie */
  full: Promise<IOptData>;
}

const runs: { [key: string]: IOptLoad & { at: number } } = {};

/** Einträge eines älteren „Aktualisieren“-Stands oder älter als 15 Minuten freigeben – sonst wächst der Speicher mit jedem Neuladen. */
function prune(base: string): void {
  const now = Date.now();
  const prefix = `${base}|`;
  Object.keys(runs).forEach(k => { if (k.indexOf(prefix) !== 0 || now - runs[k].at >= CACHE_MS) { delete runs[k]; } });
  Object.keys(parts).forEach(k => { if (k.indexOf(prefix) !== 0 || now - parts[k].at >= CACHE_MS) { delete parts[k]; } });
}

/**
 * Startet die Auswertung (oder liefert die laufende bzw. höchstens 15 Minuten alte). reloadKey: geändert
 * (z. B. „Aktualisieren“ im Cockpit) = alles neu laden.
 */
export function startLicenseOptimization(service: DataverseService, graph: MSGraphClientFactory, days: number, reloadKey?: string): IOptLoad {
  const base = `${service.baseUrl.toLowerCase()}|${reloadKey || ''}`;
  const key = `${base}|${days}`;
  prune(base);
  const hit = runs[key];
  if (hit && Date.now() - hit.at < CACHE_MS) {
    return hit;
  }
  const since = new Date(daysAgoIso(days));
  const end = new Date(Date.now() + 86400000);
  const holdersP = cachedPart<IHolders>(`${base}|holders`, () => loadHolders(graph, reloadKey).then(value => ({ value, problems: [] })));
  // Zeitraum statt „ge since“: bei mehr als 50.000 Einträgen teilt das Cockpit ihn auf (sonst wäre das Ergebnis unvollständig)
  const pairsP = cachedPart<{ a: string; b: string; n: number }[]>(`${key}|pairs`, () => service.getGroupedPairs('admin_auditlog', 'admin_userupn', '_admin_applookup_value',
    LAUNCH_FILTER, { field: 'admin_creationtime', from: since, to: end })
    .then(value => ({ value, problems: [] }), e => ({ problems: [`App-Starts aus dem CoE-Audit-Log nicht lesbar: ${message(e)}`] })));
  // Letzter Start aller, die im Zeitraum gestartet haben (gleiche Zeitspanne wie die Starts)
  const lastP = cachedPart<{ [upn: string]: string }>(`${key}|last`, () => service.getGroupedMax('admin_auditlog', 'admin_userupn', LAUNCH_FILTER, 'admin_creationtime',
    { field: 'admin_creationtime', from: since, to: end })
    .then(value => ({ value, problems: [] }), e => ({ problems: [`Letzter App-Start aus dem CoE-Audit-Log nicht lesbar: ${message(e)}`] })));
  const appsP = cachedPart(`${base}|apps`, () => loadPremiumApps(service));
  const flowsP = cachedPart(`${base}|flows`, () => loadFlowCounts(service));

  const first = Promise.all([holdersP, pairsP, lastP, appsP, flowsP]).then(([holders, pairsR, lastR, appsR, flowsR]) => {
    const lic = holders.value!;
    const problems: string[] = [];
    if (lic.skuSource === 'ids') {
      problems.push('Namen der Lizenzen nicht lesbar – Premium-Lizenzen können nicht erkannt werden.');
    } else if (lic.unnamed) {
      problems.push(`Namen von ${lic.unnamed} Lizenzart(en) nicht lesbar – ist darunter eine Premium-Lizenz, fehlen deren Inhaber hier.`);
    }
    [pairsR, lastR, appsR, flowsR].forEach(r => r.problems.forEach(p => problems.push(p)));
    const pairs = pairsR.value;
    const apps = appsR.value;
    const flows = flowsR.value;
    if (pairs && pairs.length === 0) {
      problems.push(`Im CoE-Audit-Log gibt es in den letzten ${days} Tagen keine App-Starts – ist die Audit-Log-Synchronisierung des CoE eingerichtet? Ohne sie gelten alle Power-Apps-Lizenzen als ungenutzt.`);
    }
    // Abgeschnitten = unvollständig: dann gilt nur „genutzt“ als Aussage, „ungenutzt“ wird zu „nicht prüfbar“
    const appsComplete = !!apps && apps.complete;
    const flowsComplete = !!flows && flows.complete;
    const premiumApps = apps ? apps.ids : {};
    const usage: { [upn: string]: { premium: number; any: number; apps: { [id: string]: boolean }; appCount: number } } = {};
    (pairs || []).forEach(p => {
      const u = usage[p.a] = usage[p.a] || { premium: 0, any: 0, apps: {}, appCount: 0 };
      u.any += p.n;
      if (premiumApps[p.b]) {
        u.premium += p.n;
        if (!u.apps[p.b]) {
          u.apps[p.b] = true;
          u.appCount++;
        }
      }
    });
    const lastBy: { [upn: string]: string } = {};
    const last = lastR.value || {};
    Object.keys(last).forEach(k => { lastBy[k.toLowerCase()] = last[k]; });
    const flowCount = flows ? flows.counts : {};

    const rows: IOptRow[] = lic.users.map(user => {
      const upn = user.upn.toLowerCase();
      const use = usage[upn];
      const activeFlows = flowCount[user.id.toLowerCase()] || 0;
      const licenses: IOptLicense[] = lic.skus.filter(s => user.skus.indexOf(s.id) >= 0).map(s => ({
        ...s,
        // Ohne App-Starts oder ohne Lizenzklasse der Apps keine Aussage „ungenutzt“ (sonst gälte jede Lizenz als Einsparung)
        used: s.kind === 'apps'
          ? (pairs && apps ? (!!use && use.premium > 0 ? true : appsComplete ? false : undefined) : undefined)
          : (flows ? (activeFlows > 0 ? true : flowsComplete ? false : undefined) : undefined)
      }));
      const known = licenses.filter(l => l.used !== undefined);
      const status: IOptRow['status'] = !known.length ? 'unknown'
        : known.every(l => l.used) ? 'used' : known.every(l => !l.used) ? 'unused' : 'partial';
      return {
        user, licenses,
        premiumLaunches: use ? use.premium : 0,
        premiumApps: use ? use.appCount : 0,
        anyLaunches: use ? use.any : 0,
        lastLaunch: lastBy[upn] || '',
        activeFlows,
        status
      };
    });
    // Lange Historie nur nötig, wenn der Zeitraum lesbar war und es Personen ohne Start darin gibt
    const lastPending = !!lastR.value && rows.some(r => !r.lastLaunch && !!r.user.upn);
    // Stand = Zeitpunkt der Lizenzdaten (können bis zu 15 Minuten zwischengespeichert sein)
    return { rows, skus: lic.skus, days, problems, loadedAt: lic.loadedAt, lastPending } as IOptData;
  });

  let historyFailed = false;
  const full = first.then(async d => {
    if (!d.lastPending) {
      return d;
    }
    const seen: { [upn: string]: boolean } = {};
    const upns: string[] = [];
    d.rows.forEach(r => {
      const upn = r.user.upn.toLowerCase();
      if (upn && !r.lastLaunch && !seen[upn]) {
        seen[upn] = true;
        upns.push(upn);
      }
    });
    const blocks: string[][] = [];
    for (let i = 0; i < upns.length; i += UPN_BLOCK) {
      blocks.push(upns.slice(i, i + UPN_BLOCK));
    }
    const older: { [upn: string]: string } = {};
    const problems = d.problems.slice();
    try {
      // Nur diese Personen, nur vor dem Zeitraum (der Zeitraum selbst ist schon ausgewertet); der Dienst begrenzt die Parallelität
      // im Hintergrund höchstens 2 Blöcke gleichzeitig; nach dem ersten Fehler keine weiteren Blöcke mehr abfragen
      let blockFailed = false;
      const results = await Promise.all(blocks.map(block => inBackground(() => (blockFailed
        ? Promise.resolve({} as { [upn: string]: string })
        : service.getGroupedMax('admin_auditlog', 'admin_userupn',
          `${LAUNCH_FILTER} and (${block.map(u => `admin_userupn eq '${u.replace(/'/g, "''")}'`).join(' or ')})`, 'admin_creationtime',
          { field: 'admin_creationtime', from: new Date(Date.now() - LAST_START_DAYS * 86400000), to: since })
          .catch((e: unknown) => { blockFailed = true; throw e; })))));
      results.forEach(res => Object.keys(res).forEach(k => {
        const upn = k.toLowerCase();
        if (!older[upn] || res[k] > older[upn]) {
          older[upn] = res[k];
        }
      }));
    } catch (e) {
      historyFailed = true;
      problems.push(`Letzter App-Start aus dem CoE-Audit-Log nicht lesbar: ${message(e)}`);
    }
    const rows = d.rows.map(r => {
      const found = !r.lastLaunch ? older[r.user.upn.toLowerCase()] : undefined;
      return found ? { ...r, lastLaunch: found } : r;
    });
    return { ...d, rows, problems, lastPending: false };
  });

  const run = { at: Date.now(), first, full };
  runs[key] = run;
  const drop = (): void => { if (runs[key] === run) { delete runs[key]; } };
  first.catch(drop);
  // Lauf mit gescheiterten Teilen nicht 15 Minuten festhalten – beim nächsten Öffnen werden nur diese Teile neu versucht
  Promise.all([pairsP, lastP, appsP, flowsP]).then(rs => { if (rs.some(r => r.value === undefined)) { drop(); } }, drop);
  full.then(() => { if (historyFailed) { drop(); } }, drop);
  return run;
}

/** reloadKey: geändert (z. B. „Aktualisieren“ im Cockpit) = Lizenzdaten neu laden statt aus dem Zwischenspeicher. */
export function loadLicenseOptimization(service: DataverseService, graph: MSGraphClientFactory, days: number, reloadKey?: string): Promise<IOptData> {
  return startLicenseOptimization(service, graph, days, reloadKey).full;
}
