import { PowerPlatformApiService, PpApiError, PPAPI_VERSIONS } from '../services/PowerPlatformApiService';

/**
 * Copilot-Credits (Copilot Studio) und Abrechnungspläne – live aus der Power Platform API, ohne CoE/Dataverse.
 * Copilot-Credits heißen in der API „MCSMessages“ (Entitlement-ID).
 */
export const CREDITS_KEY = 'copilot-credits';
export const BILLING_KEY = 'billing-plans';
export const GROUP_LICENSING = 'Lizenzen & Kapazität';
export const MCS = 'MCSMessages';
/** Wie lange geladene Daten beim Wechsel zwischen den Ansichten wiederverwendet werden. */
export const CREDITS_CACHE_MS = 15 * 60 * 1000;
/** Parallele Abfragen je Environment. */
export const CREDITS_CONCURRENCY = 6;

export type CreditStatus = 'within' | 'overage' | 'covered' | '';

export interface ICreditRow {
  environmentId: string;
  name: string;
  /** Environment-Typ (deutsch) */
  type: string;
  managed?: boolean;
  /** Zugewiesene Copilot-Credits; undefined = keine Zuweisung */
  allocated?: number;
  /** Verbraucht aus Prepaid-Kapazität */
  consumed?: number;
  /** Laut API noch verfügbar (zugewiesen − verbraucht) */
  available?: number;
  status: CreditStatus;
  /** „Aus der verfügbaren Tenant-Kapazität ziehen“ (Regel TenantPool) */
  tenantPool?: boolean;
  /** Verrechnet über einen Abrechnungsplan mit Copilot Studio */
  payGo: boolean;
  /** Name des verknüpften Abrechnungsplans (auch wenn er Copilot Studio nicht verrechnet) */
  payGoPlan?: string;
  payGoConsumed?: number;
  updatedOn?: string;
  /** Details je Environment geladen? */
  detail: 'ok' | 'missing' | 'error';
  /** true = Details werden noch geladen (Zwischenstand) */
  pending?: boolean;
}

export interface ICreditSummary {
  purchased?: number;
  allocated?: number;
  consumed?: number;
  /** Noch zuweisbar (gekauft − zugewiesen) */
  assignable?: number;
  payGoConsumed?: number;
  status?: CreditStatus;
}

export interface IBillingPlan {
  id: string;
  name: string;
  status: string;
  location: string;
  subscriptionId: string;
  resourceGroup: string;
  createdOn: string;
  products: string[];
  /** Verrechnet Copilot Studio? (Fehlen die Produktangaben, wird „ja“ angenommen.) */
  copilot: boolean;
  environments: { id: string; name: string }[];
}

export interface ICreditsData {
  rows: ICreditRow[];
  summary: ICreditSummary;
  plans: IBillingPlan[];
  plansError?: string;
  loadedAt: Date;
  /** true = alle Environments des Tenants geprüft, false = nur solche mit Zuweisung, Verbrauch oder Abrechnungsplan */
  allChecked: boolean;
  envTotal?: number;
  warnings: string[];
  /** true = Zwischenstand (Details je Environment werden noch geladen) */
  partial?: boolean;
  /** Verbrauch je Agent im laufenden Monat (fehlt = nicht abrufbar) */
  agents?: IAgentCredit[];
}

// ---------- Rohformate der API (nur die genutzten Felder) ----------
interface IValue { value?: number; autoAllocated?: number; lastUpdatedOn?: string }
interface IRule { ruleType?: string; enabled?: boolean }
interface IEnvEntitlement {
  entitlementId?: string;
  environmentId?: string;
  environmentName?: string;
  environmentType?: string;
  isManagedEnvironment?: boolean;
  entitlement?: {
    capacity?: { allocated?: IValue; consumed?: IValue; availableQuantity?: number; status?: string; enforcementRules?: IRule[] };
    payGo?: { consumed?: IValue; entitled?: IValue };
  };
}
interface ITenantEntitlement {
  entitlementId?: string;
  entitlement?: {
    capacity?: { entitled?: IValue; allocated?: IValue; consumed?: IValue; availableQuantity?: number; status?: string };
    payGo?: { consumed?: IValue };
  };
}
interface ICurrencyReport { currencyType?: string; purchased?: number; allocated?: number }
interface IAllocation { environmentId?: string; currencyAllocations?: { currencyType?: string; allocated?: number; autoAllocated?: number; enforcementRules?: IRule[] }[] }
interface IPolicy {
  id?: string; name?: string; status?: string; location?: string; createdOn?: string;
  billingInstrument?: { subscriptionId?: string; resourceGroup?: string };
  payGoEntitlements?: { entitlementId?: string; productCategory?: string; payAsYouGoState?: boolean }[];
}
interface IPolicyEnv { environmentId?: string; billingPolicyId?: string }
interface IEnvironment { id?: string; environmentId?: string; name?: string; displayName?: string; type?: string; environmentSku?: string; properties?: { displayName?: string; environmentSku?: string } }
/** Verbrauch je Ressource (Agent). Die API liefert flache Zeilen oder value[].resources[] (mit includeFields) – beides wird gelesen. */
interface IResource {
  environmentId?: string; resourceId?: string; consumed?: number; unit?: string;
  metadata?: { ResourceName?: string; resourceName?: string };
  resources?: IResource[];
}

/** Copilot-Credits je Agent (laufender Monat, über Kanäle/Funktionen summiert). */
export interface IAgentCredit {
  /** Agent-ID (klein) */
  resourceId: string;
  /** Power-Platform-ID des Environments (klein) */
  environmentId: string;
  name: string;
  consumed: number;
}

/** Verschachtelte Form (value[].resources[]) flach machen. */
export function flattenResources(list: IResource[]): IResource[] {
  const out: IResource[] = [];
  (list || []).forEach(r => {
    if (r && Array.isArray(r.resources)) {
      // Felder der übergeordneten Zeile (z. B. Environment) erben, wenn die Unterzeile sie nicht hat
      r.resources.forEach(x => {
        if (x) {
          out.push({ environmentId: r.environmentId, resourceId: r.resourceId, metadata: r.metadata, unit: r.unit, ...x });
        }
      });
    } else if (r) {
      out.push(r);
    }
  });
  return out;
}

/** Je Agent (und Environment) summieren. */
export function agentCredits(list: IResource[]): IAgentCredit[] {
  const map: { [k: string]: IAgentCredit } = {};
  flattenResources(list).forEach(r => {
    const id = String(r.resourceId || '').toLowerCase();
    const env = String(r.environmentId || '').toLowerCase();
    if (!id) {
      return;
    }
    const k = `${env}|${id}`;
    const name = (r.metadata && (r.metadata.ResourceName || r.metadata.resourceName)) || '';
    if (!map[k]) {
      map[k] = { resourceId: id, environmentId: env, name, consumed: 0 };
    }
    map[k].consumed += Number(r.consumed) || 0;
    if (!map[k].name && name) {
      map[k].name = name;
    }
  });
  return Object.keys(map).map(k => map[k]);
}

/** Nur der Verbrauch je Agent im laufenden Monat (für „Agents ohne Nutzung“). */
export async function loadAgentCredits(api: PowerPlatformApiService): Promise<{ agents: IAgentCredit[]; truncated: boolean }> {
  const now = new Date();
  const monthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const r = await api.getAllInfo<IResource>(`/licensing/entitlements/${MCS}/resources?fromDate=${isoDate(monthStart)}&toDate=${isoDate(now)}`);
  return { agents: agentCredits(r.items), truncated: r.truncated };
}

const TYPE_LABEL: { [k: string]: string } = {
  production: 'Produktion', sandbox: 'Sandbox', developer: 'Developer', default: 'Default', trial: 'Testversion',
  subscriptionbasedtrial: 'Testversion (Abo)', teams: 'Teams', support: 'Support', preview: 'Vorschau', platform: 'Plattform'
};

export function typeLabel(t: string | undefined): string {
  if (!t) {
    return '';
  }
  return TYPE_LABEL[t.toLowerCase()] || t;
}

export const STATUS_LABEL: { [k in CreditStatus]: string } = {
  within: 'Im Rahmen',
  overage: 'Überschritten',
  covered: 'Überschritten (gedeckt)',
  '': '–'
};

export const STATUS_HINT: { [k in CreditStatus]: string } = {
  within: 'Verbrauch liegt innerhalb der zugewiesenen Copilot-Credits.',
  overage: 'Die Zuweisung ist aufgebraucht und nichts fängt den Mehrverbrauch auf – Agents können stoppen.',
  covered: 'Die Zuweisung ist aufgebraucht; der Mehrverbrauch wird aus der Tenant-Kapazität oder über Pay-as-you-go gedeckt.',
  '': ''
};

function statusOf(s: string | undefined): CreditStatus {
  switch ((s || '').toLowerCase()) {
    case 'withincapacity': return 'within';
    case 'overage': return 'overage';
    case 'coveredoverage': return 'covered';
    default: return '';
  }
}

const PRODUCT_LABEL: { [k: string]: string } = {
  powerapps: 'Power Apps', powerautomate: 'Power Automate', powervirtualagent: 'Copilot Studio', copilotstudio: 'Copilot Studio',
  dataverse: 'Dataverse', powerpages: 'Power Pages', d365apps: 'Dynamics 365', aibuilder: 'AI Builder', windows365: 'Windows 365'
};

export function productLabel(p: string): string {
  return PRODUCT_LABEL[p.toLowerCase()] || p;
}

export const PLAN_STATUS_LABEL: { [k: string]: string } = {
  enabled: 'Aktiv', disabled: 'Deaktiviert', disabledbysubscription: 'Durch Abo deaktiviert', suspended: 'Ausgesetzt', deleted: 'Gelöscht'
};

export function planStatusLabel(s: string): string {
  return PLAN_STATUS_LABEL[(s || '').toLowerCase()] || s.replace(/([a-z])([A-Z])/g, '$1 $2') || '–';
}

function num(v: IValue | number | undefined): number | undefined {
  if (typeof v === 'number') {
    return v;
  }
  return v && typeof v.value === 'number' ? v.value : undefined;
}

/** Riesige Platzhalterwerte der API (z. B. 1.79e308 = „unbegrenzt“) nicht als Zahl anzeigen. */
function sane(n: number | undefined): number | undefined {
  return n === undefined || !isFinite(n) || Math.abs(n) > 1e12 ? undefined : n;
}

function arrayOf<T>(x: unknown): T[] {
  if (Array.isArray(x)) {
    return x as T[];
  }
  const v = x && (x as { value?: T[] }).value;
  return Array.isArray(v) ? v : [];
}

function lower(id: string | undefined): string {
  return String(id || '').toLowerCase();
}

function settle<T>(p: Promise<T>): Promise<{ ok: true; value: T } | { ok: false; error: PpApiError }> {
  return p.then(value => ({ ok: true as const, value }), (error: PpApiError) => ({ ok: false as const, error }));
}

function isoDate(d: Date): string {
  const two = (n: number): string => (n < 10 ? '0' : '') + n;
  return `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`;
}

function sleep(ms: number): Promise<void> {
  return new Promise<void>(resolve => setTimeout(resolve, ms));
}

/** Pause für alle Abfragen, wenn die API trotz Wiederholungen drosselt (gemeinsame Bremse statt jeder Abfrage einzeln). */
const THROTTLE_PAUSE_MS = 15000;

export interface ILoadOptions {
  /** Alle Environments des Tenants prüfen (langsamer) */
  all: boolean;
  onProgress?: (done: number, total: number) => void;
  cancelled?: () => boolean;
  /** Zwischenstand: Zeilen aus den Sammelabfragen, während die Details je Environment noch geladen werden */
  onPartial?: (data: ICreditsData) => void;
}

/**
 * Lädt Copilot-Credits und Abrechnungspläne.
 * 1. Tenant-Summen, Zuweisungen je Environment, Abrechnungspläne, Environment-Namen und Verbrauch (laufender Monat) parallel;
 *    die Environments der Abrechnungspläne werden gleich nach den Plänen gelesen (nicht erst nach allen Abfragen)
 * 2. Details je relevantem Environment (Zuweisung, Verbrauch, Status, Pay-as-you-go) – die Zeilen sind vorher schon da
 */
export async function loadCopilotCredits(api: PowerPlatformApiService, opts: ILoadOptions): Promise<ICreditsData> {
  const warnings: string[] = [];
  const now = new Date();
  const monthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  /** Listen über mehr als 50 Seiten: abgeschnitten – warnen statt still weniger anzeigen */
  const listOf = <T>(what: string) => (r: { items: T[]; truncated: boolean }): T[] => {
    if (r.truncated) {
      warnings.push(`${what}: Die Liste ist sehr lang und wurde nach 50 Seiten abgeschnitten – Angaben können fehlen.`);
    }
    return r.items;
  };

  // Abrechnungspläne + ihre Environments (startet, sobald die Pläne da sind)
  const policyP = api.getAllInfo<IPolicy>('/licensing/billingPolicies', PPAPI_VERSIONS.billing).then(listOf<IPolicy>('Abrechnungspläne'));
  const planOf: { [envId: string]: IBillingPlan } = {};
  const plansP: Promise<IBillingPlan[]> = policyP.then(list => Promise.all(list.map(async p => {
    const products = (p.payGoEntitlements || []).filter(x => x.payAsYouGoState).map(x => productLabel(x.productCategory || x.entitlementId || ''));
    const unique = products.filter((x, i) => x && products.indexOf(x) === i);
    const plan: IBillingPlan = {
      id: String(p.id || ''),
      name: p.name || String(p.id || ''),
      status: p.status || '',
      location: p.location || '',
      subscriptionId: (p.billingInstrument && p.billingInstrument.subscriptionId) || '',
      resourceGroup: (p.billingInstrument && p.billingInstrument.resourceGroup) || '',
      createdOn: p.createdOn || '',
      products: unique,
      copilot: !p.payGoEntitlements || !p.payGoEntitlements.length
        || p.payGoEntitlements.some(x => !!x.payAsYouGoState && (lower(x.entitlementId) === lower(MCS) || lower(x.productCategory) === 'powervirtualagent')),
      environments: []
    };
    if (plan.id) {
      try {
        const envs = listOf<IPolicyEnv>(`Environments des Abrechnungsplans „${plan.name}“`)(
          await api.getAllInfo<IPolicyEnv>(`/licensing/billingPolicies/${encodeURIComponent(plan.id)}/environments`, PPAPI_VERSIONS.billing));
        plan.environments = envs.map(e => ({ id: lower(e.environmentId), name: '' })).filter(e => !!e.id);
      } catch (e) {
        if ((e as PpApiError).kind !== 'notFound') {
          warnings.push(`Environments des Abrechnungsplans „${plan.name}“ nicht abrufbar.`);
        }
      }
    }
    return plan;
  })));
  plansP.catch(() => undefined); // Fehler kommt über policyR

  const [tenantR, reportR, allocR, policyR, envR, resR] = await Promise.all([
    settle(api.get<ITenantEntitlement>(`/licensing/entitlements/${MCS}`)),
    settle(api.get<ICurrencyReport[] | { value?: ICurrencyReport[] }>('/licensing/tenantCapacity/currencyReports')),
    settle(api.getAllInfo<IAllocation>('/licensing/allocationsByEnvironment').then(listOf<IAllocation>('Zuweisungen je Environment'))),
    settle(policyP),
    settle(api.getAllInfo<IEnvironment>('/environmentmanagement/environments', PPAPI_VERSIONS.environments).then(listOf<IEnvironment>('Environment-Liste'))),
    settle(api.getAllInfo<IResource>(`/licensing/entitlements/${MCS}/resources?fromDate=${isoDate(monthStart)}&toDate=${isoDate(now)}`)
      .then(listOf<IResource>('Verbrauch je Agent (laufender Monat)')))
  ]);

  // Ohne Berechtigung bringt keine Abfrage etwas → Fehler nach oben (Hinweis auf Rolle/Freigabe).
  const results = [tenantR, reportR, allocR, policyR, envR, resR];
  if (results.every(r => !r.ok)) {
    const errs = results.map(r => (r as { error: PpApiError }).error);
    throw errs.filter(e => e.kind === 'consent')[0] || errs.filter(e => e.kind === 'forbidden')[0] || errs[0];
  }

  // Namen und Typen aus der Environment-Liste
  const names: { [id: string]: { name: string; type: string } } = {};
  if (envR.ok) {
    envR.value.forEach(e => {
      const id = lower(e.environmentId || e.name || e.id);
      if (id) {
        names[id] = { name: e.displayName || (e.properties && e.properties.displayName) || id, type: e.type || e.environmentSku || (e.properties && e.properties.environmentSku) || '' };
      }
    });
  } else if (envR.error.kind !== 'notFound') {
    warnings.push('Environment-Liste nicht verfügbar – Namen kommen aus den Lizenzdaten.');
  }

  // Zuweisungen
  const alloc: { [id: string]: { allocated?: number; tenantPool?: boolean } } = {};
  if (allocR.ok) {
    allocR.value.forEach(a => {
      const id = lower(a.environmentId);
      const c = (a.currencyAllocations || []).filter(x => lower(x.currencyType) === lower(MCS))[0];
      if (id && c) {
        const rule = (c.enforcementRules || []).filter(r => lower(r.ruleType) === 'tenantpool')[0];
        alloc[id] = { allocated: (c.allocated || 0) + (c.autoAllocated || 0), tenantPool: rule ? rule.enabled !== false : undefined };
      }
    });
  } else if (allocR.error.kind !== 'notFound') {
    warnings.push(`Zuweisungen je Environment nicht abrufbar (${allocR.error.message}).`);
  }

  // Verbrauch laufender Monat (je Agent/Ressource) → Environments mit Verbrauch
  const usedEnvs: { [id: string]: number } = {};
  const agents: IAgentCredit[] | undefined = resR.ok ? agentCredits(resR.value) : undefined;
  if (resR.ok) {
    flattenResources(resR.value).forEach(r => {
      const id = lower(r.environmentId);
      if (id) {
        usedEnvs[id] = (usedEnvs[id] || 0) + (r.consumed || 0);
      }
    });
  }

  let plans: IBillingPlan[] = [];
  let plansError: string | undefined;
  if (policyR.ok) {
    plans = await plansP;
    plans.forEach(plan => plan.environments.forEach(e => { planOf[e.id] = plan; }));
    plans.sort((a, b) => a.name.localeCompare(b.name));
  } else {
    plansError = policyR.error.kind === 'forbidden' ? 'Für Abrechnungspläne fehlt die Berechtigung (Rolle „Power Platform Administrator“).' : policyR.error.message;
  }

  // Relevante Environments (Objekt-Map statt indexOf)
  const ids: string[] = [];
  const seen: { [id: string]: boolean } = {};
  const add = (id: string): void => {
    if (id && !seen[id]) {
      seen[id] = true;
      ids.push(id);
    }
  };
  Object.keys(alloc).forEach(add);
  Object.keys(planOf).forEach(add);
  Object.keys(usedEnvs).forEach(add);
  if (opts.all) {
    Object.keys(names).forEach(add);
  }

  // Details je Environment
  const details: { [id: string]: IEnvEntitlement | null | undefined } = {};
  const finished: { [id: string]: boolean } = {};

  const buildRows = (): ICreditRow[] => ids.map(id => {
    const d = details[id];
    const cap = d && d.entitlement ? d.entitlement.capacity : undefined;
    const pg = d && d.entitlement ? d.entitlement.payGo : undefined;
    const a = alloc[id];
    const plan = planOf[id];
    const rule = cap && (cap.enforcementRules || []).filter(r => lower(r.ruleType) === 'tenantpool')[0];
    const allocated = sane(cap && cap.allocated ? (num(cap.allocated) || 0) + (cap.allocated.autoAllocated || 0) : a && a.allocated);
    const nm = names[id];
    const capConsumed = cap ? sane(num(cap.consumed)) : undefined;
    const row: ICreditRow = {
      environmentId: id,
      name: (d && d.environmentName) || (nm && nm.name) || id,
      type: typeLabel((d ? d.environmentType : undefined) || (nm ? nm.type : undefined)),
      managed: d ? d.isManagedEnvironment : undefined,
      allocated: allocated !== undefined && allocated > 0 ? allocated : undefined,
      consumed: capConsumed !== undefined ? capConsumed : usedEnvs[id],
      available: sane(cap ? cap.availableQuantity : undefined),
      status: statusOf(cap && cap.status),
      tenantPool: rule ? rule.enabled !== false : a ? a.tenantPool : undefined,
      payGo: !!plan && plan.copilot,
      payGoPlan: plan ? plan.name : undefined,
      payGoConsumed: sane(num(pg ? pg.consumed : undefined)),
      updatedOn: (cap && cap.consumed && cap.consumed.lastUpdatedOn) || undefined,
      detail: d ? 'ok' : d === null ? 'missing' : 'error'
    };
    if (!finished[id]) {
      row.pending = true;
    }
    return row;
  });

  const buildData = (rows: ICreditRow[], partial: boolean): ICreditsData => {
    // Namen auch in den Abrechnungsplänen
    const rowName: { [id: string]: string } = {};
    rows.forEach(r => { rowName[r.environmentId] = r.name; });
    plans.forEach(p => p.environments.forEach(e => { e.name = rowName[e.id] || (names[e.id] && names[e.id].name) || e.id; }));

    // Summen: bevorzugt die Tenant-Werte der API, sonst Währungsbericht bzw. Summe der Zeilen
    const summary: ICreditSummary = {};
    const sum = (f: (r: ICreditRow) => number | undefined): number => rows.reduce((s, r) => s + (f(r) || 0), 0);
    if (tenantR.ok && tenantR.value && tenantR.value.entitlement) {
      const cap = tenantR.value.entitlement.capacity;
      summary.purchased = sane(num(cap && cap.entitled));
      summary.allocated = sane(cap && cap.allocated ? (num(cap.allocated) || 0) + (cap.allocated.autoAllocated || 0) : undefined);
      summary.consumed = sane(num(cap && cap.consumed));
      summary.payGoConsumed = sane(num(tenantR.value.entitlement.payGo && tenantR.value.entitlement.payGo.consumed));
      summary.status = statusOf(cap && cap.status);
    }
    if (reportR.ok) {
      const rep = arrayOf<ICurrencyReport>(reportR.value).filter(r => lower(r.currencyType) === lower(MCS))[0];
      if (rep) {
        if (summary.purchased === undefined) {
          summary.purchased = sane(rep.purchased);
        }
        if (summary.allocated === undefined) {
          summary.allocated = sane(rep.allocated);
        }
      }
    }
    if (summary.allocated === undefined && rows.length) {
      summary.allocated = sum(r => r.allocated);
    }
    if (summary.consumed === undefined && rows.length) {
      summary.consumed = sum(r => r.consumed);
    }
    if (summary.payGoConsumed === undefined && rows.some(r => r.payGoConsumed !== undefined)) {
      summary.payGoConsumed = sum(r => r.payGoConsumed);
    }
    if (summary.purchased !== undefined && summary.allocated !== undefined) {
      summary.assignable = Math.max(0, summary.purchased - summary.allocated);
    }
    return {
      rows,
      summary,
      plans,
      plansError,
      loadedAt: new Date(),
      allChecked: opts.all,
      envTotal: envR.ok ? envR.value.length : undefined,
      warnings: warnings.slice(),
      partial: partial || undefined,
      agents
    };
  };

  // Zwischenstand sofort (Zeilen aus den Sammelabfragen), danach höchstens jede Sekunde
  let lastPartial = 0;
  const partial = (force: boolean): void => {
    if (opts.onPartial && (force || Date.now() - lastPartial > 1000)) {
      lastPartial = Date.now();
      opts.onPartial(buildData(buildRows(), true));
    }
  };
  partial(true);

  let done = 0;
  if (opts.onProgress) {
    opts.onProgress(0, ids.length);
  }
  // Gemeinsame Bremse: drosselt die API trotz Wiederholungen, pausieren alle Abfragen und die betroffene kommt noch einmal dran
  const queue = ids.slice();
  const attempts: { [id: string]: number } = {};
  let pausedUntil = 0;
  const stop = (): boolean => !!opts.cancelled && opts.cancelled();
  const worker = async (): Promise<void> => {
    while (queue.length && !stop()) {
      const wait = pausedUntil - Date.now();
      if (wait > 0) {
        await sleep(wait);
        continue;
      }
      const id = queue.shift()!;
      try {
        const list = arrayOf<IEnvEntitlement>(await api.get<unknown>(`/licensing/environments/${encodeURIComponent(id)}/entitlements`));
        details[id] = list.filter(e => lower(e.entitlementId) === lower(MCS))[0] || null;
      } catch (e) {
        const err = e as PpApiError;
        if (err && err.kind === 'throttled' && (attempts[id] || 0) < 2) {
          attempts[id] = (attempts[id] || 0) + 1;
          pausedUntil = Math.max(pausedUntil, Date.now() + THROTTLE_PAUSE_MS);
          queue.push(id);
          continue;
        }
        details[id] = err && err.kind === 'notFound' ? null : undefined;
      }
      finished[id] = true;
      done++;
      if (opts.onProgress) {
        opts.onProgress(done, ids.length);
      }
      partial(false);
    }
  };
  const workers: Promise<void>[] = [];
  for (let k = 0; k < Math.min(CREDITS_CONCURRENCY, ids.length); k++) {
    workers.push(worker());
  }
  await Promise.all(workers);
  const failed = ids.filter(id => details[id] === undefined).length;
  if (failed) {
    warnings.push(`Für ${failed} Environment(s) konnten keine Details geladen werden – angezeigt werden nur Zuweisung und Abrechnungsplan.`);
  }
  // Endstand: auch abgebrochene Environments gelten als fertig (ohne Details)
  ids.forEach(id => { finished[id] = true; });
  return buildData(buildRows(), false);
}

// ---------- Zuweisung je Environment ändern (Power Platform API, allocationsByEnvironment) ----------

/** Obergrenze für eine Eingabe (Schutz vor Tippfehlern wie einer Null zu viel) */
export const CREDITS_ALLOC_MAX = 100000000;

export interface IAllocRule { ruleType: string; enabled: boolean }
export interface IAllocCurrency { currencyType: string; allocated: number; enforcementRules: IAllocRule[] }

/** Aktuelle Zuweisung eines Environments laut Microsoft (live gelesen). */
export interface IEnvAllocation {
  environmentId: string;
  /** Manuell zugewiesene Copilot-Credits (änderbar) */
  allocated: number;
  /** Automatisch zugewiesen (z. B. aus Lizenzen) – nicht änderbar, zählt aber zur Anzeige „Zugewiesen“ */
  autoAllocated: number;
  /** Regel „Aus der verfügbaren Tenant-Kapazität ziehen“ (TenantPool); undefined = nicht gesetzt */
  tenantPool?: boolean;
  /** Alle Währungen des Environments, wie Microsoft sie liefert – werden beim Speichern unverändert mitgeschickt */
  currencies: IAllocCurrency[];
}

function intOf(v: unknown): number {
  const x = Number(v);
  return isFinite(x) && x > 0 ? Math.round(x) : 0;
}

function toEnvAllocation(envId: string, a: IAllocation | undefined): IEnvAllocation {
  const currencies: IAllocCurrency[] = ((a && a.currencyAllocations) || []).filter(c => !!c && !!c.currencyType).map(c => ({
    currencyType: String(c.currencyType),
    allocated: intOf(c.allocated),
    enforcementRules: (c.enforcementRules || []).filter(r => !!r && !!r.ruleType).map(r => ({ ruleType: String(r.ruleType), enabled: r.enabled !== false }))
  }));
  const raw = ((a && a.currencyAllocations) || []).filter(c => lower(c.currencyType) === lower(MCS))[0];
  const mcs = currencies.filter(c => lower(c.currencyType) === lower(MCS))[0];
  const pool = mcs ? mcs.enforcementRules.filter(r => lower(r.ruleType) === 'tenantpool')[0] : undefined;
  return {
    environmentId: envId,
    allocated: mcs ? mcs.allocated : 0,
    autoAllocated: raw ? intOf(raw.autoAllocated) : 0,
    tenantPool: pool ? pool.enabled : undefined,
    currencies
  };
}

/**
 * Zuweisung eines Environments live lesen. Erst die Einzelabfrage; liefert sie 404 (keine Zuweisung oder Route im Tenant
 * nicht verfügbar), aus der Gesamtliste suchen. Fehlt das Environment dort, hat es keine Zuweisung (0).
 */
export async function readEnvAllocation(api: PowerPlatformApiService, environmentId: string): Promise<IEnvAllocation> {
  const id = lower(environmentId);
  const pick = (list: IAllocation[]): IAllocation | undefined => list.filter(a => lower(a.environmentId) === id)[0];
  try {
    const one = await api.get<IAllocation | IAllocation[] | { value?: IAllocation[] }>(`/licensing/allocationsByEnvironment/${encodeURIComponent(id)}`);
    const list = arrayOf<IAllocation>(one);
    // Einzelabfrage: ein Eintrag ohne environmentId gehört zu diesem Environment (die ID steht in der URL)
    const found = list.length ? (pick(list) || (list.length === 1 && !list[0].environmentId ? list[0] : undefined))
      : (one && !Array.isArray(one) && (one as IAllocation).currencyAllocations ? one as IAllocation : undefined);
    if (found) {
      return toEnvAllocation(id, found);
    }
    if (list.length) {
      // Nicht eindeutig: lieber nichts ändern, als mit einer leeren Konfiguration alle Währungen und Regeln zu überschreiben
      throw new PpApiError('failed', 'Die Zuweisung dieses Environments ist nicht eindeutig lesbar – es wird nichts geändert.', 200,
        `Antwort mit ${list.length} Einträgen, keiner für ${id}.`);
    }
  } catch (e) {
    if (!(e instanceof PpApiError) || e.kind !== 'notFound') {
      throw e;
    }
  }
  const all = await api.getAllInfo<IAllocation>('/licensing/allocationsByEnvironment');
  const hit = pick(all.items);
  if (!hit && all.truncated) {
    // Liste unvollständig: „keine Zuweisung“ wäre geraten – ein PATCH würde die echte Konfiguration überschreiben
    throw new PpApiError('failed', 'Die Zuweisung dieses Environments ist nicht sicher lesbar (Liste unvollständig) – es wird nichts geändert.');
  }
  return toEnvAllocation(id, hit);
}

/** Noch zuweisbare Copilot-Credits im Tenant (gekauft − zugewiesen) live; undefined = nicht lesbar. */
export async function readAssignable(api: PowerPlatformApiService): Promise<number | undefined> {
  try {
    const rep = arrayOf<ICurrencyReport>(await api.get<ICurrencyReport[] | { value?: ICurrencyReport[] }>('/licensing/tenantCapacity/currencyReports'))
      .filter(r => lower(r.currencyType) === lower(MCS))[0];
    return rep && typeof rep.purchased === 'number' && typeof rep.allocated === 'number' ? sane(rep.purchased - rep.allocated) : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Body für PATCH /licensing/allocationsByEnvironment: Microsoft ersetzt damit die gesamte Konfiguration des Environments.
 * Deshalb alle Währungen und Regeln wie gelesen mitschicken und nur bei Copilot-Credits (MCSMessages) den Wert und
 * – wenn angegeben – die Regel TenantPool ändern.
 */
export function allocationPatchBody(current: IEnvAllocation, allocated: number, tenantPool: boolean | undefined): { environmentId: string; currencyAllocations: IAllocCurrency[] } {
  let found = false;
  const currencies = current.currencies.map(c => {
    if (lower(c.currencyType) !== lower(MCS)) {
      return { currencyType: c.currencyType, allocated: c.allocated, enforcementRules: c.enforcementRules.map(r => ({ ruleType: r.ruleType, enabled: r.enabled })) };
    }
    found = true;
    let rules = c.enforcementRules.map(r => ({ ruleType: r.ruleType, enabled: r.enabled }));
    if (tenantPool !== undefined) {
      if (rules.some(r => lower(r.ruleType) === 'tenantpool')) {
        rules = rules.map(r => (lower(r.ruleType) === 'tenantpool' ? { ruleType: r.ruleType, enabled: tenantPool } : r));
      } else {
        rules.push({ ruleType: 'TenantPool', enabled: tenantPool });
      }
    }
    return { currencyType: c.currencyType, allocated, enforcementRules: rules };
  });
  if (!found) {
    currencies.push({ currencyType: MCS, allocated, enforcementRules: tenantPool !== undefined ? [{ ruleType: 'TenantPool', enabled: tenantPool }] : [] });
  }
  return { environmentId: current.environmentId, currencyAllocations: currencies };
}
