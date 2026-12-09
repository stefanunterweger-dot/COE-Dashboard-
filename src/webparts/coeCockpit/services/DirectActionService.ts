import { AadHttpClient, AadHttpClientFactory, HttpClientResponse } from '@microsoft/sp-http';
import { ActionCode, COE_WRITTEN, DEVELOPER_NO_DISABLE, ENV_CONFIRMED, IActionRequest, UNMANAGED_DEVELOPER } from '../models/actions';
import { DataverseService, IAttributeMeta } from './DataverseService';
import { chooseManagedAttribute, detectStateAttribute, environmentAttributes } from '../models/devEnvironments';
import { PowerPlatformApiService, PpApiError } from './PowerPlatformApiService';
import { allocationPatchBody, CREDITS_ALLOC_MAX, IEnvAllocation, readAssignable, readEnvAllocation } from '../models/copilotCredits';

/**
 * Cockpit-Aktionen direkt im Webpart – im Namen der angemeldeten Person, ohne Flow und ohne Dienstkonto.
 * Microsoft prüft bei jedem Aufruf selbst, ob die Person die Rolle „Power Platform Administrator“ aktiv hat (PIM).
 *
 *  - Apps:  Power-Apps-Admin-Schnittstelle (api.powerapps.com, dieselbe wie „Power Apps for Admins“ und das
 *           PowerShell-Modul Microsoft.PowerApps.Administration.PowerShell) – Token für „PowerApps Service“
 *  - Flows: Power-Automate-Admin-Schnittstelle (api.flow.microsoft.com, wie „Power Automate for Admins“)
 *           – Token für „Microsoft Flow Service“
 *  - Environments: Power Platform API (api.powerplatform.com, offiziell dokumentiert)
 *
 * Nur „Solution löschen“ braucht zusätzlich Rechte im jeweiligen Environment (System Administrator) und läuft
 * deshalb weiter über den Flow „CoE Cockpit | Aktion ausführen“.
 */
export const POWERAPPS_RESOURCE = 'https://service.powerapps.com/';
export const FLOW_RESOURCE = 'https://service.flow.microsoft.com/';
const POWERAPPS_ADMIN = 'https://api.powerapps.com/providers/Microsoft.PowerApps/scopes/admin/environments';
const FLOW_ADMIN = 'https://api.flow.microsoft.com/providers/Microsoft.ProcessSimple/scopes/admin/environments';
/** Verwaltungsschnittstelle der Environments (BAP) – Token wie die Power-Apps-Verwaltung (wie die Microsoft-PowerShell-Befehle) */
const BAP_BASE = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform';
const BAP_ENVIRONMENTS = `${BAP_BASE}/scopes/admin/environments`;
/** Bestätigung von Deaktivieren/Aktivieren: so oft bzw. so lange den Zustand nachlesen (Vorschau setzt kürzere Werte). */
export const ENV_CONFIRM = { pollMs: 5000, maxMs: 45000 };
/** api-version für Lesen und Löschen eines Environments (wie Microsofts Terraform-Provider) */
const BAP_ENV_API = '2023-06-01';

interface ILiveEnvironment {
  sku: string;
  runtime: string;
  management: string;
  name: string;
  instanceUrl: string;
  /** governanceConfiguration.protectionLevel: „Standard“ = Managed, „Basic“ = nicht Managed */
  protection: string;
  /** ID der Umgebungsgruppe (leer = in keiner Gruppe) */
  group: string;
  /** properties.lastModifiedTime – letzte Änderung am Environment laut Microsoft */
  modified: string;
  /** Managed-Einstellungen (governanceConfiguration.settings.extendedSettings) – werden beim Ändern vollständig mitgeschickt */
  extendedSettings: { [k: string]: string };
  /** Von Microsoft gesperrte Vorgänge (lifecycleOperationsEnforcement): Vorgang (klein) → Grund */
  disallowed: { [op: string]: string };
}

/** Aktionen, die weiter der Flow ausführt (brauchen Rechte im Environment, die die Admin-Rolle nicht hat). */
export const FLOW_ACTIONS: ActionCode[] = ['soldelete', 'solpurgeflow', 'mailnotice'];

export function runsDirect(code: ActionCode): boolean {
  return FLOW_ACTIONS.indexOf(code) < 0;
}

export type DirectErrorKind = 'consent' | 'forbidden' | 'notFound' | 'rejected' | 'failed';

export class DirectActionError extends Error {
  constructor(public kind: DirectErrorKind, message: string, public detail?: string) {
    super(message);
    Object.setPrototypeOf(this, DirectActionError.prototype);
  }
}

export interface IDirectResult {
  /** Ergebnis für das Aktionsprotokoll */
  text: string;
  /** Hinweis, z. B. wenn das CoE-Inventar nicht aktualisiert werden konnte */
  note: string;
}

const FORBIDDEN = 'Zugriff verweigert. Für diese Aktion brauchst du die aktive Rolle „Power Platform Administrator“ (bei PIM vorher aktivieren; '
  + 'nach dem Aktivieren kann es einige Minuten dauern – notfalls einmal ab- und wieder anmelden).';

const CONSENT: { [resource: string]: string } = {
  [POWERAPPS_RESOURCE]: 'Das Webpart darf die Power-Apps-Verwaltung noch nicht aufrufen. Ein Administrator muss die Berechtigung „User“ der Microsoft-App '
    + '„PowerApps Service“ für SharePoint freigeben (scripts/Grant-CoeCockpitPermissions.ps1 -Actions).',
  [FLOW_RESOURCE]: 'Das Webpart darf die Power-Automate-Verwaltung noch nicht aufrufen. Ein Administrator muss die Berechtigungen „User“, „Flows.Read.All“ und '
    + '„Flows.Manage.All“ der Microsoft-App „Microsoft Flow Service“ für SharePoint freigeben (scripts/Grant-CoeCockpitPermissions.ps1 -Actions).'
};

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function wait(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function errorText(e: unknown): string {
  const m = typeof e === 'object' && e !== null ? (e as { message?: unknown }).message : undefined;
  return typeof m === 'string' && m ? m : String(e);
}

function isConsentError(msg: string): boolean {
  return /AADSTS(65001|650057|500011|50105|90094|65004)|consent|resource principal|not been granted|has not consented/i.test(msg);
}

function messageOf(text: string): string {
  try {
    const b = JSON.parse(text) as { error?: { message?: string; code?: string }; message?: string };
    return (b.error && (b.error.message || b.error.code)) || b.message || text;
  } catch {
    return text;
  }
}

/**
 * Microsoft lehnt das Umstellen auf Managed ab, wenn das Environment in einer Umgebungsgruppe liegt (409 „… because it is in an
 * environment group“). Umgebungsgruppen enthalten nur Managed Environments – das Environment ist also bereits Managed.
 */
function inEnvironmentGroup(...errors: unknown[]): boolean {
  return errors.some(e => {
    if (!e) {
      return false;
    }
    const d = typeof e === 'object' ? (e as { detail?: unknown }).detail : undefined;
    return /environment group|GovernanceConfigurationChangeBlockedByGroup/i.test(`${errorText(e)} ${typeof d === 'string' ? d : ''}`);
  });
}

const ALREADY_MANAGED_IN_GROUP = 'Keine Änderung nötig: Das Environment liegt in einer Umgebungsgruppe (Environment group). In Umgebungsgruppen sind nur '
  + 'Managed Environments erlaubt – es ist also bereits Managed. Die Einstellungen (Regeln) kommen von der Gruppe und lassen sich nur dort ändern '
  + '(Power Platform Admin Center → Umgebungsgruppen). Das CoE-Inventar zeigt „Managed“ nach der nächsten Synchronisierung.';

/** 409 der Verwaltungsschnittstelle: Für das Environment läuft gerade ein anderer Vorgang (z. B. „OperationNotStartable“). */
function envBusy(e: unknown): unknown {
  if (e instanceof DirectActionError && e.kind === 'failed' && /^409:/.test(e.message) && !/environment group/i.test(e.message)) {
    return new DirectActionError('failed', 'Für dieses Environment läuft bei Microsoft gerade ein anderer Vorgang (evtl. auch der eben angestoßene) – bitte in ein paar '
      + `Minuten den Stand im Admin Center prüfen bzw. erneut versuchen. (Meldung von Microsoft: ${e.detail || e.message})`, e.detail);
  }
  return e;
}

/** Fehler der Power Platform API in die Sprache dieses Dienstes übersetzen. */
function fromPpApi(e: unknown): DirectActionError {
  if (e instanceof PpApiError) {
    const kind: DirectErrorKind = e.kind === 'consent' ? 'consent' : e.kind === 'forbidden' ? 'forbidden' : e.kind === 'notFound' ? 'notFound' : 'failed';
    let msg = e.message;
    if (kind === 'forbidden') {
      msg = e.detail ? `${FORBIDDEN} Meldung von Microsoft: ${e.detail}` : FORBIDDEN;
    } else if (kind === 'notFound') {
      msg = 'Das Environment wurde nicht gefunden (bereits gelöscht?).';
    } else if (e.status === 400 && /lifecycle|operation.*(progress|running|active)/i.test(e.detail || '')) {
      msg = 'Für dieses Environment läuft bei Microsoft gerade ein anderer Vorgang. Bitte in ein paar Minuten erneut versuchen.';
    } else if ((e.status === 400 || e.status === 409) && e.detail) {
      msg = `Power Platform API: ${e.detail}`;
    }
    return new DirectActionError(kind, msg, e.detail);
  }
  return new DirectActionError('failed', errorText(e));
}

/** Fehlende Freigabe zum Ändern der Copilot-Credits-Zuweisung */
export const CREDITS_WRITE_CONSENT = 'Das Webpart darf Copilot-Credits noch nicht zuweisen. Ein Administrator muss die Berechtigung „Licensing.Allocations.ReadWrite“ '
  + 'der „Power Platform API“ für SharePoint freigeben (API-Zugriff im SharePoint Admin Center bzw. scripts/Grant-CoeCockpitPermissions.ps1 -Actions).';

function creditsNumber(v: number): string {
  return new Intl.NumberFormat('de-AT', { maximumFractionDigits: 0 }).format(v);
}

/** Fehler beim Zuweisen von Copilot-Credits verständlich machen */
function creditsError(e: unknown): DirectActionError {
  const err = fromPpApi(e);
  const detail = err.detail || '';
  if (err.kind === 'consent') {
    return new DirectActionError('consent', CREDITS_WRITE_CONSENT, err.detail);
  }
  if (/TenantPoolLockedByPolicy/i.test(detail)) {
    return new DirectActionError('rejected', '„Aus der verfügbaren Tenant-Kapazität ziehen“ ist für dieses Environment durch eine Regel seiner Umgebungsgruppe festgelegt '
      + 'und lässt sich hier nicht ändern (Power Platform Admin Center → Umgebungsgruppen).', detail);
  }
  if (err.kind === 'forbidden') {
    return err;
  }
  if (e instanceof PpApiError && (e.kind === 'throttled' || e.status === 429 || e.status === 503)) {
    return new DirectActionError('failed', 'Die Power Platform API drosselt gerade – nichts geändert, bitte später erneut versuchen.', detail);
  }
  if (err.kind === 'notFound') {
    return new DirectActionError('failed', `Die Power Platform API hat die Zuweisung nicht gefunden bzw. nicht angenommen${detail ? `: ${detail}` : '.'}`, detail);
  }
  if (e instanceof PpApiError && (e.status === 400 || e.status === 409) && /insufficient|exceed|not enough|available capacity|capacity.*(exceed|insufficient)/i.test(detail)) {
    return new DirectActionError('rejected', `Microsoft lehnt die Menge ab – nicht genug freie Copilot-Credits im Tenant. Meldung: ${detail}`, detail);
  }
  return err;
}

/** Längste Wartezeit nach einer Drosselung (Retry-After darüber wird auf diesen Wert begrenzt) */
const THROTTLE_MAX_MS = 60000;

/**
 * Wartezeit nach 429/503: „Retry-After“ als Sekunden oder HTTP-Datum (höchstens 60 s). Ohne lesbaren Header (bei Aufrufen aus dem
 * Browser oft nicht freigegeben) exponentiell 4/8/16/32 s mit ±20 % Zufall, damit parallele Aufrufe nicht gleichzeitig wiederholen.
 */
function throttleDelay(res: HttpClientResponse, attempt: number): number {
  const raw = String((res.headers && res.headers.get('Retry-After')) || '').trim();
  let ms = NaN;
  if (/^\d+(\.\d+)?$/.test(raw)) {
    ms = Number(raw) * 1000;
  } else if (raw) {
    const at = Date.parse(raw);
    ms = isNaN(at) ? NaN : at - Date.now();
  }
  if (!isNaN(ms)) {
    return Math.min(Math.max(ms, 1000), THROTTLE_MAX_MS);
  }
  const base = Math.min(4000 * Math.pow(2, attempt), THROTTLE_MAX_MS);
  return Math.round(base * (0.8 + Math.random() * 0.4));
}

/** Optionale Steuerung von adminRequest (z. B. gemeinsame Begrenzung je Host über viele parallele Prüfungen). */
export interface IAdminRequestHooks {
  /** Vor jedem Versuch: Platz belegen (gemeinsame Begrenzung); die gelieferte Funktion gibt ihn wieder frei. */
  acquire?: () => Promise<() => void>;
  /** Drosselung erkannt (429/503): so lange (ms) wird gewartet – z. B. als gemeinsame Pause für alle Aufrufe desselben Hosts. */
  onThrottle?: (waitMs: number) => void;
  /** true = abbrechen; wird während der Wartezeit geprüft (wirft dann DirectActionError 'failed'). */
  stopped?: () => boolean;
}

/**
 * Aufruf einer Admin-Schnittstelle (Power Apps, Power Automate, BAP) mit Wiederholung bei Drosselung (429/503):
 * GET bis zu 5 Wiederholungen, andere Methoden bis zu 3. Liefert den Antworttext; Fehler als DirectActionError (consent, forbidden, notFound, failed).
 */
export async function adminRequest(
  getClient: () => Promise<AadHttpClient>, resource: string, method: 'GET' | 'POST' | 'PATCH' | 'DELETE', url: string, body?: unknown,
  hooks: IAdminRequestHooks = {}
): Promise<string> {
  const maxRetries = method === 'GET' ? 5 : 3;
  for (let attempt = 0; ; attempt++) {
    let res: HttpClientResponse;
    let text: string;
    const release = hooks.acquire ? await hooks.acquire() : undefined;
    try {
      try {
        const client = await getClient();
        res = await client.fetch(url, AadHttpClient.configurations.v1, {
          method,
          headers: { 'Accept': 'application/json', 'Content-Type': 'application/json' },
          body: body === undefined ? undefined : JSON.stringify(body)
        });
      } catch (e) {
        const msg = errorText(e);
        if (isConsentError(msg)) {
          throw new DirectActionError('consent', CONSENT[resource] || msg, msg);
        }
        throw new DirectActionError('failed', `Die Verwaltungsschnittstelle ist nicht erreichbar: ${msg}`, msg);
      }
      text = await res.text().catch(() => '');
    } finally {
      if (release) {
        release();
      }
    }
    if (res.ok) {
      return text;
    }
    if ((res.status === 429 || res.status === 503) && attempt < maxRetries) {
      const delay = throttleDelay(res, attempt);
      if (hooks.onThrottle) {
        hooks.onThrottle(delay);
      }
      // in kurzen Schritten warten, damit ein Abbruch sofort greift
      for (const end = Date.now() + delay; Date.now() < end;) {
        if (hooks.stopped && hooks.stopped()) {
          throw new DirectActionError('failed', 'Abgebrochen.');
        }
        await wait(Math.min(250, end - Date.now()));
      }
      continue;
    }
    const msg = messageOf(text) || `HTTP ${res.status}`;
    if (res.status === 401 || res.status === 403) {
      throw new DirectActionError(isConsentError(msg) ? 'consent' : 'forbidden', isConsentError(msg) ? (CONSENT[resource] || msg) : `${FORBIDDEN} (${msg})`, msg);
    }
    if (res.status === 404) {
      throw new DirectActionError('notFound', `Nicht gefunden – vermutlich bereits gelöscht oder in einem anderen Environment (${msg}).`, msg);
    }
    throw new DirectActionError('failed', `${res.status}: ${msg}`, msg);
  }
}

export class DirectActionService {
  private clients: { [resource: string]: Promise<AadHttpClient> } = {};

  constructor(
    private factory: AadHttpClientFactory,
    private ppApi: PowerPlatformApiService,
    /** CoE-Environment (für das Nachziehen des Inventars und die Solution-Prüfung) */
    private coe: DataverseService | undefined,
    /** E-Mail-Adresse → Entra-Objekt-ID (Microsoft Graph) */
    private resolveUser?: (mail: string) => Promise<string | undefined>,
    /** managedField: gewählte CoE-Spalte für den Managed-Status; tenantId: Entra-Tenant (Freigabe „Alle im Unternehmen“) */
    private opts: { managedField?: string; tenantId?: string } = {}
  ) {}

  private client(resource: string): Promise<AadHttpClient> {
    if (!this.clients[resource]) {
      const p = this.factory.getClient(resource);
      this.clients[resource] = p;
      p.catch(() => { delete this.clients[resource]; });
    }
    return this.clients[resource];
  }

  /** Aufruf einer Admin-Schnittstelle mit Wiederholung bei Drosselung. */
  private async call(resource: string, method: 'POST' | 'PATCH' | 'DELETE', url: string, body?: unknown): Promise<void> {
    await adminRequest(() => this.client(resource), resource, method, url, body);
  }

  /** Environment live aus der Verwaltungsschnittstelle (Typ, Zustand) – vor Löschen und Typ-Umstellung, nicht aus dem CoE. */
  private async liveEnvironment(env: string): Promise<ILiveEnvironment> {
    // Mit $expand wie Microsofts Terraform-Provider (dann liefert Microsoft auch die gesperrten Vorgänge); scheitert das, ohne $expand
    const get = (query: string): Promise<string> => adminRequest(() => this.client(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'GET', `${BAP_ENVIRONMENTS}/${env}?${query}api-version=${BAP_ENV_API}`);
    const text = await get('$expand=permissions,properties.capacity,properties/billingPolicy,properties/copilotPolicies&').catch((e: unknown) => {
      if (e instanceof DirectActionError && e.kind === 'failed') {
        return get('');
      }
      throw e;
    });
    interface IOp { type?: { id?: string }; reason?: { message?: string } }
    let p: {
      displayName?: string; environmentSku?: string; isDefault?: boolean; states?: { runtime?: { id?: string }; management?: { id?: string } };
      linkedEnvironmentMetadata?: { instanceUrl?: string }; lifecycleOperationsEnforcement?: { disallowedOperations?: IOp[] };
      governanceConfiguration?: { protectionLevel?: string; settings?: { extendedSettings?: { [k: string]: string } } };
      parentEnvironmentGroup?: { id?: string }; lastModifiedTime?: string;
    } = {};
    let parsed: { properties?: typeof p } | undefined;
    try {
      parsed = JSON.parse(text) as { properties?: typeof p };
    } catch {
      parsed = undefined;
    }
    // Ohne lesbare Daten keine Live-Prüfung – leere Felder würden sonst jede Prüfung bestehen
    if (!parsed || !parsed.properties || (!parsed.properties.environmentSku && parsed.properties.isDefault !== true)) {
      throw new DirectActionError('failed', 'Die Verwaltungsschnittstelle hat keine lesbaren Environment-Daten geliefert – Live-Prüfung nicht möglich, nichts geändert.');
    }
    p = parsed.properties;
    const disallowed: { [op: string]: string } = {};
    ((p.lifecycleOperationsEnforcement && p.lifecycleOperationsEnforcement.disallowedOperations) || []).forEach(o => {
      const id = String((o.type && o.type.id) || '').toLowerCase();
      if (id) {
        disallowed[id] = String((o.reason && o.reason.message) || 'von Microsoft gesperrt');
      }
    });
    return {
      sku: p.isDefault === true ? 'Default' : String(p.environmentSku || ''),
      // ohne Administrationsmodus lässt Microsoft states.runtime oft weg – dann „Enabled“ (wie Microsofts Terraform-Provider)
      runtime: String((p.states && p.states.runtime && p.states.runtime.id) || 'Enabled'),
      management: String((p.states && p.states.management && p.states.management.id) || ''),
      name: String(p.displayName || ''),
      instanceUrl: String((p.linkedEnvironmentMetadata && p.linkedEnvironmentMetadata.instanceUrl) || ''),
      protection: String((p.governanceConfiguration && p.governanceConfiguration.protectionLevel) || ''),
      // „00000000-…“ = in keiner Gruppe (so liefert Microsoft es nach dem Entfernen aus einer Gruppe)
      group: String((p.parentEnvironmentGroup && p.parentEnvironmentGroup.id) || '').replace(/^0{8}-0{4}-0{4}-0{4}-0{12}$/, ''),
      modified: String(p.lastModifiedTime || ''),
      extendedSettings: (p.governanceConfiguration && p.governanceConfiguration.settings && p.governanceConfiguration.settings.extendedSettings) || {},
      disallowed
    };
  }

  /**
   * Freigaben einer App nach einer Änderung neu lesen und die Anzahl (Benutzer, Gruppen – ohne Besitzer) ins CoE schreiben.
   * Nicht lesbar = kein Hinweis (der nächste CoE-Sync zieht es nach).
   */
  private async coeAppShareCounts(app: string, coeId: string): Promise<string> {
    if (!this.coe || !coeId) {
      return '';
    }
    interface IPerm { properties?: { roleName?: string; principal?: { type?: string } } }
    const list: IPerm[] = [];
    try {
      // alle Seiten lesen; nicht sicher vollständig (Seitenlimit, fremder Host, unerwartete Antwort) = nichts schreiben
      let url = `${app}/permissions?api-version=2016-11-01`;
      for (let n = 0; url; n++) {
        if (n >= 50 || (/^https:\/\//i.test(url) && !/^https:\/\/api\.powerapps\.com\//i.test(url))) {
          return '';
        }
        const text = await adminRequest(() => this.client(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'GET', url);
        const page = JSON.parse(text) as { value?: IPerm[]; nextLink?: string; '@odata.nextLink'?: string };
        if (!page || !Array.isArray(page.value)) {
          return '';
        }
        page.value.forEach(v => list.push(v));
        url = String(page.nextLink || page['@odata.nextLink'] || '');
      }
    } catch {
      return '';
    }
    const count = (type: string): number => list.filter(p => p.properties && p.properties.roleName !== 'Owner'
      && p.properties.principal && String(p.properties.principal.type || '').toLowerCase() === type).length;
    return this.coeUpdate('admin_apps', coeId, { admin_appsharedusers: count('user'), admin_appsharedgroups: count('group') });
  }

  /** Neuen Zustand bei Microsoft abwarten (Microsoft setzt ihn im Hintergrund um) – Ergebnis als Satz für das Protokoll. */
  private async confirmRuntime(env: string, target: string, word: string): Promise<string> {
    const started = Date.now();
    for (;;) {
      const live = await this.liveEnvironment(env).catch(() => undefined);
      if (live && live.runtime.toLowerCase() === target.toLowerCase()) {
        return `${ENV_CONFIRMED} ${word}.`;
      }
      if (!live) {
        return 'Den neuen Zustand konnte das Cockpit nicht nachlesen – bitte im Admin Center prüfen.';
      }
      if (Date.now() - started >= ENV_CONFIRM.maxMs) {
        return `Von Microsoft angenommen; nach ${Math.round(ENV_CONFIRM.maxMs / 1000)} Sekunden war es noch nicht ${word} – der Vorgang läuft weiter, bitte im Admin Center prüfen.`;
      }
      await wait(ENV_CONFIRM.pollMs);
    }
  }

  /** Tenant-Einstellungen (wie Get-TenantSettings bzw. Microsofts Terraform-Provider) – vollständiges Objekt. */
  public async tenantSettings(): Promise<{ [key: string]: unknown }> {
    const text = await adminRequest(() => this.client(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'POST', `${BAP_BASE}/listtenantsettings?api-version=2020-10-01`, {});
    return JSON.parse(text || '{}') as { [key: string]: unknown };
  }

  /** Mandantenisolation (Tenant-Isolation-Richtlinie). undefined = keine Richtlinie angelegt. */
  public async tenantIsolation(): Promise<{ isDisabled?: boolean; allowedTenants?: { tenantId?: string; direction?: { inbound?: boolean; outbound?: boolean } }[] } | undefined> {
    const tenant = String(this.opts.tenantId || '');
    if (!GUID.test(tenant)) {
      return undefined;
    }
    try {
      const text = await adminRequest(() => this.client(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'GET',
        `https://api.bap.microsoft.com/providers/PowerPlatform.Governance/v1/tenants/${tenant}/tenantIsolationPolicy`);
      return ((JSON.parse(text || '{}') as { properties?: unknown }).properties || {}) as { isDisabled?: boolean };
    } catch (e) {
      if (e instanceof DirectActionError && e.kind === 'notFound') {
        return undefined;
      }
      throw e;
    }
  }

  /** Liegt in diesem Environment das CoE (die Datenquelle des Cockpits)? */
  private isCoeEnvironment(instanceUrl: string): boolean {
    const host = (u: string): string => u.trim().toLowerCase().replace(/^https?:\/\//, '').replace(/[/:?#].*$/, '');
    return !!this.coe && !!instanceUrl && host(instanceUrl) === host(this.coe.baseUrl);
  }

  /** Zielperson/-gruppe als Entra-Objekt-ID. */
  private async target(req: IActionRequest): Promise<string> {
    const t = (req.targetUser || '').trim();
    if (GUID.test(t)) {
      return t;
    }
    if (!t) {
      throw new DirectActionError('rejected', 'Keine Person bzw. Gruppe angegeben.');
    }
    const id = this.resolveUser ? await this.resolveUser(t).catch(() => undefined) : undefined;
    if (!id) {
      throw new DirectActionError('rejected', `Die Person „${t}“ wurde nicht gefunden. Gruppen bitte aus den Vorschlägen wählen.`);
    }
    return id;
  }

  /** Löschen nur, wenn die Ressource laut CoE NICHT Teil einer Solution ist (unbekannt = ablehnen). */
  private async ensureNotInSolution(logicalName: string, field: string, coeId: string, label: string): Promise<void> {
    let value: unknown;
    try {
      value = this.coe ? (await this.coe.getRecord(logicalName, coeId))[field] : undefined;
    } catch {
      value = undefined;
    }
    if (value !== false) {
      throw new DirectActionError('rejected', `${label} ist Teil einer Solution (oder das ist im CoE nicht erfasst) – Löschen nur über die Solution (ALM).`);
    }
  }

  /**
   * CoE-Inventar sofort nachziehen (die CoE-Sync-Flows laufen nicht laufend) – vorher prüfen, ob die angemeldete Person in der
   * CoE-Tabelle schreiben darf. Fehler sind nur ein Hinweis: das Cockpit zeigt die Änderung über das Aktionsprotokoll ohnehin an.
   */
  private async coeUpdate(entitySet: string, id: string, values: { [field: string]: unknown }): Promise<string> {
    if (!this.coe || !id || !Object.keys(values).length) {
      return '';
    }
    const logical = entitySet.replace(/s$/, '');
    const access = await this.coe.canWrite(logical);
    if (access === 'no' || access === 'own') {
      return ` (CoE-Inventar nicht sofort aktualisiert: Du hast im CoE keine Schreibrechte auf die Tabelle „${logical}“${access === 'own' ? ' (nur auf eigene Datensätze)' : ''}. `
        + 'Im Cockpit siehst du die Änderung trotzdem (Aktionsprotokoll); das CoE zieht sie beim nächsten Sync nach. Abhilfe: im CoE-Environment die '
        + 'Sicherheitsrolle „Power Platform Admin SR“ zuweisen.)';
    }
    try {
      await this.coe.update(entitySet, id, values);
      return ` ${COE_WRITTEN}`;
    } catch (e) {
      return ` (CoE-Inventar nicht aktualisiert: ${errorText(e)} – der nächste CoE-Sync zieht es nach.)`;
    }
  }

  /**
   * Environment-Änderung ins CoE schreiben (Tabelle admin_environment). Die Spalten werden über die Metadaten bestimmt: Managed-Spalte
   * wie in den Webpart-Einstellungen (sonst automatisch), Zustand („Environment Runtime State“), Typ, Name, gelöscht. Werte passend
   * zum Spaltentyp (Text, Ja/Nein, Auswahl).
   */
  private async coeEnvUpdate(req: IActionRequest, change: { managed?: boolean; runtime?: 'Enabled' | 'Disabled' | 'AdminMode'; deleted?: boolean; name?: string; sku?: string }): Promise<string> {
    if (!this.coe || !req.coeRecordId || !GUID.test(req.coeRecordId)) {
      return '';
    }
    const coe = this.coe;
    let attrs: IAttributeMeta[] = [];
    try {
      attrs = await environmentAttributes(coe);
    } catch {
      attrs = [];
    }
    const has = (f: string): IAttributeMeta | undefined => attrs.filter(a => a.logicalName === f)[0];
    const pick = async (attr: IAttributeMeta | undefined, on: RegExp, text: string, bool?: boolean): Promise<unknown> => {
      if (!attr) {
        return undefined;
      }
      if (attr.type === 'Boolean') {
        return bool;
      }
      if (attr.type === 'Picklist' || attr.type === 'State' || attr.type === 'Status') {
        const opt = (await coe.getOptions('admin_environment', attr.logicalName)).filter(o => on.test(o.label))[0];
        return opt ? opt.value : undefined;
      }
      return attr.type === 'String' || attr.type === 'Memo' ? text : undefined;
    };
    const values: { [field: string]: unknown } = {};
    if (change.managed !== undefined) {
      const attr = chooseManagedAttribute(attrs, this.opts.managedField || '');
      const isLevel = !!attr && /protectionlevel/i.test(attr.logicalName);
      const v = await pick(attr, change.managed ? /^(standard|managed|yes|ja|true|verwaltet)$/i : /^(basic|unmanaged|no|nein|false|nicht verwaltet)$/i,
        isLevel ? (change.managed ? 'Standard' : 'Basic') : (change.managed ? 'Yes' : 'No'), change.managed);
      if (attr && v !== undefined) {
        values[attr.logicalName] = v;
      }
    }
    if (change.runtime) {
      const attr = detectStateAttribute(attrs);
      if (attr && /runtime/i.test(attr.logicalName)) {
        const label = change.runtime === 'AdminMode' ? /^admin ?mode$/i : change.runtime === 'Disabled' ? /^disabled$/i : /^enabled$/i;
        const v = await pick(attr, label, change.runtime, change.runtime !== 'Disabled');
        if (v !== undefined) {
          values[attr.logicalName] = v;
        }
      }
    }
    if (change.sku && has('admin_environmentsku')) {
      const v = await pick(has('admin_environmentsku'), new RegExp(`^${change.sku}$`, 'i'), change.sku);
      if (v !== undefined) {
        values.admin_environmentsku = v;
      }
    }
    if (change.name && has('admin_displayname')) {
      values.admin_displayname = change.name;
    }
    if (change.deleted) {
      if (has('admin_environmentdeleted')) {
        values.admin_environmentdeleted = true;
      }
      if (has('admin_environmentdeletedon')) {
        values.admin_environmentdeletedon = new Date().toISOString();
      }
    }
    return this.coeUpdate('admin_environments', req.coeRecordId, values);
  }

  public async run(req: IActionRequest): Promise<IDirectResult> {
    const env = encodeURIComponent(req.environmentId);
    const id = encodeURIComponent(req.resourceId);
    const now = new Date().toISOString();
    const app = `${POWERAPPS_ADMIN}/${env}/apps/${id}`;
    const flow = `${FLOW_ADMIN}/${env}/flows/${id}`;
    const v2016 = 'api-version=2016-11-01';
    const isApp = req.resourceType === 'app';
    const isFlow = req.resourceType === 'flow';
    const ptype = req.targetIsGroup ? 'group' : 'user';
    if (req.resourceType !== 'tenant' && (!req.environmentId || (!req.resourceId && req.resourceType !== 'environment'))) {
      throw new DirectActionError('rejected', 'Environment oder ID der Ressource ist im CoE nicht erfasst.');
    }

    switch (req.action) {
      case 'quarantine':
      case 'unquarantine': {
        if (!isApp) {
          break;
        }
        const on = req.action === 'quarantine';
        await this.call(POWERAPPS_RESOURCE, 'POST', `${app}/setPowerAppQuarantineState?api-version=2021-02-01`, { quarantineStatus: on ? 'Quarantined' : 'Unquarantined' });
        const note = await this.coeUpdate('admin_apps', req.coeRecordId, on ? { admin_quarantineapp: true, admin_quarantineappdate: now } : { admin_quarantineapp: false });
        if (note.indexOf(COE_WRITTEN) >= 0) {
          // zweites Quarantäne-Feld eigens schreiben (fehlt in älteren CoE-Versionen – dann bleibt es beim ersten)
          await this.coeUpdate('admin_apps', req.coeRecordId, { admin_appisquarantined: on });
        }
        return { text: on ? 'Die App ist jetzt in Quarantäne.' : 'Die App ist nicht mehr in Quarantäne.', note };
      }

      case 'delete': {
        if (isApp) {
          await this.ensureNotInSolution('admin_app', 'admin_issolutionapp', req.coeRecordId, 'Die App');
          await this.call(POWERAPPS_RESOURCE, 'DELETE', `${app}?${v2016}`);
          return { text: 'Die App wurde im Tenant gelöscht.', note: await this.coeUpdate('admin_apps', req.coeRecordId, { admin_appdeleted: true, admin_appdeletedon: now }) };
        }
        if (isFlow) {
          await this.ensureNotInSolution('admin_flow', 'admin_issolutionflow', req.coeRecordId, 'Der Flow');
          await this.call(FLOW_RESOURCE, 'DELETE', `${flow}?${v2016}`);
          return { text: 'Der Flow wurde im Tenant gelöscht.', note: await this.coeUpdate('admin_flows', req.coeRecordId, { admin_flowdeleted: true, admin_flowdeletedon: now }) };
        }
        break;
      }

      case 'setowner': {
        const who = await this.target(req);
        if (isApp) {
          await this.call(POWERAPPS_RESOURCE, 'POST', `${app}/modifyAppOwner?${v2016}`, { roleForOldAppOwner: 'CanEdit', newAppOwner: who });
          const note = await this.coeUpdate('admin_apps', req.coeRecordId, { 'admin_AppOwner@odata.bind': `/admin_makers(${who})` });
          // nicht mehr verwaist (eigener Versuch – ältere CoE-Versionen kennen das Feld evtl. nicht)
          await this.coeUpdate('admin_apps', req.coeRecordId, { cr5d5_appisorphaned: 'No' });
          return { text: `${req.targetName || who} ist jetzt Besitzer der App; der bisherige Besitzer ist Mitbesitzer.`, note };
        }
        if (isFlow) {
          await this.call(FLOW_RESOURCE, 'POST', `${flow}/modifyOwners?${v2016}`, { put: [{ properties: { principal: { id: who, type: ptype }, roleName: 'CanEdit' } }] });
          const note = await this.coeUpdate('admin_flows', req.coeRecordId, { 'admin_DerivedOwner@odata.bind': `/admin_makers(${who})` });
          await this.coeUpdate('admin_flows', req.coeRecordId, { cr5d5_flowisorphaned: 'No' });
          return {
            text: `${req.targetName || who} ist jetzt Mitbesitzer des Flows. Den Ersteller eines Flows außerhalb einer Solution kann Power Automate nicht ändern.`,
            note
          };
        }
        break;
      }

      case 'addviewer':
      case 'addeditor': {
        const who = await this.target(req);
        const role = req.action === 'addeditor' ? 'CanEdit' : 'CanView';
        if (isApp) {
          await this.call(POWERAPPS_RESOURCE, 'POST', `${app}/modifyPermissions?${v2016}`, {
            put: [{ properties: { roleName: role, principal: { id: who, type: ptype, tenantId: null } } }]
          });
          return { text: `Freigabe für ${req.targetName || who} hinzugefügt (${role === 'CanEdit' ? 'Mitbesitzer' : 'Benutzer'}).`, note: await this.coeAppShareCounts(app, req.coeRecordId) };
        }
        if (isFlow) {
          await this.call(FLOW_RESOURCE, 'POST', `${flow}/modifyOwners?${v2016}`, { put: [{ properties: { principal: { id: who, type: ptype }, roleName: 'CanEdit' } }] });
          return { text: `${req.targetName || who} ist jetzt Mitbesitzer des Flows.`, note: '' };
        }
        break;
      }

      case 'removeuser': {
        const who = await this.target(req);
        if (isApp) {
          await this.call(POWERAPPS_RESOURCE, 'POST', `${app}/modifyPermissions?${v2016}`, { delete: [{ id: who }] });
          return { text: `Freigabe für ${req.targetName || who} entfernt.`, note: await this.coeAppShareCounts(app, req.coeRecordId) };
        }
        if (isFlow) {
          await this.call(FLOW_RESOURCE, 'POST', `${flow}/modifyOwners?${v2016}`, { delete: [{ id: who }] });
          return { text: `Freigabe für ${req.targetName || who} entfernt.`, note: '' };
        }
        break;
      }

      case 'appunshare': {
        if (!isApp) {
          break;
        }
        const tenant = String(this.opts.tenantId || '').trim();
        if (!GUID.test(tenant)) {
          throw new DirectActionError('rejected', 'Die Tenant-ID ist nicht bekannt – Freigabe für alle nicht entfernt.');
        }
        await this.call(POWERAPPS_RESOURCE, 'POST', `${app}/modifyPermissions?api-version=2022-11-01`, { delete: [{ id: `tenant-${tenant}` }] });
        return { text: 'Die Freigabe „Alle im Unternehmen“ wurde entfernt.', note: await this.coeUpdate('admin_apps', req.coeRecordId, { admin_appsharedwithtenant: false }) };
      }

      case 'appbypasson':
      case 'appbypassoff': {
        if (!isApp) {
          break;
        }
        const on = req.action === 'appbypasson';
        await this.call(POWERAPPS_RESOURCE, 'POST', `${app}/setPowerAppConnectionDirectConsentBypass?api-version=2021-02-01`, { bypassconsent: on });
        return { text: on ? 'Der Zustimmungsdialog für Verbindungen wird übersprungen.' : 'Benutzer stimmen den Verbindungen wieder selbst zu.', note: '' };
      }

      case 'flowrestore': {
        if (!isFlow) {
          break;
        }
        // Wiederherstellen aus dem Papierkorb (bis 21 Tage nach dem Löschen) – der Flow ist danach ausgeschaltet
        await this.call(FLOW_RESOURCE, 'POST', `${flow}/restore?${v2016}`);
        return {
          text: 'Der Flow wurde wiederhergestellt und ist ausgeschaltet – bei Bedarf „Flow einschalten“.',
          note: await this.coeUpdate('admin_flows', req.coeRecordId, { admin_flowdeleted: false, admin_flowdeletedon: null, admin_flowstate: 'Stopped' })
        };
      }

      case 'flowoff':
      case 'flowon': {
        if (!isFlow) {
          break;
        }
        const on = req.action === 'flowon';
        await this.call(FLOW_RESOURCE, 'POST', `${flow}/${on ? 'start' : 'stop'}?${v2016}`);
        return { text: on ? 'Der Flow ist eingeschaltet.' : 'Der Flow ist ausgeschaltet.', note: await this.coeUpdate('admin_flows', req.coeRecordId, { admin_flowstate: on ? 'Started' : 'Stopped' }) };
      }

      case 'envmanaged': {
        if (req.resourceType !== 'environment') {
          break;
        }
        try {
          await this.ppApi.post(`/environmentmanagement/environments/${env}/governanceSetting/enableManaged`, {});
        } catch (e) {
          const err = fromPpApi(e);
          if (inEnvironmentGroup(err)) {
            return { text: ALREADY_MANAGED_IN_GROUP, note: await this.coeEnvUpdate(req, { managed: true }) };
          }
          if (err.kind !== 'forbidden' && err.kind !== 'consent') {
            throw err;
          }
          // Zweiter Weg: die Verwaltungsschnittstelle (BAP) – wie Set-AdminPowerAppEnvironmentGovernanceConfiguration. Die Power
          // Platform API prüft zusätzlich ihr eigenes Rollenmodell (RBAC) und lehnt manche Admins trotz aktiver Rolle ab.
          try {
            await this.call(POWERAPPS_RESOURCE, 'POST', `${BAP_BASE}/environments/${env}/governanceConfiguration?api-version=2021-04-01`,
              { protectionLevel: 'Standard', settings: { extendedSettings: {} } });
          } catch (e2) {
            if (inEnvironmentGroup(e2)) {
              return { text: ALREADY_MANAGED_IN_GROUP, note: await this.coeEnvUpdate(req, { managed: true }) };
            }
            throw new DirectActionError(err.kind, `${err.message} Zweiter Versuch über die Verwaltungsschnittstelle: ${errorText(e2)}`, err.detail);
          }
          return { text: 'Das Environment wird zum Managed Environment (über die Verwaltungsschnittstelle; Vorgang läuft bei Microsoft weiter, Dauer wenige Minuten).', note: await this.coeEnvUpdate(req, { managed: true }) };
        }
        return { text: 'Das Environment wird zum Managed Environment (Vorgang läuft bei Microsoft weiter, Dauer wenige Minuten).', note: await this.coeEnvUpdate(req, { managed: true }) };
      }

      case 'envdisable':
      case 'envenable': {
        if (req.resourceType !== 'environment') {
          break;
        }
        const disable = req.action === 'envdisable';
        const target = disable ? 'Disabled' : 'Enabled';
        const word = disable ? 'deaktiviert' : 'aktiviert';
        // Deaktivieren nur nach Live-Prüfung (Default/CoE); fürs Aktivieren genügt sie als Hinweis
        let live: ILiveEnvironment | undefined;
        try {
          live = await this.liveEnvironment(env);
        } catch (e) {
          if (disable) {
            throw new DirectActionError(e instanceof DirectActionError ? e.kind : 'failed',
              `Live-Prüfung des Environments nicht möglich – nicht deaktiviert. ${errorText(e)}`, e instanceof DirectActionError ? e.detail : undefined);
          }
          live = undefined;
        }
        if (disable && live && /^default$/i.test(live.sku)) {
          throw new DirectActionError('rejected', 'Das Default Environment wird nicht deaktiviert.');
        }
        if (disable && live && this.isCoeEnvironment(live.instanceUrl)) {
          throw new DirectActionError('rejected', 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Deaktivieren abgelehnt.');
        }
        if (disable && live && /^developer$/i.test(live.sku)) {
          throw new DirectActionError('rejected', DEVELOPER_NO_DISABLE);
        }
        if (disable && live && live.disallowed.disable) {
          throw new DirectActionError('rejected', `Microsoft lässt das Deaktivieren dieses Environments derzeit nicht zu: ${live.disallowed.disable}`);
        }
        if (live && live.runtime.toLowerCase() === target.toLowerCase()) {
          return { text: `Keine Änderung nötig: Das Environment ist laut Microsoft bereits ${word}.`, note: await this.coeEnvUpdate(req, { runtime: target }) };
        }
        // Wie Set-AdminPowerAppEnvironmentRuntimeState bzw. Microsofts Terraform-Provider: Zustand über die Verwaltungsschnittstelle (BAP).
        // Die Power Platform API (Enable/Disable, von Microsoft als veraltet markiert) nur als zweiter Weg.
        let via = '';
        try {
          await this.call(POWERAPPS_RESOURCE, 'PATCH', `${BAP_ENVIRONMENTS}/${env}?api-version=2021-04-01`, { properties: { states: { runtime: { id: target } } } });
        } catch (e) {
          const err = e instanceof DirectActionError ? e : new DirectActionError('failed', errorText(e));
          // Microsoft lehnt den Zielzustand für diesen Typ ab (z. B. Developer) – kein zweiter Weg, verständlich als „Abgelehnt“ melden
          if (/runtime state cannot be updated/i.test(`${err.message} ${err.detail || ''}`)) {
            throw new DirectActionError('rejected', `Microsoft lässt das ${disable ? 'Deaktivieren' : 'Aktivieren'} dieses Environments nicht zu`
              + `${live ? ` (Typ „${live.sku}“)` : ''}. ${disable ? 'Manche Typen (z. B. Developer) deaktiviert nur Microsoft selbst. ' : ''}`
              + `(Meldung von Microsoft: ${err.detail || err.message})`);
          }
          if (err.kind !== 'forbidden' && err.kind !== 'consent') {
            throw envBusy(err);
          }
          try {
            await this.ppApi.post(`/environmentmanagement/environments/${env}/${disable ? 'Disable' : 'Enable'}`, disable ? { reason: 'UserRequested' } : {});
            via = ' (über die Power Platform API)';
          } catch (e2) {
            throw new DirectActionError(err.kind, `${err.message} Zweiter Versuch über die Power Platform API: ${fromPpApi(e2).message}`, err.detail);
          }
        }
        const confirmed = await this.confirmRuntime(env, target, word);
        // ins CoE nur, was Microsoft bestätigt hat
        return { text: `Das Environment wird ${word}${via}. ${confirmed}`, note: confirmed.indexOf(ENV_CONFIRMED) === 0 ? await this.coeEnvUpdate(req, { runtime: target }) : '' };
      }

      case 'envunmanaged': {
        if (req.resourceType !== 'environment') {
          break;
        }
        // Wie Microsofts Terraform-Provider bzw. Set-AdminPowerAppEnvironmentGovernanceConfiguration mit protectionLevel „Basic“
        const IN_GROUP = 'Das Environment liegt in einer Umgebungsgruppe (Environment group) – dort sind nur Managed Environments erlaubt. '
          + 'Zum Umstellen zuerst im Power Platform Admin Center unter „Umgebungsgruppen“ aus der Gruppe entfernen.';
        const ALREADY = 'Keine Änderung nötig: Das Environment ist laut Microsoft bereits nicht Managed.';
        // Ohne Live-Prüfung (Typ, Gruppe) wird nicht umgestellt
        let live: ILiveEnvironment;
        try {
          live = await this.liveEnvironment(env);
        } catch (e) {
          throw new DirectActionError(e instanceof DirectActionError ? e.kind : 'failed',
            `Live-Prüfung des Environments nicht möglich – nicht umgestellt. ${errorText(e)}`, e instanceof DirectActionError ? e.detail : undefined);
        }
        if (/^developer$/i.test(live.sku)) {
          throw new DirectActionError('rejected', UNMANAGED_DEVELOPER);
        }
        if (/^basic$/i.test(live.protection)) {
          return { text: ALREADY, note: await this.coeEnvUpdate(req, { managed: false }) };
        }
        if (live.group) {
          throw new DirectActionError('rejected', IN_GROUP);
        }
        if (live.disallowed.disablegovernanceconfiguration) {
          throw new DirectActionError('rejected', `Microsoft lässt das Umstellen nicht zu: ${live.disallowed.disablegovernanceconfiguration}`);
        }
        try {
          await this.call(POWERAPPS_RESOURCE, 'POST', `${BAP_BASE}/environments/${env}/governanceConfiguration?api-version=2021-04-01`, { protectionLevel: 'Basic' });
        } catch (e) {
          if (inEnvironmentGroup(e)) {
            throw new DirectActionError('rejected', IN_GROUP);
          }
          // 409 heißt „nicht übernommen“: bereits nicht Managed – oder es läuft ein anderer Vorgang (wie Microsofts Terraform-Provider prüfen)
          if (e instanceof DirectActionError && /^409:/.test(e.message)) {
            const again = await this.liveEnvironment(env).catch(() => undefined);
            if (again && /^basic$/i.test(again.protection)) {
              return { text: ALREADY, note: await this.coeEnvUpdate(req, { managed: false }) };
            }
            throw new DirectActionError('failed', 'Nicht umgestellt: Microsoft hat die Änderung abgelehnt, weil gerade ein anderer Vorgang läuft (409). '
              + `Bitte in ein paar Minuten erneut versuchen. (Meldung von Microsoft: ${e.detail || e.message})`, e.detail);
          }
          throw envBusy(e);
        }
        return {
          text: 'Das Environment wird auf „nicht Managed“ umgestellt (Vorgang läuft bei Microsoft weiter, Dauer wenige Minuten). Managed-Funktionen wie '
            + 'Freigabelimits und Nutzungseinblicke entfallen.',
          note: await this.coeEnvUpdate(req, { managed: false })
        };
      }

      case 'envdelete': {
        if (req.resourceType !== 'environment') {
          break;
        }
        // Live prüfen (nicht nur am CoE): nicht Default, nicht das CoE-Environment, deaktiviert, Löschen nicht von Microsoft gesperrt.
        // Die 30-Tage-Frist prüft der Dialog unmittelbar vorher am Aktionsprotokoll.
        if (!GUID.test(req.environmentId)) {
          throw new DirectActionError('rejected', `Ungültige Environment-ID „${req.environmentId}“ – gelöscht wird nur über die Environment-ID (GUID), nie das Default Environment.`);
        }
        let live: ILiveEnvironment;
        try {
          live = await this.liveEnvironment(env);
        } catch (e) {
          if (e instanceof DirectActionError && e.kind === 'notFound') {
            return { text: 'Keine Änderung nötig: Das Environment gibt es laut Microsoft nicht mehr (bereits gelöscht).', note: await this.coeEnvUpdate(req, { deleted: true }) };
          }
          throw e;
        }
        if (/^default$/i.test(live.sku)) {
          throw new DirectActionError('rejected', 'Das Default Environment kann nicht gelöscht werden.');
        }
        if (this.isCoeEnvironment(live.instanceUrl)) {
          throw new DirectActionError('rejected', 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Löschen abgelehnt.');
        }
        if (live.disallowed.delete) {
          throw new DirectActionError('rejected', `Microsoft lässt das Löschen dieses Environments nicht zu: ${live.disallowed.delete}`);
        }
        const developer = /^developer$/i.test(live.sku);
        // Sofort-Löschen nur, wenn Microsoft das Environment live als Developer führt (das CoE kann veraltet sein)
        if (req.devDelete && !developer) {
          throw new DirectActionError('rejected', `Laut Microsoft ist das kein Developer-Environment (Typ „${live.sku || 'unbekannt'}“) – hier gilt die 30-Tage-Regel `
            + '(erst deaktivieren, frühestens 30 Tage danach löschen). Nicht gelöscht.');
        }
        if (!developer) {
          if (!/^disabled$/i.test(live.runtime)) {
            throw new DirectActionError('rejected', `Das Environment ist laut Microsoft nicht deaktiviert (Zustand „${live.runtime || 'unbekannt'}“) – gelöscht wird nur ein deaktiviertes Environment.`);
          }
          // Seit der Deaktivierung laut Aktionsprotokoll darf Microsoft keine spätere Änderung kennen (z. B. außerhalb des Cockpits
          // wieder aktiviert und deaktiviert) – sonst ist „30 Tage ununterbrochen deaktiviert“ nicht nachweisbar (2 Stunden Puffer)
          const modified = Date.parse(live.modified);
          if (!req.disabledSince) {
            throw new DirectActionError('rejected', 'Ohne Nachweis aus dem Aktionsprotokoll, seit wann das Environment deaktiviert ist, wird nicht gelöscht.');
          }
          if (isNaN(modified) || modified > req.disabledSince + 2 * 3600000) {
            throw new DirectActionError('rejected', `Das Environment wurde nach der Deaktivierung im Cockpit laut Microsoft noch geändert (${isNaN(modified) ? 'Zeitpunkt nicht lesbar' : new Date(modified).toLocaleString('de-AT')}) – `
              + 'dass es seit 30 Tagen ununterbrochen deaktiviert ist, ist nicht nachweisbar. Bitte im Cockpit aktivieren und wieder deaktivieren (die Frist beginnt neu).');
          }
        }
        try {
          // Wie Microsofts Terraform-Provider: DELETE mit Begründungscode 7 („Application“)
          await this.call(POWERAPPS_RESOURCE, 'DELETE', `${BAP_ENVIRONMENTS}/${env}?api-version=${BAP_ENV_API}`,
            { code: '7', message: 'Deleted via CoE Cockpit' });
        } catch (e) {
          if (!(e instanceof DirectActionError && e.kind === 'notFound')) {
            throw envBusy(e);
          }
        }
        return {
          text: 'Das Environment wird gelöscht (Vorgang läuft bei Microsoft weiter, meist einige Minuten). Ein Admin kann es 7 Tage lang wiederherstellen '
            + '(Produktion mit Dynamics-365-Apps: 28 Tage) – Admin Center → Environments → „Kürzlich gelöschte Environments“. Die Adresse ist 24 Stunden lang nicht '
            + 'wieder verwendbar.',
          note: await this.coeEnvUpdate(req, { deleted: true })
        };
      }

      case 'envadminon':
      case 'envadminoff': {
        if (req.resourceType !== 'environment') {
          break;
        }
        const on = req.action === 'envadminon';
        const live = await this.liveEnvironment(env);
        // nur das Einschalten ist gesperrt – Ausschalten stellt den Normalbetrieb wieder her
        if (on && (/^default$/i.test(live.sku) || this.isCoeEnvironment(live.instanceUrl))) {
          throw new DirectActionError('rejected', 'Default Environment bzw. CoE-Environment – Administrationsmodus nicht über das Cockpit einschalten.');
        }
        if (on && !/^(production|sandbox|trial|subscriptionbasedtrial)$/i.test(live.sku)) {
          throw new DirectActionError('rejected', `Den Administrationsmodus gibt es nur für Produktion, Sandbox und Testversion (hier: „${live.sku}“).`);
        }
        if (on && !live.instanceUrl) {
          throw new DirectActionError('rejected', 'Das Environment hat kein Dataverse – Administrationsmodus nicht möglich.');
        }
        if (/^disabled$/i.test(live.runtime)) {
          throw new DirectActionError('rejected', 'Das Environment ist deaktiviert – erst aktivieren.');
        }
        const target = on ? 'AdminMode' : 'Enabled';
        if (live.runtime.toLowerCase() === target.toLowerCase()) {
          return { text: `Keine Änderung nötig: Der Administrationsmodus ist laut Microsoft bereits ${on ? 'eingeschaltet' : 'ausgeschaltet'}.`, note: await this.coeEnvUpdate(req, { runtime: target }) };
        }
        const stopBackground = on && req.param && req.param.background === 'off';
        const body: { properties: { states: { runtime: { id: string } }; linkedEnvironmentMetadata?: { backgroundOperationsState: string } } } = { properties: { states: { runtime: { id: target } } } };
        if (stopBackground || !on) {
          body.properties.linkedEnvironmentMetadata = { backgroundOperationsState: on ? 'Disabled' : 'Enabled' };
        }
        try {
          await this.call(POWERAPPS_RESOURCE, 'PATCH', `${BAP_ENVIRONMENTS}/${env}?api-version=2021-04-01`, body);
        } catch (e) {
          throw envBusy(e);
        }
        const confirmed = await this.confirmRuntime(env, target, on ? 'im Administrationsmodus' : 'wieder für alle verfügbar');
        return {
          text: `Der Administrationsmodus wird ${on ? `eingeschaltet${stopBackground ? ' (Hintergrundvorgänge angehalten)' : ''}` : 'ausgeschaltet'}. ${confirmed}`,
          note: confirmed.indexOf(ENV_CONFIRMED) === 0 ? await this.coeEnvUpdate(req, { runtime: target }) : ''
        };
      }

      case 'envselfadmin': {
        if (req.resourceType !== 'environment') {
          break;
        }
        // Microsofts „Rechte erhöhen“ (wie „Add me“ im Admin Center): nur für die angemeldete Person, Rolle läuft mit der PIM-Aktivierung ab
        let res: { errors?: unknown[]; information?: { Code?: string; Description?: string }[] } | undefined;
        try {
          res = await this.ppApi.post<{ errors?: unknown[]; information?: { Code?: string; Description?: string }[] }>(
            `/usermanagement/environments/${env}/user/applyAdminRole`, {}, ['2022-03-01-preview']);
        } catch (e) {
          throw fromPpApi(e);
        }
        const already = ((res && res.information) || []).some(i => /userexists/i.test(String(i.Code || '')));
        return {
          text: already ? 'Du bist in diesem Environment bereits Systemadministrator bzw. hast die Rolle jetzt erhalten (Microsoft: „UserExists“).'
            : 'Du hast in diesem Environment die Sicherheitsrolle „Systemadministrator“ erhalten. Sie wird entfernt, wenn deine PIM-Aktivierung abläuft.',
          note: ''
        };
      }

      case 'envsecgroup':
      case 'envrename': {
        if (req.resourceType !== 'environment') {
          break;
        }
        const live = await this.liveEnvironment(env);
        if (/^disabled$/i.test(live.runtime)) {
          throw new DirectActionError('rejected', 'Das Environment ist deaktiviert – Änderungen erst nach dem Aktivieren.');
        }
        if (live.disallowed.edit) {
          throw new DirectActionError('rejected', `Microsoft lässt Änderungen an diesem Environment derzeit nicht zu: ${live.disallowed.edit}`);
        }
        if (req.action === 'envrename') {
          const name = String((req.param && req.param.name) || '').trim();
          if (!name || name.length > 100) {
            throw new DirectActionError('rejected', 'Bitte einen neuen Namen angeben (höchstens 100 Zeichen).');
          }
          if (name === live.name) {
            return { text: 'Keine Änderung nötig: Das Environment heißt bereits so.', note: await this.coeEnvUpdate(req, { name }) };
          }
          const patch = (): Promise<void> => this.call(POWERAPPS_RESOURCE, 'PATCH', `${BAP_ENVIRONMENTS}/${env}?api-version=2021-04-01`, { properties: { displayName: name } });
          try {
            await patch();
            // Microsoft übernimmt den Namen nicht immer beim ersten Mal (so auch Microsofts Terraform-Provider) – nachlesen, einmal wiederholen
            const again = await this.liveEnvironment(env).catch(() => undefined);
            if (again && again.name !== name) {
              await wait(ENV_CONFIRM.pollMs);
              await patch();
            }
          } catch (e) {
            throw envBusy(e);
          }
          return { text: `Das Environment heißt jetzt „${name}“ (vorher „${live.name}“).`, note: await this.coeEnvUpdate(req, { name }) };
        }
        // Sicherheitsgruppe: nur mit Dataverse, nicht Default/Developer/Teams
        if (!live.instanceUrl || /^(default|developer|teams)$/i.test(live.sku)) {
          throw new DirectActionError('rejected', `Eine Sicherheitsgruppe lässt sich nur für Environments mit Dataverse festlegen (nicht Default, Developer oder Teams; hier: „${live.sku}“).`);
        }
        const groupId = String(req.targetUser || '').trim();
        if (groupId && this.isCoeEnvironment(live.instanceUrl)) {
          throw new DirectActionError('rejected', 'CoE-Environment (Datenquelle des Cockpits) – Sicherheitsgruppe nicht über das Cockpit festlegen, sonst verlieren Cockpit-Benutzer außerhalb der Gruppe den Zugriff.');
        }
        if (groupId && !GUID.test(groupId)) {
          throw new DirectActionError('rejected', 'Bitte eine Sicherheitsgruppe aus der Suche wählen.');
        }
        try {
          await this.call(POWERAPPS_RESOURCE, 'PATCH', `${BAP_ENVIRONMENTS}/${env}?api-version=2021-04-01`,
            { properties: { linkedEnvironmentMetadata: { securityGroupId: groupId || '00000000-0000-0000-0000-000000000000' } } });
        } catch (e) {
          throw envBusy(e);
        }
        return {
          text: groupId ? `Sicherheitsgruppe „${req.targetName || groupId}“ festgelegt (Vorgang läuft bei Microsoft weiter). Benutzer außerhalb der Gruppe werden im Environment deaktiviert.`
            : 'Die Sicherheitsgruppe wurde entfernt – das Environment steht wieder allen lizenzierten Benutzern offen (Vorgang läuft bei Microsoft weiter).',
          note: await this.coeUpdate('admin_environments', req.coeRecordId, { admin_securitygroupname: groupId ? (req.targetName || groupId) : 'Not assigned' })
        };
      }

      case 'envsharing':
      case 'envchecker': {
        if (req.resourceType !== 'environment') {
          break;
        }
        // Managed-Einstellungen: alle vorhandenen Einstellungen mitschicken (sonst gehen sie verloren), nur die gewählten ändern
        const live = await this.liveEnvironment(env);
        if (!/^standard$/i.test(live.protection)) {
          throw new DirectActionError('rejected', 'Das Environment ist laut Microsoft kein Managed Environment – erst „Auf Managed umstellen“.');
        }
        if (live.group) {
          throw new DirectActionError('rejected', 'Das Environment liegt in einer Umgebungsgruppe – diese Einstellungen kommen von der Gruppe (Admin Center → Umgebungsgruppen).');
        }
        const p = req.param || {};
        const changes: { [k: string]: string } = {};
        if (req.action === 'envsharing') {
          if (p.mode === 'limit') {
            const max = Math.max(1, Math.min(10000, parseInt(p.max || '20', 10) || 20));
            changes.isGroupSharingDisabled = 'true';
            changes.limitSharingMode = 'excludeSharingToSecurityGroups';
            changes.maxLimitUserSharing = String(max);
          } else {
            changes.isGroupSharingDisabled = 'false';
            changes.limitSharingMode = 'noLimit';
            changes.maxLimitUserSharing = '-1';
          }
        } else {
          const mode = /^(none|warn|block)$/.test(p.mode || '') ? p.mode : 'warn';
          changes.solutionCheckerMode = mode;
        }
        const settings: { [k: string]: string } = { ...live.extendedSettings, ...changes };
        try {
          await this.call(POWERAPPS_RESOURCE, 'POST', `${BAP_BASE}/environments/${env}/governanceConfiguration?api-version=2021-04-01`,
            { protectionLevel: 'Standard', settings: { extendedSettings: settings } });
        } catch (e) {
          if (inEnvironmentGroup(e)) {
            throw new DirectActionError('rejected', 'Das Environment liegt in einer Umgebungsgruppe – diese Einstellungen kommen von der Gruppe.');
          }
          throw envBusy(e);
        }
        return { text: `Managed-Einstellung geändert: ${req.targetName || Object.keys(changes).map(k => `${k} = ${changes[k]}`).join(', ')} (Vorgang läuft bei Microsoft weiter).`, note: '' };
      }

      case 'envtoprod':
      case 'envtosandbox': {
        if (req.resourceType !== 'environment') {
          break;
        }
        // Nur Sandbox ↔ Produktion (wie im Admin Center „Convert to production/sandbox“). Typ live prüfen – das CoE kann veraltet sein.
        const target = req.action === 'envtoprod' ? 'Production' : 'Sandbox';
        const source = req.action === 'envtoprod' ? 'Sandbox' : 'Production';
        const label = target === 'Production' ? 'Produktion' : 'Sandbox';
        const live = await this.liveEnvironment(env);
        if (live.sku.toLowerCase() === target.toLowerCase()) {
          return { text: `Keine Änderung nötig: Das Environment ist laut Microsoft bereits vom Typ ${label}.`, note: await this.coeEnvUpdate(req, { sku: target }) };
        }
        if (live.sku.toLowerCase() !== source.toLowerCase()) {
          throw new DirectActionError('rejected', `Das Environment ist laut Microsoft vom Typ „${live.sku || 'unbekannt'}“ – umgewandelt werden nur Sandbox ↔ Produktion.`);
        }
        if (target === 'Sandbox' && this.isCoeEnvironment(live.instanceUrl)) {
          throw new DirectActionError('rejected', 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Umwandlung in eine Sandbox abgelehnt.');
        }
        if (live.disallowed.convert) {
          throw new DirectActionError('rejected', `Microsoft lässt die Typ-Umstellung dieses Environments derzeit nicht zu: ${live.disallowed.convert}`);
        }
        // „Ready“ und „NotSpecified“ (bzw. leer) = kein Vorgang aktiv
        if (live.management && !/^(ready|notspecified)$/i.test(live.management)) {
          throw new DirectActionError('rejected', `Für dieses Environment läuft bei Microsoft gerade ein anderer Vorgang (Status „${live.management}“). Bitte später erneut versuchen.`);
        }
        try {
          await this.call(POWERAPPS_RESOURCE, 'POST', `${BAP_ENVIRONMENTS}/${env}/modifySku?api-version=2021-04-01`, { environmentSku: target });
        } catch (e) {
          throw envBusy(e);
        }
        // Ergebnis abwarten – ins CoE nur, was Microsoft bestätigt (die Umwandlung kann z. B. an der Kapazität scheitern)
        const started = Date.now();
        let confirmed = false;
        for (;;) {
          const now2 = await this.liveEnvironment(env).catch(() => undefined);
          if (now2 && now2.sku.toLowerCase() === target.toLowerCase()) {
            confirmed = true;
            break;
          }
          if (!now2 || Date.now() - started >= ENV_CONFIRM.maxMs) {
            break;
          }
          await wait(ENV_CONFIRM.pollMs);
        }
        return confirmed
          ? { text: `${ENV_CONFIRMED} Das Environment ist jetzt vom Typ ${label}.`, note: await this.coeEnvUpdate(req, { sku: target }) }
          : {
            text: `Die Umwandlung in ${label} ist bei Microsoft angestoßen und läuft im Hintergrund weiter. Ob sie gelungen ist, zeigt das Admin Center bzw. das CoE-Inventar nach dem nächsten Sync.`,
            note: ''
          };
      }

      case 'tenantsetting': {
        if (req.resourceType !== 'tenant') {
          break;
        }
        // Nur die geänderte Einstellung senden (Teil-Objekt, wie CLI für Microsoft 365 und Terraform); Pfad z. B. powerPlatform.powerApps.disableShareWithEveryone
        const path = String((req.param && req.param.path) || '');
        const value = req.param && req.param.value;
        if (!/^[A-Za-z][\w.]*$/.test(path) || (value !== 'true' && value !== 'false')) {
          throw new DirectActionError('rejected', 'Unbekannte Tenant-Einstellung.');
        }
        const body: { [k: string]: unknown } = {};
        let node = body;
        const parts = path.split('.');
        parts.forEach((part, i) => {
          if (i === parts.length - 1) {
            node[part] = value === 'true';
          } else {
            node[part] = {};
            node = node[part] as { [k: string]: unknown };
          }
        });
        await this.call(POWERAPPS_RESOURCE, 'POST', `${BAP_BASE}/scopes/admin/updateTenantSettings?api-version=2020-10-01`, body);
        return { text: `Tenant-Einstellung geändert: ${req.targetName || `${path} = ${value}`}. Gilt sofort für den ganzen Tenant.`, note: '' };
      }

      case 'creditalloc': {
        if (req.resourceType !== 'environment') {
          break;
        }
        const p = req.param || {};
        const target = Number(p.allocated);
        if (String(p.allocated || '').trim() === '' || !isFinite(target) || target < 0 || Math.floor(target) !== target || target > CREDITS_ALLOC_MAX) {
          throw new DirectActionError('rejected', `Bitte eine ganze Zahl von 0 bis ${creditsNumber(CREDITS_ALLOC_MAX)} angeben.`);
        }
        const pool = p.tenantPool === 'true' ? true : p.tenantPool === 'false' ? false : undefined;
        let cur: IEnvAllocation;
        try {
          cur = await readEnvAllocation(this.ppApi, req.environmentId);
        } catch (e) {
          throw creditsError(e);
        }
        // Wurde die Zuweisung seit dem Öffnen des Dialogs geändert (Admin Center, zweite Person)? Dann nicht überschreiben.
        if (p.expected !== undefined && String(p.expected).trim() !== '' && Number(p.expected) !== cur.allocated) {
          throw new DirectActionError('rejected', `Die Zuweisung wurde inzwischen geändert (jetzt ${creditsNumber(cur.allocated)} statt ${creditsNumber(Number(p.expected))}). `
            + 'Bitte die Ansicht aktualisieren und noch einmal prüfen – nichts geändert.');
        }
        const poolChange = pool !== undefined && pool !== (cur.tenantPool === true);
        if (target === cur.allocated && !poolChange) {
          return { text: `Keine Änderung nötig: „${req.resourceName}“ hat bereits ${creditsNumber(target)} Copilot-Credits zugewiesen.`, note: '' };
        }
        const more = target - cur.allocated;
        if (more > 0) {
          const free = await readAssignable(this.ppApi);
          if (free !== undefined && more > free) {
            throw new DirectActionError('rejected', `Nicht genug freie Copilot-Credits: noch zuweisbar ${creditsNumber(Math.max(0, free))}, `
              + `für diese Änderung nötig ${creditsNumber(more)}. Zuerst bei einem anderen Environment weniger zuweisen – nichts geändert.`);
          }
        }
        try {
          await this.ppApi.patch('/licensing/allocationsByEnvironment', allocationPatchBody(cur, target, poolChange ? pool : undefined));
        } catch (e) {
          throw creditsError(e);
        }
        // Nachlesen: Microsoft übernimmt die Änderung meist sofort, manchmal mit kurzer Verzögerung
        let after: IEnvAllocation | undefined;
        for (let i = 0; i < 3; i++) {
          after = await readEnvAllocation(this.ppApi, req.environmentId).catch(() => undefined);
          if (after && after.allocated === target && (!poolChange || after.tenantPool === pool)) {
            break;
          }
          await wait(1500 * (i + 1));
        }
        const confirmed = !!after && after.allocated === target && (!poolChange || after.tenantPool === pool);
        const parts = [`Copilot-Credits für „${req.resourceName}“: ${creditsNumber(cur.allocated)} → ${creditsNumber(target)} manuell zugewiesen`];
        if (cur.autoAllocated) {
          parts.push(`zusätzlich ${creditsNumber(cur.autoAllocated)} automatisch zugewiesen (unverändert)`);
        }
        if (poolChange) {
          parts.push(`„Aus der verfügbaren Tenant-Kapazität ziehen“: ${pool ? 'ein' : 'aus'}`);
        }
        return {
          text: `${parts.join('; ')}.`,
          note: confirmed ? '' : ` Microsoft hat die Änderung angenommen, meldet beim Nachlesen aber noch ${after ? creditsNumber(after.allocated) : 'keinen Wert'} – `
            + 'die Übernahme kann einige Minuten dauern. Bitte später in der Ansicht „Copilot-Credits“ prüfen.'
        };
      }

      case 'conndelete': {
        // Verbindung löschen – ob sie noch verwendet wird, prüft die Ansicht „Verbindungen“ unmittelbar vorher live (Microsoft verweigert nichts)
        if (req.resourceType !== 'connection') {
          break;
        }
        const connector = String((req.param && req.param.connector) || req.targetName || '');
        const connection = String((req.param && req.param.connection) || req.resourceId || '');
        if (!/^[A-Za-z0-9_.-]+$/.test(connector) || !/^[A-Za-z0-9_.-]+$/.test(connection)) {
          throw new DirectActionError('rejected', 'Connector oder Name der Verbindung ist ungültig – nicht gelöscht.');
        }
        /**
         * Steht die Verbindung noch in der Verbindungsliste des Environments? true/false; undefined = Liste nicht (sicher vollständig) lesbar.
         * Alle Seiten; Folgeseiten nur auf api.powerapps.com bzw. *.api.powerapps.com (https, Standard-Port).
         */
        const stillListed = async (): Promise<boolean | undefined> => {
          const top = 1000;
          let url = `${POWERAPPS_ADMIN}/${env}/connections?${v2016}&$top=${top}`;
          try {
            for (let n = 0; url; n++) {
              let host: URL;
              try {
                host = new URL(url);
              } catch {
                return undefined;
              }
              const h = host.hostname.toLowerCase();
              if (n >= 50 || host.protocol !== 'https:' || (host.port !== '' && host.port !== '443')
                || (h !== 'api.powerapps.com' && h.slice(-'.api.powerapps.com'.length) !== '.api.powerapps.com')) {
                return undefined;
              }
              const page = JSON.parse(await adminRequest(() => this.client(POWERAPPS_RESOURCE), POWERAPPS_RESOURCE, 'GET', url) || '{}') as
                { value?: { name?: string }[]; nextLink?: string; '@odata.nextLink'?: string };
              if (!page || !Array.isArray(page.value)) {
                return undefined;
              }
              if (page.value.some(c => !!c && String(c.name || '').toLowerCase() === connection.toLowerCase())) {
                return true;
              }
              url = String(page.nextLink || page['@odata.nextLink'] || '');
              if (!url && page.value.length >= top) {
                return undefined; // volle Seite ohne Folgeseite – womöglich abgeschnitten
              }
            }
            return false;
          } catch {
            return undefined;
          }
        };
        try {
          await this.call(POWERAPPS_RESOURCE, 'DELETE', `${POWERAPPS_ADMIN}/${env}/apis/${connector}/connections/${connection}?${v2016}`);
        } catch (e) {
          if (e instanceof DirectActionError && e.kind === 'notFound') {
            // 404 heißt nicht sicher „schon weg“ (z. B. falscher Connector-Pfad oder verwaister eigener Connector) – in der Liste nachsehen
            const listed = await stillListed();
            if (listed === false) {
              return { text: 'Die Verbindung war bereits gelöscht (steht nicht mehr in der Verbindungsliste des Environments).', note: '' };
            }
            if (listed) {
              throw new DirectActionError('failed', `Löschen mit 404 abgelehnt, die Verbindung besteht weiterhin – nicht gelöscht (${e.detail || e.message}).`, e.detail);
            }
            throw new DirectActionError('failed', 'Löschen mit 404 abgelehnt; ob die Verbindung noch besteht, ist nicht bestätigt (Verbindungsliste nicht lesbar) – '
              + `bitte im Admin Center prüfen (${e.detail || e.message}).`, e.detail);
          }
          throw e;
        }
        return { text: `Die Verbindung „${req.resourceName || connection}“ (Connector ${connector}) wurde gelöscht.`, note: '' };
      }

      default:
        throw new DirectActionError('rejected', 'Diese Aktion führt der Flow „CoE Cockpit | Aktion ausführen“ aus.');
    }
    throw new DirectActionError('rejected', 'Diese Aktion gibt es für diese Art von Ressource nicht.');
  }
}
