import { AadHttpClient, AadHttpClientFactory, HttpClientResponse } from '@microsoft/sp-http';
import { ActionCode, ENV_CONFIRMED, IActionRequest, UNMANAGED_DEVELOPER } from '../models/actions';
import { DataverseService } from './DataverseService';
import { PowerPlatformApiService, PpApiError } from './PowerPlatformApiService';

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
  /** Von Microsoft gesperrte Vorgänge (lifecycleOperationsEnforcement): Vorgang (klein) → Grund */
  disallowed: { [op: string]: string };
}

/** Aktionen, die weiter der Flow ausführt (brauchen Rechte im Environment, die die Admin-Rolle nicht hat). */
export const FLOW_ACTIONS: ActionCode[] = ['soldelete'];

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

/**
 * Aufruf einer Admin-Schnittstelle (Power Apps, Power Automate, BAP) mit Wiederholung bei Drosselung.
 * Liefert den Antworttext; Fehler als DirectActionError (consent, forbidden, notFound, failed).
 */
export async function adminRequest(
  getClient: () => Promise<AadHttpClient>, resource: string, method: 'GET' | 'POST' | 'PATCH' | 'DELETE', url: string, body?: unknown
): Promise<string> {
  for (let attempt = 0; ; attempt++) {
    let res: HttpClientResponse;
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
    if (res.ok) {
      return res.text().catch(() => '');
    }
    const text = await res.text().catch(() => '');
    if ((res.status === 429 || res.status === 503) && attempt < 3) {
      const after = Number(res.headers && res.headers.get('Retry-After')) || 0;
      await wait(Math.min(after > 0 ? after * 1000 : 2000 * (attempt + 1), 15000));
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
    private resolveUser?: (mail: string) => Promise<string | undefined>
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
      governanceConfiguration?: { protectionLevel?: string }; parentEnvironmentGroup?: { id?: string }; lastModifiedTime?: string;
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
      runtime: String((p.states && p.states.runtime && p.states.runtime.id) || ''),
      management: String((p.states && p.states.management && p.states.management.id) || ''),
      name: String(p.displayName || ''),
      instanceUrl: String((p.linkedEnvironmentMetadata && p.linkedEnvironmentMetadata.instanceUrl) || ''),
      protection: String((p.governanceConfiguration && p.governanceConfiguration.protectionLevel) || ''),
      // „00000000-…“ = in keiner Gruppe (so liefert Microsoft es nach dem Entfernen aus einer Gruppe)
      group: String((p.parentEnvironmentGroup && p.parentEnvironmentGroup.id) || '').replace(/^0{8}-0{4}-0{4}-0{4}-0{12}$/, ''),
      modified: String(p.lastModifiedTime || ''),
      disallowed
    };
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

  /** CoE-Inventar nachziehen – Fehler dabei sind nur ein Hinweis (der nächste CoE-Sync korrigiert es ohnehin). */
  private async coeUpdate(entitySet: string, id: string, values: { [field: string]: unknown }): Promise<string> {
    if (!this.coe || !id) {
      return '';
    }
    try {
      await this.coe.update(entitySet, id, values);
      return '';
    } catch (e) {
      return ` (CoE-Inventar nicht aktualisiert: ${errorText(e)} – der nächste CoE-Sync zieht es nach.)`;
    }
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
    if (!req.environmentId || (!req.resourceId && req.resourceType !== 'environment')) {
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
        if (!note) {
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
          return { text: `Freigabe für ${req.targetName || who} hinzugefügt (${role === 'CanEdit' ? 'Mitbesitzer' : 'Benutzer'}).`, note: '' };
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
          return { text: `Freigabe für ${req.targetName || who} entfernt.`, note: '' };
        }
        if (isFlow) {
          await this.call(FLOW_RESOURCE, 'POST', `${flow}/modifyOwners?${v2016}`, { delete: [{ id: who }] });
          return { text: `Freigabe für ${req.targetName || who} entfernt.`, note: '' };
        }
        break;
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
            return { text: ALREADY_MANAGED_IN_GROUP, note: '' };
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
              return { text: ALREADY_MANAGED_IN_GROUP, note: '' };
            }
            throw new DirectActionError(err.kind, `${err.message} Zweiter Versuch über die Verwaltungsschnittstelle: ${errorText(e2)}`, err.detail);
          }
          return { text: 'Das Environment wird zum Managed Environment (über die Verwaltungsschnittstelle; Vorgang läuft bei Microsoft weiter, Dauer wenige Minuten).', note: '' };
        }
        return { text: 'Das Environment wird zum Managed Environment (Vorgang läuft bei Microsoft weiter, Dauer wenige Minuten).', note: '' };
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
        if (live && live.runtime.toLowerCase() === target.toLowerCase()) {
          return { text: `Keine Änderung nötig: Das Environment ist laut Microsoft bereits ${word}. Das CoE-Inventar zeigt das nach dem nächsten Sync.`, note: '' };
        }
        // Wie Set-AdminPowerAppEnvironmentRuntimeState bzw. Microsofts Terraform-Provider: Zustand über die Verwaltungsschnittstelle (BAP).
        // Die Power Platform API (Enable/Disable, von Microsoft als veraltet markiert) nur als zweiter Weg.
        let via = '';
        try {
          await this.call(POWERAPPS_RESOURCE, 'PATCH', `${BAP_ENVIRONMENTS}/${env}?api-version=2021-04-01`, { properties: { states: { runtime: { id: target } } } });
        } catch (e) {
          const err = e instanceof DirectActionError ? e : new DirectActionError('failed', errorText(e));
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
        return { text: `Das Environment wird ${word}${via}. ${await this.confirmRuntime(env, target, word)}`, note: '' };
      }

      case 'envunmanaged': {
        if (req.resourceType !== 'environment') {
          break;
        }
        // Wie Microsofts Terraform-Provider bzw. Set-AdminPowerAppEnvironmentGovernanceConfiguration mit protectionLevel „Basic“
        const IN_GROUP = 'Das Environment liegt in einer Umgebungsgruppe (Environment group) – dort sind nur Managed Environments erlaubt. '
          + 'Zum Umstellen zuerst im Power Platform Admin Center unter „Umgebungsgruppen“ aus der Gruppe entfernen.';
        const ALREADY = 'Keine Änderung nötig: Das Environment ist laut Microsoft bereits nicht Managed. Das CoE-Inventar zeigt das nach dem nächsten Sync.';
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
          return { text: ALREADY, note: '' };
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
              return { text: ALREADY, note: '' };
            }
            throw new DirectActionError('failed', 'Nicht umgestellt: Microsoft hat die Änderung abgelehnt, weil gerade ein anderer Vorgang läuft (409). '
              + `Bitte in ein paar Minuten erneut versuchen. (Meldung von Microsoft: ${e.detail || e.message})`, e.detail);
          }
          throw envBusy(e);
        }
        return {
          text: 'Das Environment wird auf „nicht Managed“ umgestellt (Vorgang läuft bei Microsoft weiter, Dauer wenige Minuten). Managed-Funktionen wie '
            + 'Freigabelimits und Nutzungseinblicke entfallen. Das CoE-Inventar zeigt das nach dem nächsten Sync.',
          note: ''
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
            return { text: 'Keine Änderung nötig: Das Environment gibt es laut Microsoft nicht mehr (bereits gelöscht). Das CoE-Inventar zeigt das nach dem nächsten Sync.', note: '' };
          }
          throw e;
        }
        if (/^default$/i.test(live.sku)) {
          throw new DirectActionError('rejected', 'Das Default Environment kann nicht gelöscht werden.');
        }
        if (this.isCoeEnvironment(live.instanceUrl)) {
          throw new DirectActionError('rejected', 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Löschen abgelehnt.');
        }
        if (!/^disabled$/i.test(live.runtime)) {
          throw new DirectActionError('rejected', `Das Environment ist laut Microsoft nicht deaktiviert (Zustand „${live.runtime || 'unbekannt'}“) – gelöscht wird nur ein deaktiviertes Environment.`);
        }
        if (live.disallowed.delete) {
          throw new DirectActionError('rejected', `Microsoft lässt das Löschen dieses Environments nicht zu: ${live.disallowed.delete}`);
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
            + 'wieder verwendbar. Das CoE-Inventar zeigt die Löschung nach dem nächsten Sync.',
          note: ''
        };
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
          return { text: `Keine Änderung nötig: Das Environment ist laut Microsoft bereits vom Typ ${label}. Das CoE-Inventar zeigt das nach dem nächsten Sync.`, note: '' };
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
        return {
          text: `Die Umwandlung in ${label} ist bei Microsoft angestoßen und läuft im Hintergrund weiter. Ob sie gelungen ist, zeigt das Admin Center bzw. das CoE-Inventar nach dem nächsten Sync.`,
          note: ''
        };
      }

      default:
        throw new DirectActionError('rejected', 'Diese Aktion führt der Flow „CoE Cockpit | Aktion ausführen“ aus.');
    }
    throw new DirectActionError('rejected', 'Diese Aktion gibt es für diese Art von Ressource nicht.');
  }
}
