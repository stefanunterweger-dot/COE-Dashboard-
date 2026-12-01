/* Simulierte DLP-Schnittstelle (api.bap.microsoft.com, PowerPlatform.Governance/v2) für die DLP-Auswirkungsanalyse.
   Richtlinien aus den CoE-Testdaten; jeder Aufruf steht in window.__coeBapCalls. */
import { IMockResponse } from './odata';
import { DATABASES, DLP_MOCK } from './data';

interface IRef { id: string; name: string; type: string }
interface IPolicy {
  name: string; displayName: string; defaultConnectorsClassification: string;
  connectorGroups: { classification: string; connectors: IRef[] }[];
  environmentType: string; environments: IRef[];
  createdBy: { displayName: string }; createdTime: string; lastModifiedBy: { displayName: string }; lastModifiedTime: string; etag: string; isLegacySchemaVersion: boolean;
}
interface IBapWindow {
  __coeAdminDeny?: '' | 'forbidden' | 'consent' | 'busy';
  __coeBapCalls?: { method: string; url: string; body: unknown }[];
  /** Name einer Richtlinie, die „jemand anderes“ vor dem nächsten Lesen ändert (Konflikt-Test) */
  __coeBapTouch?: string;
  /** Live-Liste schlägt fehl (z. B. ohne Rolle) – das Cockpit zeigt dann den CoE-Stand */
  __coeBapDown?: boolean;
  /** Test: Environment liegt in einer Umgebungsgruppe → governanceConfiguration antwortet mit 409 */
  __coeBapGroup?: boolean;
  /** Live-Zustand je Environment-ID (abweichend vom CoE; z. B. { runtime: 'Enabled' }) */
  __coeLiveEnv?: { [id: string]: { sku?: string; runtime?: string; protection?: string; deleted?: boolean; disallowDelete?: string; modified?: string;
    name?: string; securityGroupId?: string; extendedSettings?: { [k: string]: string }; group?: string } };
  /** Tenant-Einstellungen (simuliert, änderbar über updateTenantSettings) */
  __coeTenantSettings?: { [k: string]: unknown };
  /** Test: Deaktivieren lehnt Microsoft ab (400 runtime state) – auch für andere Typen als Developer */
  __coeBapDenyDisable?: boolean;
  /** Test: modifySku/DELETE antworten mit 409 (anderer Vorgang läuft) */
  __coeBapBusy?: boolean;
}
const w = window as unknown as IBapWindow;
const DAY = 86400000;
const iso = (days: number): string => new Date(Date.now() - days * DAY).toISOString();
const ENV_TYPE = 'Microsoft.BusinessAppPlatform/scopes/environments';
const envRef = (name: string): IRef => ({ id: `/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/${name}`, name, type: ENV_TYPE });
const conRef = (name: string): IRef => ({ id: `/providers/Microsoft.PowerApps/apis/${name}`, name, type: 'Microsoft.PowerApps/apis' });

/** Connectors, die sich nicht blockieren lassen (Namen wie in den Testdaten). */
const UNBLOCKABLE = ['shared_approvals', 'shared_notifications', 'shared_sharepoint', 'shared_office365outlook', 'shared_microsoftteams', 'shared_office365users',
  'shared_microsoftdataverse', 'shared_onedriveforbusiness', 'shared_excelonlinebusiness', 'shared_planner', 'shared_powerbi', 'shared_microsoftforms'];

let store: IPolicy[] | undefined;
function policies(): IPolicy[] {
  if (store) {
    return store;
  }
  const envName: { [coe: string]: string } = {};
  DLP_MOCK.environments.forEach(e => { envName[e.coeId] = e.name; });
  const conName: { [coe: string]: string } = {};
  DLP_MOCK.connectors.forEach(c => { conName[c.coeId] = c.name; });
  const standard = DLP_MOCK.connectors.filter(c => !c.custom).map(c => c.name);
  const people = ['Anna Berger', 'Lukas Huber', 'Service Center of Excellence', 'Maria Gruber'];
  store = DLP_MOCK.policies.map((p, i) => {
    const business = ((p.__nav_admin_confidential_policy_connectors || []) as string[]).map(id => conName[id]).filter(n => !!n);
    if (i === 0) {
      business.push('shared_excelonlinebusiness', 'shared_office365users');
    }
    const blocked = ((p.__nav_admin_blocked_policy_connectors || []) as string[]).map(id => conName[id]).filter(n => !!n);
    const general = standard.filter(n => business.indexOf(n) < 0 && blocked.indexOf(n) < 0);
    const scope = p.admin_scope === 597910000 ? 'AllEnvironments' : p.admin_scope === 597910002 ? 'ExceptEnvironments' : 'OnlyEnvironments';
    return {
      name: `5a1d0000-0000-4000-8000-${String(i + 1).padStart(12, '0')}`,
      displayName: String(p.admin_name),
      defaultConnectorsClassification: 'General',
      connectorGroups: [
        { classification: 'Confidential', connectors: business.map(conRef) },
        { classification: 'General', connectors: general.map(conRef) },
        { classification: 'Blocked', connectors: blocked.map(conRef) }
      ],
      environmentType: scope,
      environments: scope === 'AllEnvironments' ? [] : ((p.__nav_admin_policy_environments || []) as string[]).map(id => envName[id]).filter(n => !!n).map(envRef),
      createdBy: { displayName: people[i % people.length] },
      createdTime: iso(400 - i * 60),
      lastModifiedBy: { displayName: people[(i + 1) % people.length] },
      lastModifiedTime: iso(40 - i * 7),
      etag: `etag-${i + 1}`,
      isLegacySchemaVersion: false
    };
  });
  return store;
}

function respond(status: number, body?: unknown): IMockResponse {
  const text = body === undefined ? '' : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: { get: () => null },
    json: () => Promise.resolve(text ? JSON.parse(text) : undefined),
    text: () => Promise.resolve(text)
  };
}

const copy = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T;

function tenantSettings(): { [k: string]: unknown } {
  if (!w.__coeTenantSettings) {
    w.__coeTenantSettings = {
      walkMeOptOut: false, disableNPSCommentsReachout: false, disableNewsletterSendout: false,
      disableEnvironmentCreationByNonAdminUsers: true, disablePortalsCreationByNonAdminUsers: false, disableSurveyFeedback: false,
      disableTrialEnvironmentCreationByNonAdminUsers: false, disableCapacityAllocationByEnvironmentAdmins: false, disableSupportTicketsVisibleByAllUsers: false,
      powerPlatform: {
        powerApps: { disableShareWithEveryone: false, enableGuestsToMake: false, disableConnectionSharingWithEveryone: false },
        powerAutomate: { disableCopilot: false },
        governance: { disableAdminDigest: false, disableDeveloperEnvironmentCreationByNonAdminUsers: false, enableDefaultEnvironmentRouting: false },
        licensing: { disableBillingPolicyCreationByNonAdminUsers: true, enableTenantCapacityReportForEnvironmentAdmins: false, enableTenantLicensingReportForEnvironmentAdmins: false,
          disableUseOfUnassignedAIBuilderCredits: false, applyAutoClaimToOnlyManagedEnvironments: false },
        intelligence: { disableCopilot: false }
      }
    };
  }
  return w.__coeTenantSettings;
}

/** Live-Zustand eines Environments: CoE-Testdaten, überlagert von window.__coeLiveEnv (dort schreiben auch die simulierten Aktionen hin). */
function liveEnv(id: string): { row: Record<string, unknown>; sku: string; runtime: string; protection: string; deleted: boolean; disallowDelete?: string; modified: string;
  name: string; securityGroupId: string; extendedSettings: { [k: string]: string }; group: string } | undefined {
  const key = id.toLowerCase();
  const row = DATABASES[0].tables.admin_environment.rows.filter(r => String(r.admin_environmentname || '').toLowerCase() === key)[0];
  if (!row) {
    return undefined;
  }
  const o = (w.__coeLiveEnv = w.__coeLiveEnv || {})[key] || {};
  return {
    row,
    sku: o.sku || String(row.admin_environmentsku || ''),
    runtime: o.runtime || String(row.admin_environmentruntimestate || 'Enabled'),
    protection: o.protection || String(row.admin_governanceprotectionlevel || 'Basic'),
    deleted: o.deleted !== undefined ? o.deleted : row.admin_environmentdeleted === true,
    disallowDelete: o.disallowDelete,
    // letzte Änderung laut Microsoft: Standard vor 60 Tagen, nach simulierten Aktionen „jetzt“
    modified: o.modified || iso(60),
    name: o.name || String(row.admin_displayname || ''),
    securityGroupId: o.securityGroupId || '',
    extendedSettings: o.extendedSettings || { limitSharingMode: 'noLimit', maxLimitUserSharing: '-1', isGroupSharingDisabled: 'false', solutionCheckerMode: 'none', makerOnboardingMarkdown: 'Willkommen' },
    group: o.group || ''
  };
}
function setLive(id: string, values: { sku?: string; runtime?: string; protection?: string; deleted?: boolean; name?: string; securityGroupId?: string; extendedSettings?: { [k: string]: string } }): void {
  const all = (w.__coeLiveEnv = w.__coeLiveEnv || {});
  all[id.toLowerCase()] = { ...(all[id.toLowerCase()] || {}), ...values, modified: new Date().toISOString() };
}

function validate(def: IPolicy | undefined): string {
  if (!def || !Array.isArray(def.connectorGroups) || def.connectorGroups.length !== 3 || !def.displayName || !def.environmentType) {
    return 'DLPConnectorDefinitionInvalid: The policy definition is incomplete.';
  }
  const blocked = (def.connectorGroups.filter(g => g.classification === 'Blocked')[0] || { connectors: [] }).connectors;
  const bad = blocked.filter(c => UNBLOCKABLE.indexOf(c.name) >= 0);
  if (bad.length) {
    return `DLPUnblockableConnectorBlocked: Connector(s) ${bad.map(c => c.name).join(', ')} cannot be blocked.`;
  }
  if (def.environmentType === 'OnlyEnvironments' && !(def.environments || []).length) {
    return 'DLPEnvironmentListInvalid: At least one environment is required.';
  }
  return '';
}

export function mockBapCall(method: string, url: string, body?: string): Promise<IMockResponse> {
  return new Promise(resolve => setTimeout(() => {
    const u = new URL(url);
    const parsed = body ? JSON.parse(body) as { policyDefinition?: IPolicy } : undefined;
    (w.__coeBapCalls = w.__coeBapCalls || []).push({ method, url, body: parsed });
    if (w.__coeAdminDeny === 'forbidden' || w.__coeBapDown) {
      resolve(respond(403, { error: { code: 'Forbidden', message: 'The caller does not have permission to perform this action (Power Platform Administrator role required).' } }));
      return;
    }
    const path = u.pathname;
    // Managed Environment bzw. Zustand über die Verwaltungsschnittstelle (wie die PowerShell-Befehle
    // Set-AdminPowerAppEnvironmentGovernanceConfiguration und Set-AdminPowerAppEnvironmentRuntimeState)
    if (method === 'POST' && /^\/providers\/Microsoft\.BusinessAppPlatform\/environments\/[^/]+\/governanceConfiguration$/i.test(path)) {
      const id = path.split('/')[4];
      // Test: Environment liegt in einer Umgebungsgruppe → Microsoft antwortet mit 409
      if (w.__coeBapGroup) {
        resolve(respond(409, { error: { code: 'EnvironmentInGroup', message: `The environment '${id}' cannot have its governance configuration updated because it is in an environment group.` } }));
        return;
      }
      const gc = (parsed as { protectionLevel?: string; settings?: { extendedSettings?: { [k: string]: string } } } | undefined) || {};
      const level = String(gc.protectionLevel || '');
      if (level) {
        setLive(id, { protection: level });
      }
      if (gc.settings && gc.settings.extendedSettings && Object.keys(gc.settings.extendedSettings).length) {
        setLive(id, { extendedSettings: gc.settings.extendedSettings });
      }
      resolve(respond(202));
      return;
    }
    // Tenant-Einstellungen (Get-TenantSettings / Set-TenantSettings)
    if (method === 'POST' && /^\/providers\/Microsoft\.BusinessAppPlatform\/listtenantsettings$/i.test(path)) {
      resolve(respond(200, tenantSettings()));
      return;
    }
    if (method === 'POST' && /^\/providers\/Microsoft\.BusinessAppPlatform\/scopes\/admin\/updateTenantSettings$/i.test(path)) {
      const merge = (target: { [k: string]: unknown }, src: { [k: string]: unknown }): void => {
        Object.keys(src).forEach(k => {
          const v = src[k];
          if (v && typeof v === 'object' && !Array.isArray(v)) {
            target[k] = target[k] && typeof target[k] === 'object' ? target[k] : {};
            merge(target[k] as { [k: string]: unknown }, v as { [k: string]: unknown });
          } else {
            target[k] = v;
          }
        });
      };
      merge(tenantSettings(), (parsed as unknown as { [k: string]: unknown }) || {});
      resolve(respond(200, tenantSettings()));
      return;
    }
    if (method === 'GET' && /^\/providers\/PowerPlatform\.Governance\/v1\/tenants\/[^/]+\/tenantIsolationPolicy$/i.test(path)) {
      resolve(respond(200, { properties: { tenantId: path.split('/')[5], isDisabled: false, allowedTenants: [{ tenantId: '11111111-2222-4333-8444-555555555555', direction: { inbound: true, outbound: false } }] } }));
      return;
    }
    const envPath = /^\/providers\/Microsoft\.BusinessAppPlatform\/scopes\/admin\/environments\/([^/]+)(\/modifySku)?$/i.exec(path);
    if (envPath) {
      const id = decodeURIComponent(envPath[1]);
      const live = liveEnv(id);
      if (!live || live.deleted) {
        resolve(respond(404, { error: { code: 'EnvironmentNotFound', message: `The environment '${id}' could not be found.` } }));
        return;
      }
      if (method === 'GET' && !envPath[2]) {
        const disallowed = live.disallowDelete ? [{ type: { id: 'Delete' }, reason: { message: live.disallowDelete, type: 'Policy' } }] : [];
        resolve(respond(200, {
          id: `/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/${id}`, name: id,
          properties: {
            displayName: live.name, environmentSku: live.sku,
            // wie Microsoft: ohne Administrationsmodus fehlt states.runtime bei aktivierten Environments oft
            states: live.runtime === 'Enabled' ? { management: { id: 'Ready' } } : { management: { id: 'Ready' }, runtime: { id: live.runtime } },
            linkedEnvironmentMetadata: { instanceUrl: live.row.admin_environmentcdsinstanceurl, securityGroupId: live.securityGroupId || undefined },
            governanceConfiguration: { protectionLevel: live.protection, settings: { extendedSettings: live.extendedSettings } }, lastModifiedTime: live.modified,
            parentEnvironmentGroup: live.group ? { id: live.group } : undefined,
            lifecycleOperationsEnforcement: { allowedOperations: [], disallowedOperations: disallowed }
          }
        }));
        return;
      }
      // „Anderer Vorgang läuft“ (wie Microsoft: 409 OperationNotStartable) – auch beim Test-Schalter für die Power Platform API
      if (method !== 'GET' && (w.__coeBapBusy || w.__coeAdminDeny === 'busy')) {
        resolve(respond(409, { error: { code: 'OperationNotStartable', message: 'There is an active lifecycle operation on the environment.' } }));
        return;
      }
      if (method === 'POST' && envPath[2]) {
        setLive(id, { sku: String((parsed as { environmentSku?: string } | undefined || {}).environmentSku || live.sku) });
        resolve(respond(202));
        return;
      }
      if (method === 'DELETE') {
        setLive(id, { deleted: true });
        resolve(respond(202));
        return;
      }
      if (method === 'PATCH') {
        const st = (parsed as { properties?: { displayName?: string; states?: { runtime?: { id?: string } }; linkedEnvironmentMetadata?: { securityGroupId?: string } } } | undefined || {}).properties;
        const rt = st && st.states && st.states.runtime && st.states.runtime.id;
        // wie im Tenant beobachtet: Developer-Environments lassen sich von Admins nicht deaktivieren
        if (rt === 'Disabled' && (/^developer$/i.test(live.sku) || w.__coeBapDenyDisable)) {
          resolve(respond(400, { error: { code: 'BadRequest', message: "The environment runtime state cannot be updated to 'Disabled'." } }));
          return;
        }
        if (rt) {
          setLive(id, { runtime: rt });
        }
        if (st && st.displayName) {
          setLive(id, { name: st.displayName });
        }
        if (st && st.linkedEnvironmentMetadata && st.linkedEnvironmentMetadata.securityGroupId !== undefined) {
          setLive(id, { securityGroupId: /^0{8}-/.test(st.linkedEnvironmentMetadata.securityGroupId) ? '' : st.linkedEnvironmentMetadata.securityGroupId });
        }
        resolve(respond(202));
        return;
      }
    }
    if (/\/PowerPlatform\.Governance\/v1\/connectors\/metadata\/unblockable$/i.test(path)) {
      resolve(respond(200, { value: UNBLOCKABLE.map(n => ({ id: `/providers/Microsoft.PowerApps/apis/${n}`, metadata: { unblockable: true } })) }));
      return;
    }
    const m = /\/PowerPlatform\.Governance\/v2\/policies(?:\/([^/]+))?$/i.exec(path);
    if (!m) {
      resolve(respond(404, { error: { code: 'NotFound', message: `Keine simulierte Route für ${path}` } }));
      return;
    }
    const list = policies();
    const name = m[1] ? decodeURIComponent(m[1]) : '';
    const idx = name ? list.map(p => p.name).indexOf(name) : -1;
    if (name && idx < 0) {
      resolve(respond(404, { error: { code: 'PolicyNotFound', message: `Policy ${name} not found.` } }));
      return;
    }
    if (method === 'GET' && !name) {
      // wie BAP: die Liste enthält die Connector-Gruppen nicht
      resolve(respond(200, { value: list.map(p => { const c = copy(p) as Partial<IPolicy>; delete c.connectorGroups; return { policyDefinition: c }; }) }));
      return;
    }
    if (method === 'GET') {
      if (w.__coeBapTouch === name) {
        w.__coeBapTouch = '';
        list[idx].lastModifiedTime = new Date().toISOString();
        list[idx].lastModifiedBy = { displayName: 'Jemand anderes' };
      }
      resolve(respond(200, { policyDefinition: copy(list[idx]) }));
      return;
    }
    if (method === 'POST' && !name) {
      const def = parsed && parsed.policyDefinition;
      const problem = validate(def);
      if (problem) {
        resolve(respond(400, { error: { code: problem.split(':')[0], message: problem } }));
        return;
      }
      const now = new Date().toISOString();
      const created: IPolicy = { ...copy(def!), name: `5a1d0000-0000-4000-8000-${Date.now().toString().slice(-12)}`, createdBy: { displayName: 'Vorschau-Benutzer' }, createdTime: now,
        lastModifiedBy: { displayName: 'Vorschau-Benutzer' }, lastModifiedTime: now, etag: `etag-${Date.now()}`, isLegacySchemaVersion: false };
      list.push(created);
      resolve(respond(201, { policyDefinition: copy(created) }));
      return;
    }
    if (method === 'PATCH' && name) {
      const def = parsed && parsed.policyDefinition;
      const problem = validate(def) || (def && def.name !== name ? 'DLPPolicyNameMismatch: The policy name does not match.' : '');
      if (problem) {
        resolve(respond(400, { error: { code: problem.split(':')[0], message: problem } }));
        return;
      }
      const now = new Date().toISOString();
      list[idx] = { ...list[idx], ...copy(def!), lastModifiedBy: { displayName: 'Vorschau-Benutzer' }, lastModifiedTime: now, etag: `etag-${Date.now()}` };
      resolve(respond(200, { policyDefinition: copy(list[idx]) }));
      return;
    }
    if (method === 'DELETE' && name) {
      list.splice(idx, 1);
      resolve(respond(200));
      return;
    }
    resolve(respond(405, { error: { code: 'MethodNotAllowed', message: `${method} ${path}` } }));
  }, 240));
}
