/* Simulierte Admin-Schnittstellen für direkte Aktionen: Power Apps (api.powerapps.com), Power Automate (api.flow.microsoft.com)
   und die schreibenden Environment-Aufrufe der Power Platform API. Jeder Aufruf wird in window.__coeAdminCalls festgehalten. */
import { IMockResponse } from './odata';
import { connBapRoute, connDelay, connRoute, mockConnBap, mockConnCall } from './connections';

interface IAdminWindow {
  /** 'forbidden' = Rolle nicht aktiv, 'consent' = Berechtigung für SharePoint fehlt, 'busy' = anderer Vorgang läuft (PPAPI) */
  __coeAdminDeny?: '' | 'forbidden' | 'consent' | 'busy';
  /** at = Zeitpunkt der Bearbeitung (ms) – für Tests der gemeinsamen Pause nach Drosselung */
  __coeAdminCalls?: { method: string; url: string; body: unknown; at?: number }[];
  /** Power Platform API lehnt Environment-Änderungen ab (eigenes Rollenmodell/RBAC), die Verwaltungsschnittstelle nicht */
  __coePpRbacDeny?: boolean;
  /** Ausführungsverlauf in Power Automate je Flow-Name (klein geschrieben); fehlt = keine Läufe */
  __flowApiRuns?: { [flow: string]: unknown[] };
  /** Ausführungsverlauf in Power Automate nicht lesbar (403) */
  __flowApiRunsDeny?: boolean;
}
const w = window as unknown as IAdminWindow;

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

/** Fehlende Freigabe beim Token-Abruf (wie AadHttpClient bei AADSTS65001). */
export function adminConsentError(resource: string): Error | undefined {
  return w.__coeAdminDeny === 'consent'
    ? new Error(`AADSTS65001: The user or administrator has not consented to use the application with ID '08e18876-6177-487e-b8b5-cf950c1e598c' named 'SharePoint Online Web Client Extensibility'. Send an interactive authorization request for this user and resource. Resource: ${resource}`)
    : undefined;
}

const ROUTES: RegExp[] = [
  /^\/providers\/Microsoft\.PowerApps\/scopes\/admin\/environments\/[^/]+\/apps\/[^/]+(\/(setPowerAppQuarantineState|modifyAppOwner|modifyPermissions|setPowerAppConnectionDirectConsentBypass|permissions))?$/i,
  /^\/providers\/Microsoft\.ProcessSimple\/scopes\/admin\/environments\/[^/]+\/flows\/[^/]+(\/(start|stop|modifyOwners|restore|runs))?$/i,
  /^\/environmentmanagement\/environments\/[^/]+\/(governanceSetting\/enableManaged|Disable|Enable)$/i,
  /^\/usermanagement\/environments\/[^/]+\/user\/applyAdminRole$/i
];

export function mockAdminCall(method: string, url: string, body?: string): Promise<IMockResponse> {
  // Verbindungen (Listen, Flow-Details, Löschen): eigene Routen in connections.ts, kurze Antwortzeit (viele Einzelabrufe)
  const conn = connRoute(method, url);
  return new Promise(resolve => setTimeout(() => {
    const u = new URL(url);
    const parsed = body ? JSON.parse(body) as unknown : undefined;
    (w.__coeAdminCalls = w.__coeAdminCalls || []).push({ method, url, body: parsed, at: Date.now() });
    if (w.__coeAdminDeny === 'forbidden') {
      resolve(respond(403, { error: { code: 'Forbidden', message: 'The caller does not have permission to perform this action (Power Platform Administrator role required).' } }));
      return;
    }
    if (w.__coePpRbacDeny && /powerplatform/.test(u.hostname)) {
      resolve(respond(403, { error: { code: 'Forbidden', message: 'The caller is not authorized to perform this operation (Power Platform RBAC).' } }));
      return;
    }
    if (w.__coeAdminDeny === 'busy' && /powerplatform/.test(u.hostname)) {
      resolve(respond(400, { error: { code: 'EnvironmentLifecycleOperationInProgress', message: 'There is an active lifecycle operation on this environment.' } }));
      return;
    }
    if (conn) {
      resolve(mockConnCall(method, url));
      return;
    }
    if (!ROUTES.some(r => r.test(u.pathname))) {
      resolve(respond(404, { error: { code: 'NotFound', message: `Keine simulierte Route für ${u.pathname}` } }));
      return;
    }
    // Ausführungsverlauf eines Flows (Live-Vorschau „Solution gesamt löschen“)
    const runs = /\/flows\/([^/]+)\/runs$/i.exec(u.pathname);
    if (runs && method === 'GET') {
      if (w.__flowApiRunsDeny) {
        resolve(respond(403, { error: { code: 'Forbidden', message: 'The caller does not have permission to read the run history of this flow.' } }));
        return;
      }
      resolve(respond(200, { value: (w.__flowApiRuns || {})[decodeURIComponent(runs[1]).toLowerCase()] || [] }));
      return;
    }
    if (/\/applyAdminRole$/i.test(u.pathname)) {
      resolve(respond(200, { errors: [], information: [{ Subject: 'Result', Description: 'Der Benutzer hat die Rolle Systemadministrator.', Code: 'UserExists' }] }));
      return;
    }
    // Freigaben einer App (nach dem Ändern neu gelesen – für die Anzahl im CoE)
    if (method === 'GET' && /\/apps\/[^/]+\/permissions$/i.test(u.pathname)) {
      const p = (type: string, role: string): unknown => ({ properties: { roleName: role, principal: { type } } });
      resolve(respond(200, { value: [p('User', 'Owner'), p('User', 'CanView'), p('User', 'CanView'), p('User', 'CanEdit'), p('Group', 'CanView')] }));
      return;
    }
    if (/powerplatform/.test(u.hostname)) {
      resolve(respond(202));
      return;
    }
    resolve(respond(method === 'DELETE' ? 204 : 200, method === 'DELETE' ? undefined : { put: [] }));
  }, conn ? connDelay(method, url) : 260));
}

/**
 * Verbindungen (1.24.0) – Einhänge-Punkt für preview/shims/sp-http.ts (vor dem allgemeinen Host-Routing):
 *  - Folgeseiten auf regionalen Admin-Hosts (z. B. emea.api.flow.microsoft.com) bzw. mit ausdrücklichem Port 443 → wie api.flow.microsoft.com
 *  - Dataverse-Status eines Environments (GET der Verwaltungsschnittstelle BAP, api-version 2021-04-01) → schnelle Antwort aus connections.ts
 * Sonst undefined (dann gilt das bisherige Routing).
 */
export function mockConnHost(method: string, url: string, resource: string, body?: string): Promise<IMockResponse> | undefined {
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return undefined;
  }
  const h = u.hostname.toLowerCase();
  const adminHost = /(^|\.)api\.(flow\.microsoft\.com|powerapps\.com)$/.test(h);
  const regional = adminHost && (!/^api\./.test(h) || /^https:\/\/[^/]+:443\//i.test(url));
  const bap = connBapRoute(method, url);
  if (!regional && !bap) {
    return undefined;
  }
  const consent = adminConsentError(resource);
  if (consent) {
    return Promise.reject(consent);
  }
  if (regional) {
    return mockAdminCall(method, url, body);
  }
  return new Promise(resolve => setTimeout(() => {
    (w.__coeAdminCalls = w.__coeAdminCalls || []).push({ method, url, body: undefined, at: Date.now() });
    resolve(mockConnBap(url));
  }, 25));
}
