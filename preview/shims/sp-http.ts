/* Ersatz für @microsoft/sp-http in der Vorschau: leitet Aufrufe an die simulierte Dataverse-API. */
import { IMockResponse, mockDelete, mockGet, mockPatch, mockPost } from '../mock/odata';
import { mockBapCall } from '../mock/bap';
import { isPimUrl, mockPim } from '../mock/pim';
import { adminConsentError, mockAdminCall } from '../mock/adminapi';
import { mockGraphGet, mockGraphPost } from '../mock/graph';
import { mockSharePoint } from '../mock/sharepoint';
import { mockPpApiGet, mockPpApiPatch, ppApiConsentError } from '../mock/ppapi';
import { mockConnDataverse } from '../mock/connections';
import { mockConnHost } from '../mock/adminapi'; // Verbindungen (1.24.0): regionale Admin-Hosts, Dataverse-Status (BAP)
import { mockSolPurge } from '../mock/solpurge';
import { mockStorageAnalysis } from '../mock/storage';

export type HttpClientResponse = IMockResponse;

export class AadHttpClient {
  public static configurations = { v1: {} };
  constructor(private resource: string) {}
  public get(url: string, _config: unknown, options?: { headers?: { [k: string]: string } }): Promise<HttpClientResponse> {
    if (/^https:\/\/api\.powerplatform\.com\//i.test(url)) {
      const consent = ppApiConsentError();
      return consent ? Promise.reject(consent) : mockPpApiGet(url);
    }
    // --- Verbindungen (1.24.0): Leserecht auf Verbindungsreferenzen in einzelnen Environments verweigert bzw. eingeschränkt ---
    const connDv = mockConnDataverse(url);
    if (connDv) {
      return connDv;
    }
    // --- Ende Verbindungen ---
    // --- Speicheranalyse je Environment (1.26.0) ---
    const storage = mockStorageAnalysis('GET', url);
    if (storage) {
      return storage;
    }
    // --- Ende Speicheranalyse ---
    // --- Solution gesamt löschen (1.24.0): Funktionen und Metadaten im Ziel-Environment ---
    const solPurge = mockSolPurge('GET', url);
    if (solPurge) {
      return solPurge;
    }
    // --- Ende Solution gesamt löschen ---
    return mockGet(url, (options && options.headers) || {});
  }
  public post(url: string, _config: unknown, options?: { headers?: { [k: string]: string }; body?: string }): Promise<HttpClientResponse> {
    if (/^https:\/\/api\.powerplatform\.com\//i.test(url)) {
      const consent = adminConsentError(this.resource) || ppApiConsentError();
      return consent ? Promise.reject(consent) : mockAdminCall('POST', url, options && options.body);
    }
    return mockGraphPost(url, (options && options.body) || '');
  }
  /** Allgemeiner Aufruf (Methode in options) – Admin-Schnittstellen und PATCH ins CoE. */
  public fetch(url: string, _config: unknown, options?: { method?: string; headers?: { [k: string]: string }; body?: string }): Promise<HttpClientResponse> {
    const method = ((options && options.method) || 'GET').toUpperCase();
    // --- Verbindungen (1.24.0): regionale Admin-Hosts (Folgeseiten) und Dataverse-Status je Environment (BAP) ---
    const connHost = mockConnHost(method, url, this.resource, options && options.body);
    if (connHost) {
      return connHost;
    }
    // --- Ende Verbindungen ---
    if (/^https:\/\/api\.powerplatform\.com\//i.test(url)) {
      const consent = adminConsentError(this.resource) || ppApiConsentError();
      if (consent) {
        return Promise.reject(consent);
      }
      return method === 'PATCH' ? mockPpApiPatch(url, options && options.body) : method === 'GET' ? mockPpApiGet(url) : mockAdminCall(method, url, options && options.body);
    }
    if (/^https:\/\/api\.(powerapps\.com|flow\.microsoft\.com)\//i.test(url)) {
      const consent = adminConsentError(this.resource);
      return consent ? Promise.reject(consent) : mockAdminCall(method, url, options && options.body);
    }
    if (/^https:\/\/api\.bap\.microsoft\.com\//i.test(url)) {
      const consent = adminConsentError(this.resource);
      return consent ? Promise.reject(consent) : mockBapCall(method, url, options && options.body);
    }
    const storageFetch = mockStorageAnalysis(method, url);
    if (storageFetch) {
      return storageFetch;
    }
    // --- Solution gesamt löschen (1.24.0): Deinstallation, Metadaten-DELETEs, Funktionen ---
    const solPurge = mockSolPurge(method, url, options && options.body);
    if (solPurge) {
      return solPurge;
    }
    // --- Ende Solution gesamt löschen ---
    if (method === 'PATCH') {
      return mockPatch(url, (options && options.body) || '{}');
    }
    if (method === 'POST') {
      return mockPost(url, (options && options.body) || '{}');
    }
    if (method === 'DELETE') {
      return mockDelete(url);
    }
    return mockGet(url, (options && options.headers) || {});
  }
}

export class AadHttpClientFactory {
  public getClient(resource: string): Promise<AadHttpClient> {
    return Promise.resolve(new AadHttpClient(resource));
  }
}

interface IGraphRequest {
  post(body: unknown): Promise<unknown>;
  get(): Promise<unknown>;
  select(s: string): IGraphRequest;
  filter(f: string): IGraphRequest;
  top(n: number): IGraphRequest;
}

/** Ersatz für MSGraphClientV3: leitet Aufrufe an die simulierte Graph-API (wirft wie GraphError). */
export class MSGraphClientV3 {
  public api(path: string): { version(v: string): IGraphRequest; post(body: unknown): Promise<unknown>; get(): Promise<unknown> } {
    const base = (version: string): string => (/^https:/.test(path) ? path : `https://graph.microsoft.com/${version}${path}`);
    let query: string[] = [];
    const full = (version: string): string => (query.length ? `${base(version)}${base(version).indexOf('?') >= 0 ? '&' : '?'}${query.join('&')}` : base(version));
    const handle = async (res: IMockResponse): Promise<unknown> => {
      const text = await res.text();
      if (res.ok) {
        return text ? JSON.parse(text) : {};
      }
      const err = JSON.parse(text || '{}') as { error?: { code?: string; message?: string } };
      // wie der GraphError von SPFx: ohne Antwort-Header (also auch ohne „Retry-After“)
      throw { statusCode: res.status, code: err.error && err.error.code, message: err.error && err.error.message };
    };
    const send = (version: string, body: unknown): Promise<unknown> => (isPimUrl(full(version)) ? mockPim('POST', full(version), JSON.stringify(body)) : mockGraphPost(full(version), JSON.stringify(body))).then(handle);
    const get = (version: string): Promise<unknown> => (isPimUrl(full(version)) ? mockPim('GET', full(version)) : mockGraphGet(full(version))).then(handle);
    const request = (v: string): IGraphRequest => ({
      post: (b: unknown) => send(v, b),
      get: () => get(v),
      select: (s: string) => { query = query.concat(`$select=${s}`); return request(v); },
      // wie der echte Graph-Client (hängt den Text roh an, der Browser kodiert den Rest): bereits kodierte %XX bleiben erhalten
      filter: (f: string) => {
        query = query.concat(`$filter=${f.split(/(%[0-9A-Fa-f]{2})/).map(part => (/^%[0-9A-Fa-f]{2}$/.test(part) ? part : encodeURIComponent(part))).join('')}`);
        return request(v);
      },
      top: (n: number) => { query = query.concat(`$top=${n}`); return request(v); }
    });
    return {
      version: (v: string) => request(v),
      post: (b: unknown) => send('v1.0', b),
      get: () => get('v1.0')
    };
  }
}

export class MSGraphClientFactory {
  public getClient(_version: string): Promise<MSGraphClientV3> {
    return Promise.resolve(new MSGraphClientV3());
  }
}

/** Ersatz für SPHttpClient (SharePoint-REST der eigenen Website). */
export class SPHttpClient {
  public static configurations = { v1: {} };
  public get(url: string, _config: unknown, options?: { headers?: { [k: string]: string } }): Promise<HttpClientResponse> {
    return mockSharePoint('GET', url, undefined, options && options.headers);
  }
  public post(url: string, _config: unknown, options?: { body?: unknown; headers?: { [k: string]: string } }): Promise<HttpClientResponse> {
    return mockSharePoint('POST', url, options && options.body, options && options.headers);
  }
}

/** Ersatz für AadTokenProviderFactory: liefert ein Beispiel-Token mit den aktiven Rollen (Claim „wids“). */
export class AadTokenProviderFactory {
  public getTokenProvider(): Promise<{ getToken(resource: string, useCachedToken?: boolean): Promise<string> }> {
    return Promise.resolve({
      getToken: (_resource: string) => {
        const inactive = !!(window as unknown as { __coeRoleInactive?: boolean }).__coeRoleInactive;
        const wids = ['b79fbf4d-3ef9-4689-8143-76b194e85509'].concat(inactive ? [] : ['11648597-926c-4cf3-9c36-bcebb0ba8dcc']);
        const b64 = (o: unknown): string => btoa(JSON.stringify(o)).replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_');
        return new Promise<string>(resolve => setTimeout(() => resolve(`${b64({ alg: 'none' })}.${b64({ wids, exp: Math.floor(Date.now() / 1000) + 3600 })}.x`), 300));
      }
    });
  }
}
