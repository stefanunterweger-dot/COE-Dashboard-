/**
 * Gemeinsame Bremse für Microsoft Graph in diesem Browser-Tab.
 *
 * Alle SPFx-Lösungen eines Tenants teilen sich das Graph-Kontingent der SPFx-App („SharePoint Online Web Client
 * Extensibility“) – für Benutzer, Gruppen und Lizenzen 8.000 Resource Units je 10 Sekunden (Tenant-Größe L), für das
 * Message Center (Service Communications) 240 Abfragen je Minute bzw. 800 je Stunde. Microsoft zählt während einer
 * Drosselung weiter mit; wer weiterfeuert, verlängert sie für alle. Deshalb: nach einer 429-Antwort pausieren ALLE
 * Graph-Teile des Cockpits, die dasselbe Kontingent nutzen, bis zum „Retry-After“ – nicht nur der eine Strang.
 */

/** Getrennte Kontingente: Verzeichnis (Benutzer, Gruppen, Lizenzen) und Message Center */
export type GraphBucket = 'directory' | 'serviceComms';

const notBefore: { [bucket: string]: number } = {};

/** Höchste Wartezeit (wie der Wiederholungs-Handler des Graph-SDK) */
export const MAX_RETRY_AFTER_MS = 180000;

/**
 * Mindestpause nach einem GEWORFENEN 429: Das Graph-SDK von SPFx hat dann bereits dreimal nach „Retry-After“ gewartet
 * und gibt die Angabe nicht mit dem Fehler weiter – also bewusst großzügig warten (Vorschau setzt kürzere Werte).
 */
export const THROTTLE_TIMING = { thrownMinMs: 30000, transientMinMs: 5000 };

/** Header für Hintergrund-Abfragen: bei Drosselung werden sie zuerst abgewiesen, interaktive Anfragen anderer Lösungen kommen eher durch. */
export const LOW_PRIORITY = { 'x-ms-throttle-priority': 'Low' };

function sleep(ms: number): Promise<void> {
  return new Promise<void>(resolve => setTimeout(resolve, ms));
}

/** Vor jeder Graph-Anfrage: warten, solange die gemeinsame Pause dieses Kontingents läuft. */
export async function graphGate(bucket: GraphBucket = 'directory'): Promise<void> {
  for (;;) {
    const wait = (notBefore[bucket] || 0) - Date.now();
    if (wait <= 0) {
      return;
    }
    await sleep(Math.min(wait, MAX_RETRY_AFTER_MS));
  }
}

/** Nach einer Drosselung: alle Graph-Teile dieses Kontingents pausieren mindestens so lange. */
export function graphHold(ms: number, bucket: GraphBucket = 'directory'): void {
  if (ms > 0) {
    notBefore[bucket] = Math.max(notBefore[bucket] || 0, Date.now() + Math.min(ms, MAX_RETRY_AFTER_MS));
  }
}

/** Wartezeit aus „Retry-After“ (Sekunden; Objekt- oder Headers-Form), sonst 2, 4, 8 … s; höchstens 180 s. */
export function retryAfterFrom(headers: { [h: string]: string } | { get?(name: string): string | null } | undefined, attempt: number): number {
  let raw: string | null | undefined;
  if (headers && typeof (headers as { get?: unknown }).get === 'function') {
    raw = (headers as { get(name: string): string | null }).get('Retry-After');
  } else if (headers) {
    const h = headers as { [k: string]: string };
    const key = Object.keys(h).filter(k => /^retry-after$/i.test(k))[0];
    raw = key ? h[key] : undefined;
  }
  const sec = raw !== undefined && raw !== null && raw !== '' ? Number(raw) : NaN;
  return Math.min(!isNaN(sec) && sec >= 0 ? sec * 1000 : Math.pow(2, attempt + 1) * 1000, MAX_RETRY_AFTER_MS);
}

/** Anmelde-/Zustimmungsfehler (Token nicht erhältlich) – das SDK meldet sie ohne HTTP-Antwort, wie Netzfehler, mit -1 */
const AUTH_FAILURE = /AADSTS\d+|consent|interaction_required|login_required|invalid_grant/i;

export function isAuthFailure(e: unknown): boolean {
  const err = (e || {}) as { code?: string; message?: string };
  return AUTH_FAILURE.test(`${err.code || ''} ${err.message || ''}`);
}

/** Statuscode eines Graph-Fehlers; Anmelde-/Zustimmungsfehler 401 (nicht vorübergehend), sonst ohne HTTP-Antwort (Netzfehler) 0. */
export function graphStatusOf(e: unknown): number {
  const c = Number((e as { statusCode?: number } | undefined || {}).statusCode);
  if (c > 0) {
    return c;
  }
  return isAuthFailure(e) ? 401 : 0;
}

/** Vorübergehend: Drosselung, Serverfehler oder keine Antwort */
export function isTransient(status: number): boolean {
  return status === 429 || status >= 500 || status === 0;
}

/** Wartezeit nach einem geworfenen Graph-Fehler (429: mindestens 30 s, sonst mindestens 5 s; „Retry-After“, falls vorhanden). */
export function waitAfterError(e: unknown, attempt: number): number {
  const headers = (e as { headers?: { get?(name: string): string | null } } | undefined || {}).headers;
  const fromHeader = retryAfterFrom(headers, attempt + 1);
  return Math.min(Math.max(fromHeader, graphStatusOf(e) === 429 ? THROTTLE_TIMING.thrownMinMs : THROTTLE_TIMING.transientMinMs), MAX_RETRY_AFTER_MS);
}

/** Abbruch während einer Wiederholung (ctl.stop) – kein Fehler von Graph */
export const GRAPH_STOPPED = { stopped: true };

/**
 * Eine Graph-Leseanfrage mit gemeinsamer Pause und Wiederholung bei Drosselung, Serverfehlern und Netzfehlern
 * (bis zu retries-mal). Andere Fehler (z. B. 401/403/400) werden sofort weitergegeben. stopped(): vor jedem Versuch
 * geprüft – dann wird GRAPH_STOPPED geworfen.
 */
export async function graphGet<T>(call: () => Promise<T>, opts: { bucket?: GraphBucket; retries?: number; stopped?: () => boolean } = {}): Promise<T> {
  const retries = opts.retries === undefined ? 3 : opts.retries;
  for (let attempt = 0; ; attempt++) {
    await graphGate(opts.bucket);
    if (opts.stopped && opts.stopped()) {
      throw GRAPH_STOPPED;
    }
    try {
      return await call();
    } catch (e) {
      const status = graphStatusOf(e);
      if (!isTransient(status)) {
        throw e;
      }
      const wait = waitAfterError(e, attempt);
      if (status === 429) {
        graphHold(wait, opts.bucket);
      }
      if (attempt >= retries || (opts.stopped && opts.stopped())) {
        throw e;
      }
      await sleep(wait);
    }
  }
}

/** Nur für Tests/Vorschau */
export function resetGraphGate(): void {
  Object.keys(notBefore).forEach(k => { delete notBefore[k]; });
}
