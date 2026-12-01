/**
 * Gemeinsame Bremse für Microsoft Graph in diesem Browser-Tab.
 *
 * Alle SPFx-Lösungen eines Tenants teilen sich das Graph-Kontingent der SPFx-App („SharePoint Online Web Client
 * Extensibility“) – für Benutzer, Gruppen und Lizenzen 8.000 Resource Units je 10 Sekunden (Tenant-Größe L). Microsoft
 * zählt während einer Drosselung weiter mit; wer weiterfeuert, verlängert sie für alle. Deshalb: nach einer 429-Antwort
 * pausieren ALLE Graph-Teile des Cockpits bis zum „Retry-After“ – nicht nur der eine Strang, der die Antwort bekam.
 */

let notBefore = 0;

/** Höchste Wartezeit (wie der Wiederholungs-Handler des Graph-SDK) */
export const MAX_RETRY_AFTER_MS = 180000;

/** Header für Hintergrund-Abfragen: bei Drosselung werden sie zuerst abgewiesen, interaktive Anfragen anderer Lösungen kommen eher durch. */
export const LOW_PRIORITY = { 'x-ms-throttle-priority': 'Low' };

function sleep(ms: number): Promise<void> {
  return new Promise<void>(resolve => setTimeout(resolve, ms));
}

/** Vor jeder Graph-Anfrage: warten, solange die gemeinsame Pause läuft. */
export async function graphGate(): Promise<void> {
  for (;;) {
    const wait = notBefore - Date.now();
    if (wait <= 0) {
      return;
    }
    await sleep(Math.min(wait, MAX_RETRY_AFTER_MS));
  }
}

/** Nach einer Drosselung: alle Graph-Teile des Cockpits pausieren mindestens so lange. */
export function graphHold(ms: number): void {
  if (ms > 0) {
    notBefore = Math.max(notBefore, Date.now() + Math.min(ms, MAX_RETRY_AFTER_MS));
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

/** Statuscode eines Graph-Fehlers (GraphError bzw. Antwort) */
export function graphStatusOf(e: unknown): number {
  return Number((e as { statusCode?: number } | undefined || {}).statusCode || 0);
}

/** Nur für Tests/Vorschau */
export function resetGraphGate(): void {
  notBefore = 0;
}
