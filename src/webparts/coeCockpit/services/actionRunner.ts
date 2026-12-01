import { AadTokenProviderFactory } from '@microsoft/sp-http';
import { ActionStatus, ENV_DELETE_AFTER_DAYS, envDisabledSince, IActionRequest } from '../models/actions';
import { ActionService } from './ActionService';
import { DirectActionError, DirectActionService, FLOW_RESOURCE, POWERAPPS_RESOURCE, runsDirect } from './DirectActionService';
import { PPAPI_RESOURCE } from './PowerPlatformApiService';
import { refreshTokens } from './RoleCheckService';

/**
 * Ausführung einer Cockpit-Aktion – gemeinsam für den Einzel-Dialog und die Sammel-Aktionen, damit überall dieselben
 * Prüfungen gelten und jede Aktion einzeln im Aktionsprotokoll steht:
 *  1. Eintrag „In Arbeit“ anlegen (scheitert das, wird nichts ausgeführt)
 *  2. bei „Environment löschen“ die 30-Tage-Frist mit der Serverzeit des Eintrags am Protokoll prüfen
 *  3. direkt ausführen (Rechte der angemeldeten Person) und das Ergebnis zurückschreiben
 * Aktionen, die Rechte im Environment brauchen (Solution löschen), gehen als Auftrag „Angefordert“ an den Flow.
 */
export interface IRunDeps {
  actions: ActionService;
  direct: DirectActionService | undefined;
  requestedBy: string;
  tokenFactory?: AadTokenProviderFactory;
}

export interface IRunOutcome {
  /** ID des Protokolleintrags (0 = keiner angelegt) */
  id: number;
  status: ActionStatus;
  result: string;
  /** Ergebnis konnte nicht ins Protokoll geschrieben werden */
  logProblem: string;
  /** Auftrag an den Flow (Status „Angefordert“) */
  queued: boolean;
}

/**
 * Frische Tokens holen: ein zwischengespeicherter Token kann noch ohne die gerade aktivierte Rolle (PIM) bzw. ohne gerade
 * freigegebene Berechtigungen sein – Microsoft lehnt die Aktion dann ab („Zugriff verweigert“). Bei Sammel-Aktionen einmal vorab.
 */
export function refreshActionTokens(factory?: AadTokenProviderFactory): Promise<void> {
  return factory
    ? refreshTokens(factory, [POWERAPPS_RESOURCE, FLOW_RESOURCE, PPAPI_RESOURCE, 'https://graph.microsoft.com']).then(() => undefined, () => undefined)
    : Promise.resolve();
}

/** Löschen nur, wenn das Environment laut Aktionsprotokoll seit mindestens 30 Tagen (bestätigt) deaktiviert ist. */
export async function ensureDisabledLongEnough(actions: ActionService, envId: string, now: number): Promise<Date> {
  const items = await actions.listFor(envId, ['envdisable', 'envenable']).catch(() => undefined);
  if (!items) {
    throw new DirectActionError('rejected', 'Das Aktionsprotokoll ist nicht lesbar – ohne Nachweis, seit wann das Environment deaktiviert ist, wird nicht gelöscht.');
  }
  const since = envDisabledSince(items, envId);
  const fmt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' });
  if (!since) {
    throw new DirectActionError('rejected', 'Laut Aktionsprotokoll ist das Environment nicht (mehr) nachweisbar über das Cockpit deaktiviert – Löschen abgelehnt.');
  }
  const allowed = since.getTime() + ENV_DELETE_AFTER_DAYS * 24 * 3600000;
  if (now < allowed) {
    throw new DirectActionError('rejected', `Deaktiviert erst am ${fmt.format(since)} – löschen frühestens ab ${fmt.format(new Date(allowed))}.`);
  }
  return since;
}

/**
 * Eine Aktion mit Protokoll ausführen. onLogged meldet die ID, sobald der Eintrag „In Arbeit“ steht (für die Anzeige).
 * Wirft nur, wenn der Protokolleintrag nicht angelegt werden konnte – dann wurde nichts ausgeführt.
 */
export async function runLoggedAction(req: IActionRequest, deps: IRunDeps, opts: { skipTokenRefresh?: boolean; onLogged?: (id: number) => void } = {}): Promise<IRunOutcome> {
  if (!runsDirect(req.action)) {
    const id = await deps.actions.add(req, deps.requestedBy);
    if (opts.onLogged) {
      opts.onLogged(id);
    }
    return { id, status: 'Angefordert', result: 'Auftrag an den Flow „CoE Cockpit | Aktion ausführen“ übergeben.', logProblem: '', queued: true };
  }
  const id = await deps.actions.add(req, deps.requestedBy, 'In Arbeit', 'Wird direkt im CoE Cockpit ausgeführt (Rechte der angemeldeten Person) …');
  if (opts.onLogged) {
    opts.onLogged(id);
  }
  if (!opts.skipTokenRefresh) {
    await refreshActionTokens(deps.tokenFactory);
  }
  let status: ActionStatus;
  let result: string;
  try {
    if (!deps.direct) {
      throw new DirectActionError('failed', 'Direkte Aktionen sind in diesem Webpart nicht verfügbar (keine Anmeldung an den Microsoft-Schnittstellen möglich).');
    }
    let toRun: IActionRequest = req;
    // Developer-Environments: ohne 30-Tage-Nachweis (lassen sich nicht deaktivieren) – der Dienst prüft den Typ live bei Microsoft
    if (req.action === 'envdelete' && !req.devDelete) {
      // „jetzt“ = Serverzeit des eben angelegten Protokolleintrags, nicht die PC-Uhr
      const logged = await deps.actions.get(id).catch(() => undefined);
      const serverNow = logged ? Date.parse(logged.created) : NaN;
      if (isNaN(serverNow)) {
        throw new DirectActionError('rejected', 'Die Serverzeit des Protokolleintrags ist nicht lesbar – ohne sie wird die 30-Tage-Frist nicht bestätigt, nicht gelöscht.');
      }
      const since = await ensureDisabledLongEnough(deps.actions, req.resourceId, serverNow);
      toRun = { ...req, disabledSince: since.getTime() };
    }
    const r = await deps.direct.run(toRun);
    status = 'Erledigt';
    result = `${r.text}${r.note}`;
  } catch (e) {
    status = e instanceof DirectActionError && e.kind === 'rejected' ? 'Abgelehnt' : 'Fehler';
    result = e instanceof Error ? e.message : String(e);
  }
  let logProblem = '';
  try {
    await deps.actions.complete(id, status, result.slice(0, 4000));
  } catch (e) {
    logProblem = e instanceof Error ? e.message : String(e);
  }
  return { id, status, result, logProblem, queued: false };
}

/** Kleine Arbeitswarteschlange: höchstens size gleichzeitig, stop() bricht vor dem nächsten Eintrag ab. */
export async function runPool<T>(items: T[], size: number, fn: (item: T, index: number) => Promise<void>, stopped: () => boolean): Promise<void> {
  let next = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length && !stopped()) {
      const i = next++;
      await fn(items[i], i);
    }
  };
  const workers: Promise<void>[] = [];
  for (let w = 0; w < Math.min(size, items.length); w++) {
    workers.push(worker());
  }
  await Promise.all(workers);
}
