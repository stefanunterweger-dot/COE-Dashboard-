import { AadHttpClient, AadHttpClientFactory, HttpClientResponse } from '@microsoft/sp-http';

const GRAPH = 'https://graph.microsoft.com';

/**
 * Versand über Microsoft Graph im Namen des angemeldeten Benutzers (POST /me/sendMail) – bewusst über AadHttpClient statt
 * MSGraphClientV3: das Graph-SDK wiederholt POSTs bei 429/503/504 selbst (bis zu 3-mal), zusammen mit der eigenen
 * Wiederholung wären das bis zu 16 Versuche je Mail und bei 503/504 möglicherweise Doppelversand. So gibt es höchstens
 * 3 Wiederholungen – nur bei echter Drosselung (429 bzw. 503 mit „Retry-After“), nach der angegebenen Wartezeit;
 * bei 504 und 503 ohne „Retry-After“ keinen Neuversuch (Exchange hat die Mail dann oft schon angenommen).
 * Benötigt die delegierte Berechtigung „Microsoft Graph – Mail.Send“ (SharePoint Admin Center → API-Zugriff).
 * Die Mails liegen danach in „Gesendete Elemente“ des Benutzers; Antworten gehen an ihn.
 */

/** Abstand zwischen zwei Mails – Exchange Online erlaubt etwa 30 Nachrichten pro Minute und Postfach (2,5 s = 24 pro Minute, mit Puffer). */
export const MAIL_TIMING = { intervalMs: 2500, maxRetries: 3 };

export type MailErrorKind = 'notApproved' | 'throttled' | 'failed';

export class MailError extends Error {
  constructor(message: string, public kind: MailErrorKind, public status: number, public retryAfterMs?: number) {
    super(message);
    Object.setPrototypeOf(this, MailError.prototype);
  }
}

export interface IOutgoingMail {
  to: string[];
  cc: string[];
  subject: string;
  html: string;
}

export const NOT_APPROVED_HINT = 'Die Berechtigung „Microsoft Graph – Mail.Send“ ist noch nicht genehmigt. Ein SharePoint-Admin gibt sie im ' +
  'SharePoint Admin Center unter Erweitert → API-Zugriff frei. Bis dahin „Nacheinander in Outlook“ verwenden.';

const wait = (ms: number): Promise<void> => new Promise(resolve => window.setTimeout(resolve, ms));

export class MailService {
  private _client: Promise<AadHttpClient> | undefined;

  constructor(private _factory: AadHttpClientFactory) {}

  /** Eine Mail senden; bei Drosselung (429/503) wird nach „Retry-After“ erneut versucht. */
  public async send(mail: IOutgoingMail): Promise<void> {
    for (let attempt = 0; ; attempt++) {
      try {
        await this._sendOnce(mail);
        return;
      } catch (e) {
        if (e instanceof MailError && e.kind === 'throttled' && attempt < MAIL_TIMING.maxRetries) {
          await wait(e.retryAfterMs || 10000);
          continue;
        }
        throw e;
      }
    }
  }

  private _getClient(): Promise<AadHttpClient> {
    if (!this._client) {
      const p = this._factory.getClient(GRAPH);
      this._client = p;
      p.catch(() => { this._client = undefined; });
    }
    return this._client;
  }

  private async _sendOnce(mail: IOutgoingMail): Promise<void> {
    let client: AadHttpClient;
    try {
      client = await this._getClient();
    } catch (e) {
      throw this._toError(0, e instanceof Error ? e.message : String(e));
    }
    const payload = {
      message: {
        subject: mail.subject,
        body: { contentType: 'HTML', content: `<html><head><meta charset="utf-8"></head><body>${mail.html}</body></html>` },
        toRecipients: mail.to.map(address => ({ emailAddress: { address } })),
        ccRecipients: mail.cc.map(address => ({ emailAddress: { address } })),
        // Antworten an das CC-Postfach (Team), nicht nur an die Person, die gerade sendet
        replyTo: mail.cc.map(address => ({ emailAddress: { address } }))
      },
      saveToSentItems: true
    };
    let res: HttpClientResponse;
    try {
      res = await client.post(`${GRAPH}/v1.0/me/sendMail`, AadHttpClient.configurations.v1, {
        headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
        body: JSON.stringify(payload)
      });
    } catch (e) {
      // Token bzw. Netzwerk (z. B. AADSTS65001 – Berechtigung nicht genehmigt)
      throw this._toError(0, e instanceof Error ? e.message : String(e));
    }
    if (!res.ok) {
      let text = `HTTP ${res.status}`;
      try {
        const body = await res.text();
        const j = body ? JSON.parse(body) as { error?: { code?: string; message?: string } } : {};
        text = [j.error && j.error.code, j.error && j.error.message].filter(x => !!x).join(' ') || body || text;
      } catch {
        // Text bleibt „HTTP …“
      }
      const retry = Number((res.headers && res.headers.get && res.headers.get('Retry-After')) || 0);
      throw this._toError(res.status, text, retry > 0 ? retry * 1000 : undefined);
    }
  }

  private _toError(status: number, message: string, retryAfterMs?: number): MailError {
    if (/AADSTS65001|consent|AADSTS500011|AADSTS50105|ErrorAccessDenied|Access is denied|Authorization_RequestDenied/i.test(message) || status === 401 || status === 403) {
      return new MailError(message, 'notApproved', status);
    }
    // Nur echte Drosselung erneut versuchen. Bei 503 ohne „Retry-After“ und 504 hat Exchange die Mail oft schon angenommen –
    // ein automatischer Neuversuch würde sie doppelt zustellen.
    if (status === 429 || (status === 503 && !!retryAfterMs)) {
      return new MailError(message, 'throttled', status, retryAfterMs);
    }
    if (status === 503 || status === 504) {
      return new MailError(`${message} – Zeitüberschreitung bei Exchange: Die Mail wurde möglicherweise trotzdem gesendet. Bitte zuerst unter „Gesendete Elemente“ nachsehen, bevor sie erneut gesendet wird.`, 'failed', status);
    }
    return new MailError(message, 'failed', status);
  }
}
