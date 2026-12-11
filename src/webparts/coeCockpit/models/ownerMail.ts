import { IMailDraft, INotifySettings, parseAddresses } from './notification';
import { fillText, resolveTemplate } from './mailTemplates';
import { escHtml, mailKit } from './mailHtml';
import { isMailAddress, isSafeLink } from '../utils/format';

/**
 * Sammel-Mail je Person: alle fehlerhaften Verbindungen bzw. gesperrten Flows einer Person in EINER Mail
 * (statt einer Mail je Ressource – bei Tausenden Verbindungen im Tenant sonst Spam).
 */
export type OwnerIssueKind = 'connerror' | 'flowsuspended';

export interface IOwnerIssueItem {
  /** Name der Verbindung bzw. des Flows */
  name: string;
  /** z. B. Connector bzw. Sperrgrund */
  detail: string;
  environment: string;
  /** Link zum Öffnen (Neu anmelden bzw. Flow-Details) */
  openUrl?: string;
}

export interface IOwnerGroup {
  /** E-Mail (klein) bzw. Name, wenn keine Adresse bekannt ist */
  key: string;
  name: string;
  email: string;
  items: IOwnerIssueItem[];
}

const DAY = 86400000;
const dateFmt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' });
/** Höchstens so viele Zeilen in der Mail-Tabelle (Rest als Hinweis „… und n weitere“). */
export const OWNER_MAIL_MAX_ROWS = 50;

/** Nach Person gruppieren (Schlüssel: E-Mail klein, sonst Name). */
export function groupByOwner<T>(rows: T[], owner: (r: T) => { name: string; email: string }, item: (r: T) => IOwnerIssueItem): IOwnerGroup[] {
  const map: { [k: string]: IOwnerGroup } = {};
  const order: string[] = [];
  rows.forEach(r => {
    const o = owner(r);
    const email = isMailAddress((o.email || '').trim()) ? o.email.trim() : '';
    const key = email ? email.toLowerCase() : `?${(o.name || 'Unbekannt').toLowerCase()}`;
    if (!map[key]) {
      map[key] = { key, name: o.name || email || 'Unbekannt', email, items: [] };
      order.push(key);
    }
    map[key].items.push(item(r));
  });
  return order.map(k => map[k]).sort((a, b) => b.items.length - a.items.length || a.name.localeCompare(b.name));
}

/** Kurzer, stabiler Hash (für Protokollschlüssel, die sonst zu lang würden). */
function hash(s: string): string {
  let h = 5381;
  for (let i = 0; i < s.length; i++) {
    h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  }
  return (h >>> 0).toString(36);
}

/** Protokollschlüssel je Person, höchstens 80 Zeichen (Spalte EnvironmentId der Protokoll-Liste). */
export function ownerLogKey(kind: OwnerIssueKind, ownerKey: string): string {
  const prefix = kind === 'connerror' ? 'connerr:' : 'flowsusp:';
  const full = prefix + ownerKey.toLowerCase();
  return full.length <= 80 ? full : `${full.slice(0, 68)}~${hash(full)}`;
}

export function buildOwnerIssueMail(kind: OwnerIssueKind, g: IOwnerGroup, s: INotifySettings, today: Date = new Date(), accent: string = '#0f6cbd'): IMailDraft {
  const start = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const replyBy = new Date(start.getTime() + Math.max(1, s.replyDays || 14) * DAY);
  const frist = dateFmt.format(replyBy);
  const t = resolveTemplate(kind, s.formal, false, s.templates);
  const vars = { Name: g.name, Anzahl: String(g.items.length), Frist: frist };
  const f = (x: string): string => fillText(x, vars);
  const signature = s.signature || (s.formal ? 'Ihr Power-Platform-Team' : 'Dein Power-Platform-Team');
  const conn = kind === 'connerror';
  const cols = conn ? ['Verbindung', 'Connector', 'Environment'] : ['Flow', 'Sperrgrund', 'Environment'];
  const shown = g.items.slice(0, OWNER_MAIL_MAX_ROWS);
  const more = g.items.length - shown.length;

  const k = mailKit(accent);
  const th = (x: string, w: string): string => `<td width="${w}" style="padding:8px 10px;border-bottom:2px solid ${k.BORDER};">${k.tx(escHtml(x), { size: 12, color: k.MUTED, bold: true })}</td>`;
  const td = (html: string): string => `<td valign="top" style="padding:8px 10px;border-bottom:1px solid ${k.BORDER};">${html}</td>`;
  const rows = shown.map(it => {
    const link = it.openUrl && isSafeLink(it.openUrl);
    return `<tr>${td(link ? k.link(it.openUrl as string, it.name, k.ink, true) : k.tx(escHtml(it.name), { bold: true }))}`
      + `${td(k.tx(escHtml(it.detail || '–'), { size: 13 }))}${td(k.tx(escHtml(it.environment || '–'), { size: 13 }))}</tr>`;
  }).join('');
  const table = `<tr>${th(cols[0], '40%')}${th(cols[1], '30%')}${th(cols[2], '30%')}</tr>${rows}`;
  const html = k.frame([
    k.header(conn ? 'POWER PLATFORM &middot; VERBINDUNGEN' : 'POWER PLATFORM &middot; FLOWS', f(t.headline)),
    k.space(24),
    k.block(k.tx(escHtml(f(t.greeting)))),
    k.space(12),
    k.block(k.tx(escHtml(f(t.intro)))),
    k.space(22),
    k.heading(conn ? `Fehlerhafte Verbindungen (${g.items.length})` : `Gesperrte Flows (${g.items.length})`),
    k.space(8),
    k.block(k.table(table, `border:1px solid ${k.BORDER};`)),
    more > 0 ? k.space(8) + k.block(k.tx(escHtml(`… und ${more} weitere`), { size: 13, color: k.MUTED })) : '',
    conn ? k.space(8) + k.block(k.tx(escHtml('Der Link führt zur Verbindungsliste des Environments – dort die Verbindung auswählen und neu anmelden.'), { size: 12, color: k.MUTED })) : '',
    k.space(24),
    k.block(k.tx(escHtml(f(t.question)))),
    k.space(12),
    t.options.length ? k.block(k.table(t.options.map((o, i) => k.option(String(i + 1), f(o))).join(''))) : '',
    t.note ? k.space(6) + k.note(f(t.note)) : '',
    k.space(24),
    k.block(`${k.tx(escHtml(f(t.closing)))}<br>${k.tx(escHtml(signature), { bold: true })}`),
    k.space(28)
  ]);

  const body = [f(t.greeting), '', f(t.intro), '', (conn ? 'FEHLERHAFTE VERBINDUNGEN' : 'GESPERRTE FLOWS')]
    .concat(shown.map(it => `• ${it.name} – ${it.detail || '–'} – ${it.environment || '–'}${it.openUrl ? ` – ${it.openUrl}` : ''}`))
    .concat(more > 0 ? [`… und ${more} weitere`] : [])
    .concat(['', f(t.question)])
    .concat(t.options.map((o, i) => `${i + 1} – ${f(o)}`))
    .concat(t.note ? ['', f(t.note)] : [])
    .concat(['', f(t.closing), signature])
    .join('\r\n');

  return {
    to: g.email ? [g.email] : [],
    cc: parseAddresses(s.cc),
    subject: f(t.subject),
    body,
    html,
    missing: g.email ? [] : [g.name],
    replyBy,
    makerUrl: ''
  };
}
