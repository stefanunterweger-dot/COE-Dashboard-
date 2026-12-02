import { IColumnConfig, IRecord } from '../models/ITableConfig';
import { translateValue } from './valueLabels';

export const FORMATTED = '@OData.Community.Display.V1.FormattedValue';

const dateFmt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' });
const dateTimeFmt = new Intl.DateTimeFormat('de-AT', {
  day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit'
});
const timeFmt = new Intl.DateTimeFormat('de-AT', { hour: '2-digit', minute: '2-digit' });
const numberFmt = new Intl.NumberFormat('de-AT');

const AVATAR_COLORS = [
  '#0f6cbd', '#8764b8', '#038387', '#ca5010', '#4f6bed',
  '#c239b3', '#498205', '#986f0b', '#e3008c', '#005b70'
];

/**
 * Anzeigewert eines Feldes (bevorzugt den formatierten Wert von Dataverse).
 * Englische CoE-Werte werden für die Anzeige übersetzt (z. B. „Suspended“ → „Gesperrt“).
 */
export function displayValue(record: IRecord, field: string): string {
  const raw = record[field];
  if (typeof raw === 'boolean') {
    return raw ? 'Ja' : 'Nein';
  }
  const formatted = record[field + FORMATTED];
  if (formatted !== undefined && formatted !== null && formatted !== '') {
    return translateValue(field, String(formatted));
  }
  if (raw === undefined || raw === null) {
    return '';
  }
  return translateValue(field, String(raw));
}

/** Originalwert eines Feldes ohne Übersetzung (für Logik und Abfragen). */
export function rawValue(record: IRecord, field: string): string {
  const raw = record[field];
  return raw === undefined || raw === null ? '' : String(raw);
}

export function toDate(value: unknown): Date | undefined {
  if (value === undefined || value === null || value === '') {
    return undefined;
  }
  const d = new Date(String(value));
  return isNaN(d.getTime()) ? undefined : d;
}

export function formatDate(d: Date, withTime?: boolean): string {
  return withTime ? dateTimeFmt.format(d) : dateFmt.format(d);
}

export function formatTime(d: Date): string {
  return timeFmt.format(d);
}

export function formatNumber(n: number): string {
  return numberFmt.format(n);
}

/** Anzahl; mit atLeast = true als „mindestens“ (z. B. „50.000+“). */
export function formatCount(n: number | undefined, atLeast?: boolean): string {
  if (n === undefined) {
    return '–';
  }
  return formatNumber(n) + (atLeast ? '+' : '');
}

/** Nur sichere Links (https) zulassen – verhindert z. B. javascript:-Links aus Link-Vorlagen. */
export function isSafeLink(url: string | undefined): boolean {
  return !!url && /^https:\/\//i.test(url.trim());
}

export function relativeTime(d: Date): string {
  const diffMs = Date.now() - d.getTime();
  const day = 24 * 60 * 60 * 1000;
  const days = Math.floor(diffMs / day);
  if (days < 0) {
    return 'in der Zukunft';
  }
  if (days === 0) {
    return 'heute';
  }
  if (days === 1) {
    return 'gestern';
  }
  if (days < 30) {
    return `vor ${days} Tagen`;
  }
  const months = Math.floor(days / 30);
  if (months < 12) {
    return months === 1 ? 'vor 1 Monat' : `vor ${months} Monaten`;
  }
  const years = Math.floor(days / 365);
  return years <= 1 ? 'vor 1 Jahr' : `vor ${years} Jahren`;
}

/** Ganze Kalendertage zwischen d und now (positiv = Vergangenheit, negativ = Zukunft), nach lokaler Zeit. */
export function calendarDaysAgo(d: Date, now?: Date | number): number {
  const ref = now === undefined ? new Date() : new Date(typeof now === 'number' ? now : now.getTime());
  const a = Date.UTC(ref.getFullYear(), ref.getMonth(), ref.getDate());
  const b = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate());
  return Math.round((a - b) / 86400000);
}

/**
 * Kurze relative Angabe neben einem Datum in Tabellen: „heute“, „gestern“, „5 T.“, „3 Mon.“, „1 J.“;
 * Zukunft: „morgen“, „in 4 T.“, „in 2 Mon.“, „in 1 J.“.
 */
export function relativeShort(d: Date, now?: Date | number): string {
  const days = calendarDaysAgo(d, now);
  if (days === 0) {
    return 'heute';
  }
  if (days === 1) {
    return 'gestern';
  }
  if (days === -1) {
    return 'morgen';
  }
  const n = Math.abs(days);
  const text = n < 30 ? `${n} T.` : n < 365 ? `${Math.floor(n / 30)} Mon.` : `${Math.floor(n / 365)} J.`;
  return days < 0 ? `in ${text}` : text;
}

export function initials(name: string): string {
  const clean = name.replace(/[(<].*$/, '').trim();
  if (!clean) {
    return '?';
  }
  const parts = clean.split(/[\s.,_-]+/).filter(p => p.length > 0);
  if (parts.length === 1) {
    return parts[0].substring(0, 2).toUpperCase();
  }
  return (parts[0].charAt(0) + parts[parts.length - 1].charAt(0)).toUpperCase();
}

export function hashColor(text: string): string {
  let h = 0;
  for (let i = 0; i < text.length; i++) {
    h = (h * 31 + text.charCodeAt(i)) | 0;
  }
  return AVATAR_COLORS[Math.abs(h) % AVATAR_COLORS.length];
}

/** Hex-Farbe mit Transparenz als rgba(). */
export function withAlpha(color: string, alpha: number): string {
  let hex = color.trim();
  if (hex.charAt(0) !== '#') {
    return color;
  }
  hex = hex.substring(1);
  if (hex.length === 3) {
    hex = hex.charAt(0) + hex.charAt(0) + hex.charAt(1) + hex.charAt(1) + hex.charAt(2) + hex.charAt(2);
  }
  if (hex.length !== 6) {
    return color;
  }
  const r = parseInt(hex.substring(0, 2), 16);
  const g = parseInt(hex.substring(2, 4), 16);
  const b = parseInt(hex.substring(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

/** Vergleichswert für die Sortierung. */
export function sortValue(record: IRecord, column: IColumnConfig): string | number {
  if (column.type === 'date' || column.type === 'datetime') {
    const d = toDate(record[column.field]);
    return d ? d.getTime() : -Infinity;
  }
  if (column.type === 'number') {
    const n = Number(record[column.field]);
    return isNaN(n) ? -Infinity : n;
  }
  return displayValue(record, column.field).toLowerCase();
}

/**
 * geo-Parameter des Power Platform Admin Centers aus Region oder Dataverse-Adresse ableiten
 * (bekannt: Europa = „Emea“; Dataverse-Adressen auf crm4.dynamics.com liegen in Europa). Sonst leer.
 */
function ppacGeo(hints: unknown[]): string {
  for (const h of hints) {
    const t = String(h === undefined || h === null ? '' : h).trim();
    if (/^(europe|europa|emea)$/i.test(t) || /(^|[./])crm4\.dynamics\.com/i.test(t)) {
      return 'Emea';
    }
  }
  return '';
}

/** Hinweise auf die Region eines CoE-Environment-Datensatzes (Region, Dataverse-Adresse). */
function regionHints(record?: IRecord): unknown[] {
  if (!record) {
    return [];
  }
  return [
    displayValue(record, 'admin_environmentregion'), rawValue(record, 'admin_environmentregion'),
    displayValue(record, 'admin_region'), rawValue(record, 'admin_region'),
    rawValue(record, 'admin_environmentcdsinstanceurl')
  ];
}

/**
 * Link zur Detailseite eines Environments im Power Platform Admin Center (aktuelles Adressformat
 * …/manage/environments/environment/{ID}/hub; das alte …/environments/{ID}/hub zeigt nur noch eine leere Seite).
 * regionHint: Region (z. B. „Europe“) oder Dataverse-Adresse des Environments – daraus kommt ?geo=…
 */
export function ppacEnvironmentUrl(environmentId: string, ...regionHint: unknown[]): string {
  const geo = ppacGeo(regionHint);
  return `https://admin.powerplatform.microsoft.com/manage/environments/environment/${encodeURIComponent(environmentId)}/hub${geo ? `?geo=${geo}` : ''}`;
}

/**
 * Admin-Center-Links (auch alte aus gespeicherten Tabellen-Einstellungen) auf das aktuelle Format bringen
 * und – wenn die Region bekannt ist und der Link noch keinen hat – den geo-Parameter ergänzen.
 */
export function fixLegacyPpacLink(url: string, record?: IRecord): string {
  const m = /^https:\/\/admin\.powerplatform\.microsoft\.com\/(?:manage\/)?environments\/(?:environment\/)?([^/?#]+)\/hub\/?(\?[^#]*)?(#.*)?$/i.exec(url);
  if (!m || /^(hub|environment)$/i.test(m[1])) {
    return url;
  }
  const query = m[2] || '';
  if (/[?&]geo=/i.test(query)) {
    return `https://admin.powerplatform.microsoft.com/manage/environments/environment/${m[1]}/hub${query}${m[3] || ''}`;
  }
  const base = ppacEnvironmentUrl(decodeURIComponent(m[1]), ...regionHints(record));
  const rest = query.replace(/^\?/, '');
  return rest ? `${base}${base.indexOf('?') < 0 ? '?' : '&'}${rest}${m[3] || ''}` : `${base}${m[3] || ''}`;
}

/** Ersetzt {feld}-Platzhalter. Gibt undefined zurück, wenn ein Wert fehlt. */
export function fillTemplate(template: string, record: IRecord): string | undefined {
  let missing = false;
  const result = template.replace(/\{([A-Za-z0-9_]+)\}/g, (_m: string, field: string) => {
    const v = record[field];
    if (v === undefined || v === null || v === '') {
      missing = true;
      return '';
    }
    return encodeURIComponent(String(v));
  });
  return missing ? undefined : fixLegacyPpacLink(result, record);
}

export function templateFields(template: string): string[] {
  const out: string[] = [];
  const re = /\{([A-Za-z0-9_]+)\}/g;
  let m: RegExpExecArray | null = re.exec(template);
  while (m) {
    out.push(m[1]);
    m = re.exec(template);
  }
  return out;
}

export function combineFilters(a?: string, b?: string): string | undefined {
  const parts = [a, b].filter(p => !!p && p.trim().length > 0) as string[];
  if (parts.length === 0) {
    return undefined;
  }
  if (parts.length === 1) {
    return parts[0];
  }
  return parts.map(p => `(${p})`).join(' and ');
}

/** CSV mit Semikolon (Excel, deutschsprachig) und BOM. */
export function toCsv(records: IRecord[], columns: IColumnConfig[]): string {
  const esc = (raw: string): string => {
    // Werte, die Excel als Formel ausführen würde (=, +, -, @), mit ' entschärfen
    const s = /^[=+\-@\t\r]/.test(raw) && isNaN(Number(raw.replace(',', '.'))) ? `'${raw}` : raw;
    return /[";\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const lines: string[] = [columns.map(c => esc(c.label)).join(';')];
  records.forEach(r => {
    lines.push(columns.map(c => {
      if (c.type === 'date' || c.type === 'datetime') {
        const d = toDate(r[c.field]);
        return d ? formatDate(d, c.type === 'datetime') : '';
      }
      return esc(displayValue(r, c.field));
    }).join(';'));
  });
  return '﻿' + lines.join('\r\n');
}

export function downloadText(fileName: string, content: string, mime: string): void {
  const blob = new Blob([content], { type: mime });
  const nav = window.navigator as unknown as { msSaveOrOpenBlob?: (b: Blob, n: string) => void };
  if (nav.msSaveOrOpenBlob) {
    nav.msSaveOrOpenBlob(blob, fileName);
    return;
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function isValidEnvironmentUrl(url: string | undefined): boolean {
  if (!url) {
    return false;
  }
  return /^https:\/\/[a-z0-9-]+(\.[a-z0-9-]+)*\.(dynamics\.com|microsoftdynamics\.de|microsoftdynamics\.us|appsplatform\.us|dynamics\.cn)\/?$/i.test(url.trim());
}

export function hostOf(url: string): string {
  return url.replace(/^https?:\/\//i, '').replace(/\/.*$/, '');
}

/**
 * Einfache Prüfung einer E-Mail-Adresse. Erlaubt nur Zeichen, die in einem mailto-Link nicht maskiert
 * werden müssen (Gäste-UPNs mit „#EXT#“ sind keine Postfächer und fallen damit heraus).
 */
/**
 * Trennzeichen für Listen-Spalten mit Personennamen (Maker, System-Administratoren). Nicht „, “ –
 * Namen wie „Müller, Thomas“ würden sonst als zwei Personen gelesen.
 */
export const LIST_SEP = '; ';

/** Einzelwerte einer Listen-Spalte: mit „; “ getrennt (Namen), sonst mit „, “ (z. B. E-Mail-Adressen, ältere Werte). */
export function splitList(text: string): string[] {
  if (!text) {
    return [];
  }
  return (text.indexOf(';') >= 0 ? text.split(';') : text.split(', ')).map(s => s.trim()).filter(s => !!s);
}

/**
 * Suchbegriff für contains()/startswith() in Dataverse: Hochkomma verdoppeln und die Platzhalter [ % _ in eckige
 * Klammern setzen (Dataverse wertet sie sonst wie SQL-LIKE aus, z. B. „[DEV] App“ fände die App nicht).
 */
export function odataLikeLiteral(s: string): string {
  return s.replace(/'/g, "''").replace(/[[%_]/g, c => `[${c}]`);
}

export function isMailAddress(x: string): boolean {
  // auch Apostroph (z. B. o'connor@contoso.com) – in Exchange zulässig
  return /^[A-Za-z0-9._+'-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$/.test(x);
}
