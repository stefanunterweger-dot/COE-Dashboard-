import { DEV_ENV_DEADLINES } from './devEnvironments';
import { PREMIUM_DEADLINE } from './premiumLicensing';

/**
 * Fristen (Lagebild der Übersicht, Handlungsbedarf, Kachel-Fuß, Hinweis in der Navigation).
 * Eine einzige Regel für die Dringlichkeit, damit „13 Tage“ überall gleich (kritisch) aussieht.
 */
export type DeadlineSeverity = 'crit' | 'warn' | 'info';

/** ≤ 14 Tage kritisch, ≤ 90 Tage Warnung, sonst Hinweis (abgelaufene Fristen bleiben kritisch). */
export function deadlineSeverity(days: number): DeadlineSeverity {
  return days <= 14 ? 'crit' : days <= 90 ? 'warn' : 'info';
}

const DAY = 86400000;
/** Fenster vor einer Frist, wenn Microsoft keinen Ankündigungstag nennt (bzw. er nicht geprüft ist). */
export const DEADLINE_WINDOW_DAYS = 90;

function startOfDay(d: Date): Date {
  const x = new Date(d.getTime());
  x.setHours(0, 0, 0, 0);
  return x;
}

/** Ganze Tage bis zum Stichtag (heute = 0, vorbei = negativ). */
export function daysUntil(date: Date, today: Date = new Date()): number {
  return Math.round((startOfDay(date).getTime() - startOfDay(today).getTime()) / DAY);
}

const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
/** 15.12.2026 */
export function formatDay(d: Date): string {
  return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`;
}
/** 16.09. */
export function formatDayShort(d: Date): string {
  return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.`;
}

export interface IDeadline {
  key: 'devBlock' | 'devDelete' | 'premium';
  title: string;
  date: Date;
  /** Beginn des Fensters (Ankündigung oder Stichtag − 90 Tage) */
  windowStart: Date;
  /** Tage bis zum Stichtag (nie negativ) */
  days: number;
  severity: DeadlineSeverity;
  /** verstrichener Anteil des Fensters, 0 … 1 */
  progress: number;
  /** Beschriftung am Ende der Leiste, z. B. „Sperre 15.12.2026“ */
  endLabel: string;
}

function build(key: IDeadline['key'], title: string, date: Date, endLabel: string, announced: Date | undefined, today: Date): IDeadline {
  const end = startOfDay(date);
  const start = announced && announced.getTime() < end.getTime() ? startOfDay(announced) : new Date(end.getTime() - DEADLINE_WINDOW_DAYS * DAY);
  const raw = daysUntil(end, today);
  const span = Math.max(1, end.getTime() - start.getTime());
  const progress = Math.max(0, Math.min(1, (startOfDay(today).getTime() - start.getTime()) / span));
  return { key, title, date: end, windowStart: start, days: Math.max(0, raw), severity: deadlineSeverity(raw), progress, endLabel };
}

/**
 * Frist der nicht verwalteten Developer-Environments: bis zur Sperre die Sperre, danach die Löschung.
 * Der Ankündigungstag wird verwendet, sobald er in DEV_ENV_DEADLINES.announced eingetragen (und geprüft) ist.
 */
export function devEnvDeadline(today: Date = new Date()): IDeadline {
  const d = DEV_ENV_DEADLINES as { block: Date; delete: Date; announced?: Date };
  if (daysUntil(d.block, today) >= 0 || !d.delete) {
    return build('devBlock', 'Sperre Dev-Environments', d.block, `Sperre ${formatDay(d.block)}`, d.announced, today);
  }
  return build('devDelete', 'Löschung Dev-Environments', d.delete, `Löschung ${formatDay(d.delete)}`, d.block, today);
}

/** Premium-Lizenzpflicht in Managed Environments (Microsoft: „ab Februar 2027“). */
export function premiumDeadline(today: Date = new Date()): IDeadline {
  return build('premium', 'Premium-Lizenzpflicht', PREMIUM_DEADLINE, `ab ${formatDay(PREMIUM_DEADLINE)}`, undefined, today);
}
