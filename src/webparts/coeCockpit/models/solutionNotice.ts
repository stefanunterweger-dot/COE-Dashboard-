import { IPurgeKeep } from './solutionPurge';

/**
 * E-Mail an die Person, die „Solution gesamt löschen (inkl. Inhalt)“ gestartet hat: welche Solutions nicht gelöscht wurden (gesperrt,
 * abgelehnt, Fehler, übersprungen, nicht gestartet) und bei welchen gelöschten Komponenten erhalten blieben (noch verwendet bzw. in anderen
 * Solutions). Das Webpart legt dafür einen Auftrag „mailnotice“ an; der Flow „CoE Cockpit | Aktion ausführen“ (ab 1.4.0.0) schickt den Text
 * an die Person, die den Eintrag angelegt hat (nie an eine andere Adresse).
 */
export interface INoticeRow {
  name: string;
  env: string;
  /** Nicht gelöscht: Grund (Status und Text); leer = gelöscht bzw. nichts zu melden */
  notDeleted?: string;
  /** Gelöscht, aber diese Komponenten blieben erhalten */
  keeps?: IPurgeKeep[];
}

export interface INotice {
  /** Betreff ohne Präfix (der Flow setzt „CoE Cockpit: “ davor) – steht im Aktionsprotokoll als Ressourcenname */
  subject: string;
  /** reiner Text mit Zeilenumbrüchen (der Flow maskiert ihn und setzt <br>) */
  body: string;
}

/** Höchstlänge des Texts (mehrzeiliges Textfeld der Liste; großzügig unter der Grenze von SharePoint) */
export const NOTICE_MAX = 20000;
/** je Solution höchstens so viele Zeichen Grund bzw. so viele erhaltene Komponenten */
const REASON_MAX = 1500;
const KEEPS_MAX = 25;

const clip = (text: string, max: number): string => (text.length <= max ? text : `${text.slice(0, max - 1)}…`);
const two = (n: number): string => (n < 10 ? `0${n}` : String(n));

function head(r: INoticeRow): string {
  return `• „${r.name}“ (Environment „${r.env}“)`;
}

function keepText(keeps: IPurgeKeep[]): string {
  const shown = keeps.slice(0, KEEPS_MAX).map(k => `${k.typeName} „${k.name}“ (${k.reason})`);
  return shown.join('; ') + (keeps.length > KEEPS_MAX ? `; und ${keeps.length - KEEPS_MAX} weitere` : '');
}

/**
 * Text der E-Mail – undefined, wenn alles gelöscht wurde und nichts erhalten blieb.
 * total: Anzahl der Solutions, für die gelöscht wurde (Auswahl); started: Zeitpunkt des Starts; reason: Begründung.
 */
export function purgeNotice(rows: INoticeRow[], total: number, started: Date, reason: string): INotice | undefined {
  const failed = rows.filter(r => !!r.notDeleted);
  const kept = rows.filter(r => !r.notDeleted && (r.keeps || []).length > 0);
  if (!failed.length && !kept.length) {
    return undefined;
  }
  const one = (n: number): string => (n === 1 ? 'Solution' : 'Solutions');
  const name = (r: INoticeRow): string => clip(r.name, 100);
  const subject = failed.length && kept.length
    ? `${failed.length} ${one(failed.length)} nicht gelöscht, bei ${kept.length} blieben Komponenten erhalten`
    : failed.length === 1 ? `Solution „${name(failed[0])}“ nicht gelöscht`
      : failed.length ? `${failed.length} Solutions nicht gelöscht`
        : kept.length === 1 ? `Solution „${name(kept[0])}“ gelöscht – Komponenten blieben erhalten`
          : `${kept.length} Solutions gelöscht – Komponenten blieben erhalten`;
  const when = `${two(started.getDate())}.${two(started.getMonth() + 1)}.${started.getFullYear()} um ${two(started.getHours())}:${two(started.getMinutes())}`;
  const parts: string[] = [
    `du hast am ${when} im CoE Cockpit „Solution gesamt löschen (inkl. Inhalt)“ für ${total} ${one(total)} gestartet. Begründung: ${clip(reason.trim(), 500)}`
  ];
  if (failed.length) {
    parts.push(`NICHT GELÖSCHT (${failed.length}) – die Solution samt Inhalt ist unverändert im Environment:\n`
      + failed.map(r => `${head(r)}: ${clip(r.notDeleted || '', REASON_MAX)}`).join('\n'));
  }
  if (kept.length) {
    parts.push(`GELÖSCHT, ABER KOMPONENTEN BLIEBEN ERHALTEN (${kept.length}) – sie werden noch verwendet bzw. gehören auch zu anderen Solutions:\n`
      + kept.map(r => `${head(r)}: ${keepText(r.keeps || [])}`).join('\n'));
  }
  parts.push('Alle Einträge stehen im Aktionsprotokoll des CoE Cockpits (Liste „CoE Cockpit Aktionen“).');
  let body = parts.join('\n\n');
  if (body.length > NOTICE_MAX) {
    const tail = '\n… (gekürzt – vollständig im Aktionsprotokoll bzw. in „Ergebnisse als CSV“ im Dialog)';
    body = body.slice(0, NOTICE_MAX - tail.length) + tail;
  }
  return { subject: clip(subject, 240), body };
}
