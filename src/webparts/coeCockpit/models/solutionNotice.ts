import { IPurgeKeep } from './solutionPurge';

/**
 * E-Mail an die Person, die „Solution gesamt löschen (inkl. Inhalt)“ gestartet hat: welche Solutions nicht gelöscht wurden (gesperrt,
 * abgelehnt, Fehler, übersprungen, nicht gestartet) und bei welchen gelöschten Komponenten erhalten blieben (auch in anderen Solutions,
 * System- bzw. verwaltete Komponenten, Teile bleibender Tabellen). Das Webpart legt dafür einen Auftrag „mailnotice“ an; der Flow „CoE Cockpit | Aktion ausführen“ (ab 1.4.0.0) schickt den Text
 * an die Person, die den Eintrag angelegt hat (nie an eine andere Adresse).
 */
export interface INoticeRow {
  name: string;
  env: string;
  /** Nicht (vollständig) gelöscht: Grund (Status und Text); leer = gelöscht bzw. nichts zu melden */
  notDeleted?: string;
  /** zu notDeleted: Löschen bzw. Deinstallation hatte schon begonnen – ein Teil kann bereits gelöscht sein */
  begun?: boolean;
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
/** Platz für alle Zeilen zusammen (Kopf je Solution plus Grund) – je Solution ein gleicher Anteil, damit keine Solution bzw. kein Abschnitt wegfällt */
const ROWS_MAX = 17000;
const REASON_MAX = 1500;
const ROW_MIN = 200;
const KEEPS_MAX = 25;

const clip = (text: string, max: number): string => (text.length <= max ? text : `${text.slice(0, max - 1)}…`);
const two = (n: number): string => (n < 10 ? `0${n}` : String(n));

function head(r: INoticeRow): string {
  return `• „${clip(r.name, 150)}“ (Environment „${clip(r.env, 150)}“)`;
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
  const untouched = rows.filter(r => !!r.notDeleted && !r.begun);
  const begun = rows.filter(r => !!r.notDeleted && !!r.begun);
  const kept = rows.filter(r => !r.notDeleted && (r.keeps || []).length > 0);
  const count = untouched.length + begun.length + kept.length;
  if (!count) {
    return undefined;
  }
  const one = (n: number): string => (n === 1 ? 'Solution' : 'Solutions');
  const name = (r: INoticeRow): string => clip(r.name, 100);
  let subject: string;
  if (count === 1) {
    subject = untouched.length ? `Solution „${name(untouched[0])}“ nicht gelöscht`
      : begun.length ? `Solution „${name(begun[0])}“ nicht vollständig gelöscht – bitte prüfen`
        : `Solution „${name(kept[0])}“ gelöscht – Komponenten blieben erhalten`;
  } else {
    const parts: string[] = [];
    if (untouched.length) {
      parts.push(`${untouched.length} ${one(untouched.length)} nicht gelöscht`);
    }
    if (begun.length) {
      parts.push(parts.length ? `${begun.length} nicht vollständig gelöscht` : `${begun.length} ${one(begun.length)} nicht vollständig gelöscht`);
    }
    if (kept.length) {
      parts.push(parts.length ? `bei ${kept.length} blieben Komponenten erhalten` : `${kept.length} Solutions gelöscht – Komponenten blieben erhalten`);
    }
    subject = parts.join(', ');
  }
  const heads = untouched.concat(begun, kept).reduce((sum, r) => sum + head(r).length + 3, 0);
  const each = Math.min(REASON_MAX, Math.max(ROW_MIN, Math.floor((ROWS_MAX - heads) / count)));
  const when = `${two(started.getDate())}.${two(started.getMonth() + 1)}.${started.getFullYear()} um ${two(started.getHours())}:${two(started.getMinutes())}`;
  const parts: string[] = [
    `du hast am ${when} im CoE Cockpit „Solution gesamt löschen (inkl. Inhalt)“ für ${total} ${one(total)} gestartet. Begründung: ${clip(reason.trim(), 500)}`
  ];
  if (untouched.length) {
    parts.push(`NICHT GELÖSCHT (${untouched.length}) – dieser Lauf hat daran nichts gelöscht oder geändert:\n`
      + untouched.map(r => `${head(r)}: ${clip(r.notDeleted || '', each)}`).join('\n'));
  }
  if (begun.length) {
    parts.push(`NICHT VOLLSTÄNDIG GELÖSCHT (${begun.length}) – das Löschen hatte begonnen, ein Teil des Inhalts kann bereits gelöscht sein; `
      + 'bitte den Stand im Environment prüfen:\n'
      + begun.map(r => `${head(r)}: ${clip(r.notDeleted || '', each)}`).join('\n'));
  }
  if (kept.length) {
    parts.push(`GELÖSCHT, ABER KOMPONENTEN BLIEBEN ERHALTEN (${kept.length}) – sie gehören auch zu anderen Solutions, sind System- bzw. verwaltete `
      + 'Komponenten oder Teil einer Tabelle, die bleibt (Grund je Komponente in Klammern):\n'
      + kept.map(r => `${head(r)}: ${clip(keepText(r.keeps || []), each)}`).join('\n'));
  }
  parts.push('Jede ausgeführte Löschung steht einzeln im Aktionsprotokoll des CoE Cockpits (Liste „CoE Cockpit Aktionen“), diese Zusammenfassung '
    + 'als Eintrag „E-Mail-Benachrichtigung“.');
  let body = parts.join('\n\n');
  if (body.length > NOTICE_MAX) {
    const tail = '\n… (gekürzt – vollständig in der Ergebnisliste des Lösch-Dialogs bzw. „Ergebnisse als CSV“)';
    body = body.slice(0, NOTICE_MAX - tail.length) + tail;
  }
  return { subject: clip(subject, 240), body };
}
