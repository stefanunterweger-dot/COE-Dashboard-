import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import { IColumnConfig, IRecord, Tone } from '../models/ITableConfig';
import { ENV_LOOKUP_FIELD, envTypeTag, isFormerOwner, staleAfterDays } from '../models/cellRules';
import { calendarDaysAgo, displayValue, formatDate, hostOf, initials, LIST_SEP, rawValue, relativeShort, relativeTime, splitList, toDate } from '../utils/format';
import { avatarStyle } from './avatarTone';
import { useDesign } from './DesignContext';
import { shapeForTone, StatusShape } from './StatusShape';

export function toneClass(tone: Tone | undefined): string {
  switch (tone) {
    case 'success': return styles.toneSuccess;
    case 'warning': return styles.toneWarning;
    case 'serious': return styles.toneSerious;
    case 'danger': return styles.toneDanger;
    case 'info': return styles.toneInfo;
    case 'accent': return styles.toneAccent;
    default: return styles.toneNeutral;
  }
}

export function resolveTone(column: IColumnConfig, record: IRecord): Tone {
  const map = column.statusMap || {};
  const shown = displayValue(record, column.field).toLowerCase();
  const raw = record[column.field];
  const rawText = raw === undefined || raw === null ? '' : String(raw).toLowerCase();
  const keys = Object.keys(map);
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i].toLowerCase();
    if (k === shown || k === rawText) {
      return map[keys[i]];
    }
  }
  return 'neutral';
}

/**
 * Daten für Zellen, die das Cockpit einmal je Sitzung bereitstellt (keine eigenen Abfragen in den Zellen).
 * envTypes: Environment-ID (klein geschrieben) → Typ/SKU, z. B. „Production“ – dann erscheint neben Environment-Verweisen
 * ein Kürzel („Prod“, „Dev“ …). now: Bezugszeitpunkt für relative Datumsangaben (Standard: jetzt).
 */
export interface ICellContext {
  envTypes?: { [environmentId: string]: string };
  now?: number;
}

export const CellContext = React.createContext<ICellContext>({});

/** Status-Chip: Form + Text (Farbe nie das einzige Merkmal). „accent“ ist eine Kennzeichnung ohne Status – ohne Form. */
export const Pill: React.FC<{ tone?: Tone; title?: string }> = ({ tone, title, children }) => (
  <span className={`${styles.pill} ${toneClass(tone)}`} title={title}>
    {tone === 'accent'
      ? <span className={styles.dot} />
      : <StatusShape kind={shapeForTone(tone)} size={10} className={styles.pillShape} />}
    {children}
  </span>
);

const YES_NO = /^(ja|nein|yes|no|true|false)$/i;

/**
 * Status nach der Design-Einstellung „Statusfarben“:
 * - 'all': jeder Wert als farbiger Chip (wie bisher).
 * - 'exceptions': nur Abweichungen (warning, serious, danger) als Chip; ok und neutral als ruhiger Text mit kleinem Punkt
 *   bzw. Ring (Ja/Nein ganz ohne Zeichen), info als neutrale Kennzeichnung, accent als hervorgehobene Kennzeichnung.
 * Nur Darstellung – Filter, Suche und Export verwenden weiterhin den Anzeigewert.
 */
export const StatusValue: React.FC<{ tone: Tone; text: string; title?: string }> = ({ tone, text, title }) => {
  const { statusStyle } = useDesign();
  if (statusStyle !== 'exceptions' || tone === 'warning' || tone === 'serious' || tone === 'danger') {
    return <Pill tone={tone} title={title}>{text}</Pill>;
  }
  if (tone === 'info' || tone === 'accent') {
    return <span className={`${styles.typeTag} ${tone === 'accent' ? styles.typeTagAccent : ''}`} title={title || text}>{text}</span>;
  }
  // Ja/Nein ohne Zeichen (z. B. „Verwaist: Nein“), sonst kleiner Punkt (ok) bzw. Ring (neutral)
  if (YES_NO.test(text)) {
    return <span className={styles.quietText} title={title}>{text}</span>;
  }
  return (
    <span className={styles.statusQuiet} title={title || text}>
      <span className={tone === 'success' ? styles.quietDot : styles.quietRing} aria-hidden="true" />
      <span className={styles.ellipsis}>{text}</span>
    </span>
  );
};

export const EmptyValue: React.FC = () => <span className={styles.empty}>—</span>;

/** Text in einer Tabellenzelle: einzeilig, kürzt mit „…“ (in der Tabelle darf die Spalte dafür schmäler werden), voller Text im Tooltip. */
const CellText: React.FC<{ text: string }> = ({ text }) => (
  <span className={styles.cellText} title={text}><span className={styles.ellipsis}>{text}</span></span>
);

export const Avatar: React.FC<{ name: string }> = ({ name }) => (
  <span className={styles.avatar} style={avatarStyle(name)} aria-hidden="true">
    {initials(name)}
  </span>
);

/** Environment-Kürzel („Prod“, „Dev“ …) – nur, wenn der Typ bekannt ist. */
export const EnvTag: React.FC<{ type: string | undefined }> = ({ type }) => {
  const tag = envTypeTag(type);
  if (!tag) {
    return null;
  }
  return <span className={`${styles.envTag} ${tag.prod ? styles.envTagProd : ''}`} title={type}>{tag.label}</span>;
};

export interface ICellValueProps {
  record: IRecord;
  column: IColumnConfig;
  /** In der Detailansicht: mehr Platz, relative Datumsangabe zusätzlich. */
  expanded?: boolean;
  /** Nur für Zahlenspalten mit display = 'bar': größter Wert der angezeigten Seite (Maßstab des Balkens). */
  barMax?: number;
}

export const CellValue: React.FC<ICellValueProps> = ({ record, column, expanded, barMax }) => {
  const { statusStyle } = useDesign();
  const cell = React.useContext(CellContext);
  const text = displayValue(record, column.field);
  const raw = record[column.field];
  const exceptions = statusStyle === 'exceptions';

  switch (column.type) {
    case 'title': {
      if (!text) {
        return <EmptyValue />;
      }
      return (
        <span className={styles.titleCell} title={text}>
          <span className={styles.titleAvatar} style={avatarStyle(text)} aria-hidden="true">
            {text.charAt(0).toUpperCase()}
          </span>
          <span className={styles.ellipsis}>{text}</span>
        </span>
      );
    }
    case 'person': {
      if (!text) {
        return <EmptyValue />;
      }
      // früherer Besitzer (Datensatz verwaist): Name bleibt sichtbar, nur gedämpft – die Abweichung zeigt die Spalte „Verwaist“
      const former = isFormerOwner(record, column.field);
      return (
        <span className={`${styles.person} ${former ? styles.personFormer : ''}`} title={former ? `${text} – Besitzer nicht mehr im Unternehmen` : text}>
          <Avatar name={text} />
          <span className={styles.ellipsis}>{text}</span>
        </span>
      );
    }
    case 'date':
    case 'datetime': {
      const d = toDate(raw);
      if (!d) {
        return <EmptyValue />;
      }
      const withTime = column.type === 'datetime' || !!expanded;
      const staleDays = staleAfterDays(column.field);
      const stale = staleDays !== undefined && calendarDaysAgo(d, cell.now) > staleDays;
      const staleText = stale ? `älter als ${staleDays} Tage` : '';
      if (expanded) {
        return (
          <span className={stale ? styles.dateStale : undefined} title={staleText || undefined}>
            {stale && <Icon iconName="HourGlass" className={styles.dateStaleIcon} ariaLabel={staleText} />}
            {formatDate(d, withTime)}
            <span className={styles.muted}> · {relativeTime(d)}</span>
          </span>
        );
      }
      return (
        <span className={`${styles.dateCell} ${stale ? styles.dateStale : ''}`} title={`${formatDate(d, true)} · ${relativeTime(d)}${stale ? ` · ${staleText}` : ''}`}>
          {stale && <Icon iconName="HourGlass" className={styles.dateStaleIcon} ariaLabel={staleText} />}
          {formatDate(d, withTime)}
          <span className={styles.relShort}>{relativeShort(d, cell.now)}</span>
        </span>
      );
    }
    case 'boolean': {
      if (raw === undefined || raw === null) {
        return <EmptyValue />;
      }
      const yes = raw === true || String(raw).toLowerCase() === 'true';
      const label = text || (yes ? 'Ja' : 'Nein');
      if (column.statusMap && Object.keys(column.statusMap).length > 0) {
        return <StatusValue tone={resolveTone(column, record)} text={label} />;
      }
      return exceptions ? <span className={styles.quietText}>{label}</span> : <Pill tone={yes ? 'success' : 'neutral'}>{label}</Pill>;
    }
    case 'status':
      return text ? <StatusValue tone={resolveTone(column, record)} text={text} /> : <EmptyValue />;
    case 'choice':
      if (!text) {
        return <EmptyValue />;
      }
      return exceptions ? <CellText text={text} /> : <span className={styles.chip} title={text}>{text}</span>;
    case 'url': {
      if (!text) {
        return <EmptyValue />;
      }
      const href = /^https?:\/\//i.test(text) ? text : `https://${text}`;
      return (
        <a className={styles.link} href={href} target="_blank" rel="noopener noreferrer" onClick={e => e.stopPropagation()} title={text}>
          {expanded ? text : hostOf(text)}
          <Icon iconName="OpenInNewWindow" style={{ fontSize: 11 }} />
        </a>
      );
    }
    case 'number': {
      if (!text) {
        return <EmptyValue />;
      }
      if (column.display === 'bar' && !expanded) {
        const n = Number(raw);
        const pct = barMax && barMax > 0 && !isNaN(n) ? Math.max(0, Math.min(100, (n / barMax) * 100)) : 0;
        return (
          <span className={styles.numBar}>
            <span className={styles.numBarTrack} aria-hidden="true"><span className={styles.numBarFill} style={{ width: `${pct}%` }} /></span>
            <span className={styles.numeric}>{text}</span>
          </span>
        );
      }
      return <span className={styles.numeric}>{text}</span>;
    }
    case 'list': {
      const items = splitList(text);
      if (!items.length) {
        return <EmptyValue />;
      }
      if (expanded) {
        return <span>{items.join(LIST_SEP)}</span>;
      }
      const shown = items.slice(0, 2);
      return (
        <span className={styles.listCell} title={items.join('\n')}>
          <span className={styles.ellipsis}>{shown.join(LIST_SEP)}</span>
          {items.length > shown.length && <span className={styles.listMore}>+{items.length - shown.length}</span>}
        </span>
      );
    }
    default: {
      if (!text) {
        return <EmptyValue />;
      }
      // Verweis auf ein Environment: Typ-Kürzel dahinter, sobald das Cockpit die Typen kennt (ohne Abfrage in der Zelle)
      const envType = cell.envTypes && ENV_LOOKUP_FIELD.test(column.field) ? cell.envTypes[rawValue(record, column.field).toLowerCase()] : undefined;
      if (envType && envTypeTag(envType)) {
        return (
          <span className={styles.envCell} title={`${text} · ${envType}`}>
            <span className={styles.ellipsis}>{text}</span>
            <EnvTag type={envType} />
          </span>
        );
      }
      return expanded ? <span title={text}>{text}</span> : <CellText text={text} />;
    }
  }
};
