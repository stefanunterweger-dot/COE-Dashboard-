import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import { TrendChart } from './Charts';
import { dayKey, IKpiHistory, KPI_LIST_TITLE, KpiField, KpiHistoryService } from '../services/KpiHistoryService';
import { formatNumber } from '../utils/format';

/**
 * Karte „Verlauf der Kennzahlen“ in der Übersicht: tägliche Momentaufnahmen aus der SharePoint-Liste „CoE Cockpit Kennzahlen“.
 * Zeigt, ob Aufräumarbeit wirkt (verwaiste Apps/Flows, gesperrte Flows, fehlerhafte Verbindungen, Speicher …).
 */
interface IGroup {
  key: string;
  label: string;
  /** kleiner ist besser (Handlungsbedarf, Speicher) */
  lowerIsBetter: boolean;
  /** Umrechnung für die Anzeige (MB → GB) */
  scale?: number;
  unit?: string;
  series: { field: KpiField; label: string }[];
}

const GROUPS: IGroup[] = [
  {
    key: 'stock', label: 'Bestand', lowerIsBetter: false, series: [
      { field: 'Apps', label: 'Apps' }, { field: 'Flows', label: 'Flows' }, { field: 'Environments', label: 'Environments' },
      { field: 'Makers', label: 'Maker' }, { field: 'Bots', label: 'Bots' }, { field: 'DesktopFlows', label: 'Desktop Flows' }
    ]
  },
  {
    key: 'action', label: 'Handlungsbedarf', lowerIsBetter: true, series: [
      { field: 'OrphanApps', label: 'Verwaiste Apps' }, { field: 'OrphanFlows', label: 'Verwaiste Flows' }, { field: 'SuspendedFlows', label: 'Gesperrte Flows' },
      { field: 'UnusedApps', label: 'Apps ohne Nutzung' }, { field: 'Guests', label: 'Gast-Maker' }, { field: 'ConnErrors', label: 'Fehlerhafte Verbindungen' }
    ]
  },
  {
    key: 'storage', label: 'Speicher', lowerIsBetter: true, scale: 1 / 1024, unit: 'GB', series: [
      { field: 'DbUsedMb', label: 'Datenbank' }, { field: 'FileUsedMb', label: 'Datei' }, { field: 'LogUsedMb', label: 'Log' }
    ]
  }
];
const RANGES = [30, 90, 365];
const GROUP_KEY = 'coe-cockpit:kpi-history-group';

function readGroup(): string {
  try {
    return window.localStorage.getItem(GROUP_KEY) || 'action';
  } catch {
    return 'action';
  }
}

export interface IKpiHistoryCardProps {
  service: KpiHistoryService;
  /** Neu laden, wenn sich der Wert ändert (z. B. nach dem Speichern der heutigen Momentaufnahme) */
  reloadKey: string;
  /** Hinweis zum Speichern (z. B. fehlende Rechte) */
  saveNote?: string;
}

export const KpiHistoryCard: React.FC<IKpiHistoryCardProps> = props => {
  const [data, setData] = React.useState<IKpiHistory | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [group, setGroup] = React.useState<string>(readGroup);
  const [range, setRange] = React.useState<number>(90);
  const [hidden, setHidden] = React.useState<{ [f: string]: boolean }>({});

  React.useEffect(() => {
    let cancelled = false;
    props.service.load().then(d => { if (!cancelled) { setData(d); setError(''); } }, (e: unknown) => { if (!cancelled) { setError(e instanceof Error ? e.message : String(e)); } });
    return () => { cancelled = true; };
  }, [props.service, props.reloadKey]);

  const pickGroup = (k: string): void => {
    setGroup(k);
    setHidden({});
    try {
      window.localStorage.setItem(GROUP_KEY, k);
    } catch {
      // nur für diese Sitzung
    }
  };

  const g = GROUPS.filter(x => x.key === group)[0] || GROUPS[1];
  const from = dayKey(new Date(Date.now() - range * 86400000));
  const snaps = data ? data.snapshots.filter(s => s.day >= from) : [];
  const scale = (v: number): number => (g.scale ? Math.round(v * g.scale * 10) / 10 : v);
  const fmt = (v: number): string => `${formatNumber(scale(v))}${g.unit ? ` ${g.unit}` : ''}`;
  // Reihen mit mindestens einem Wert. Die Linie beginnt am ersten gemessenen Tag (davor nichts erfinden); spätere Lücken
  // (Wert an einem Tag nicht erfasst) zeigen den letzten bekannten Wert, im Tooltip als „kein Wert“ gekennzeichnet.
  const available = g.series.map(s => {
    const raw = snaps.map(x => x.values[s.field]);
    const known = raw.filter((v): v is number => v !== undefined);
    if (!known.length) {
      return undefined;
    }
    const from = raw.findIndex(v => v !== undefined);
    let last = known[0];
    const values = raw.map(v => { if (v !== undefined) { last = v; } return last; });
    const carried = raw.map((v, i) => v === undefined && i > from);
    return { ...s, values, from, carried, first: known[0], firstDay: snaps[from].day, current: known[known.length - 1], gaps: carried.some(c => c) };
  }).filter((s): s is NonNullable<typeof s> => !!s);
  const shown = available.filter(s => !hidden[s.field]);
  const colorOf = (f: KpiField): string => `var(--coe-series-${g.series.map(s => s.field).indexOf(f) + 1})`;
  const dm = (day: string): string => `${day.slice(8, 10)}.${day.slice(5, 7)}.`;

  return (
    <section className={styles.ovCard} data-kpi-history="1">
      <header className={styles.ovCardHead}>
        <span className={styles.ovCardIcon}><Icon iconName="Chart" /></span>
        <div className={styles.ovCardHeadText}>
          <h3 className={styles.ovCardTitle}>Verlauf der Kennzahlen</h3>
          <div className={styles.ovCardSub}>Tägliche Momentaufnahme – wirkt die Aufräumarbeit?</div>
        </div>
        <div className={styles.ccSegments} role="group" aria-label="Kennzahlen">
          {GROUPS.map(x => (
            <button key={x.key} type="button" className={`${styles.ccSegment} ${g.key === x.key ? styles.ccSegmentActive : ''}`} aria-pressed={g.key === x.key} onClick={() => pickGroup(x.key)}>{x.label}</button>
          ))}
        </div>
        <div className={styles.ccSegments} role="group" aria-label="Zeitraum">
          {RANGES.map(r => (
            <button key={r} type="button" className={`${styles.ccSegment} ${range === r ? styles.ccSegmentActive : ''}`} aria-pressed={range === r} onClick={() => setRange(r)}>{r} Tage</button>
          ))}
        </div>
      </header>
      <div className={styles.ovCardBody}>
        {error && <div className={styles.ovFailed}><Icon iconName="Info" /> Verlauf nicht lesbar – {error}</div>}
        {!data && !error && <div className={styles.ovSkeleton}><span className={styles.skeleton} style={{ height: 18, width: '70%' }} /></div>}
        {data && !data.exists && (
          <div className={styles.muted}><Icon iconName="Info" /> Noch kein Verlauf: Die Liste „{KPI_LIST_TITLE}“ wird beim ersten Speichern angelegt
            (dafür braucht es einmal Besitzer-Rechte auf dieser Website).</div>
        )}
        {data && data.exists && available.length === 0 && (
          <div className={styles.muted}><Icon iconName="Info" /> Für diesen Zeitraum gibt es noch keine Werte{g.key === 'storage' ? ' zum Speicher' : ''}.</div>
        )}
        {available.length > 0 && (
          <>
            <div className={styles.trendChips} role="group" aria-label="Datenreihen">
              {available.map(s => {
                const on = !hidden[s.field];
                const delta = s.current - s.first;
                const good = delta === 0 ? undefined : (delta < 0) === g.lowerIsBetter;
                return (
                  <button key={s.field} type="button" className={`${styles.trendChip} ${on ? styles.trendChipOn : ''}`} aria-pressed={on} data-kpi-series={s.field}
                    title={on && shown.length === 1 ? 'Mindestens eine Reihe bleibt eingeblendet' : `${s.label}${s.firstDay !== snaps[0].day ? ` – erfasst ab ${dm(s.firstDay)}, Veränderung seit diesem Tag` : ''}${s.gaps ? ' – einzelne Tage ohne Wert (letzter Wert fortgeschrieben)' : ''}`}
                    onClick={() => { if (!(on && shown.length === 1)) { setHidden(h => ({ ...h, [s.field]: on })); } }}>
                    <span className={`${styles.legendKey} ${on ? '' : styles.trendKeyOff}`} style={on ? { background: colorOf(s.field) } : undefined} />
                    {s.label}
                    <span className={styles.trendChipSum}>{fmt(s.current)}</span>
                    {snaps.length > 1 && (
                      <span className={styles.trendChipSum} data-kpi-delta={delta}
                        style={good === undefined ? undefined : { color: good ? 'var(--coe-status-good)' : 'var(--coe-status-critical)', fontWeight: 600 }}>
                        {delta > 0 ? '+' : delta < 0 ? '−' : '±'}{formatNumber(Math.abs(scale(delta)))}
                      </span>
                    )}
                  </button>
                );
              })}
              <span className={styles.chartLegendNote}>Veränderung seit {dm(snaps[0].day)}</span>
            </div>
            {snaps.length > 1
              ? (
                <TrendChart
                  height={240}
                  areas={false}
                  noSum={true}
                  labels={snaps.map(s => dm(s.day))}
                  subLabels={snaps.map(s => s.day.slice(0, 4))}
                  longLabels={snaps.map(s => `${s.day.slice(8, 10)}.${s.day.slice(5, 7)}.${s.day.slice(0, 4)}`)}
                  series={shown.map(s => ({ key: s.field, label: s.label, color: colorOf(s.field), values: s.values.map(scale), from: s.from, carried: s.carried }))}
                />
              )
              : <div className={styles.muted}><Icon iconName="Info" /> Erst eine Momentaufnahme ({dm(snaps[0].day)}) – ab dem nächsten Tag entsteht eine Linie.</div>}
          </>
        )}
        <div className={styles.ccFoot}>
          Einmal täglich beim Öffnen der Übersicht gespeichert (Liste „{KPI_LIST_TITLE}“ auf dieser Website){data && data.exists ? ` · ${formatNumber(data.snapshots.length)} Tage erfasst` : ''}.
          Fehlerhafte Verbindungen werden nach einem vollständigen Prüflauf in „Verbindungen“ ergänzt.{props.saveNote ? ` ${props.saveNote}` : ''}
        </div>
      </div>
    </section>
  );
};
