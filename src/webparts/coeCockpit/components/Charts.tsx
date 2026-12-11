import * as React from 'react';
import styles from './CoeCockpit.module.scss';
import { formatNumber } from '../utils/format';
import { BLACK, readableOn, WHITE } from '../models/color';

/*
 * Schlanke SVG-Diagramme ohne Fremdbibliothek.
 * Regeln: dünne Markierungen (2px Linien, Balken ≤ 24px mit 4px gerundetem Ende),
 * Text immer in Textfarben (nie in Serienfarbe), Legende ab zwei Serien,
 * Hover-Tooltip auf jeder Markierung, Farben über CSS-Variablen (Hell/Dunkel getrennt gewählt).
 * Daten nie in der Bedienfarbe (Akzent) – die ist Links, Auswahl und Fokus vorbehalten.
 */

/** Gemessene Breite eines Elements (für pixelgenaue SVGs ohne verzerrte Schrift). */
function useWidth(fallback: number): [React.RefObject<HTMLDivElement>, number] {
  const ref = React.useRef<HTMLDivElement>(null);
  const [width, setWidth] = React.useState<number>(fallback);
  React.useEffect(() => {
    const el = ref.current;
    if (!el) {
      return;
    }
    const update = (): void => setWidth(Math.max(120, Math.round(el.getBoundingClientRect().width)));
    update();
    const RO = (window as unknown as { ResizeObserver?: new (cb: () => void) => { observe: (e: Element) => void; disconnect: () => void } }).ResizeObserver;
    if (RO) {
      const ro = new RO(update);
      ro.observe(el);
      return () => ro.disconnect();
    }
    window.addEventListener('resize', update);
    return () => window.removeEventListener('resize', update);
  }, []);
  return [ref, width];
}

/** „Schöne“ Achsenwerte: 0 … max in 3–5 runden Schritten. */
function niceTicks(max: number): number[] {
  if (max <= 0) {
    return [0, 1];
  }
  const raw = max / 4;
  const pow = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map(m => m * pow).filter(s => s >= raw)[0] || pow * 10;
  const ticks: number[] = [];
  for (let v = 0; v <= max + step * 0.001; v += step) {
    ticks.push(Math.round(v));
  }
  if (ticks[ticks.length - 1] < max) {
    ticks.push(Math.round(ticks[ticks.length - 1] + step));
  }
  return ticks;
}

/** Anteil als Text: unter 1 % mit einer Nachkommastelle („0,3 %“), sonst ganze Prozent. */
export function shareText(value: number, total: number): string {
  if (!total) {
    return '–';
  }
  const p = (value / total) * 100;
  return `${formatNumber(p > 0 && p < 1 ? Math.round(p * 10) / 10 : Math.round(p))} %`;
}

export function compactNumber(n: number): string {
  if (n >= 1000000) {
    return `${formatNumber(Math.round(n / 100000) / 10)} Mio.`;
  }
  if (n >= 10000) {
    return `${formatNumber(Math.round(n / 100) / 10)}K`;
  }
  return formatNumber(n);
}

// ---------------------------------------------------------------------------
// Sparkline (12 Punkte, Verlauf in ruhiger Datenfarbe – nie in der Bedienfarbe)
// ---------------------------------------------------------------------------
export const Sparkline: React.FC<{
  values: number[];
  label: string;
  /** Feste Größe (z. B. 72×24 in den Kacheln des Lagebilds); ohne Breite füllt sie den Platz. */
  width?: number;
  height?: number;
  /** Achse von Minimum bis Maximum (aussagekräftiger bei kleinen Linien); sonst ab 0. */
  fit?: boolean;
}> = ({ values, label, width, height, fit }) => {
  const [ref, measured] = useWidth(width || 120);
  const w = width || measured;
  const h = height || 30;
  if (values.length < 2) {
    return <div ref={ref} />;
  }
  const max = Math.max(1, ...values);
  const min = fit ? Math.min(...values) : 0;
  const range = Math.max(1, max - min);
  const inset = fit ? 3 : 4;
  const x = (i: number): number => 2 + (i * (w - (fit ? 5 : 8))) / (values.length - 1);
  const y = (v: number): number => h - inset - ((v - min) / range) * (h - inset * 2);
  const d = values.map((v, i) => `${i === 0 ? 'M' : 'L'}${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(' ');
  const last = values.length - 1;
  return (
    <div ref={width ? undefined : ref} className={width ? styles.sparkFixed : styles.sparkBox}>
      <svg className={styles.sparkline} width={w} height={h} role="img" aria-label={`${label}: Verlauf der letzten ${values.length} Monate`}>
        {!fit && <path d={`${d} L${x(last)},${h - 2} L${x(0)},${h - 2} Z`} className={styles.sparkArea} />}
        <path d={d} className={`${styles.sparkLine} ${fit ? styles.sparkLineThin : ''}`} />
        <circle cx={x(last)} cy={y(values[last])} r={fit ? 2.6 : 3.5} className={styles.sparkDot} />
      </svg>
    </div>
  );
};

// ---------------------------------------------------------------------------
// Verlauf: Linien je Serie, Fadenkreuz + Tooltip beim Überfahren
// ---------------------------------------------------------------------------
export interface ITrendSeries {
  key: string;
  label: string;
  /** CSS-Farbe, z. B. var(--coe-series-1) */
  color: string;
  values: number[];
  /** Erster Index mit echtem Wert – davor wird nichts gezeichnet (Reihe beginnt später) */
  from?: number;
  /** Je Index: Wert nicht gemessen, sondern vom Vortag fortgeschrieben (Tooltip-Hinweis) */
  carried?: boolean[];
}

export const TrendChart: React.FC<{
  series: ITrendSeries[];
  labels: string[];
  longLabels: string[];
  height?: number;
  /** Zweite Zeile unter der Monatsbeschriftung (z. B. Jahr) – gezeigt, wenn sie sich ändert. */
  subLabels?: string[];
  /**
   * Letzter Punkt ist ein laufender (unvollständiger) Zeitraum: Linie nur bis zum letzten vollständigen Monat,
   * der laufende Monat als Hohlpunkt ohne Verbindungslinie.
   */
  partialLast?: boolean;
  /** Flächen unter den Linien (bei vielen Reihen besser aus) */
  areas?: boolean;
  /** Endbeschriftung mit Reihenname („Flows 301“) statt nur der Zahl */
  endNames?: boolean;
  /** Keine „Summe“ im Tooltip (Reihen, die sich nicht sinnvoll addieren lassen) */
  noSum?: boolean;
}> = ({ series, labels, longLabels, height = 240, subLabels, partialLast, areas = true, endNames, noSum }) => {
  const [ref, width] = useWidth(640);
  const [hover, setHover] = React.useState<number | undefined>(undefined);
  const pad = { top: 16, right: endNames ? 84 : 56, bottom: subLabels ? 38 : 28, left: 44 };
  const innerW = Math.max(10, width - pad.left - pad.right);
  const innerH = height - pad.top - pad.bottom;
  const n = labels.length;
  const fromOf = (s: ITrendSeries): number => Math.max(0, Math.min(s.from || 0, s.values.length - 1));
  const max = Math.max(1, ...series.map(s => Math.max(...s.values.slice(fromOf(s)))));
  const ticks = niceTicks(max);
  const top = ticks[ticks.length - 1];
  const x = (i: number): number => pad.left + (n <= 1 ? 0 : (i * innerW) / (n - 1));
  const y = (v: number): number => pad.top + innerH - (v / top) * innerH;
  const path = (vals: number[], start: number = 0): string => vals.map((v, i) => `${i === 0 ? 'M' : 'L'}${x(i + start).toFixed(1)},${y(v).toFixed(1)}`).join(' ');
  const partial = !!partialLast && n > 2;
  const solidEnd = partial ? n - 2 : n - 1;

  // Endbeschriftungen am letzten vollständigen Monat – überlappungsfrei (mind. 14 px Abstand)
  const endLabels = series.length <= 3
    ? series
      .map(s => ({
        key: s.key,
        y: y(s.values[solidEnd]) + (endNames ? -7 : 4),
        text: endNames ? `${s.label} ${compactNumber(s.values[solidEnd])}` : compactNumber(s.values[solidEnd])
      }))
      .sort((a, b) => a.y - b.y)
    : [];
  for (let i = 1; i < endLabels.length; i++) {
    if (endLabels[i].y - endLabels[i - 1].y < 14) {
      endLabels[i].y = endLabels[i - 1].y + 14;
    }
  }

  const onMove = (e: React.MouseEvent<SVGRectElement>): void => {
    const rect = (e.currentTarget as SVGRectElement).getBoundingClientRect();
    const px = e.clientX - rect.left;
    const i = Math.round((px / rect.width) * (n - 1));
    setHover(Math.max(0, Math.min(n - 1, i)));
  };
  // Tooltip rechts vom Fadenkreuz, am rechten Rand links davon
  const tipLeft = hover !== undefined ? (x(hover) + 200 > width ? Math.max(8, x(hover) - 196) : x(hover) + 12) : 0;
  // Beschriftung ausdünnen, damit nichts überlappt (Platz je Label nach der längsten Beschriftung, z. B. „Jän“ ≈ 36 px);
  // der letzte Monat bleibt immer sichtbar
  const labelGap = Math.max(36, Math.max(...labels.map(l => l.length)) * 7 + 14);
  const every = Math.max(1, Math.ceil((n * labelGap) / innerW));
  let lastSub = '';

  return (
    <div className={styles.chartBox} ref={ref}>
      <svg width={width} height={height} role="img" aria-label={`Verlauf: ${series.map(s => s.label).join(', ')}`}>
        {ticks.map(t => (
          <g key={t}>
            <line x1={pad.left} x2={pad.left + innerW} y1={y(t)} y2={y(t)} className={t === 0 ? styles.chartBaseline : styles.chartGrid} />
            <text x={pad.left - 8} y={y(t) + 4} textAnchor="end" className={styles.chartTick}>{compactNumber(t)}</text>
          </g>
        ))}
        {labels.map((l, i) => {
          const show = i === n - 1 || (i % every === 0 && n - 1 - i >= every);
          if (!show) {
            return null;
          }
          const sub = subLabels ? subLabels[i] : '';
          const showSub = !!sub && sub !== lastSub;
          if (sub) {
            lastSub = sub;
          }
          return (
            <g key={i}>
              <text x={x(i)} y={height - (subLabels ? 20 : 8)} textAnchor="middle"
                className={`${styles.chartTick} ${partial && i === n - 1 ? styles.chartTickCurrent : ''}`}>{l}</text>
              {showSub && <text x={x(i)} y={height - 5} textAnchor="middle" className={styles.chartTickSub}>{sub}</text>}
            </g>
          );
        })}
        {series.map(s => (
          <g key={s.key}>
            {areas && <path d={`${path(s.values.slice(fromOf(s), solidEnd + 1), fromOf(s))} L${x(solidEnd)},${y(0)} L${x(fromOf(s))},${y(0)} Z`} fill={s.color} className={styles.chartArea} />}
            <path d={path(s.values.slice(fromOf(s), solidEnd + 1), fromOf(s))} stroke={s.color} className={styles.chartLine} />
            {partial
              ? (
                <>
                  <circle cx={x(solidEnd)} cy={y(s.values[solidEnd])} r={3.5} fill={s.color} className={styles.chartDotSmall} />
                  <circle cx={x(n - 1)} cy={y(s.values[n - 1])} r={4} stroke={s.color} className={styles.chartDotHollow} />
                </>
              )
              : <circle cx={x(n - 1)} cy={y(s.values[n - 1])} r={4.5} fill={s.color} className={styles.chartDot} />}
          </g>
        ))}
        {endLabels.map(l => <text key={l.key} x={x(solidEnd) + 10} y={l.y} className={styles.chartEndLabel}>{l.text}</text>)}
        {hover !== undefined && (
          <g pointerEvents="none">
            <line x1={x(hover)} x2={x(hover)} y1={pad.top} y2={pad.top + innerH} className={styles.chartCrosshair} />
            {series.filter(s => hover >= fromOf(s)).map(s => (partial && hover === n - 1
              ? <circle key={s.key} cx={x(hover)} cy={y(s.values[hover])} r={4.5} stroke={s.color} className={styles.chartDotHollow} />
              : <circle key={s.key} cx={x(hover)} cy={y(s.values[hover])} r={4.5} fill={s.color} className={styles.chartDot} />))}
          </g>
        )}
        <rect
          x={pad.left - 10} y={pad.top} width={innerW + 20} height={innerH} fill="transparent"
          onMouseMove={onMove} onMouseLeave={() => setHover(undefined)}
        />
      </svg>
      {hover !== undefined && (
        <div className={styles.chartTip} style={{ left: tipLeft, top: 8 }} role="status">
          <div className={styles.chartTipTitle}>{longLabels[hover]}</div>
          {series.filter(s => hover >= fromOf(s)).sort((a, b) => (b.values[hover] || 0) - (a.values[hover] || 0)).map(s => (
            <div key={s.key} className={styles.chartTipRow}>
              <span className={styles.legendKey} style={{ background: s.color }} />
              <span>{s.label}{s.carried && s.carried[hover] ? ' (kein Wert, letzter Stand)' : ''}</span>
              <strong>{formatNumber(s.values[hover])}</strong>
            </div>
          ))}
          {series.length > 1 && !noSum && (
            <div className={`${styles.chartTipRow} ${styles.chartTipSum}`}>
              <span>Summe</span>
              <strong>{formatNumber(series.reduce((sum, s) => sum + (s.values[hover] || 0), 0))}</strong>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

// ---------------------------------------------------------------------------
// Segmentierter Balken (Teil vom Ganzen, ≤ 6 Teile) mit Legende
// ---------------------------------------------------------------------------
export interface IPart {
  key: string;
  label: string;
  value: number;
  color: string;
  onClick?: () => void;
}

/**
 * Schrift für eine gemessene Fläche („rgb(…)“): Weiß oder Schwarz, je nachdem, was mehr Kontrast hat – eine der beiden erreicht
 * auf jeder deckenden Farbe mindestens 4,58 : 1. Durchscheinende oder unlesbare Werte: undefined.
 */
function inkOn(cssColor: string): string | undefined {
  const m = /rgba?\(([^)]+)\)/.exec(cssColor || '');
  const v = m ? m[1].split(/[\s,/]+/).filter(x => !!x).map(Number) : [];
  if (v.length < 3 || (v.length > 3 && v[3] < 1)) {
    return undefined;
  }
  const hex = `#${v.slice(0, 3).map(n => (n < 16 ? '0' : '') + Math.round(n).toString(16)).join('')}`;
  return readableOn(hex, BLACK, WHITE);
}

export const SegmentedBar: React.FC<{
  parts: IPart[];
  label: string;
  /** Schmaler Balken (8 px) ohne Beschriftung im Balken – der Anteil steht dann in der Legende. */
  thin?: boolean;
}> = ({ parts, label, thin }) => {
  const [ref, width] = useWidth(320);
  const [hover, setHover] = React.useState<string | undefined>(undefined);
  // Schrift der Anteile im Balken je Segment nach Kontrast (fest Weiß ergab auf Grün, Grau, Türkis nur 2,5–4,1 : 1). Die Farben
  // kommen als CSS-Variablen aus dem Design – deshalb die gezeichnete Farbe lesen, vor dem Anzeigen und nach jeder Änderung.
  const barRef = React.useRef<HTMLDivElement>(null);
  const [inks, setInks] = React.useState<{ [key: string]: string }>({});
  React.useLayoutEffect(() => {
    const bar = barRef.current;
    if (!bar || thin) {
      return;
    }
    const next: { [key: string]: string } = {};
    for (let i = 0; i < bar.children.length; i++) {
      const el = bar.children[i] as HTMLElement;
      const key = el.getAttribute('data-part');
      const ink = inkOn(getComputedStyle(el).backgroundColor);
      if (key !== null && ink) {
        next[key] = ink;
      }
    }
    // nur bei Änderung neu setzen (läuft nach jedem Zeichnen, z. B. nach einem Wechsel des Designs)
    const sig = (o: { [key: string]: string }): string => Object.keys(o).map(k => `${k}=${o[k]}`).join('|');
    if (sig(next) !== sig(inks)) {
      setInks(next);
    }
  });
  const total = parts.reduce((s, p) => s + p.value, 0);
  const visible = parts.filter(p => p.value > 0);
  const gap = 2;
  const avail = Math.max(0, width - gap * Math.max(0, visible.length - 1));
  return (
    <div className={styles.segWrap} ref={ref}>
      <div ref={barRef} className={`${styles.segBar} ${thin ? styles.segBarThin : ''}`} role="img"
        aria-label={`${label}: ${parts.map(p => `${p.label} ${formatNumber(p.value)}`).join(', ')}`}>
        {visible.map(p => {
          const w = total ? Math.max(thin ? 3 : 0, (p.value / total) * avail) : 0;
          const share = total ? Math.round((p.value / total) * 100) : 0;
          // Anteil nur mit gemessener, lesbarer Schriftfarbe (vor der ersten Messung ohne Beschriftung)
          const ink = inks[p.key];
          const inside = !thin && w >= 46 && !!ink;
          return (
            <button
              key={p.key}
              type="button"
              data-part={p.key}
              className={`${styles.segPart} ${hover && hover !== p.key ? styles.segDim : ''}`}
              style={{ width: w, padding: inside ? '0 8px' : 0, background: p.color, color: ink }}
              onMouseEnter={() => setHover(p.key)}
              onMouseLeave={() => setHover(undefined)}
              onFocus={() => setHover(p.key)}
              onBlur={() => setHover(undefined)}
              onClick={p.onClick}
              title={`${p.label}: ${formatNumber(p.value)} (${share} %)`}
              aria-label={`${p.label}: ${formatNumber(p.value)} (${share} %)`}
            >
              {inside ? `${share} %` : ''}
            </button>
          );
        })}
      </div>
      <ul className={styles.segLegend}>
        {parts.map(p => (
          <li key={p.key}>
            <button
              type="button"
              className={`${styles.segLegendItem} ${hover === p.key ? styles.segLegendHover : ''}`}
              onMouseEnter={() => setHover(p.key)}
              onMouseLeave={() => setHover(undefined)}
              onClick={p.onClick}
              disabled={!p.onClick}
            >
              <span className={styles.legendKey} style={{ background: p.color }} />
              <span className={styles.segLegendLabel}>{p.label}</span>
              <span className={styles.segLegendValue}>{formatNumber(p.value)}</span>
              {thin && <span className={styles.segLegendShare}>{shareText(p.value, total)}</span>}
            </button>
          </li>
        ))}
      </ul>
    </div>
  );
};

// ---------------------------------------------------------------------------
// Rangliste: waagrechte Balken, Wert am Balkenende, Zeile anklickbar
// ---------------------------------------------------------------------------
export interface IBarItem {
  key: string;
  label: string;
  sub?: string;
  value: number;
  /** Zusatz im Tooltip, z. B. „183 Flows“ */
  detail?: string;
  onClick?: () => void;
}

export const BarList: React.FC<{ items: IBarItem[]; unit: string }> = ({ items, unit }) => {
  const max = Math.max(1, ...items.map(i => i.value));
  return (
    <ol className={styles.barList}>
      {items.map((it, idx) => (
        <li key={it.key}>
          <button
            type="button"
            className={styles.barRow}
            onClick={it.onClick}
            disabled={!it.onClick}
            title={`${it.label}: ${formatNumber(it.value)} ${unit}${it.detail ? ` · ${it.detail}` : ''}`}
          >
            <span className={styles.barRank}>{idx + 1}</span>
            <span className={styles.barText}>
              <span className={styles.barLabel}>{it.label}</span>
              {it.sub && <span className={styles.barSub}>{it.sub}</span>}
            </span>
            <span className={styles.barTrack}>
              <span className={styles.barFill} style={{ width: `${Math.max(2, (it.value / max) * 100)}%` }} />
            </span>
            <span className={styles.barValue}>{formatNumber(it.value)}</span>
          </button>
        </li>
      ))}
    </ol>
  );
};
