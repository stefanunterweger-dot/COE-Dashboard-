import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import { ITableConfig, Tone } from '../models/ITableConfig';
import { formatCount } from '../utils/format';
import { toneClass } from './Cells';
import { useDesign } from './DesignContext';
import { shapeForTone, StatusShape } from './StatusShape';

export interface IKpiState {
  status: 'loading' | 'ready' | 'error';
  loadKey: string;
  total?: number;
  /** Zählgrenze von Dataverse erreicht – es sind mindestens so viele. */
  totalAtLeast?: boolean;
  highlight?: number;
  highlightAtLeast?: boolean;
}

/** Zusätzliche Abweichung für eine Kennzahl ohne eigene Hervorhebung (z. B. Environments: „14 vor Sperre“). */
export interface IKpiExtra {
  value: number;
  atLeast?: boolean;
  label: string;
  tone?: Tone;
  onClick?: () => void;
}

export interface IKpiStripProps {
  tables: ITableConfig[];
  kpis: { [key: string]: IKpiState };
  activeKey: string | undefined;
  onSelect: (key: string) => void;
  /**
   * Klick auf die Abweichung („◆ 718 verwaist ›“): Tabelle gefiltert öffnen (Schnellfilter). Fehlt die Funktion,
   * öffnet die Abweichung die Tabelle wie ein Klick auf die Kennzahl.
   */
  onSelectHighlight?: (key: string) => void;
  /** Abweichungen, die nicht aus der Tabellen-Kennzahl kommen (Schlüssel = Tabellen-Schlüssel). */
  extras?: { [key: string]: IKpiExtra | undefined };
  /** Leiste einklappen (je Person gemerkt, siehe useKpiFolded). Nur in der Darstellung „Leiste“; ohne Funktion keine Schaltfläche. */
  onFold?: () => void;
}

interface IKpiView {
  table: ITableConfig;
  loading: boolean;
  error: boolean;
  value: string;
  /** Abweichung mit Zahl > 0 (klickbar) */
  highlight?: { value: string; label: string; tone: Tone | undefined; onClick: () => void };
  /** ruhiger Text unter bzw. neben der Zahl */
  quiet?: string;
  /** quiet ist nur der Standardtext („Einträge gesamt“) – in der Leiste weggelassen */
  quietDefault?: boolean;
}

function viewOf(t: ITableConfig, k: IKpiState | undefined, props: IKpiStripProps): IKpiView {
  const loading = !k || k.status === 'loading';
  const error = !!k && k.status === 'error';
  const value = loading ? '' : error ? '–' : formatCount(k.total, k.totalAtLeast);
  const view: IKpiView = { table: t, loading, error, value };
  if (loading) {
    return view;
  }
  if (error) {
    view.quiet = 'Nicht verfügbar';
    return view;
  }
  const kpi = t.kpi;
  const select = (): void => (props.onSelectHighlight ? props.onSelectHighlight(t.key) : props.onSelect(t.key));
  if (kpi && kpi.highlightFilter && k.highlight !== undefined) {
    if (k.highlight > 0) {
      view.highlight = { value: formatCount(k.highlight, k.highlightAtLeast), label: kpi.highlightLabel || '', tone: kpi.tone, onClick: select };
    } else {
      view.quiet = `0 ${kpi.highlightLabel || ''}`.trim();
    }
    return view;
  }
  const extra = props.extras && props.extras[t.key];
  if (extra && extra.value > 0) {
    view.highlight = { value: formatCount(extra.value, extra.atLeast), label: extra.label, tone: extra.tone, onClick: extra.onClick || select };
    return view;
  }
  view.quiet = 'Einträge gesamt';
  view.quietDefault = true;
  return view;
}

/** Zustand „Kennzahlen eingeklappt“ je Person und Webpart (Browser-Speicher; ohne Speicher gilt: ausgeklappt). */
export function useKpiFolded(instanceId: string): [boolean, (folded: boolean) => void] {
  const key = `coe-cockpit:kpi-folded:${instanceId}`;
  const [folded, setFolded] = React.useState<boolean>(() => {
    try {
      return window.localStorage.getItem(key) === '1';
    } catch {
      return false;
    }
  });
  const set = React.useCallback((v: boolean): void => {
    setFolded(v);
    try {
      if (v) {
        window.localStorage.setItem(key, '1');
      } else {
        window.localStorage.removeItem(key);
      }
    } catch {
      // ohne Browser-Speicher nur für diesen Seitenaufruf
    }
  }, [key]);
  return [folded, set];
}

const HighlightButton: React.FC<{ h: NonNullable<IKpiView['highlight']>; className: string; title: string }> = ({ h, className, title }) => (
  <button type="button" className={className} onClick={e => { e.stopPropagation(); h.onClick(); }} title={title} aria-label={title}>
    <StatusShape kind={shapeForTone(h.tone)} size={9} />
    <b className={toneClass(h.tone)}>{h.value}</b>
    <span className={styles.ellipsis}>{h.label}</span>
    <Icon iconName="ChevronRightSmall" className={styles.kpiChevron} />
  </button>
);

export const KpiStrip: React.FC<IKpiStripProps> = props => {
  const { tables, kpis, activeKey, onSelect, onFold } = props;
  const { kpiLayout } = useDesign();
  const visible = tables.filter(t => t.showInKpis !== false && !!t.logicalName);
  if (visible.length === 0) {
    return null;
  }
  const views = visible.map(t => viewOf(t, kpis[t.key], props));

  if (kpiLayout === 'bar') {
    return (
      <div className={styles.kpiBar} role="group" aria-label="Kennzahlen">
        <div className={styles.kpiBarCells}>
          {views.map(v => {
            const t = v.table;
            const active = activeKey === t.key;
            return (
              <div key={t.key} className={`${styles.kpiCell} ${active ? styles.kpiCellActive : ''}`}>
                {/* Bezeichnung über die ganze Zellenbreite; die Schaltfläche (Zahl) spannt ihre Klickfläche über die ganze Zelle */}
                <span className={styles.kpiCellLabel} aria-hidden="true" title={t.title}>
                  <Icon iconName={t.icon || 'Table'} /><span className={styles.ellipsis}>{t.title}</span>
                </span>
                <button type="button" className={styles.kpiCellMain} aria-pressed={active} onClick={() => onSelect(t.key)}
                  aria-label={`${t.title}: ${v.loading ? 'wird geladen' : v.value}`}>
                  {v.loading
                    ? <span className={`${styles.skeleton} ${styles.kpiCellSkeleton}`} />
                    : <span className={styles.kpiCellValue}>{v.value}</span>}
                </button>
                {v.highlight && (
                  <HighlightButton h={v.highlight} className={styles.kpiCellX} title={`${t.title}: ${v.highlight.value} ${v.highlight.label} anzeigen`} />
                )}
                {!v.highlight && v.quiet && !v.quietDefault && <span className={styles.kpiCellQuiet}>{v.quiet}</span>}
              </div>
            );
          })}
        </div>
        {onFold && (
          <button type="button" className={styles.kpiFold} onClick={onFold} title="Kennzahlen einklappen (nur für Sie)">
            <Icon iconName="ChevronUpSmall" />
            <span>Einklappen</span>
          </button>
        )}
      </div>
    );
  }

  return (
    <div className={styles.kpis} role="group" aria-label="Kennzahlen">
      {views.map(v => {
        const t = v.table;
        const active = activeKey === t.key;
        return (
          <div key={t.key} className={`${styles.kpi} ${active ? styles.kpiActive : ''}`}>
            <button type="button" className={styles.kpiMain} onClick={() => onSelect(t.key)} aria-pressed={active}>
              <span className={styles.kpiTop}>
                <span className={styles.kpiLabel}>{t.title}</span>
                <span className={styles.kpiIcon}><Icon iconName={t.icon || 'Table'} /></span>
              </span>
              {v.loading
                ? <span className={`${styles.skeleton} ${styles.skeletonValue}`} />
                : <span className={styles.kpiValue}>{v.value}</span>}
            </button>
            {v.highlight
              ? <HighlightButton h={v.highlight} className={`${styles.kpiFoot} ${styles.kpiFootButton}`} title={`${t.title}: ${v.highlight.value} ${v.highlight.label} anzeigen`} />
              : <div className={styles.kpiFoot}>{!v.loading && <span>{v.quiet}</span>}</div>}
          </div>
        );
      })}
    </div>
  );
};
