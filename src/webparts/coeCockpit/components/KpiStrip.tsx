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
   * Klick auf die Abweichung („◆ 718 verwaist ›“): liefert die Aktion, die die Tabelle gefiltert öffnet (Schnellfilter).
   * Ohne Funktion oder ohne Ergebnis (kein passender Filter bekannt) ist die Abweichung nur Text – keine „anzeigen“-Aktion,
   * ein Klick darauf öffnet die Tabelle wie ein Klick auf die Kennzahl.
   */
  highlightAction?: (key: string) => (() => void) | undefined;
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
  /** Abweichung mit Zahl > 0 (klickbar, wenn es einen passenden Filter gibt) */
  highlight?: { value: string; label: string; tone: Tone | undefined; onClick?: () => void };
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
  if (kpi && kpi.highlightFilter && k.highlight !== undefined) {
    if (k.highlight > 0) {
      view.highlight = {
        value: formatCount(k.highlight, k.highlightAtLeast), label: kpi.highlightLabel || '', tone: kpi.tone,
        onClick: props.highlightAction ? props.highlightAction(t.key) : undefined
      };
    } else {
      view.quiet = `0 ${kpi.highlightLabel || ''}`.trim();
    }
    return view;
  }
  const extra = props.extras && props.extras[t.key];
  if (extra && extra.value > 0) {
    view.highlight = { value: formatCount(extra.value, extra.atLeast), label: extra.label, tone: extra.tone, onClick: extra.onClick };
    return view;
  }
  view.quiet = 'Einträge gesamt';
  view.quietDefault = true;
  return view;
}

/**
 * Abweichung ohne Ziel (nur Text, lässt die Maus durch): Tooltip mit dem vollen Text über der ganzen Kennzahl,
 * auch wenn der Text gekürzt ist. Als aria-hidden-Fläche in der Schaltfläche – kein zusätzlicher title an ihr selbst,
 * der neben ihrem Namen noch einmal als Beschreibung vorgelesen würde. Ohne solche Abweichung: nichts.
 */
function staticTip(v: IKpiView): JSX.Element | null {
  const h = v.highlight;
  if (!h || h.onClick) {
    return null;
  }
  return <span className={styles.tipLayer} aria-hidden="true" title={`${v.table.title}: ${h.value} ${h.label}`.trim()} />;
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

/**
 * Abweichung: mit Ziel als Schaltfläche („… anzeigen“, öffnet die Tabelle gefiltert), sonst als ruhiger Text ohne Pfeil.
 * Der Text lässt Klicks durch – darunter liegt die Kennzahl, die die Tabelle ungefiltert öffnet; den Tooltip mit dem
 * vollen Text liefert deshalb die Kennzahl selbst (staticTip).
 * textInName: der Text steht schon im Namen der Kennzahl-Schaltfläche (Leiste) – dann für Screenreader ausgeblendet.
 */
const Highlight: React.FC<{ h: NonNullable<IKpiView['highlight']>; className: string; name: string; textInName?: boolean }> = ({ h, className, name, textInName }) => {
  const onClick = h.onClick;
  if (!onClick) {
    return (
      <span className={`${className} ${styles.kpiXStatic}`} aria-hidden={textInName ? true : undefined}>
        <StatusShape kind={shapeForTone(h.tone)} size={9} />
        <b className={toneClass(h.tone)}>{h.value}</b>
        <span className={styles.ellipsis}>{h.label}</span>
      </span>
    );
  }
  const title = `${name}: ${h.value} ${h.label} anzeigen`;
  return (
    <button type="button" className={className} onClick={e => { e.stopPropagation(); onClick(); }} title={title} aria-label={title}>
      <StatusShape kind={shapeForTone(h.tone)} size={9} />
      <b className={toneClass(h.tone)}>{h.value}</b>
      <span className={styles.ellipsis}>{h.label}</span>
      <Icon iconName="ChevronRightSmall" className={styles.kpiChevron} />
    </button>
  );
};

/**
 * Eingeklappte Kennzahlenleiste: eine schmale Leiste an derselben Stelle, damit das Ausklappen dort zu finden ist,
 * wo die Kennzahlen vorher standen (nur Layout „Leiste“).
 */
export const KpiFoldedBar: React.FC<{ onUnfold: () => void }> = ({ onUnfold }) => (
  <div className={`${styles.kpiBar} ${styles.kpiFolded}`} data-kpi-folded="1">
    <span className={styles.kpiFoldedText}><Icon iconName="BarChartVertical" />Kennzahlen eingeklappt</span>
    <button type="button" className={styles.kpiFold} onClick={onUnfold} title="Kennzahlen ausklappen (nur für Sie)" aria-expanded={false} data-kpi-unfold="1">
      <Icon iconName="ChevronDownSmall" />
      <span>Kennzahlen ausklappen</span>
    </button>
  </div>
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
                  aria-label={`${t.title}: ${v.loading ? 'wird geladen' : v.value}${v.highlight && !v.highlight.onClick ? `, ${v.highlight.value} ${v.highlight.label}` : ''}`}>
                  {v.loading
                    ? <span className={`${styles.skeleton} ${styles.kpiCellSkeleton}`} />
                    : <span className={styles.kpiCellValue}>{v.value}</span>}
                  {staticTip(v)}
                </button>
                {v.highlight && <Highlight h={v.highlight} className={styles.kpiCellX} name={t.title} textInName={true} />}
                {!v.highlight && v.quiet && !v.quietDefault && <span className={styles.kpiCellQuiet}>{v.quiet}</span>}
              </div>
            );
          })}
        </div>
        {onFold && (
          <button type="button" className={styles.kpiFold} onClick={onFold} title="Kennzahlen einklappen (nur für Sie)" aria-expanded={true} data-kpi-fold="1">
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
              {staticTip(v)}
            </button>
            {v.highlight
              ? <Highlight h={v.highlight} className={`${styles.kpiFoot} ${styles.kpiFootButton}`} name={t.title} />
              : <div className={styles.kpiFoot}>{!v.loading && <span>{v.quiet}</span>}</div>}
          </div>
        );
      })}
    </div>
  );
};
