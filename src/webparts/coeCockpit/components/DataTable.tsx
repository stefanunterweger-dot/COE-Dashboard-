import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import styles from './CoeCockpit.module.scss';
import { IColumnConfig, IRecord, ISortConfig } from '../models/ITableConfig';
import { IColumnFilter, isFilterActive } from '../utils/filters';
import { formatNumber } from '../utils/format';
import { CellValue } from './Cells';
import { ColumnFilterCallout } from './ColumnFilterCallout';
import { DesignDensity, useDesign } from './DesignContext';

export interface IDataTableProps {
  columns: IColumnConfig[];
  records: IRecord[];
  idField: string;
  loading: boolean;
  /**
   * @deprecated Zeilenhöhe kommt aus dem Design-Kontext (useDesign().density) bzw. aus `density`.
   * Bleibt nur für ältere Aufrufer erhalten: wird verwendet, wenn weder `density` noch ein Kontext gesetzt ist.
   */
  compact?: boolean;
  /** Zeilenhöhe nur für diese Tabelle (sonst aus dem Design-Kontext): 32 / 40 / 44 px */
  density?: DesignDensity;
  sort: ISortConfig | undefined;
  filters: { [field: string]: IColumnFilter };
  themeVars: React.CSSProperties;
  /** Datensätze für die Filterwerte einer Spalte (Suche + alle anderen Filter). */
  getFilterSource: (field: string) => IRecord[];
  onSort: (field: string) => void;
  onSetSort: (field: string, desc: boolean) => void;
  onFilterChange: (field: string, filter: IColumnFilter | undefined) => void;
  onOpen: (record: IRecord) => void;
  /** Optionale Aktion je Zeile (Symbol-Schaltfläche vor dem Pfeil), z. B. „Maker verständigen“. */
  rowAction?: { icon: string; label: string; isDisabled?: (record: IRecord) => boolean; onClick: (record: IRecord) => void };
  /** Mehrfachauswahl für Sammel-Aktionen (Kontrollkästchen vor jeder Zeile) */
  selection?: {
    isSelected: (record: IRecord) => boolean;
    onToggle: (record: IRecord) => void;
    /** Kopfzeile: alle Zeilen dieser Seite an- bzw. abwählen */
    onTogglePage: (records: IRecord[], select: boolean) => void;
  };
}

const SKELETON_WIDTHS = [72, 55, 64, 40, 80, 48, 60, 52];

const DENSITY_CLASS: { [k in DesignDensity]: string } = {
  compact: styles.dens32,
  standard: styles.dens40,
  comfortable: styles.dens44
};

/**
 * Kontrollkästchen mit Trefferfläche 24 × 24 px. Das echte <input> liegt unsichtbar darüber (Tastatur, Screenreader,
 * Tests mit data-select-*), das Kästchen darunter folgt den Design-Farben (Rahmen --coe-check-border, gewählt = Bedienfarbe).
 */
const SelectBox: React.FC<{
  checked: boolean;
  indeterminate?: boolean;
  disabled?: boolean;
  label: string;
  onChange: () => void;
  data: { [attr: string]: string };
}> = ({ checked, indeterminate, disabled, label, onChange, data }) => {
  const ref = React.useRef<HTMLInputElement>(null);
  React.useEffect(() => {
    if (ref.current) {
      ref.current.indeterminate = !!indeterminate && !checked;
    }
  }, [indeterminate, checked]);
  return (
    <span className={styles.checkHit}>
      <input ref={ref} type="checkbox" className={styles.checkInput} aria-label={label} checked={checked} disabled={disabled} onChange={onChange} {...data} />
      <span className={styles.checkBox} aria-hidden="true">
        <svg viewBox="0 0 12 12" width="12" height="12" focusable="false">
          <path className={styles.checkMark} d="M2.6 6.3 4.9 8.5 9.4 3.6" />
          <rect className={styles.checkDash} x="2.5" y="5.25" width="7" height="1.5" rx="0.75" />
        </svg>
      </span>
    </span>
  );
};

export const DataTable: React.FC<IDataTableProps> = props => {
  const { columns, records, idField, loading, compact, sort, filters, themeVars, getFilterSource, onSort, onSetSort, onFilterChange, onOpen } = props;
  const design = useDesign();
  const density: DesignDensity = props.density || design.density || (compact ? 'compact' : 'comfortable');
  const [openFilter, setOpenFilter] = React.useState<{ field: string; target: HTMLElement } | undefined>(undefined);

  const onRowKey = (e: React.KeyboardEvent<HTMLTableRowElement>, r: IRecord): void => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      onOpen(r);
    }
  };

  const openColumn = openFilter ? columns.filter(c => c.field === openFilter.field)[0] : undefined;

  /** Maßstab der Balken-Spalten: größter Wert der angezeigten Seite */
  const barMax = React.useMemo(() => {
    const out: { [field: string]: number } = {};
    columns.forEach(c => {
      if (c.type === 'number' && c.display === 'bar') {
        let max = 0;
        records.forEach(r => {
          const n = Number(r[c.field]);
          if (!isNaN(n) && n > max) {
            max = n;
          }
        });
        out[c.field] = max;
      }
    });
    return out;
  }, [columns, records]);

  const sel = props.selection;
  const selectedOnPage = sel ? records.filter(r => sel.isSelected(r)).length : 0;
  const allOnPage = records.length > 0 && selectedOnPage === records.length;

  const tableClass = [
    styles.table,
    styles.dtable,
    DENSITY_CLASS[density] || styles.dens44,
    design.zebra ? styles.dZebra : ''
  ].filter(c => !!c).join(' ');

  return (
    <div className={`${styles.tableWrap} ${styles.dtableWrap}`}>
      <table className={tableClass}>
        <thead>
          <tr>
            {sel && (
              <th className={`${styles.th} ${styles.thAction} ${styles.thCheck}`} scope="col">
                <SelectBox
                  label="Alle Zeilen dieser Seite auswählen"
                  checked={allOnPage}
                  indeterminate={selectedOnPage > 0}
                  disabled={!records.length}
                  onChange={() => sel.onTogglePage(records, !allOnPage)}
                  data={{ 'data-select-page': '1' }}
                />
              </th>
            )}
            {props.rowAction && <th className={`${styles.th} ${styles.thAction}`} aria-label={props.rowAction.label} />}
            {columns.map(c => {
              const sorted = !!sort && sort.field === c.field;
              const ariaSort = sorted ? (sort && sort.desc ? 'descending' : 'ascending') : 'none';
              const filtered = isFilterActive(filters[c.field]);
              const isOpen = !!openFilter && openFilter.field === c.field;
              return (
                <th key={c.field} className={`${styles.th} ${c.type === 'number' ? styles.thNumeric : ''}`} aria-sort={ariaSort} scope="col">
                  <div className={styles.thInner}>
                    <button type="button" className={`${styles.thButton} ${sorted ? styles.thSorted : ''}`} onClick={() => onSort(c.field)} title={c.label}>
                      <span className={styles.ellipsis}>{c.label}</span>
                      <Icon className={styles.sortIcon} iconName={sorted && sort && sort.desc ? 'SortDown' : 'SortUp'} />
                    </button>
                    <button
                      type="button"
                      className={`${styles.thFilter} ${filtered ? styles.thFilterActive : ''} ${isOpen ? styles.thFilterOpen : ''}`}
                      title={filtered ? `Filter „${c.label}“ aktiv` : `Nach „${c.label}“ filtern`}
                      aria-label={`Filter ${c.label}`}
                      aria-haspopup="dialog"
                      aria-expanded={isOpen}
                      onClick={e => {
                        const el = e.currentTarget as HTMLElement;
                        setOpenFilter(isOpen ? undefined : { field: c.field, target: el });
                      }}
                    >
                      <Icon iconName={filtered ? 'FilterSolid' : 'Filter'} />
                    </button>
                  </div>
                </th>
              );
            })}
            <th className={`${styles.th} ${styles.thChevron}`} aria-label="Details" />
          </tr>
        </thead>
        <tbody>
          {loading && SKELETON_WIDTHS.map((w, i) => (
            <tr key={`sk${i}`}>
              {sel && <td className={`${styles.td} ${styles.tdCheck}`} />}
              {props.rowAction && <td className={styles.td} />}
              {columns.map((c, ci) => (
                <td key={c.field} className={styles.td}>
                  <span className={styles.skeleton} style={{ width: `${Math.max(30, (w + ci * 13) % 90)}%` }} />
                </td>
              ))}
              <td className={`${styles.td} ${styles.tdChevron}`} />
            </tr>
          ))}
          {!loading && records.map((r, i) => {
            const selected = !!sel && sel.isSelected(r);
            return (
              <tr
                key={String(r[idField] || i)}
                className={`${styles.row} ${selected ? styles.rowSelected : ''}`}
                tabIndex={0}
                aria-selected={sel ? selected : undefined}
                onClick={() => onOpen(r)}
                onKeyDown={e => onRowKey(e, r)}
              >
                {sel && (
                  <td
                    className={`${styles.td} ${styles.tdAction} ${styles.tdCheck}`}
                    onClick={e => {
                      e.stopPropagation();
                      // ganze Zelle ist Trefferfläche: Klick neben das Kästchen schaltet ebenfalls um
                      if (e.target === e.currentTarget) {
                        sel.onToggle(r);
                      }
                    }}
                    onKeyDown={e => e.stopPropagation()}
                  >
                    <SelectBox label="Zeile auswählen" checked={selected} onChange={() => sel.onToggle(r)} data={{ 'data-select-row': '1' }} />
                  </td>
                )}
                {props.rowAction && (() => {
                  const action = props.rowAction;
                  const disabled = !!action.isDisabled && action.isDisabled(r);
                  return (
                    <td className={`${styles.td} ${styles.tdAction}`}>
                      <button
                        type="button"
                        className={styles.rowActionButton}
                        title={disabled ? `${action.label} – keine E-Mail-Adresse vorhanden` : action.label}
                        aria-label={action.label}
                        disabled={disabled}
                        onClick={e => { e.stopPropagation(); action.onClick(r); }}
                        onKeyDown={e => e.stopPropagation()}
                      >
                        <Icon iconName="Mail" />
                      </button>
                    </td>
                  );
                })()}
                {columns.map(c => (
                  <td key={c.field} className={`${styles.td} ${c.type === 'number' ? styles.numeric : ''}`}>
                    <CellValue record={r} column={c} barMax={barMax[c.field]} />
                  </td>
                ))}
                <td className={`${styles.td} ${styles.tdChevron}`}>
                  <Icon iconName="ChevronRight" className={styles.chevron} />
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>

      {openFilter && openColumn && (
        <ColumnFilterCallout
          key={openFilter.field}
          column={openColumn}
          target={openFilter.target}
          filter={filters[openFilter.field]}
          records={getFilterSource(openFilter.field)}
          sort={sort}
          themeVars={themeVars}
          onApply={f => { onFilterChange(openFilter.field, f); setOpenFilter(undefined); }}
          onSort={desc => { onSetSort(openFilter.field, desc); setOpenFilter(undefined); }}
          onDismiss={() => setOpenFilter(undefined)}
        />
      )}
    </div>
  );
};

/** Seitenliste mit Lücken: 1 2 3 … 193 bzw. 1 … 50 51 52 … 193 (null = Lücke). */
export function pagerItems(page: number, pageCount: number): (number | null)[] {
  if (pageCount <= 0) {
    return [];
  }
  const last = pageCount - 1;
  const start = Math.max(0, Math.min(page - 1, last - 2));
  const end = Math.min(last, start + 2);
  const pages: number[] = [0];
  for (let p = start; p <= end; p++) {
    if (pages.indexOf(p) < 0) {
      pages.push(p);
    }
  }
  if (pages.indexOf(last) < 0) {
    pages.push(last);
  }
  const out: (number | null)[] = [];
  pages.forEach((p, i) => {
    const prev = i > 0 ? pages[i - 1] : -1;
    if (i > 0 && p - prev === 2) {
      out.push(prev + 1);
    } else if (i > 0 && p - prev > 2) {
      out.push(null);
    }
    out.push(p);
  });
  return out;
}

export interface ITableFooterProps {
  /** aktuelle Seite (ab 0) */
  page: number;
  pageCount: number;
  pageSize: number;
  pageSizes: number[];
  /** Einträge nach Suche und Filtern */
  total: number;
  onPage: (page: number) => void;
  onPageSize: (size: number) => void;
}

/** Fußzeile der Tabelle: „1–25 von 4 812 · Zeilen pro Seite [25]“ und Seitenwahl. */
export const TableFooter: React.FC<ITableFooterProps> = ({ page, pageCount, pageSize, pageSizes, total, onPage, onPageSize }) => {
  const from = total ? page * pageSize + 1 : 0;
  const to = Math.min(total, (page + 1) * pageSize);
  return (
    <div className={styles.footer}>
      <span className={styles.footerInfo}>
        {formatNumber(from)}–{formatNumber(to)} von <b>{formatNumber(total)}</b>
      </span>
      <span className={styles.footerSep} aria-hidden="true">·</span>
      <span className={styles.footerSize}>
        <span>Zeilen pro Seite</span>
        <Dropdown
          ariaLabel="Zeilen pro Seite"
          selectedKey={pageSize}
          options={pageSizes.map(n => ({ key: n, text: String(n) }))}
          onChange={(_e, o) => onPageSize(o ? Number(o.key) : pageSize)}
          styles={{
            root: { width: 72 },
            title: { height: 28, lineHeight: 26, borderRadius: 4, borderColor: 'var(--coe-input-border)' },
            caretDownWrapper: { height: 28, lineHeight: 28 }
          }}
        />
      </span>
      <span className={styles.grow} />
      <nav className={styles.pager} aria-label="Seiten">
        <button type="button" className={styles.pageButton} disabled={page <= 0} onClick={() => onPage(page - 1)} aria-label="Vorherige Seite" title="Vorherige Seite">
          <Icon iconName="ChevronLeft" />
        </button>
        {pagerItems(page, pageCount).map((p, i) => (p === null
          ? <span key={`gap${i}`} className={styles.pageGap} aria-hidden="true">…</span>
          : (
            <button key={p} type="button" className={`${styles.pageButton} ${p === page ? styles.pageButtonActive : ''}`} onClick={() => onPage(p)}
              aria-current={p === page ? 'page' : undefined} aria-label={`Seite ${p + 1}`}>
              {formatNumber(p + 1)}
            </button>
          )))}
        <button type="button" className={styles.pageButton} disabled={page >= pageCount - 1} onClick={() => onPage(page + 1)} aria-label="Nächste Seite" title="Nächste Seite">
          <Icon iconName="ChevronRight" />
        </button>
      </nav>
    </div>
  );
};
