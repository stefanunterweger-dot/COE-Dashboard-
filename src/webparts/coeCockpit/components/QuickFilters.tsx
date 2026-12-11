import * as React from 'react';
import styles from './CoeCockpit.module.scss';
import { IColumnConfig, IRecord } from '../models/ITableConfig';
import { buildOptions, IColumnFilter } from '../utils/filters';
import { formatNumber } from '../utils/format';

/**
 * Schnellfilter als Reiter („Alle (579) | Produktion (120) | Sandbox (80) …“) für eine Spalte – ein Klick setzt den
 * normalen Spaltenfilter (Chip, „Alle zurücksetzen“, CSV und Auswahl verhalten sich wie gewohnt).
 * Die Anzahl je Wert berücksichtigt Suche und alle anderen Filter.
 */
export interface IQuickFilterProps {
  column: IColumnConfig;
  /** Datensätze nach Suche und allen anderen Spaltenfiltern (ohne den dieser Spalte) */
  records: IRecord[];
  filter: IColumnFilter | undefined;
  /** Beschriftung für leere Werte */
  emptyLabel?: string;
  onChange: (filter: IColumnFilter | undefined) => void;
}

export const QuickFilter: React.FC<IQuickFilterProps> = props => {
  // gezählt nur, wenn sich die Datensätze ändern (bei 18.000+ Flows nicht bei jedem Render)
  const counted = React.useMemo(() => buildOptions(props.records, props.column), [props.records, props.column.field, props.column.type]);
  const options = counted.slice();
  const chosen = props.filter && props.filter.values && props.filter.values.length ? props.filter.values : [];
  const single = chosen.length === 1 ? chosen[0] : undefined;
  // gewählter Wert, der nach anderen Filtern nicht mehr vorkommt: trotzdem zeigen (mit 0), damit man ihn wieder abwählen kann
  if (single !== undefined && !options.some(o => o.value === single)) {
    options.push({ value: single, label: single === '' ? '(leer)' : single, count: 0 });
  }
  const tab = (key: string, label: string, count: number, active: boolean, onClick: () => void): JSX.Element => (
    <button key={key} type="button" aria-pressed={active} className={`${styles.quickTab} ${active ? styles.quickTabActive : ''}`}
      onClick={onClick} data-quick-value={key}>
      {label} <span className={styles.quickCount}>({formatNumber(count)})</span>
    </button>
  );
  return (
    <div className={styles.quickTabs} role="group" aria-label={`Schnellfilter ${props.column.label}`} data-quick-field={props.column.field}>
      <span className={styles.quickLabel} aria-hidden="true">{props.column.label}</span>
      {tab('*', 'Alle', props.records.length, chosen.length === 0, () => props.onChange(undefined))}
      {options.map(o => tab(o.value, o.value === '' ? (props.emptyLabel || '(leer)') : o.label, o.count,
        single === o.value, () => props.onChange(single === o.value ? undefined : { values: [o.value] })))}
    </div>
  );
};
