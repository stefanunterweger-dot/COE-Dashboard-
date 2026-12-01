import { IColumnConfig, IRelatedConfig, ITableConfig } from './ITableConfig';
import { getDefaultTables } from './defaultTables';

/**
 * Neue Standardspalten und -reiter in bereits gespeicherte Tabellen-Einstellungen übernehmen.
 *
 * Ein Webpart speichert seine Tabellen beim ersten Einrichten in den Eigenschaften. Spalten, die später zum Standard dazukommen,
 * kämen dort sonst nie an. Jede Nachrüstung hat eine Stufe (schema); gespeichert wird die zuletzt angewendete Stufe – so wird
 * eine Spalte genau einmal ergänzt. Entfernt jemand sie danach bewusst (und speichert die Seite), kommt sie nicht wieder.
 * Eigene Tabellen, Reihenfolgen und Anpassungen bleiben unberührt; ergänzt wird nur, was in der Tabelle noch fehlt.
 */
export const TABLES_SCHEMA = 1;

interface IUpgrade {
  schema: number;
  /** Standardtabelle (Schlüssel) – Spalten/Reiter kommen aus deren aktueller Standarddefinition */
  tableKey: string;
  logicalName: string;
  /** Spalten (Feldnamen) und nach welchem Feld sie eingefügt werden (fehlt es, am Ende) */
  columns?: { fields: string[]; after?: string };
  /** Reiter der Detailansicht (Schlüssel) */
  related?: string[];
  /** vorhandene Reiter: „Datensatz öffnen über“ (openLookup) aus dem Standard übernehmen, wenn er fehlt */
  patchRelated?: string[];
}

const UPGRADES: IUpgrade[] = [
  // 1.22.1: Maker (Ersteller) bei Custom Connectors, Reiter „Custom Connectors“ beim Maker;
  // Zeilen in „Verwendet in Apps/Flows“, „Verbindungen“, „Freigegeben für“, „Zugriff auf“ und „Rollen“ öffnen App, Flow, Connector bzw. Benutzer
  {
    schema: 1, tableKey: 'connectors', logicalName: 'admin_connector',
    columns: { fields: ['_admin_maker_value', '_admin_environmentcustomconnector_value', 'admin_connectorcreatordisplayname', 'admin_connectorcreateddatetime'], after: 'admin_publisher' },
    patchRelated: ['usedapps', 'usedflows']
  },
  { schema: 1, tableKey: 'apps', logicalName: 'admin_app', patchRelated: ['shared', 'connections'] },
  { schema: 1, tableKey: 'flows', logicalName: 'admin_flow', patchRelated: ['shared', 'connections'] },
  { schema: 1, tableKey: 'makers', logicalName: 'admin_maker', related: ['connectors'], patchRelated: ['access'] },
  { schema: 1, tableKey: 'ppusers', logicalName: 'admin_powerplatformuser', patchRelated: ['roles'] }
];

/** Gespeicherte Tabellen auf die aktuelle Stufe bringen (from = zuletzt angewendete Stufe). Liefert neue Objekte, ändert nichts in place. */
export function upgradeTables(saved: ITableConfig[], from: number): ITableConfig[] {
  const pending = UPGRADES.filter(u => u.schema > from);
  if (!pending.length || !saved || !saved.length) {
    return saved;
  }
  const defaults = getDefaultTables();
  return saved.map(table => {
    const steps = pending.filter(u => u.tableKey === table.key && u.logicalName === table.logicalName);
    if (!steps.length) {
      return table;
    }
    const def = defaults.filter(d => d.key === table.key)[0];
    if (!def) {
      return table;
    }
    let columns: IColumnConfig[] = table.columns.slice();
    let related: IRelatedConfig[] = (table.related || []).slice();
    steps.forEach(u => {
      if (u.columns) {
        const add = u.columns.fields
          .filter(f => !columns.some(c => c.field === f))
          .map(f => def.columns.filter(c => c.field === f)[0])
          .filter(c => !!c);
        if (add.length) {
          const at = u.columns.after ? columns.map(c => c.field).indexOf(u.columns.after) : -1;
          columns = at >= 0 ? columns.slice(0, at + 1).concat(add, columns.slice(at + 1)) : columns.concat(add);
        }
      }
      (u.patchRelated || []).forEach(key => {
        const r = (def.related || []).filter(x => x.key === key)[0];
        if (r && r.openLookup) {
          related = related.map(x => (x.key === key && x.logicalName === r.logicalName && !x.openLookup ? { ...x, openLookup: r.openLookup } : x));
        }
      });
      (u.related || []).forEach(key => {
        const r = (def.related || []).filter(x => x.key === key)[0];
        if (r && !related.some(x => x.key === key)) {
          related = related.concat([r]);
        }
      });
    });
    return { ...table, columns, related };
  });
}
