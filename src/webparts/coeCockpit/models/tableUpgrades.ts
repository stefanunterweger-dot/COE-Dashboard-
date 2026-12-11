import { IColumnConfig, IRelatedConfig, ITableConfig, Tone } from './ITableConfig';
import { getDefaultTables } from './defaultTables';

/**
 * Neue Standardspalten und -reiter in bereits gespeicherte Tabellen-Einstellungen übernehmen.
 *
 * Ein Webpart speichert seine Tabellen beim ersten Einrichten in den Eigenschaften. Spalten, die später zum Standard dazukommen,
 * kämen dort sonst nie an. Jede Nachrüstung hat eine Stufe (schema); gespeichert wird die zuletzt angewendete Stufe – so wird
 * eine Spalte genau einmal ergänzt. Entfernt jemand sie danach bewusst (und speichert die Seite), kommt sie nicht wieder.
 * Eigene Tabellen, Reihenfolgen und Anpassungen bleiben unberührt; ergänzt wird nur, was in der Tabelle noch fehlt.
 */
export const TABLES_SCHEMA = 4;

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
  /** Farbtöne nachziehen – nur wenn der gespeicherte Wert noch dem alten Standard entspricht (eigene Anpassungen bleiben) */
  patchTones?: IToneUpgrade[];
}

interface IToneUpgrade {
  /** Spalte (Feldname); fehlt sie, gilt die Änderung dem Farbton der Kennzahl (kpi.tone) */
  field?: string;
  /** Wert in der statusMap der Spalte, z. B. „Ja“ */
  value?: string;
  /** alter Standard; undefined = die Spalte hatte bisher gar keine Farbzuordnung */
  from: Tone | undefined;
  to: Tone;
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
  { schema: 1, tableKey: 'ppusers', logicalName: 'admin_powerplatformuser', patchRelated: ['roles'] },
  // 1.23.0: neue Stufe „ernst“ (Raute) für verwaiste Apps/Flows; Quarantäne als kritisch kennzeichnen
  {
    schema: 2, tableKey: 'apps', logicalName: 'admin_app',
    patchTones: [
      { from: 'warning', to: 'serious' },
      { field: 'cr5d5_appisorphaned', value: 'Ja', from: 'warning', to: 'serious' },
      { field: 'admin_appisquarantined', value: 'Ja', from: undefined, to: 'danger' }
    ]
  },
  { schema: 2, tableKey: 'flows', logicalName: 'admin_flow', patchTones: [{ field: 'cr5d5_flowisorphaned', value: 'Ja', from: 'warning', to: 'serious' }] },
  // 1.25.1: „Zuletzt gelaufen“ (Flow Last Run On) in der Tabelle Flows
  { schema: 3, tableKey: 'flows', logicalName: 'admin_flow', columns: { fields: ['admin_flowlastrunon'], after: 'admin_flowmodifiedon' } },
  // 1.27.0: „Sperrgrund“ gesperrter Flows
  { schema: 4, tableKey: 'flows', logicalName: 'admin_flow', columns: { fields: ['admin_flowsuspensionreason'], after: 'admin_flowstate' } }
];

/** Farbton-Nachrüstung auf eine Tabelle anwenden (nur Werte, die noch dem alten Standard entsprechen). */
function applyTonePatches(table: ITableConfig, columns: IColumnConfig[], patches: IToneUpgrade[]): { table: ITableConfig; columns: IColumnConfig[] } {
  let t = table;
  let cols = columns;
  patches.forEach(p => {
    if (!p.field) {
      if (t.kpi && t.kpi.tone === p.from) {
        t = { ...t, kpi: { ...t.kpi, tone: p.to } };
      }
      return;
    }
    if (!p.value) {
      return;
    }
    const key = p.value;
    cols = cols.map(c => {
      if (c.field !== p.field) {
        return c;
      }
      const map = c.statusMap || {};
      const empty = Object.keys(map).length === 0;
      const current = map[key];
      const matches = p.from === undefined ? empty : current === p.from;
      return matches ? { ...c, statusMap: { ...map, [key]: p.to } } : c;
    });
  });
  return { table: t, columns: cols };
}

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
    let base: ITableConfig = table;
    steps.forEach(u => {
      if (u.patchTones) {
        const r = applyTonePatches(base, columns, u.patchTones);
        base = r.table;
        columns = r.columns;
      }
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
    return { ...base, columns, related };
  });
}
