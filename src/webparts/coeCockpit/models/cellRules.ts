import { IRecord } from './ITableConfig';

/**
 * Darstellungsregeln für einzelne Tabellenzellen (nur Anzeige – Filter, Suche und Export bleiben unverändert).
 */

/** Datumsspalten, die ab so vielen Tagen als „veraltet“ markiert werden (Sanduhr, Warnfarbe). */
export const STALE_DATE_FIELDS: { [field: string]: number } = {
  admin_applastlaunchedon: 90
};

/**
 * Besitzer-Spalte → Kennzeichen „verwaist“ derselben Tabelle. Ist der Datensatz verwaist, wird der (frühere) Besitzer
 * gedämpft angezeigt – der Name bleibt sichtbar, die Abweichung zeigt die Spalte „Verwaist“ als Chip.
 */
export const ORPHAN_OWNER: { [logicalName: string]: [string, string] } = {
  admin_app: ['_admin_appowner_value', 'cr5d5_appisorphaned'],
  admin_flow: ['_admin_derivedowner_value', 'cr5d5_flowisorphaned']
};

const ORPHAN_FLAG_BY_OWNER: { [ownerField: string]: string } = (() => {
  const out: { [f: string]: string } = {};
  Object.keys(ORPHAN_OWNER).forEach(k => { out[ORPHAN_OWNER[k][0]] = ORPHAN_OWNER[k][1]; });
  return out;
})();

function isYes(v: unknown): boolean {
  if (v === true) {
    return true;
  }
  const s = v === undefined || v === null ? '' : String(v).trim().toLowerCase();
  return s === 'yes' || s === 'ja' || s === 'true' || s === '1';
}

/** Ist die Person in dieser Besitzer-Spalte ein früherer Besitzer (Datensatz verwaist)? Fehlt das Kennzeichen: nein. */
export function isFormerOwner(record: IRecord, ownerField: string): boolean {
  const flag = ORPHAN_FLAG_BY_OWNER[ownerField];
  return !!flag && isYes(record[flag]);
}

/** Schwelle in Tagen, ab der ein Datum dieser Spalte als veraltet gilt (undefined = keine Regel). */
export function staleAfterDays(field: string): number | undefined {
  return Object.prototype.hasOwnProperty.call(STALE_DATE_FIELDS, field) ? STALE_DATE_FIELDS[field] : undefined;
}

/** Lookup-Spalten auf ein Environment (z. B. _admin_appenvironment_value) – dort steht der Environment-Typ als Kürzel. */
export const ENV_LOOKUP_FIELD = /^_admin_.*environment_value$/;

/**
 * Kürzel für den Environment-Typ (SKU oder formatierter Typ, deutsch oder englisch).
 * Produktion → „Prod“ (hervorgehoben), Developer → „Dev“, Sandbox, Trial/Testversion → „Trial“, Default, Teams; sonst keines.
 */
export function envTypeTag(type: string | undefined): { label: string; prod: boolean } | undefined {
  const t = (type || '').trim().toLowerCase();
  if (!t) {
    return undefined;
  }
  if (t === 'production' || t === 'produktion') {
    return { label: 'Prod', prod: true };
  }
  if (t === 'developer' || t === 'entwickler') {
    return { label: 'Dev', prod: false };
  }
  if (t === 'sandbox') {
    return { label: 'Sandbox', prod: false };
  }
  if (t === 'trial' || t === 'testversion' || t === 'subscriptionbasedtrial' || t === 'testversion (abo)') {
    return { label: 'Trial', prod: false };
  }
  if (t === 'default') {
    return { label: 'Default', prod: false };
  }
  if (t === 'teams' || t === 'microsoft teams') {
    return { label: 'Teams', prod: false };
  }
  return undefined;
}
