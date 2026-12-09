import { ITableConfig } from './ITableConfig';

/**
 * Microsoft-Standard-Apps in der App-Liste ausblenden (Einstellung „Microsoft-Standard-Apps ausblenden“, Standard: an).
 *
 * Erkannt werden
 *  - Apps, deren Besitzer laut CoE „SYSTEM“ ist – von Microsoft automatisch installierte modellgesteuerte Apps wie
 *    „Dynamics 365 App for Outlook“ (in jedem Dynamics-Environment einmal);
 *  - bekannte Microsoft-Apps, die eine Person installiert hat und die daher einen echten Besitzer haben (z. B. „Kanalintegrationsframework“) –
 *    nur modellgesteuerte Apps: eine eigene Canvas-App namens „Marketing“ o. ä. bleibt sichtbar.
 * Der Filter wirkt direkt in der Dataverse-Abfrage – Liste, Kennzahlen, Zählungen und Suche bleiben stimmig.
 * In der Detailansicht eines Environments (Reiter „Apps“) bleiben alle Apps sichtbar.
 */

/** Platzhalter im OData-Filter: wird vom DataverseService durch „Besitzer ist nicht SYSTEM“ (IDs der SYSTEM-Maker) ersetzt. */
export const NOT_SYSTEM_OWNER_TOKEN = '@@notSystemOwner@@';

/** App-Typ „modellgesteuert“ im CoE (admin_powerappstype) */
export const MODEL_DRIVEN_APP_TYPE = 597910001;

/** Bekannte Microsoft-Apps (Anzeigenamen, deutsch und englisch) – gelten nur für modellgesteuerte Apps. */
export const MS_APP_NAMES: string[] = [
  'Dynamics 365 App for Outlook',
  'Channel Integration Framework', 'Kanalintegrationsframework', 'Channel Integration Framework 2.0', 'Kanalintegrationsframework 2.0',
  'Solution Health Hub', 'Lösungsintegritätshub', 'Lösungsintegritäts-Hub',
  'Power Platform Environment Settings', 'Power Platform-Umgebungseinstellungen',
  'Power Pages Management', 'Power Pages-Verwaltung', 'Portal Management', 'Portalverwaltung',
  'Omnichannel Administration', 'Omnichannel-Verwaltung', 'Customer Service admin center', 'Customer Service Admin Center',
  'Customer Service Hub', 'Customer Service workspace', 'Customer Service-Arbeitsbereich', 'Sales Hub', 'Sales Insights',
  'Field Service', 'Field Service Mobile', 'Resource Scheduling', 'Ressourcenplanung', 'Project Operations', 'Marketing',
  'Customer Insights - Journeys', 'Dynamics 365 Customer Voice', 'Copilot Studio', 'Microsoft Copilot Studio',
  'AI Builder', 'Process Mining', 'Prozess-Mining', 'Power Automate', 'Dataverse Accelerator', 'Accessibility Insights'
];

function quote(s: string): string {
  return `'${s.replace(/'/g, "''")}'`;
}

/**
 * OData-Filter: keine SYSTEM-Apps, keine bekannten modellgesteuerten Microsoft-Apps (Apps ohne Besitzer, ohne Namen, ohne Typ oder
 * Canvas-Apps mit gleichem Namen bleiben sichtbar).
 */
export function msAppsFilter(): string {
  const names = MS_APP_NAMES.map(n => `admin_displayname ne ${quote(n)}`).join(' and ');
  return `${NOT_SYSTEM_OWNER_TOKEN} and (admin_displayname eq null or admin_powerappstype eq null or admin_powerappstype ne ${MODEL_DRIVEN_APP_TYPE} or (${names}))`;
}

/** Ersetzt den Platzhalter. ids = Maker-IDs mit Namen „SYSTEM“ (leer: nichts auszuschließen). */
export function resolveNotSystemOwner(filter: string, ids: string[]): string {
  const cond = ids.length
    ? `(_admin_appowner_value eq null or (${ids.map(id => `_admin_appowner_value ne ${id}`).join(' and ')}))`
    : '(_admin_appowner_value eq null or _admin_appowner_value ne null)';
  return filter.split(NOT_SYSTEM_OWNER_TOKEN).join(cond);
}

/** App-Tabellen des CoE (nicht in einer anderen Umgebung, nicht berechnet) um den Filter ergänzen. */
/** Tabellen, deren Filter der Umschalter „Microsoft-Apps ausblenden“ ändert (CoE-App-Inventar). */
export function isMsFilteredTable(t: ITableConfig): boolean {
  return t.logicalName === 'admin_app' && !t.environmentUrl && !t.virtual;
}

export function withMsAppsHidden(tables: ITableConfig[], hide: boolean): ITableConfig[] {
  if (!hide) {
    return tables;
  }
  return tables.map(t => (isMsFilteredTable(t)
    ? { ...t, filter: t.filter && t.filter.trim() ? `(${t.filter.trim()}) and ${msAppsFilter()}` : msAppsFilter() }
    : t));
}

/** Ist eine App eine Microsoft-Standard-App? (modellgesteuert und bekannter Name) */
export function isMsAppName(name: string, appType?: number | string): boolean {
  const n = (name || '').trim().toLowerCase();
  return String(appType) === String(MODEL_DRIVEN_APP_TYPE) && MS_APP_NAMES.some(x => x.toLowerCase() === n);
}
