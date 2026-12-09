import { ITableConfig } from './ITableConfig';

/**
 * Microsoft-Standard-Apps in der App-Liste ausblenden (Einstellung „Microsoft-Standard-Apps ausblenden“, Standard: an).
 *
 * Erkannt werden
 *  - Apps, deren Besitzer laut CoE „SYSTEM“ ist – von Microsoft automatisch installierte modellgesteuerte Apps wie
 *    „Dynamics 365 App for Outlook“ (in jedem Dynamics-Environment einmal);
 *  - bekannte Microsoft-Apps, die eine Person installiert hat und die daher einen echten Besitzer haben (z. B. „Kanalintegrationsframework“).
 * Der Filter wirkt direkt in der Dataverse-Abfrage – Liste, Kennzahlen, Zählungen und Suche bleiben stimmig.
 * In der Detailansicht eines Environments (Reiter „Apps“) bleiben alle Apps sichtbar.
 */

/** Platzhalter im OData-Filter: wird vom DataverseService durch „Besitzer ist nicht SYSTEM“ (IDs der SYSTEM-Maker) ersetzt. */
export const NOT_SYSTEM_OWNER_TOKEN = '@@notSystemOwner@@';

/** Bekannte Microsoft-Apps (Anzeigenamen, deutsch und englisch). */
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

/** OData-Filter: keine SYSTEM-Apps, keine bekannten Microsoft-Apps (Apps ohne Besitzer bzw. ohne Namen bleiben sichtbar). */
export function msAppsFilter(): string {
  const names = MS_APP_NAMES.map(n => `admin_displayname ne ${quote(n)}`).join(' and ');
  return `${NOT_SYSTEM_OWNER_TOKEN} and (admin_displayname eq null or (${names}))`;
}

/** Ersetzt den Platzhalter. ids = Maker-IDs mit Namen „SYSTEM“ (leer: nichts auszuschließen). */
export function resolveNotSystemOwner(filter: string, ids: string[]): string {
  const cond = ids.length
    ? `(_admin_appowner_value eq null or (${ids.map(id => `_admin_appowner_value ne ${id}`).join(' and ')}))`
    : '(_admin_appowner_value eq null or _admin_appowner_value ne null)';
  return filter.split(NOT_SYSTEM_OWNER_TOKEN).join(cond);
}

/** App-Tabellen des CoE (nicht in einer anderen Umgebung, nicht berechnet) um den Filter ergänzen. */
export function withMsAppsHidden(tables: ITableConfig[], hide: boolean): ITableConfig[] {
  if (!hide) {
    return tables;
  }
  return tables.map(t => (t.logicalName === 'admin_app' && !t.environmentUrl && !t.virtual
    ? { ...t, filter: t.filter && t.filter.trim() ? `(${t.filter.trim()}) and ${msAppsFilter()}` : msAppsFilter() }
    : t));
}

/** Ist eine App eine Microsoft-Standard-App? (für die Anzeige, z. B. Hinweis in der Detailansicht) */
export function isMsAppName(name: string): boolean {
  const n = (name || '').trim().toLowerCase();
  return MS_APP_NAMES.some(x => x.toLowerCase() === n);
}
