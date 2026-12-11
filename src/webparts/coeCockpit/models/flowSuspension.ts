/**
 * Sperrgrund gesperrter Flows (CoE-Spalte admin_flowsuspensionreason, ab CoE Core 3.39; live: properties.flowSuspensionReason).
 * Leer bzw. „None“ = nicht gesperrt. Unbekannte Werte werden unverändert angezeigt.
 */
export const SUSPENSION_FIELD = 'admin_flowsuspensionreason';

export const SUSPENSION_REASONS: { [lowerValue: string]: { label: string; hint: string } } = {
  companydlpviolation: { label: 'DLP-Verstoß', hint: 'Der Flow verstößt gegen eine DLP-Richtlinie. Nach Behebung schaltet Microsoft ihn innerhalb von 7 Tagen automatisch wieder ein.' },
  alwaysfailingdetected: { label: 'Dauerhaft fehlgeschlagen', hint: 'Der Flow ist seit 14 Tagen bei jedem Lauf fehlgeschlagen. Ursache beheben (oft Verbindung oder Berechtigung) und wieder einschalten.' },
  allactionsfailingdetected: { label: 'Alle Aktionen schlagen fehl', hint: 'Alle Aktionen des Flows schlagen fehl. Verbindungen und Berechtigungen prüfen, dann wieder einschalten.' },
  nevertriggeringdetected: { label: '90 Tage nicht ausgelöst', hint: 'Der Trigger hat seit 90 Tagen nicht ausgelöst. Wird der Flow noch benötigt, einfach wieder einschalten.' },
  apicalloveragedetected: { label: 'Dauerhaft gedrosselt', hint: 'Der Flow überschreitet dauerhaft die Anforderungslimits. Flow anpassen bzw. Lizenz prüfen.' },
  billingconsumption: { label: 'Abrechnung/Verbrauch', hint: 'Gesperrt wegen Abrechnung bzw. Verbrauch (z. B. Abrechnungsplan oder Kapazität). Lizenzierung prüfen.' },
  billingconsumptionmissingrpalicense: { label: 'RPA-Lizenz fehlt', hint: 'Für den Desktop-Flow (RPA) fehlt die nötige Lizenz bzw. Kapazität.' }
};

/** Anzeige-Text (leer = nicht gesperrt bzw. kein Grund bekannt). */
export function suspensionLabel(raw: unknown): string {
  const v = String(raw === undefined || raw === null ? '' : raw).trim();
  if (!v || /^none$/i.test(v)) {
    return '';
  }
  const known = SUSPENSION_REASONS[v.toLowerCase()];
  return known ? known.label : v;
}

/** Erklärung zum Sperrgrund (leer, wenn unbekannt). */
export function suspensionHint(raw: unknown): string {
  const v = String(raw === undefined || raw === null ? '' : raw).trim().toLowerCase();
  return SUSPENSION_REASONS[v] ? SUSPENSION_REASONS[v].hint : '';
}
