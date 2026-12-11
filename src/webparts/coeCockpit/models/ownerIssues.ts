import { DataverseService } from '../services/DataverseService';
import { IRecord } from './ITableConfig';
import { IConnRow } from './connections';
import { inBatches, mailAddress } from './devEnvironments';
import { IOwnerGroup, groupByOwner } from './ownerMail';
import { SUSPENSION_FIELD, suspensionLabel } from './flowSuspension';
import { displayValue, isMailAddress } from '../utils/format';

/**
 * Daten für die Sammel-Mails je Besitzer:
 * - fehlerhafte Verbindungen (aus der Live-Prüfung der Ansicht „Verbindungen“)
 * - gesperrte Flows (frisch aus dem CoE geladen – nicht aus der Tabellenseite, die beim Ladelimit abgeschnitten sein kann)
 */

/** Verbindungsliste des Environments (dort lässt sich die Verbindung auswählen und neu anmelden). */
export function connectionsUrl(envId: string): string {
  return `https://make.powerapps.com/environments/${encodeURIComponent(envId)}/connections`;
}

export function connErrorGroups(rows: IConnRow[], connectorLabel: (c: string) => string): IOwnerGroup[] {
  return groupByOwner(rows,
    // echte Mail-Adresse vor dem Anmeldenamen (UPN und Mail können sich unterscheiden; Gast-UPNs mit #EXT# sind nicht zustellbar)
    r => ({ name: r.createdBy || r.createdByUpn || 'Unbekannt', email: [r.createdByMail || '', r.createdByUpn || ''].map(x => x.trim()).filter(x => isMailAddress(x) && !/#ext#/i.test(x))[0] || '' }),
    r => ({
      name: r.displayName || r.name,
      detail: connectorLabel(r.connector) + (r.stateText ? ` – ${r.stateText.length > 120 ? `${r.stateText.slice(0, 117)}…` : r.stateText}` : ''),
      environment: r.envName,
      openUrl: r.envId ? connectionsUrl(r.envId) : undefined
    }));
}

/** Höchstzahl gesperrter Flows, die geladen werden. */
export const SUSPENDED_MAX = 20000;

export interface ISuspendedResult {
  groups: IOwnerGroup[];
  flows: number;
  truncated: boolean;
  warnings: string[];
}

export async function loadSuspendedFlowGroups(service: DataverseService, max: number = SUSPENDED_MAX): Promise<ISuspendedResult> {
  const res = await service.getRecords({
    key: '_suspended', title: 'Gesperrte Flows', logicalName: 'admin_flow', icon: 'Flow', strictFilter: true,
    filter: "statecode eq 0 and admin_flowdeleted ne true and admin_flowstate eq 'Suspended'",
    columns: [
      { field: 'admin_displayname', label: 'Flow', type: 'title' },
      { field: '_admin_derivedowner_value', label: 'Besitzer', type: 'person' },
      { field: '_admin_flowcreator_value', label: 'Ersteller', type: 'person' },
      { field: '_admin_flowenvironment_value', label: 'Environment', type: 'text' },
      { field: 'admin_flowenvironmentid', label: 'Environment-ID', type: 'text' },
      { field: 'admin_flowidstring', label: 'Flow-ID', type: 'text' },
      { field: SUSPENSION_FIELD, label: 'Sperrgrund', type: 'text' },
      { field: 'admin_dlppoliciesviolated', label: 'DLP-Verstöße', type: 'text' }
    ]
  }, max);
  const flows = res.records;
  const ownerOf = (f: IRecord): string => String(f._admin_derivedowner_value || f._admin_flowcreator_value || '').toLowerCase();
  const ids: string[] = [];
  const seen: { [id: string]: boolean } = {};
  flows.forEach(f => { const id = ownerOf(f); if (id && !seen[id]) { seen[id] = true; ids.push(id); } });
  const makers: { [id: string]: { name: string; email: string } } = {};
  const failed: string[] = [];
  await inBatches(ids, async part => {
    const r = await service.getRecords({
      key: '_makers', title: 'Maker', logicalName: 'admin_maker', icon: 'People', strictFilter: true,
      filter: part.map(id => `admin_makerid eq ${id}`).join(' or '),
      columns: [
        { field: 'admin_displayname', label: 'Name', type: 'text' },
        { field: 'admin_useremail', label: 'E-Mail', type: 'text' },
        { field: 'admin_userprincipalname', label: 'UPN', type: 'text' }
      ]
    }, part.length).catch((e: Error) => { failed.push(e.message); return undefined; });
    (r ? r.records : []).forEach(m => {
      makers[String(m.admin_makerid || '').toLowerCase()] = { name: displayValue(m, 'admin_displayname'), email: mailAddress(m) };
    });
  });
  const groups = groupByOwner(flows,
    f => {
      const m = makers[ownerOf(f)];
      const fallback = displayValue(f, f._admin_derivedowner_value ? '_admin_derivedowner_value' : '_admin_flowcreator_value');
      return { name: (m && m.name) || fallback || 'Unbekannt', email: (m && m.email) || '' };
    },
    f => {
      const reason = suspensionLabel(f[SUSPENSION_FIELD]);
      const dlp = displayValue(f, 'admin_dlppoliciesviolated');
      const env = String(f.admin_flowenvironmentid || '');
      const id = String(f.admin_flowidstring || '');
      return {
        name: displayValue(f, 'admin_displayname') || id || 'Flow',
        detail: reason || (dlp ? 'DLP-Verstoß' : 'Grund unbekannt'),
        environment: displayValue(f, '_admin_flowenvironment_value'),
        openUrl: env && id ? `https://make.powerautomate.com/environments/${encodeURIComponent(env)}/flows/${encodeURIComponent(id)}/details` : undefined
      };
    });
  const warnings = res.warnings.slice();
  if (failed.length) {
    warnings.push(`Besitzer konnten nicht vollständig ermittelt werden (${failed.slice(0, 2).join('; ')}) – betroffene Flows erscheinen ohne E-Mail-Adresse.`);
  }
  return { groups, flows: flows.length, truncated: res.truncated, warnings };
}
