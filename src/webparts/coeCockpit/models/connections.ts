import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IActionRequest } from './actions';
import { DataverseService } from '../services/DataverseService';

/**
 * Verbindungen (Connections) der Environments – live über die Admin-APIs, mit Nutzungsprüfung
 * (Flows, Apps, Solutions/Verbindungsreferenzen). Wird in 1.24.0 ausgebaut.
 */
export const CONNECTIONS_KEY = 'connections';

/** Environment, dessen Verbindungen geprüft werden. */
export interface IConnEnvRef {
  /** Power-Platform-Environment-ID (Name in den Admin-APIs, z. B. „Default-<Tenant>“ oder GUID) */
  envId: string;
  /** Dataverse-URL („“ = ohne Dataverse) */
  url: string;
  displayName: string;
  /** CoE-ID (admin_environmentid) zum Öffnen – optional */
  coeId?: string;
}

/**
 * Nutzung einer Verbindung:
 * unused = nirgends verwendet und älter als die Frist; used = in Flow/App/Solution verwendet;
 * recent = nirgends verwendet, aber jünger als die Frist; unknown = nicht sicher prüfbar (nie löschbar).
 */
export type ConnUsage = 'unused' | 'used' | 'recent' | 'unknown';

/** Ergebnis der Prüfung einer Verbindung. */
export interface IConnVerdict {
  /** Name der Verbindung (= connectionid in Verbindungsreferenzen) */
  name: string;
  /** Connector, z. B. „shared_office365“ (letzter Teil von properties.apiId, klein) */
  connector: string;
  displayName: string;
  status: ConnUsage;
  /** Lesbare Gründe, z. B. „Flow „Monatsbericht““, „Verbindungsreferenz cr_sp“, „Dataverse-Rolle fehlt“ */
  reasons: string[];
  /** Verbindung gibt es im Environment nicht (mehr) */
  missing?: boolean;
}

/**
 * Prüft die genannten Verbindungen eines Environments frisch (ohne Cache), so wie unmittelbar vor dem Löschen.
 * Unbekannte Namen kommen mit missing = true zurück. Nie „unused“, wenn eine Teilprüfung unvollständig war.
 * coe = CoE-Dataverse (Vorfilter für große Environments).
 */
export function verifyConnections(
  factory: AadHttpClientFactory, coe: DataverseService, env: IConnEnvRef, names: string[], inactiveMonths: number
): Promise<IConnVerdict[]> {
  return Promise.reject(new Error('Die Verbindungsprüfung ist noch nicht verfügbar.'));
}

/** Auftrag „Verbindung löschen“ (direkt über die Admin-API, siehe DirectActionService „conndelete“). */
export function connectionDeleteRequest(
  c: { name: string; connector: string; displayName: string; envId: string }, reason: string
): IActionRequest {
  return {
    action: 'conndelete',
    resourceType: 'connection',
    resourceId: c.name,
    coeRecordId: '',
    resourceName: c.displayName || c.name,
    environmentId: c.envId,
    targetName: c.connector,
    reason,
    param: { connector: c.connector, connection: c.name }
  };
}
