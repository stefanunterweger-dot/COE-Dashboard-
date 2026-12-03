import * as React from 'react';
import { AadHttpClientFactory, AadTokenProviderFactory } from '@microsoft/sp-http';
import { IActionItem } from '../models/actions';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionService } from '../services/DirectActionService';

export interface IConnectionsViewProps {
  /** CoE-Dataverse (Environments, Flows/Connectoren als Vorfilter) */
  service: DataverseService;
  /** Token für Admin-APIs und die Dataverse-Instanzen der Environments */
  factory: AadHttpClientFactory;
  /** Für die Rollenprüfung direkt vor dem Löschen */
  tokenFactory?: AadTokenProviderFactory;
  reloadKey: string;
  /** Monate ohne Änderung, ab denen eine ungenutzte Verbindung als „nicht mehr genutzt“ gilt */
  inactiveMonths: number;
  /** Schnellfilter beim Öffnen (Knopf in „Connectors“ = 'unused') – neu angewendet, wenn filterSeq sich ändert */
  initialFilter: 'unused' | 'all';
  filterSeq: number;
  /** Admin-Rolle aktiv (die Admin-APIs verlangen sie schon zum Lesen) */
  roleActive: boolean;
  /** Darf löschen (Gruppe + aktive Rolle + Aktionsliste) */
  canAct: boolean;
  /** Warum nicht (Hinweis) */
  actHint: string;
  actions: ActionService | undefined;
  direct: DirectActionService;
  requestedBy: string;
  /** Aktionsprotokoll (Sperre gegen doppelte Aufträge) */
  openActions?: IActionItem[];
  onActionsChanged: () => void;
  /** Environment im CoE öffnen (CoE-ID admin_environmentid) */
  onOpenEnvironment?: (coeEnvironmentId: string) => void;
}

export const ConnectionsView: React.FC<IConnectionsViewProps> = () => <div data-connections-view="1" />;
