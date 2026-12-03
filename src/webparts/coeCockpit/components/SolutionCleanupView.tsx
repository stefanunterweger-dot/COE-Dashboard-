import * as React from 'react';
import { AadHttpClientFactory, AadTokenProviderFactory } from '@microsoft/sp-http';
import { IActionItem } from '../models/actions';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionService } from '../services/DirectActionService';

export interface ISolutionCleanupViewProps {
  /** CoE-Dataverse (Kandidaten, Nutzung, Environments) */
  service: DataverseService;
  /** Token für die Dataverse-Instanzen der Environments (Vorschau und Löschen) und die Admin-APIs (Verbindungen) */
  factory: AadHttpClientFactory;
  tokenFactory?: AadTokenProviderFactory;
  maxRecords: number;
  reloadKey: string;
  /** Monate ohne Nutzung (Standard 8) */
  inactiveMonths: number;
  roleActive: boolean;
  canAct: boolean;
  actHint: string;
  actions: ActionService | undefined;
  direct: DirectActionService;
  requestedBy: string;
  openActions?: IActionItem[];
  onActionsChanged: () => void;
  /** Datensatz im CoE öffnen (z. B. admin_solution, admin_environment) */
  onOpen: (logicalName: string, id: string) => void;
  /** Zurück zu „Alle Solutions“ */
  onBack: () => void;
}

export const SolutionCleanupView: React.FC<ISolutionCleanupViewProps> = () => <div data-solution-cleanup="1" />;
