import { IActionSetupState } from '../services/ActionService';
import { IMailTemplateOverrides } from './mailTemplates';
import { IDesignSettings } from './design';
import { IAssetImage } from '../services/AssetService';

/** Alle Webpart-Eigenschaften, die im Bereich „Webpart-Einstellungen“ bearbeitet werden. */
export interface ISettingsValues {
  title: string;
  subtitle: string;
  environmentUrl: string;
  showOverview: boolean;
  showKpis: boolean;
  /** SharePoint-App-Leiste links ausblenden */
  hideAppBar: boolean;
  density: 'compact' | 'standard' | 'comfortable';
  pageSize: number;
  maxRecords: number;
  showDefaultEnvironment: boolean;
  defaultEnvironmentId: string;
  showDevEnvironments: boolean;
  /** Apps: Microsoft-Standard-Apps (Besitzer SYSTEM, bekannte Namen) ausblenden */
  hideMicrosoftApps: boolean;
  devEnvManagedField: string;
  showSecurity: boolean;
  showCopilotCredits: boolean;
  showPremium2027: boolean;
  showUserLicenses: boolean;
  showOrphans: boolean;
  /** Ansicht „Verbindungen“ (live, inkl. „Nicht mehr genutzt“) */
  showConnections: boolean;
  /** „Verlauf der Kennzahlen“ in der Übersicht (tägliche Momentaufnahme in einer SharePoint-Liste) */
  showKpiHistory: boolean;
  /** Ab wie vielen Monaten ohne Nutzung Solutions/Verbindungen als „nicht mehr genutzt“ gelten (Standard 8) */
  inactiveMonths: number;
  showLicenseOptimization: boolean;
  showStorage: boolean;
  showMessageCenter: boolean;
  showDlp: boolean;
  showPipelineHosts: boolean;
  showMyRoles: boolean;
  pipelinesHostUrl: string;
  /** Dataverse-URL des Platform hosts (persönliche Pipelines) – optional */
  platformHostUrl: string;
  notifyAutoSend: boolean;
  notifyTone: 'sie' | 'du';
  notifyReplyDays: number;
  notifyInfoUrl: string;
  notifyFeedbackUrl: string;
  notifyCc: string;
  notifySignature: string;
  /** Gepflegte Mail-Texte (nur Abweichungen vom Standard) */
  mailTemplates: IMailTemplateOverrides;
  showActions: boolean;
  actionsGroup: string;
  deleteRequiresStop: boolean;
  /** Flow ab 1.5.0.0 installiert: „Solution samt ungenutzten Komponenten löschen“ anbieten */
  purgeFlow: boolean;
  /** Design (Vorlage, Farben, Logo, Hintergründe, Form) */
  design: IDesignSettings;
}

export interface ISettingsOption { key: string | number; text: string }

/** Was das Webpart dem Einstellungsbereich mitgibt (Werte, Auswahllisten, Stand, Rückrufe). */
export interface IWebPartSettings {
  values: ISettingsValues;
  /** Auswahl „Default Environment“ (inkl. „automatisch“) */
  envOptions: ISettingsOption[];
  envStatus: string;
  /** Auswahl der Managed-Spalte (inkl. „automatisch“) */
  managedOptions: ISettingsOption[];
  managedInfo: string;
  /** Auswahl Pipelines-Host (inkl. „keine“) */
  hostOptions: ISettingsOption[];
  /** SharePoint-Gruppen der Website */
  groupOptions: ISettingsOption[];
  actionSetup?: IActionSetupState;
  actionBusy: string;
  actionMessage: string;
  tableCount: number;
  defaultInfoUrl: string;
  /** Werte übernehmen (wie eine Änderung im Eigenschaftenbereich). */
  onChange: (patch: Partial<ISettingsValues>) => void;
  /** Auswahllisten und Einrichtungsstand laden (beim Öffnen). */
  onLoad: () => void;
  onActionSetup: (kind: 'group' | 'list') => void;
  onOpenTableEditor: () => void;
  /** Klassischen SharePoint-Eigenschaftenbereich öffnen. */
  onOpenPropertyPane: () => void;
  /** Bild in „Websiteobjekte/CoE Cockpit“ hochladen – liefert die Adresse */
  onUploadImage?: (kind: string, file: File) => Promise<string>;
  /** Bereits hochgeladene Bilder */
  onListImages?: () => Promise<IAssetImage[]>;
}

/** Auswahl „Monate ohne Nutzung“ (Einstellungen) */
export const INACTIVE_MONTH_OPTIONS = [3, 6, 8, 12, 18, 24];
export const DEFAULT_INACTIVE_MONTHS = 8;
/** Größter zulässiger Wert für „Monate ohne Nutzung“ (auch per Seiten-/Webpart-Eigenschaft) */
export const MAX_INACTIVE_MONTHS = 60;
/** Gültiger Wert für „Monate ohne Nutzung“ (1–60, sonst Standard 8). */
export function inactiveMonthsOf(v: unknown): number {
  const n = Math.round(Number(v));
  return n >= 1 && n <= MAX_INACTIVE_MONTHS ? n : DEFAULT_INACTIVE_MONTHS;
}
