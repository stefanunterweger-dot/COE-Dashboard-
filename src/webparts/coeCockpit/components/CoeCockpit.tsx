import * as React from 'react';
import { ThemeProvider, PartialTheme } from '@fluentui/react';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { ActionButton, IButton, IconButton, DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { ContextualMenuItemType, IContextualMenuItem } from '@fluentui/react/lib/ContextualMenu';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { TooltipHost } from '@fluentui/react/lib/Tooltip';
import { Icon } from '@fluentui/react/lib/Icon';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { AadHttpClientFactory, AadTokenProviderFactory, MSGraphClientFactory, SPHttpClient } from '@microsoft/sp-http';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import styles from './CoeCockpit.module.scss';
import { IColumnConfig, IRecord, ISortConfig, ITableConfig } from '../models/ITableConfig';
import {
  DataverseError, DataverseService, environmentLinkId, findDefaultEnvironment, ICountResult, IEntityMeta, IEnvironmentInfo, normalizeDataverseUrl
} from '../services/DataverseService';
import { buildDefaultEnvironmentTables, DEFAULT_ENV_PREFIX, isDefaultEnvKey } from '../models/defaultEnvironment';
import { buildDevEnvTable, DEV_ENV_DEADLINES, DEV_ENV_KEY, DEV_FIELDS, loadAffectedEnvironments, NOTIFIED, RECOMMENDATION } from '../models/devEnvironments';
import { OVERVIEW_KEY } from '../models/overview';
import { buildPipelineTables, GROUP_ALM, PIPELINE_KEY_PREFIX } from '../models/pipelines';
import { OverviewView, quickFilterFor } from './OverviewView';
import { SECURITY_KEY, SecurityView } from './SecurityView';
import { TENANT_KEY, TenantSettingsView } from './TenantSettingsView';
import HelpView, { HELP_KEY, IHelpNavItem } from './HelpView';
import { GlobalSearch } from './GlobalSearch';
import { copyText, NotifyDialog } from './NotifyDialog';
import { BulkNotifyPanel, IBulkMailItem } from './BulkNotifyPanel';
import { buildOwnerIssueMail, IOwnerGroup, ownerLogKey, OwnerIssueKind } from '../models/ownerMail';
import { connErrorGroups, loadSuspendedFlowGroups } from '../models/ownerIssues';
import { MailService } from '../services/MailService';
import { describeEntry, INotifyLogMap, NotifyLogService, NotifyMethod } from '../services/NotifyLogService';
import { KpiHistoryService } from '../services/KpiHistoryService';
import { ActionService, IActionSetupState } from '../services/ActionService';
import { ACTION_GROUP, ACTION_GROUP_ORDER, DEFAULT_ACTION_GROUP, isDeletedInCoe, recentEnvAction, ACTION_ICON, ACTION_LABEL, ACTION_LOG_KEY, ActionCode, actionsFor, BULK_CODES, GROUP_COMMUNICATION, hasOpenRequest, IActionItem, itemsFor, resourceOf, withEnvActions } from '../models/actions';
import { BulkActionDialog } from './BulkActionDialog';
import { ActionDialog, IActionTarget } from './ActionDialog';
import { ActionLogView } from './ActionLogView';
import { CopilotCreditsView } from './CopilotCreditsView';
import { SolutionContents } from './SolutionContents';
import { SettingsPanel } from './SettingsPanel';
import { RoleBadge } from './RoleBadge';
import { MyRolesPanel } from './MyRolesPanel';
import { PremiumView } from './PremiumView';
import { PREMIUM_KEY, setBrowserCacheUser } from '../models/premiumLicensing';
import { IUsageTarget, UsageNotify, usageLogKey } from './UsageNotify';
import { usageSupported } from '../models/usageMail';
import { IWebPartSettings } from '../models/settings';
import { BILLING_KEY, CREDITS_KEY, GROUP_LICENSING } from '../models/copilotCredits';
import { USER_LICENSES_KEY } from '../models/userLicenses';
import { UserLicensesView } from './UserLicensesView';
import { ORPHANS_KEY } from '../models/orphans';
import { OrphansView } from './OrphansView';
import { CONNECTIONS_KEY, noteConnRole, stopConnJob } from '../models/connections';
import { ConnectionsView } from './ConnectionsView';
import { SolutionCleanupView } from './SolutionCleanupView';
import { EmptyEnvironmentsView } from './EmptyEnvironmentsView';
import { UnusedAgentsView } from './UnusedAgentsView';
import { inactiveMonthsOf } from '../models/settings';
import { LICENSE_OPT_KEY } from '../models/licenseOptimization';
import { LicenseOptimizationView } from './LicenseOptimizationView';
import { STORAGE_KEY } from '../models/storage';
import { StorageView } from './StorageView';
import { DLP_KEY } from '../models/dlp';
import { DlpView } from './DlpView';
import { dropHostScan, loadPipelineIndex, PIPELINES_KEY, readHostScan, resetPipelineCache } from '../models/pipelineHosts';
import { PipelinesView } from './PipelinesView';
import { MESSAGES_KEY, resetMessageCache } from '../models/messageCenter';
import { MessageCenterView } from './MessageCenterView';
import { PowerPlatformApiService, PPAPI_RESOURCE } from '../services/PowerPlatformApiService';
import { DirectActionService, FLOW_RESOURCE, POWERAPPS_RESOURCE } from '../services/DirectActionService';
import { checkAdminRole, IRoleStatus, refreshTokens, ROLE_GLOBAL_ADMIN, ROLE_PP_ADMIN } from '../services/RoleCheckService';
import { buildDeletedFlowsTable, GROUP_GOVERNANCE } from '../models/defaultTables';
import { INotifySettings } from '../models/notification';
import { copyCurrentLink, IViewState, readViewState, writeViewState } from '../utils/deepLink';
import {
  displayValue, downloadText, formatCount, formatNumber, formatTime, hostOf, isValidEnvironmentUrl, ppacEnvironmentUrl, sortValue, toCsv
} from '../utils/format';
import { describeFilter, IColumnFilter, isDateColumn, isFilterActive, matchesFilter } from '../utils/filters';
import { devEnvDeadline } from '../models/deadlines';
import { buildDesignTheme } from './themeVars';
import { AccentLine, firstNameOf, greetingFor, IDesignSettings } from '../models/design';
import { OebbLogo } from './OebbLogo';
import { StatusShape, shapeForTone } from './StatusShape';
import { DesignContext, DesignDensity, IDesignContext } from './DesignContext';
import { DataTable, TableFooter } from './DataTable';
import { IKpiState, KpiFoldedBar, KpiStrip, useKpiFolded } from './KpiStrip';
import { PendingRequestHint } from './PendingRequestHint';
import { RecordPanel } from './RecordPanel';
import { TableEditor } from './TableEditor';
import { QuickFilter } from './QuickFilters';

/** Schnellfilter-Reiter neben der Trefferzahl je Tabelle (nur Spalten, die in der Tabellenkonfiguration vorkommen) */
const QUICK_FILTERS: { [logicalName: string]: { field: string; emptyLabel?: string }[] } = {
  'admin_environment': [
    { field: 'admin_environmentsku', emptyLabel: 'Ohne Typ' },
    { field: 'admin_governanceprotectionlevel', emptyLabel: 'Ohne Angabe' }
  ],
  'admin_app': [
    { field: 'admin_powerappstype', emptyLabel: 'Ohne Typ' },
    { field: 'cr5d5_appisorphaned', emptyLabel: 'Ohne Angabe' }
  ],
  'admin_maker': [
    { field: 'admin_userisguest', emptyLabel: 'Ohne Angabe' },
    { field: 'admin_accountenabled', emptyLabel: 'Ohne Angabe' }
  ],
  'admin_connector': [
    { field: 'admin_tier', emptyLabel: 'Ohne Stufe' }
  ],
  'admin_solution': [
    { field: 'admin_solutionismanaged', emptyLabel: 'Ohne Angabe' }
  ],
  'admin_pva': [
    { field: 'admin_pvastate', emptyLabel: 'Ohne Status' }
  ],
  'admin_flow': [
    { field: 'admin_flowstate', emptyLabel: 'Ohne Status' },
    { field: 'cr5d5_flowisorphaned', emptyLabel: 'Ohne Angabe' }
  ]
};
import { withMsAppsHidden, isMsFilteredTable } from '../models/msApps';

export interface ICoeCockpitProps {
  instanceId: string;
  title: string;
  subtitle: string;
  environmentUrl: string;
  tables: ITableConfig[];
  pageSize: number;
  maxRecords: number;
  showKpis: boolean;
  density: 'compact' | 'standard' | 'comfortable';
  theme: IReadonlyTheme | undefined;
  /** Design aus den Webpart-Einstellungen (Logo, Farben, Hintergründe, Form) */
  design?: Partial<IDesignSettings>;
  isEditMode: boolean;
  editorRequest: number;
  aadHttpClientFactory: AadHttpClientFactory;
  /** Für die Prüfung der aktiven Admin-Rolle (PIM) aus dem Anmelde-Token. */
  aadTokenProviderFactory?: AadTokenProviderFactory;
  /** Für den Mailversand über Microsoft Graph (MSGraphClientV3). */
  msGraphClientFactory: MSGraphClientFactory;
  /** Für das gemeinsame Versandprotokoll (SharePoint-Liste auf dieser Website). */
  spHttpClient: SPHttpClient;
  webUrl: string;
  currentUser: { displayName: string; email: string };
  /** Entra-Tenant-ID (z. B. für „Freigabe für alle entfernen“) */
  tenantId?: string;
  showDefaultEnvironment: boolean;
  /** Leer = automatisch erkennen (Umgebungstyp „Default“). */
  defaultEnvironmentId: string;
  /** Optional: Dataverse-URL des Default Environments (für Solutions), sonst aus dem CoE-Inventar. */
  defaultEnvironmentDataverseUrl: string;
  /** Reiter „Betroffen ab 15.12.“ (nicht verwaltete Developer-Environments) anzeigen. */
  showDevEnvironments: boolean;
  /** Microsoft-Standard-Apps in der App-Liste ausblenden (Standard: an) */
  hideMicrosoftApps?: boolean;
  /** Übersicht (Dashboard) als Startseite anzeigen. */
  showOverview: boolean;
  /** Spalte mit dem Managed-Status im CoE-Inventar (leer = automatisch erkennen). */
  devEnvManagedField: string;
  /** Ansicht „Sicherheit & Freigaben“ anzeigen. */
  showSecurity: boolean;
  /** Ansichten „Copilot-Credits“ und „Abrechnungspläne“ (live über die Power Platform API) anzeigen. */
  showCopilotCredits: boolean;
  /** Auswertung „Betroffen ab Februar 2027“ (Premium-Lizenz in Managed Environments) anzeigen. */
  showPremium2027?: boolean;
  /** Ansicht „Lizenzen je Benutzer“ (live aus Microsoft Graph, Standard: an) */
  showUserLicenses?: boolean;
  /** SharePoint-App-Leiste links auf dieser Seite ausblenden (Standard: an) */
  hideAppBar?: boolean;
  /** „Verwaiste Ressourcen“ (Standard: an) */
  showOrphans?: boolean;
  /** Ansicht „Verbindungen“ (live) und Knopf in „Connectors“ */
  showConnections?: boolean;
  /** Übersicht: „Verlauf der Kennzahlen“ (Standard an) */
  showKpiHistory?: boolean;
  /** Monate ohne Nutzung, ab denen Solutions/Verbindungen als „nicht mehr genutzt“ gelten (Standard 8) */
  inactiveMonths?: number;
  /** „Lizenz-Optimierung“ (Standard: an) */
  showLicenseOptimization?: boolean;
  /** „Dataverse-Speicher“ (Standard: an) */
  showStorage?: boolean;
  /** „Was ändert Microsoft?“ (Standard: an) */
  showMessageCenter?: boolean;
  /** „DLP-Auswirkungsanalyse“ (Standard: an) */
  showDlp?: boolean;
  /** „Pipelines-Hosts“ – alle Pipelines-Hosts mit Pipelines und Environments (Standard: an) */
  showPipelineHosts?: boolean;
  /** „Meine Rollen“ – eigene PIM-Rollen im Cockpit aktivieren (Standard: an) */
  showMyRoles?: boolean;
  /** Dataverse-URL des Pipelines-Host-Environments (leer = ALM-Pipelines ausblenden). */
  pipelinesHostUrl: string;
  /** Dataverse-URL des Platform hosts (persönliche Pipelines der Maker) – optional */
  platformHostUrl?: string;
  /** Vorlage für die E-Mail an die Maker betroffener Developer-Environments. */
  notify: INotifySettings;
  /** Automatischen Versand über Microsoft Graph (Mail.Send) anbieten. */
  notifyAutoSend: boolean;
  /** Aktionen (Quarantäne, Löschen, Besitzer, Freigaben, Flows ein/aus) anbieten. */
  showActions: boolean;
  /** SharePoint-Gruppe, deren Mitglieder Aktionen auslösen dürfen. */
  actionsGroup: string;
  /** Löschen erst, wenn die App in Quarantäne bzw. der Flow ausgeschaltet ist. */
  deleteRequiresStop: boolean;
  /** Flow „CoE Cockpit | Aktion ausführen“ ab 1.5.0.0 installiert: „Solution samt ungenutzten Komponenten löschen“ anbieten */
  purgeFlow?: boolean;
  /** Ändert sich nach dem Einrichten von Gruppe/Liste in den Eigenschaften (Stand neu prüfen). */
  actionsVersion?: number;
  onTablesChanged: (tables: ITableConfig[]) => void;
  onConfigure: () => void;
  /** Werte und Rückrufe für den Bereich „Webpart-Einstellungen“ (nur im Bearbeitungsmodus angeboten). */
  settings?: IWebPartSettings;
  /** Zähler: erhöht sich, wenn der Bereich „Webpart-Einstellungen“ geöffnet werden soll (aus dem Eigenschaftenbereich). */
  settingsRequest?: number;
}

interface IDefaultEnvState {
  status: 'idle' | 'loading' | 'ready' | 'notfound' | 'error';
  env?: IEnvironmentInfo;
  error?: string;
}

interface ITableState {
  status: 'loading' | 'ready' | 'error';
  loadKey: string;
  records: IRecord[];
  /** true = Zwischenstand: weitere Seiten werden noch geladen. */
  partial?: boolean;
  meta?: IEntityMeta;
  warnings: string[];
  truncated?: boolean;
  error?: string;
  errorHint?: string;
  loadedAt?: Date;
}

function errorHint(e: unknown, table?: ITableConfig): string {
  const status = e instanceof DataverseError ? e.status : 0;
  const msg = e instanceof Error ? e.message : String(e);
  if (/AADSTS65001|consent|AADSTS500011|AADSTS50105/i.test(msg)) {
    return 'Die API-Berechtigung „Dynamics CRM – user_impersonation“ ist noch nicht genehmigt. Ein SharePoint-Admin muss sie im SharePoint Admin Center unter Erweitert → API-Zugriff freigeben.';
  }
  if (table && table.environmentUrl && (status === 401 || status === 403 || /privilege|prvRead|not a member|does not have/i.test(msg))) {
    return `Dein Konto hat in der Umgebung ${hostOf(table.environmentUrl)} keine Leserechte für „${table.title}“. ${ADMIN_ROLE_HINT}`;
  }
  if (status === 401 || status === 403 || /privilege|prvRead|not a member|does not have/i.test(msg)) {
    return 'Dein Konto hat in der CoE-Umgebung keine ausreichenden Leserechte. Benötigt wird eine Sicherheitsrolle mit Lesezugriff auf die CoE-Tabellen (z. B. „Power Platform Admin SR“).';
  }
  if (status === 404 || /Could not find|does not exist/i.test(msg)) {
    return 'Die Tabelle wurde in dieser Umgebung nicht gefunden. Prüfe den logischen Tabellennamen im Tabellen-Editor und die Umgebungs-URL.';
  }
  return 'Prüfe die Umgebungs-URL und ob die CoE-Umgebung erreichbar ist.';
}

/** Hinweis, wenn Daten außerhalb des CoE-Environments nicht gelesen werden dürfen. */
const ADMIN_ROLE_HINT = 'Diese Daten liegen nicht im CoE, sondern im jeweiligen Environment. Als Power-Platform-Admin: Rolle „Power Platform-Administrator“ in Entra PIM aktivieren und – falls nötig – im Power Platform Admin Center beim Environment unter „Mitgliedschaft“ → „Mich hinzufügen“ die Rolle „System Administrator“ übernehmen. Danach die Seite neu laden.';

/** Ergebnis der Zugriffsprüfung für Tabellen außerhalb des CoE-Environments. */
interface IAccessState {
  status: 'checking' | 'ok' | 'denied' | 'missing' | 'error';
  message?: string;
}

function accessStatus(e: unknown): IAccessState {
  const status = e instanceof DataverseError ? e.status : 0;
  const msg = e instanceof Error ? e.message : String(e);
  if (status === 401 || status === 403 || /privilege|prvRead|not a member|does not have|AADSTS/i.test(msg)) {
    return { status: 'denied', message: msg };
  }
  if (status === 404 || /Could not find|does not exist|Resource not found/i.test(msg)) {
    return { status: 'missing', message: msg };
  }
  return { status: 'error', message: msg };
}

function readHidden(storageKey: string): { [tableKey: string]: string[] } | undefined {
  try {
    const raw = window.localStorage.getItem(storageKey);
    return raw ? JSON.parse(raw) as { [tableKey: string]: string[] } : undefined;
  } catch {
    return undefined;
  }
}

function writeHidden(storageKey: string, value: { [tableKey: string]: string[] }): void {
  try {
    window.localStorage.setItem(storageKey, JSON.stringify(value));
  } catch {
    // Browser-Speicher nicht verfügbar – Spaltenauswahl gilt dann nur für diese Sitzung.
  }
}

const PAGE_SIZES = [10, 25, 50, 100];
/** Bereich für Tabellen ohne eigene Gruppe. */
const DEFAULT_GROUP = 'Inventar';
/** Felder für die Aktionen je Tabelle (werden für den geöffneten Datensatz direkt nachgeladen). */
const ACTION_FIELDS: { [logicalName: string]: string[] } = {
  admin_app: ['admin_appid', 'admin_appenvironmentid', 'admin_issolutionapp', 'admin_appisquarantined', 'admin_quarantineapp', 'admin_appdeleted', 'admin_powerappstype',
    'admin_appsharedwithtenant'],
  admin_flow: ['admin_flowid', 'admin_flowidstring', 'admin_flowenvironmentid', 'admin_issolutionflow', 'admin_flowstate', 'admin_flowdeleted', 'admin_flowdeletedon'],
  admin_solution: ['admin_solutionid', 'admin_solutionenvtobjectguidstring', 'admin_solutionenvtguid', 'admin_solutionismanaged', 'admin_solutiondeleted', 'admin_name',
    'admin_solutiondisplayname', 'admin_solutionpublisher', '_admin_solutionenvironment_value'],
  admin_environment: ['admin_environmentid', 'admin_environmentname', 'admin_environmentsku', 'admin_environmenttype', 'admin_governanceprotectionlevel',
    'admin_environmentruntimestate', 'admin_environmentcdsinstanceurl', 'admin_environmentdeleted', 'modifiedon']
};
/** Bereich für die Übersicht (Startseite). */
const START_GROUP = 'Start';
/** Bereich für berechnete Ansichten (Default Environment, Betroffen ab 15.12.). */
const ANALYSIS_GROUP = 'Auswertungen';
const HELP_GROUP = 'Hilfe';
/** Ab so vielen Einträgen wird statt der Reiterzeile die Seitenleiste verwendet. */
const MAX_TABS = 7;
/** Unter dieser Breite (px) wird die schmale Darstellung verwendet. */
const NARROW_WIDTH = 860;
const COLLATOR = new Intl.Collator('de', { numeric: true, sensitivity: 'base' });
const NO_RECORDS: IRecord[] = [];

/** Spalten „Maker verständigt / am / von“ aus dem gemeinsamen Versandprotokoll ergänzen. */
function withNotifyInfo(r: IRecord, log: INotifyLogMap): IRecord {
  const e = log[String(r.admin_environmentid || '').toLowerCase()];
  return { ...r, [DEV_FIELDS.notified]: e ? NOTIFIED.yes : NOTIFIED.no, [DEV_FIELDS.notifiedOn]: e ? e.at : null, [DEV_FIELDS.notifiedBy]: e ? e.by : '' };
}

const CoeCockpit: React.FC<ICoeCockpitProps> = props => {
  const { theme, isEditMode, showKpis, maxRecords } = props;
  /** Microsoft-Standard-Apps (Besitzer SYSTEM, bekannte Microsoft-Apps) ausblenden – Einstellung, in der Ansicht vorübergehend einblendbar */
  const [msAppsShown, setMsAppsShown] = React.useState<boolean>(false);
  const hideMsApps = props.hideMicrosoftApps !== false && !msAppsShown;
  const tables = React.useMemo(() => withMsAppsHidden(props.tables, hideMsApps), [props.tables, hideMsApps]);
  const designTheme = React.useMemo(() => buildDesignTheme(theme, props.design), [theme, props.design]);
  const themeVars = designTheme.vars;
  const design = designTheme.design;
  const look = designTheme.look;
  // Logo, das nicht geladen werden kann (z. B. keine Leserechte), nicht als kaputtes Bild zeigen
  const [logoFailed, setLogoFailed] = React.useState<string>('');
  const envValid = isValidEnvironmentUrl(props.environmentUrl);
  // Browser-Zwischenspeicher (Lizenzen, Februar-Auswertung) je angemeldeter Person trennen
  setBrowserCacheUser(props.currentUser.email || props.currentUser.displayName);

  const coeService = React.useMemo(
    () => (envValid ? new DataverseService(props.aadHttpClientFactory, props.environmentUrl) : undefined),
    [envValid, props.environmentUrl, props.aadHttpClientFactory]
  );
  /**
   * Zugang zum CoE-Dataverse (Lesen der Inventar-Tabellen). Ohne diesen Zugang zeigt das Cockpit nichts an –
   * auch nicht die Teile aus SharePoint (Aktionsprotokoll) oder Graph; Rechte auf die SharePoint-Seite allein reichen nicht.
   */
  const [coeAccess, setCoeAccess] = React.useState<{ status: 'checking' | 'ok' | 'denied' | 'missing' | 'error'; message?: string }>({ status: 'checking' });
  const [accessTick, setAccessTick] = React.useState<number>(0);
  React.useEffect(() => {
    if (!coeService) {
      return;
    }
    let alive = true;
    setCoeAccess({ status: 'checking' });
    coeService.checkReadAccess().then(r => { if (alive) { setCoeAccess(r); } }, (e: unknown) => {
      if (alive) {
        setCoeAccess({ status: 'error', message: e instanceof Error ? e.message : String(e) });
      }
    });
    return () => { alive = false; };
  }, [coeService, accessTick]);
  const hasCoeAccess = !!coeService && coeAccess.status === 'ok';
  /** Erst nach bestätigtem Lesezugriff gesetzt – alle Ladevorgänge hängen daran, ohne Zugang wird nichts geladen. */
  const service = hasCoeAccess ? coeService : undefined;

  const servicesRef = React.useRef<{ [url: string]: DataverseService }>({});
  /** Zuletzt angeforderter Ladeschlüssel je Tabelle (verhindert veraltete Ergebnisse). */
  const requestedRef = React.useRef<{ [tableKey: string]: string }>({});
  const mountedRef = React.useRef<boolean>(true);
  /** Ansicht aus einem geteilten Link (#coe=…) – wird beim Start einmal übernommen. */
  const initialViewRef = React.useRef<IViewState | undefined>(readViewState());
  const [activeKey, setActiveKey] = React.useState<string | undefined>(
    (initialViewRef.current && initialViewRef.current.t) || (props.showOverview ? OVERVIEW_KEY : tables.length ? tables[0].key : undefined)
  );
  /** Filter/Suche, die beim nächsten Reiterwechsel gesetzt werden (Klick in der Übersicht, geteilter Link). */
  const pendingFiltersRef = React.useRef<{ [field: string]: IColumnFilter } | undefined>(initialViewRef.current && initialViewRef.current.f);
  const pendingSearchRef = React.useRef<string | undefined>(initialViewRef.current && initialViewRef.current.q);
  const [linkCopied, setLinkCopied] = React.useState<boolean>(false);
  /** Bereich, aus dem die Hilfe geöffnet wurde – dort springt die Hilfe hin */
  const [helpFrom, setHelpFrom] = React.useState<string | undefined>(undefined);
  const openHelp = (from?: string): void => {
    // Unterseiten des Default Environments gehören zum Navigationspunkt „_default“
    const area = from && isDefaultEnvKey(from) ? '_default' : from;
    setHelpFrom(area && area !== HELP_KEY ? area : undefined);
    setActiveKey(HELP_KEY);
  };
  // Breite des Webparts messen: schmale Abschnitte/Handy bekommen die Klasse „narrow“
  // (CSS-Container-Abfragen werden vom SPFx-Build entfernt, daher per Script)
  const rootRef = React.useRef<HTMLElement>(null);
  const [narrow, setNarrow] = React.useState<boolean>(false);
  /** Breitenklasse für den Kopf: l < 1180 px, m < 1024 px (Untertitel und Host werden ausgeblendet) */
  const [wide, setWide] = React.useState<'' | 'l' | 'm'>('');
  React.useEffect(() => {
    const el = rootRef.current;
    if (!el) {
      return;
    }
    const update = (): void => {
      const w = el.getBoundingClientRect().width;
      setNarrow(w < NARROW_WIDTH);
      setWide(w < 1024 ? 'm' : w < 1180 ? 'l' : '');
    };
    update();
    const RO = (window as unknown as { ResizeObserver?: new (cb: () => void) => { observe: (e: Element) => void; disconnect: () => void } }).ResizeObserver;
    if (RO) {
      const ro = new RO(update);
      ro.observe(el);
      return () => ro.disconnect();
    }
    window.addEventListener('resize', update);
    return () => window.removeEventListener('resize', update);
  }, []);
  const [lastDefaultKey, setLastDefaultKey] = React.useState<string>(`${DEFAULT_ENV_PREFIX}apps`);
  const [defaultEnv, setDefaultEnv] = React.useState<IDefaultEnvState>({ status: 'idle' });
  const [data, setData] = React.useState<{ [key: string]: ITableState }>({});
  const [kpis, setKpis] = React.useState<{ [key: string]: IKpiState }>({});
  const [reloadTick, setReloadTick] = React.useState<number>(0);
  /**
   * Nur ausdrückliches „Aktualisieren“ (nicht nach Aktionen oder PIM-Wechsel): die Graph-lastigen Ansichten (Februar-Auswertung,
   * Lizenzen, Message Center) rechnen nur dann neu – das Graph-Kontingent teilen sich alle SPFx-Lösungen des Tenants.
   */
  const [refreshTick, setRefreshTick] = React.useState<number>(0);
  /** Rolle wurde aktiv bzw. ist abgelaufen: Ansichten mit „Zugriff verweigert“ bzw. rollenabhängigen Teilen neu laden (keine Graph-Großabfragen) */
  const [roleTick, setRoleTick] = React.useState<number>(0);
  /** Zeitpunkt des letzten „Aktualisieren“ (0 = noch nie) – gespeicherte Stände, die älter sind, werden neu geladen */
  const [refreshAt, setRefreshAt] = React.useState<number>(0);
  const refreshEverything = (): void => {
    resetMessageCache();
    setRefreshAt(Date.now());
    setReloadTick(t => t + 1);
    setRefreshTick(t => t + 1);
  };
  const ppApi = React.useMemo(() => new PowerPlatformApiService(props.aadHttpClientFactory), [props.aadHttpClientFactory]);
  const [search, setSearch] = React.useState<string>('');
  const [filters, setFilters] = React.useState<{ [field: string]: IColumnFilter }>({});
  const [sort, setSort] = React.useState<ISortConfig | undefined>(undefined);
  const [page, setPage] = React.useState<number>(0);
  const [pageSize, setPageSize] = React.useState<number>(props.pageSize || 25);
  /** Zeilenhöhe: Vorgabe der Seite, je Person überschreibbar (im Browser gemerkt) */
  const densityKey = `coe-cockpit:density:${props.instanceId}`;
  const [densityOverride, setDensityOverride] = React.useState<DesignDensity | undefined>(() => {
    try {
      const v = window.localStorage.getItem(densityKey);
      return v === 'compact' || v === 'standard' || v === 'comfortable' ? v : undefined;
    } catch {
      return undefined;
    }
  });
  const density: DesignDensity = densityOverride || props.density || 'comfortable';
  const compact = density === 'compact';
  /** Kennzahlenleiste eingeklappt (je Person im Browser gemerkt) */
  const [kpiFolded, setKpiFolded] = useKpiFolded(props.instanceId);
  /**
   * Tastaturfokus nach dem Ein-/Ausklappen der Kennzahlen: die gedrückte Schaltfläche verschwindet, der Fokus geht zur
   * Gegen-Schaltfläche an derselben Stelle („Einklappen“ in der Leiste bzw. „Kennzahlen ausklappen“ in der schmalen Leiste)
   */
  const kpiFocusRef = React.useRef<'fold' | 'unfold' | undefined>(undefined);
  React.useEffect(() => {
    const target = kpiFocusRef.current;
    kpiFocusRef.current = undefined;
    if (target) {
      const el = rootRef.current && rootRef.current.querySelector<HTMLElement>(target === 'fold' ? '[data-kpi-unfold]' : '[data-kpi-fold]');
      if (el) {
        el.focus();
      }
    }
  }, [kpiFolded]);
  /** „Aktionen für Auswahl“ in der Auswahlleiste (Fokusziel nach „Alle … auswählen“) */
  const bulkActionsRef = React.useRef<IButton>(null);
  /** Fokus erst nach dem nächsten Aufbau setzen (das Ziel entsteht bzw. bleibt erst nach der Zustandsänderung). */
  const focusLater = (fn: () => void): void => {
    window.setTimeout(fn, 0);
  };
  /** Seitenleiste eingeklappt (je Person im Browser gemerkt) */
  const navFoldKey = `coe-cockpit:nav:${props.instanceId}`;
  const [navFolded, setNavFolded] = React.useState<boolean>(() => {
    try {
      return window.localStorage.getItem(navFoldKey) === '1';
    } catch {
      return false;
    }
  });
  const toggleNavFold = (): void => {
    const next = !navFolded;
    setNavFolded(next);
    try {
      window.localStorage.setItem(navFoldKey, next ? '1' : '0');
    } catch {
      // ohne Browser-Speicher nur für diesen Besuch
    }
  };
  const chooseDensity = (v: DesignDensity | undefined): void => {
    setDensityOverride(v);
    try {
      if (v) {
        window.localStorage.setItem(densityKey, v);
      } else {
        window.localStorage.removeItem(densityKey);
      }
    } catch {
      // ohne Browser-Speicher gilt die Vorgabe der Seite
    }
  };
  /** Darstellung für Tabellen, Zellen, Kennzahlen und Übersicht (Farben kommen über CSS-Variablen) */
  const designCtx = React.useMemo<IDesignContext>(() => ({
    statusStyle: design.statusStyle,
    zebra: design.zebra,
    density,
    kpiLayout: design.kpiLayout,
    overviewHero: design.overviewHero,
    workspace: look.workspace
  }), [design.statusStyle, design.zebra, density, design.kpiLayout, design.overviewHero, look.workspace]);
  /** Geöffnete Datensätze (Detailansicht); mehrere = durchgeklickt, „Zurück“ führt zum vorherigen. */
  const [panelStack, setPanelStack] = React.useState<{ table: ITableConfig; record: IRecord; meta?: IEntityMeta }[]>([]);
  const panel = panelStack.length ? panelStack[panelStack.length - 1] : undefined;
  /**
   * Felder, die die Aktionen brauchen (Solution-Kennzeichen, Quarantäne, Flow-Status, IDs). Sie werden für den geöffneten
   * Datensatz immer direkt geladen – unabhängig davon, ob sie in den (evtl. älteren) gespeicherten Tabelleneinstellungen stehen.
   */
  const [actionExtra, setActionExtra] = React.useState<{ [key: string]: IRecord }>({});
  const [actionExtraTick, setActionExtraTick] = React.useState<number>(0);
  const actionExtraKey = panel && ACTION_FIELDS[panel.table.logicalName] && !panel.table.environmentUrl && !panel.table.virtual
    ? `${panel.table.logicalName}:${String(panel.record[(panel.meta && panel.meta.primaryId) || `${panel.table.logicalName}id`] || '')}`
    : '';
  const actionExtraPending = !!actionExtraKey && !actionExtra[actionExtraKey];
  /** Datensatz für die Aktionen: Listenzeile + direkt geladene Aktionsfelder. */
  const actionRecord = (): IRecord | undefined => (panel ? { ...panel.record, ...(actionExtraKey ? actionExtra[actionExtraKey] || {} : {}) } : undefined);
  const [editorOpen, setEditorOpen] = React.useState<boolean>(false);
  const [settingsOpen, setSettingsOpen] = React.useState<boolean>(false);
  /** „Eigenschaften öffnen“: übersichtliche Webpart-Einstellungen, sonst der SharePoint-Eigenschaftenbereich. */
  const openSettings = (): void => (props.settings ? setSettingsOpen(true) : props.onConfigure());
  /** Environment, für das die E-Mail an die Maker vorbereitet wird. */
  const [notifyRecord, setNotifyRecord] = React.useState<IRecord | undefined>(undefined);
  /** Komponente, deren Besitzer nach der Verwendung gefragt wird („Nachfrage Verwendung“). */
  const [usageTarget, setUsageTarget] = React.useState<IUsageTarget | undefined>(undefined);
  const [addressesCopied, setAddressesCopied] = React.useState<string>('');
  /** Environments für den Serienversand (Panel offen, solange gesetzt). */
  const [bulkRecords, setBulkRecords] = React.useState<IRecord[] | undefined>(undefined);
  /** Sammel-Mails je Besitzer (fehlerhafte Verbindungen, gesperrte Flows) */
  const [ownerMail, setOwnerMail] = React.useState<{ items: IBulkMailItem[]; headerText: string; intro: string } | undefined>(undefined);
  const [ownerMailBusy, setOwnerMailBusy] = React.useState<boolean>(false);
  const [ownerMailNote, setOwnerMailNote] = React.useState<{ type: 'warning' | 'error'; text: string } | undefined>(undefined);
  const mailService = React.useMemo(
    () => (props.notifyAutoSend ? new MailService(props.aadHttpClientFactory) : undefined),
    [props.notifyAutoSend, props.aadHttpClientFactory]
  );
  // Farbe für E-Mails und Mail-Vorschau: Bedienfarbe der hellen Arbeitsfläche (nie die aufgehellte Nacht-Variante)
  const accentColor = design.accent || (theme && theme.palette && theme.palette.themePrimary) || '#0f6cbd';
  // Cockpit-Aktionen (Aufträge in der SharePoint-Liste, ausgeführt von einem Flow)
  const actionService = React.useMemo(
    // Auch bei ausgeschalteten Aktionen nötig: Mitgliedschaft in der Gruppe entscheidet über alle Aktions-Schaltflächen
    // Erst mit Zugang zum CoE-Dataverse – sonst würde das Protokoll allein mit SharePoint-Rechten geladen
    () => (hasCoeAccess && props.spHttpClient && props.webUrl ? new ActionService(props.spHttpClient, props.webUrl) : undefined),
    [hasCoeAccess, props.spHttpClient, props.webUrl]
  );
  const [actionSetup, setActionSetup] = React.useState<IActionSetupState | undefined>(undefined);
  const [actionItems, setActionItems] = React.useState<IActionItem[] | undefined>(undefined);
  const [actionLoading, setActionLoading] = React.useState<boolean>(false);
  const [actionProblem, setActionProblem] = React.useState<string>('');
  const [actionTarget, setActionTarget] = React.useState<IActionTarget | undefined>(undefined);
  /** Zähler je Öffnen des Aktionsdialogs – neuer key = frischer Dialog (keine alten Freigaben/Antworten) */
  const [actionSeq, setActionSeq] = React.useState<number>(0);
  /**
   * Protokolleinträge „deaktivieren/aktivieren“ je Environment (für die 30-Tage-Regel beim Löschen) – gezielt gelesen,
   * weil die allgemeine Liste nur die neuesten Einträge enthält. null = nicht lesbar.
   */
  const [envHistory, setEnvHistory] = React.useState<{ [envId: string]: IActionItem[] | null }>({});
  const [envHistoryTick, setEnvHistoryTick] = React.useState<number>(0);
  /** Mehrfachauswahl in der Tabelle (Sammel-Aktionen) und der offene Sammel-Dialog */
  const [bulkSel, setBulkSel] = React.useState<{ [id: string]: true }>({});
  /** Solutions: eigene Ansicht „Ohne gültigen Besitzer“ statt der Tabelle */
  const [solutionCleanup, setSolutionCleanup] = React.useState(false);
  /** Environments: „Leere Environments“, Agents: „Ohne Nutzung“ statt der Tabelle */
  const [subView, setSubView] = React.useState<'' | 'emptyEnvs' | 'unusedAgents'>('');
  /** Verbindungen: Schnellfilter beim Öffnen (Knopf in „Connectors“) */
  const [connJump, setConnJump] = React.useState<{ filter: 'unused' | 'all'; seq: number }>({ filter: 'all', seq: 0 });
  const [bulk, setBulk] = React.useState<{ code: ActionCode; records: IRecord[]; total: number; logicalName: string } | undefined>(undefined);
  const [bulkLoading, setBulkLoading] = React.useState<boolean>(false);
  const refreshActions = React.useCallback((): void => {
    if (!actionService) {
      return;
    }
    setActionLoading(true);
    actionService.list().then(
      items => { setActionItems(items || []); setActionProblem(items ? '' : 'Die Liste „CoE Cockpit Aktionen“ gibt es noch nicht – in den Webpart-Eigenschaften einrichten.'); setActionLoading(false); },
      (e: unknown) => { setActionProblem(`Aktionsprotokoll nicht lesbar: ${e instanceof Error ? e.message : String(e)}`); setActionLoading(false); }
    );
  }, [actionService]);
  /** Mitglied der SharePoint-Gruppe (Standard „CoE Cockpit Admins“)? Nur dann gibt es Aktions-Schaltflächen – auch für E-Mails. */
  const isGroupMember = !!actionSetup && !!actionSetup.group && actionSetup.isMember;
  // Admin-Rolle (PIM) der angemeldeten Person – Anzeige rechts oben und Voraussetzung für alle Admin-Aktionen
  const [roleStatus, setRoleStatus] = React.useState<IRoleStatus | undefined>(undefined);
  const [roleChecking, setRoleChecking] = React.useState<boolean>(!!props.aadTokenProviderFactory);
  const roleResources = [coeService ? coeService.baseUrl : '', 'https://graph.microsoft.com', PPAPI_RESOURCE];
  const roleStateRef = React.useRef<string>('');
  const checkRole = React.useCallback((fresh: boolean): void => {
    const factory = props.aadTokenProviderFactory;
    if (!factory) {
      return;
    }
    setRoleChecking(true);
    // „Erneut prüfen“ bzw. nach PIM: auch die Tokens der Admin-Schnittstellen erneuern, sonst fehlt ihnen die gerade aktivierte Rolle
    const refreshed = fresh
      ? refreshTokens(factory, [POWERAPPS_RESOURCE, FLOW_RESOURCE, PPAPI_RESOURCE, 'https://graph.microsoft.com']).catch(() => undefined)
      : Promise.resolve();
    refreshed.then(() => checkAdminRole(factory, roleResources, fresh)).then(
      st => {
        const prev = roleStateRef.current;
        roleStateRef.current = st.state;
        setRoleStatus(st);
        setRoleChecking(false);
        // Rolle wurde aktiv bzw. ist abgelaufen: Ansichten und Zugriffsprüfungen mit den neuen Tokens neu laden
        if (fresh && prev && prev !== st.state && (prev === 'active' || st.state === 'active')) {
          // eine mit der alten Rolle laufende Pipelines-Suche nicht weiterverwenden; ein gemerktes Ergebnis mit verweigerten
          // Environments (ohne Rolle entstanden) verwerfen, wenn die Rolle jetzt aktiv ist
          const cachedScan = readHostScan();
          resetPipelineCache(st.state === 'active' && !!cachedScan && cachedScan.denied > 0);
          dropHostScan();
          setReloadTick(t => t + 1);
          setRoleTick(t => t + 1);
        }
      },
      (e: Error) => { setRoleStatus({ state: 'unknown', roles: [], checkedAt: new Date(), problem: e.message }); setRoleChecking(false); }
    );
  }, [props.aadTokenProviderFactory, roleResources.join('|')]);
  React.useEffect(() => { checkRole(false); }, [checkRole]);
  // „Meine Rollen“ (PIM): nach dem Aktivieren/Beenden die Rolle mehrmals neu prüfen – Entra braucht oft 1–2 Minuten
  const [rolesOpen, setRolesOpen] = React.useState<boolean>(false);
  const recheckTimers = React.useRef<number[]>([]);
  React.useEffect(() => () => { recheckTimers.current.forEach(t => window.clearTimeout(t)); }, []);
  const rolesChanged = React.useCallback((kind: 'activate' | 'deactivate', roleDefinitionId: string): void => {
    // Admin-Rolle beendet: Aktionen sofort sperren (nicht erst nach der nächsten Prüfung)
    const id = String(roleDefinitionId || '').toLowerCase();
    if (kind === 'deactivate' && (id === ROLE_PP_ADMIN || id === ROLE_GLOBAL_ADMIN)) {
      roleStateRef.current = 'unknown';
      setRoleStatus({ state: 'unknown', roles: [], checkedAt: new Date(), problem: 'Rolle wurde beendet – wird neu geprüft …' });
    }
    recheckTimers.current.forEach(t => window.clearTimeout(t));
    recheckTimers.current = [20000, 60000, 120000].map(ms => window.setTimeout(() => checkRole(true), ms));
  }, [checkRole]);
  /** Rolle „Power Platform Administrator“ bzw. „Globaler Administrator“ gerade aktiv? */
  const adminRoleActive = !!roleStatus && roleStatus.state === 'active';
  // Der Verbindungs-Prüflauf gehört dem Modul und läuft auch, wenn „Verbindungen“ nicht offen ist: Rollenwechsel deshalb hier melden
  // (gemerkte Fehler verfallen) und ohne aktive Rolle anhalten (die Admin-Schnittstellen würden ohnehin ablehnen)
  React.useEffect(() => {
    noteConnRole(adminRoleActive);
    if (!adminRoleActive) {
      stopConnJob();
    }
  }, [adminRoleActive]);
  // Zugang fehlte und die Admin-Rolle ist jetzt aktiv (z. B. gerade per PIM aktiviert): Zugang gleich neu prüfen
  const coeAccessRef = React.useRef<string>(coeAccess.status);
  coeAccessRef.current = coeAccess.status;
  React.useEffect(() => {
    if (adminRoleActive && coeAccessRef.current === 'denied') {
      setAccessTick(t => t + 1);
    }
  }, [adminRoleActive]);
  /**
   * Admin-Aktionen (Quarantäne, Löschen …) nur für Gruppenmitglieder mit AKTIVER Admin-Rolle, eingerichteter Liste
   * (Aktionsprotokoll) und eingeschalteten Aktionen. Ohne aktive Rolle sind die Schaltflächen ausgeblendet.
   */
  const canAct = !!props.showActions && !!actionService && !!actionSetup && actionSetup.listExists && isGroupMember && adminRoleActive;
  /** Direkte Ausführung im Namen der angemeldeten Person (alles außer „Solution löschen“). */
  const directActions = React.useMemo(() => new DirectActionService(
    props.aadHttpClientFactory,
    ppApi,
    service,
    async (mail: string) => {
      const graph = await props.msGraphClientFactory.getClient('3');
      try {
        const u = await graph.api(`/users/${encodeURIComponent(mail)}`).version('v1.0').select('id').get() as { id?: string };
        if (u && u.id) {
          return u.id;
        }
      } catch {
        // nicht als UPN gefunden (z. B. E-Mail-Adresse ≠ UPN, Gäste) – über die E-Mail-Adresse suchen
      }
      const v = mail.trim().replace(/'/g, "''");
      const res = await graph.api('/users').version('v1.0').filter(`mail eq '${v}' or userPrincipalName eq '${v}'`).select('id').top(2).get() as { value?: { id?: string }[] };
      const list = (res && res.value) || [];
      return list.length === 1 && list[0].id ? list[0].id : undefined;
    }
  , { managedField: props.devEnvManagedField, tenantId: props.tenantId || '' }), [props.aadHttpClientFactory, ppApi, service, props.msGraphClientFactory, props.devEnvManagedField, props.tenantId]);
  // Gemeinsames Versandprotokoll (wer hat welches Environment wann verständigt)
  const notifyLogService = React.useMemo(
    () => (hasCoeAccess && props.spHttpClient && props.webUrl ? new NotifyLogService(props.spHttpClient, props.webUrl) : undefined),
    [hasCoeAccess, props.spHttpClient, props.webUrl]
  );
  /** „Verlauf der Kennzahlen“ (SharePoint-Liste „CoE Cockpit Kennzahlen“) */
  const kpiHistory = React.useMemo(
    () => (hasCoeAccess && props.showKpiHistory !== false && props.spHttpClient && props.webUrl ? new KpiHistoryService(props.spHttpClient, props.webUrl) : undefined),
    [hasCoeAccess, props.showKpiHistory, props.spHttpClient, props.webUrl]);
  const [notifyLog, setNotifyLog] = React.useState<INotifyLogMap>({});
  const [notifyLogProblem, setNotifyLogProblem] = React.useState<string>('');
  const refreshNotifyLog = React.useCallback((): Promise<INotifyLogMap> => {
    if (!notifyLogService) {
      return Promise.resolve({});
    }
    return notifyLogService.load().then(
      res => { setNotifyLog(res.map); setNotifyLogProblem(''); return res.map; },
      (e: unknown) => { setNotifyLogProblem(e instanceof Error ? e.message : String(e)); throw e; }
    );
  }, [notifyLogService]);
  const logNotification = (record: IRecord, method: NotifyMethod, subject: string, to: string[]): Promise<void> => {
    if (!notifyLogService) {
      return Promise.reject(new Error('Kein Versandprotokoll verfügbar.'));
    }
    const entry = {
      envId: String(record.admin_environmentid || '').toLowerCase(),
      envName: displayValue(record, 'admin_displayname'),
      at: new Date().toISOString(),
      by: props.currentUser.displayName,
      byEmail: props.currentUser.email,
      method, subject, recipients: to.join('; ')
    };
    return notifyLogService.add(entry).then(() => {
      setNotifyLog(prev => ({ ...prev, [entry.envId]: entry }));
      setNotifyLogProblem('');
    });
  };
  /** „Nachfrage Verwendung“ im gemeinsamen Versandprotokoll vermerken (Schlüssel usage:<Tabelle>:<ID>). */
  const logUsage = (key: string, title: string, method: NotifyMethod, subject: string, to: string[]): Promise<void> => {
    if (!notifyLogService) {
      return Promise.reject(new Error('Kein Versandprotokoll verfügbar.'));
    }
    const entry = {
      envId: key, envName: title, at: new Date().toISOString(),
      by: props.currentUser.displayName, byEmail: props.currentUser.email,
      method, subject, recipients: to.join('; ')
    };
    return notifyLogService.add(entry).then(() => {
      setNotifyLog(prev => ({ ...prev, [key]: entry }));
      setNotifyLogProblem('');
    });
  };
  /** Sammel-Mail je Besitzer öffnen (eine Mail pro Person, Protokoll je Person und Art). */
  const openOwnerMail = (kind: OwnerIssueKind, groups: IOwnerGroup[], note?: string): void => {
    const now = new Date();
    const conn = kind === 'connerror';
    const items: IBulkMailItem[] = groups.map(g => ({
      id: ownerLogKey(kind, g.key),
      name: g.name,
      detail: `${formatNumber(g.items.length)} ${conn ? (g.items.length === 1 ? 'fehlerhafte Verbindung' : 'fehlerhafte Verbindungen') : (g.items.length === 1 ? 'gesperrter Flow' : 'gesperrte Flows')}${g.email ? '' : ' · keine E-Mail-Adresse'}`,
      draft: buildOwnerIssueMail(kind, g, props.notify, now, accentColor)
    }));
    const total = groups.reduce((n, g) => n + g.items.length, 0);
    const intro = `${formatNumber(total)} ${conn ? 'fehlerhafte Verbindungen' : 'gesperrte Flows'} von ${formatNumber(groups.length)} Personen: Jede Person bekommt `
      + `eine Sammel-Mail mit allen ihren ${conn ? 'Verbindungen und dem Link zum Neu-Anmelden' : 'Flows, dem Sperrgrund und dem Link zum Flow'}. `
      + `„Verständigt“ gilt je Person – wer schon eine Mail bekommen hat, ist nicht vorausgewählt.${note ? ` ${note}` : ''}`;
    refreshNotifyLog().catch(() => undefined).then(
      () => setOwnerMail({ items, headerText: conn ? 'Besitzer fehlerhafter Verbindungen benachrichtigen' : 'Besitzer gesperrter Flows benachrichtigen', intro }),
      () => setOwnerMail({ items, headerText: conn ? 'Besitzer fehlerhafter Verbindungen benachrichtigen' : 'Besitzer gesperrter Flows benachrichtigen', intro })
    );
  };
  const notifySuspendedOwners = (): void => {
    if (!service || ownerMailBusy) {
      return;
    }
    setOwnerMailBusy(true);
    setOwnerMailNote(undefined);
    loadSuspendedFlowGroups(service).then(res => {
      setOwnerMailBusy(false);
      if (!res.flows) {
        setOwnerMailNote({ type: 'warning', text: 'Es gibt keine gesperrten Flows – niemand zu benachrichtigen.' });
        return;
      }
      const note = [res.truncated ? `Achtung: Nur die ersten ${formatNumber(res.flows)} gesperrten Flows wurden geladen.` : '']
        .concat(res.warnings).filter(x => !!x).join(' ');
      openOwnerMail('flowsuspended', res.groups, note);
    }, (e: unknown) => {
      setOwnerMailBusy(false);
      setOwnerMailNote({ type: 'error', text: `Gesperrte Flows konnten nicht geladen werden: ${e instanceof Error ? e.message : String(e)}` });
    });
  };
  const [collapsedGroups, setCollapsedGroups] = React.useState<{ [group: string]: boolean }>({});
  /** Akkordeon: zum Durchsehen geöffnete Gruppen (beim Seitenwechsel wieder zu) */
  const [peekGroups, setPeekGroups] = React.useState<{ [group: string]: boolean }>({});
  React.useEffect(() => { setPeekGroups({}); }, [activeKey]);
  const storageKey = `coe-cockpit:${props.instanceId}:hidden`;
  const [hidden, setHidden] = React.useState<{ [tableKey: string]: string[] }>(() => readHidden(storageKey) || {});

  // Signatur aus den konfigurierten Tabellen: der Umschalter „Microsoft-Apps ausblenden“ soll nicht
  // das ganze Cockpit neu laden, sondern nur die App-Tabelle (siehe keyFor / msKey).
  const tablesSig = React.useMemo(() => JSON.stringify(props.tables), [props.tables]);
  const msKey = `ms:${hideMsApps ? 1 : 0}`;
  const mainKey = `${service ? service.baseUrl : ''}|${tablesSig}|${reloadTick}|${maxRecords}`;

  // Default Environment ermitteln
  React.useEffect(() => {
    if (!service || !props.showDefaultEnvironment) {
      setDefaultEnv({ status: 'idle' });
      return;
    }
    let cancelled = false;
    setDefaultEnv({ status: 'loading' });
    service.getEnvironments().then(
      envs => {
        if (!cancelled) {
          const env = findDefaultEnvironment(envs, props.defaultEnvironmentId);
          setDefaultEnv(env ? { status: 'ready', env } : { status: 'notfound' });
        }
      },
      (e: unknown) => {
        if (!cancelled) {
          setDefaultEnv({ status: 'error', error: e instanceof Error ? e.message : String(e) });
        }
      }
    );
    return () => { cancelled = true; };
  }, [service, props.showDefaultEnvironment, props.defaultEnvironmentId]);

  const defaultTables = React.useMemo(
    () => (defaultEnv.status === 'ready' && defaultEnv.env
      ? buildDefaultEnvironmentTables(tables, defaultEnv.env, props.defaultEnvironmentDataverseUrl)
      : []),
    [tablesSig, hideMsApps, defaultEnv, props.defaultEnvironmentDataverseUrl]
  );
  const defaultSig = React.useMemo(() => JSON.stringify(defaultTables), [defaultTables]);
  const devTables = React.useMemo(() => (props.showDevEnvironments ? [buildDevEnvTable()] : []), [props.showDevEnvironments]);
  const pipelineTables = React.useMemo(
    () => (props.pipelinesHostUrl ? buildPipelineTables(props.pipelinesHostUrl) : []),
    [props.pipelinesHostUrl]
  );
  /** Eingebaute Ansicht „Gelöschte Flows“ (Papierkorb, Wiederherstellen bis 21 Tage) */
  const recycleTables = React.useMemo(() => [buildDeletedFlowsTable()], []);
  const allTables = tables.concat(defaultTables).concat(devTables).concat(pipelineTables).concat(recycleTables);
  /** Tabellen für die Suche über alle Bereiche (ohne die gefilterten Kopien fürs Default Environment). */
  const searchTables = React.useMemo(() => tables.concat(pipelineTables), [tablesSig, hideMsApps, pipelineTables]);
  const inDevView = props.showDevEnvironments && activeKey === DEV_ENV_KEY;
  const activeTable = allTables.filter(t => t.key === activeKey)[0];
  const inDefaultView = props.showDefaultEnvironment && isDefaultEnvKey(activeKey);

  /** Ladeschlüssel je Tabelle – ändert sich, wenn Daten neu geladen werden müssen. */
  const keyFor = (t: ITableConfig): string => (isDefaultEnvKey(t.key)
    ? `${mainKey}|${defaultSig}`
    : t.key === DEV_ENV_KEY ? `${mainKey}|${props.devEnvManagedField}`
    : isMsFilteredTable(t) ? `${mainKey}|${msKey}` : mainKey);

  /** Dataverse-Service für eine beliebige Umgebungs-URL (z. B. das Environment einer Solution). */
  const serviceForUrl = (url: string): DataverseService => {
    const u = normalizeDataverseUrl(url) || url;
    if (service && u.toLowerCase() === service.baseUrl.toLowerCase()) {
      return service;
    }
    if (!servicesRef.current[u]) {
      servicesRef.current[u] = new DataverseService(props.aadHttpClientFactory, u);
    }
    return servicesRef.current[u];
  };

  /** Dataverse-Service für eine Tabelle (CoE-Umgebung oder eigene Umgebung der Tabelle). */
  const serviceFor = (t: ITableConfig | undefined): DataverseService | undefined => {
    if (!service || !t || !t.environmentUrl) {
      return service;
    }
    const url = normalizeDataverseUrl(t.environmentUrl) || '';
    if (!url || url.toLowerCase() === service.baseUrl.toLowerCase()) {
      return service;
    }
    if (!servicesRef.current[url]) {
      servicesRef.current[url] = new DataverseService(props.aadHttpClientFactory, url);
    }
    return servicesRef.current[url];
  };
  const activeLoadKey = activeTable ? keyFor(activeTable) : '';

  React.useEffect(() => { setPageSize(props.pageSize || 25); }, [props.pageSize]);
  // SharePoint-App-Leiste (links: Discover/Publish/Build/OneDrive bzw. Startseite/Meine Websites …) auf dieser Seite ausblenden.
  // Microsoft bietet dafür keinen Schalter mehr – daher per CSS, nur solange das Cockpit auf der Seite ist.
  React.useEffect(() => {
    if (props.hideAppBar === false) {
      return;
    }
    const id = 'coe-cockpit-hide-appbar';
    let style = document.getElementById(id) as HTMLStyleElement | null;
    if (!style) {
      style = document.createElement('style');
      style.id = id;
      style.textContent = '#sp-appBar, #sp-appBar-container, [data-automation-id="sp-appBar"], [data-automationid="sp-appBar"] { display: none !important; }';
      document.head.appendChild(style);
    }
    return () => {
      const el = document.getElementById(id);
      if (el && el.parentNode) {
        el.parentNode.removeChild(el);
      }
    };
  }, [props.hideAppBar]);
  React.useEffect(() => { if (props.editorRequest > 0) { setEditorOpen(true); } }, [props.editorRequest]);
  React.useEffect(() => { if ((props.settingsRequest || 0) > 0 && props.settings) { setSettingsOpen(true); } }, [props.settingsRequest]);

  React.useEffect(() => {
    const waitingForDefault = (props.showDefaultEnvironment && isDefaultEnvKey(activeKey)) || (props.showOverview && activeKey === OVERVIEW_KEY)
      || (props.showSecurity && activeKey === SECURITY_KEY) || (props.showActions && (activeKey === ACTION_LOG_KEY || activeKey === TENANT_KEY))
      || (props.showCopilotCredits && (activeKey === CREDITS_KEY || activeKey === BILLING_KEY))
      || (props.showPremium2027 !== false && activeKey === PREMIUM_KEY) || (props.showUserLicenses !== false && activeKey === USER_LICENSES_KEY)
      || (props.showOrphans !== false && activeKey === ORPHANS_KEY) || (props.showLicenseOptimization !== false && activeKey === LICENSE_OPT_KEY)
      || (props.showConnections !== false && activeKey === CONNECTIONS_KEY)
      || (props.showStorage !== false && activeKey === STORAGE_KEY) || (props.showMessageCenter !== false && activeKey === MESSAGES_KEY)
      || (props.showDlp !== false && activeKey === DLP_KEY) || (props.showPipelineHosts !== false && activeKey === PIPELINES_KEY)
      || activeKey === HELP_KEY;
    if (!activeTable && tables.length && !waitingForDefault) {
      setActiveKey(tables[0].key);
    }
    // activeTable/defaultSig gehören dazu: z. B. wird beim Ausschalten von „Default Environment“
    // der aktive Reiter erst im nächsten Render ungültig.
    if (((!props.showOverview && activeKey === OVERVIEW_KEY) || (!props.showSecurity && activeKey === SECURITY_KEY)
      || (!props.showCopilotCredits && (activeKey === CREDITS_KEY || activeKey === BILLING_KEY))) && tables.length) {
      setActiveKey(props.showOverview ? OVERVIEW_KEY : tables[0].key);
    }
  }, [tablesSig, props.showDefaultEnvironment, props.showDevEnvironments, props.showOverview, props.showSecurity, props.showCopilotCredits, props.pipelinesHostUrl, defaultSig, !!activeTable,
    // ausgeschaltete Ansichten: der aktive Reiter fällt auf die erste Tabelle zurück
    props.showActions, props.showPremium2027, props.showUserLicenses, props.showOrphans, props.showLicenseOptimization, props.showStorage,
    props.showMessageCenter, props.showDlp, props.showPipelineHosts, props.showConnections]);

  React.useEffect(() => {
    if (activeKey && isDefaultEnvKey(activeKey)) {
      setLastDefaultKey(activeKey);
    }
  }, [activeKey]);

  // Ansicht zurücksetzen, wenn der Reiter (oder dessen Konfiguration) wechselt.
  // Vorgemerkte Filter/Suche werden erst übernommen, wenn die Tabelle feststeht (Default Environment lädt später).
  const activeTableSig = activeTable ? JSON.stringify(activeTable) : '';
  React.useEffect(() => {
    const ready = !!activeTable;
    setSearch(ready ? pendingSearchRef.current || '' : '');
    setFilters(ready ? pendingFiltersRef.current || {} : {});
    if (ready) {
      pendingFiltersRef.current = undefined;
      pendingSearchRef.current = undefined;
    }
    setPage(0);
    setPanelStack(prev => (prev.length && prev[0].table.key === (activeTable && activeTable.key) ? prev : []));
    setBulkSel({});
    setSort(activeTable && activeTable.defaultSort ? { ...activeTable.defaultSort } : undefined);
    setSolutionCleanup(false);
    setSubView('');
  }, [activeKey, activeTableSig]);

  // Datensätze des aktiven Reiters laden
  React.useEffect(() => {
    const svc = serviceFor(activeTable);
    if (!svc || !activeTable || !activeTable.logicalName || activeTable.unavailable) {
      return;
    }
    const key = activeTable.key;
    const loadKey = activeLoadKey;
    const existing = data[key];
    // Läuft die Anfrage noch (z. B. nach kurzem Reiterwechsel), wird ihr Ergebnis abgewartet.
    if (existing && existing.loadKey === loadKey && (existing.status !== 'loading' || requestedRef.current[key] === loadKey)) {
      return;
    }
    // Nicht beim Reiterwechsel abbrechen: Das Ergebnis wird übernommen, solange es die
    // zuletzt angeforderte Version dieser Tabelle ist.
    requestedRef.current[key] = loadKey;
    const isCurrent = (): boolean => mountedRef.current && requestedRef.current[key] === loadKey;
    setData(prev => ({
      ...prev,
      [key]: { status: 'loading', loadKey, records: prev[key] ? prev[key].records : [], warnings: [] }
    }));
    const request = activeTable.key === DEV_ENV_KEY
      ? loadAffectedEnvironments(svc, props.devEnvManagedField, maxRecords)
      : svc.getRecords(activeTable, maxRecords, (partialRecords, meta) => {
        if (isCurrent()) {
          setData(prev => ({
            ...prev,
            [key]: { status: 'loading', partial: true, loadKey, records: partialRecords, meta, warnings: [] }
          }));
        }
      });
    request.then(
      res => {
        if (isCurrent()) {
          setData(prev => ({
            ...prev,
            [key]: { status: 'ready', loadKey, records: res.records, meta: res.meta, warnings: res.warnings, truncated: res.truncated, loadedAt: new Date() }
          }));
        }
      },
      (e: unknown) => {
        if (isCurrent()) {
          setData(prev => ({
            ...prev,
            [key]: { status: 'error', loadKey, records: [], warnings: [], error: e instanceof Error ? e.message : String(e), errorHint: errorHint(e, activeTable), loadedAt: new Date() }
          }));
        }
      }
    );
  }, [service, activeKey, activeLoadKey]);

  React.useEffect(() => {
    mountedRef.current = true;
    return () => { mountedRef.current = false; };
  }, []);

  /** Zählt Gesamt- und Hervorhebungs-Kennzahl einer Tabelle (Hervorhebungsfilter der Reihe nach probieren). */
  const countKpi = (t: ITableConfig, lk: string, isCancelled: () => boolean): void => {
    if (!service) {
      return;
    }
    setKpis(prev => ({ ...prev, [t.key]: { status: 'loading', loadKey: lk } }));
    // Nur schreiben, solange der Eintrag noch zu dieser Anfrage gehört (z. B. nach „Microsoft-Apps ein-/ausblenden“
    // darf eine langsamere, ältere Zählung die neue nicht überschreiben)
    const mine = (prev: { [key: string]: IKpiState }): boolean => !prev[t.key] || prev[t.key].loadKey === lk;
    const highlightFilter = t.kpi && t.kpi.highlightFilter ? t.kpi.highlightFilter : undefined;
    const svc = serviceFor(t) || service; // Tabellen mit eigener Umgebungs-URL dort zählen
    const totalP = svc.getCountWithBase(t);
    // Hervorhebung: Filter der Reihe nach probieren (Spaltentyp unterscheidet sich je nach CoE-Version)
    const highlightFilters = highlightFilter ? [highlightFilter].concat((t.kpi && t.kpi.highlightFilterAlternatives) || []) : [];
    const tryHighlight = (i: number): Promise<ICountResult | undefined> => (i >= highlightFilters.length
      ? Promise.resolve(undefined)
      : svc.getCountWithBase(t, highlightFilters[i]).catch(() => tryHighlight(i + 1)));
    const highlightP: Promise<ICountResult | undefined> = tryHighlight(0);
    Promise.all([totalP, highlightP]).then(
      ([total, highlight]) => {
        if (!isCancelled()) {
          setKpis(prev => (!mine(prev) ? prev : {
            ...prev,
            [t.key]: {
              status: 'ready', loadKey: lk,
              total: total.value, totalAtLeast: total.atLeast,
              highlight: highlight ? highlight.value : undefined, highlightAtLeast: highlight ? highlight.atLeast : undefined
            }
          }));
        }
      },
      () => {
        if (!isCancelled()) {
          setKpis(prev => (!mine(prev) ? prev : { ...prev, [t.key]: { status: 'error', loadKey: lk } }));
        }
      }
    );
  };

  // Kennzahlen laden
  React.useEffect(() => {
    if (!service || !showKpis) {
      return;
    }
    let cancelled = false;
    tables.filter(t => t.showInKpis !== false && !!t.logicalName)
      .forEach(t => countKpi(t, isMsFilteredTable(t) ? `${mainKey}|${msKey}` : mainKey, () => cancelled));
    return () => { cancelled = true; };
  }, [service, mainKey, showKpis]);

  // Umschalter „Microsoft-Apps ausblenden“: nur die Kennzahl der App-Tabelle neu zählen
  const msToggleRef = React.useRef(msKey);
  React.useEffect(() => {
    if (msToggleRef.current === msKey) {
      return;
    }
    msToggleRef.current = msKey;
    if (!service || !showKpis) {
      return;
    }
    let cancelled = false;
    tables.filter(t => t.showInKpis !== false && isMsFilteredTable(t))
      .forEach(t => countKpi(t, `${mainKey}|${msKey}`, () => cancelled));
    return () => { cancelled = true; };
  }, [msKey]);

  // Betroffene Developer-Environments vorab laden (Übersicht + Zähler im Reiter)
  React.useEffect(() => {
    if (!service || !props.showDevEnvironments || activeKey === DEV_ENV_KEY) {
      return;
    }
    const devTable = devTables[0];
    if (!devTable) {
      return;
    }
    const loadKey = keyFor(devTable);
    const existing = data[DEV_ENV_KEY];
    if (existing && existing.loadKey === loadKey) {
      return;
    }
    requestedRef.current[DEV_ENV_KEY] = loadKey;
    loadAffectedEnvironments(service, props.devEnvManagedField, maxRecords).then(
      res => {
        if (mountedRef.current && requestedRef.current[DEV_ENV_KEY] === loadKey) {
          setData(prev => ({ ...prev, [DEV_ENV_KEY]: { status: 'ready', loadKey, records: res.records, meta: res.meta, warnings: res.warnings, truncated: res.truncated, loadedAt: new Date() } }));
        }
      },
      () => undefined
    );
  }, [service, mainKey, props.showDevEnvironments, props.devEnvManagedField]);

  // Gesamtzahl einer abgeschnittenen Tabelle nachladen (für den Hinweis „… von X Einträgen“)
  const totalInFlight = React.useRef<{ [key: string]: string }>({});
  React.useEffect(() => {
    const st = activeTable ? data[activeTable.key] : undefined;
    if (!activeTable || activeTable.virtual || !st || st.status !== 'ready' || !st.truncated) {
      return;
    }
    // Zählen die Kennzahlen diese Tabelle ohnehin (Effekte „Kennzahlen laden“ bzw. Umschalter, beide bei jeder
    // Änderung von mainKey/msKey/showKpis, mit Hervorhebung), hier nicht zusätzlich zählen und nichts überschreiben
    const countedByKpis = showKpis && !!service && activeTable.showInKpis !== false && !!activeTable.logicalName
      && tables.some(x => x.key === activeTable.key);
    if (countedByKpis) {
      return;
    }
    const k = kpis[activeTable.key];
    // passender Eintrag fertig → nichts tun; lädt er noch, aber ohne zuständigen Kennzahlen-Effekt (z. B. Kennzahlen
    // während des Zählens ausgeschaltet), neu zählen
    if (k && k.loadKey === keyFor(activeTable) && (k.status !== 'loading' || totalInFlight.current[activeTable.key] === keyFor(activeTable))) {
      return;
    }
    const t = activeTable;
    const svc = serviceFor(t);
    if (!svc) {
      return;
    }
    const lk = keyFor(t);
    totalInFlight.current[t.key] = lk;
    const done = (): void => { if (totalInFlight.current[t.key] === lk) { delete totalInFlight.current[t.key]; } };
    // Nur schreiben, solange der Eintrag noch zu dieser Anfrage gehört
    const mine = (prev: { [key: string]: IKpiState }): boolean => !prev[t.key] || prev[t.key].loadKey === lk;
    setKpis(prev => ({ ...prev, [t.key]: { status: 'loading', loadKey: lk } }));
    svc.getCountWithBase(t).then(
      total => { done(); setKpis(prev => (!mine(prev) ? prev : { ...prev, [t.key]: { status: 'ready', loadKey: lk, total: total.value, totalAtLeast: total.atLeast } })); },
      () => { done(); setKpis(prev => (!mine(prev) ? prev : { ...prev, [t.key]: { status: 'error', loadKey: lk } })); }
    );
  }, [activeKey, data, mainKey]);

  // Anzahl Apps / Flows / Solutions im Default Environment
  React.useEffect(() => {
    if (!service || defaultTables.length === 0) {
      return;
    }
    let cancelled = false;
    const lk = `${mainKey}|${defaultSig}`;
    defaultTables.forEach(t => {
      const svc = serviceFor(t);
      if (t.unavailable || !svc) {
        setKpis(prev => ({ ...prev, [t.key]: { status: 'error', loadKey: lk } }));
        return;
      }
      setKpis(prev => ({ ...prev, [t.key]: { status: 'loading', loadKey: lk } }));
      svc.getCountWithBase(t).then(
        total => { if (!cancelled) { setKpis(prev => ({ ...prev, [t.key]: { status: 'ready', loadKey: lk, total: total.value, totalAtLeast: total.atLeast } })); } },
        () => { if (!cancelled) { setKpis(prev => ({ ...prev, [t.key]: { status: 'error', loadKey: lk } })); } }
      );
    });
    return () => { cancelled = true; };
  }, [service, mainKey, defaultSig]);

  // Zugriff auf Tabellen außerhalb des CoE vorab prüfen (Default Environment, Pipelines-Host),
  // damit vor dem Öffnen klar ist, was ohne aktivierte Adminrolle nicht sichtbar ist.
  const externalTables = allTables.filter(t => !!t.environmentUrl && !t.unavailable && serviceFor(t) !== service);
  const externalSig = externalTables.map(t => `${t.key}|${t.environmentUrl}|${t.logicalName}`).join(',');
  const [access, setAccess] = React.useState<{ [tableKey: string]: IAccessState }>({});
  const [accessDismissed, setAccessDismissed] = React.useState<boolean>(false);
  React.useEffect(() => {
    if (!service || !externalTables.length) {
      return;
    }
    let cancelled = false;
    externalTables.forEach(t => {
      const svc = serviceFor(t);
      if (!svc) {
        return;
      }
      setAccess(prev => ({ ...prev, [t.key]: { status: 'checking' } }));
      svc.getRecords({ ...t, key: `_probe_${t.key}`, columns: [], links: [], defaultSort: undefined }, 1).then(
        () => { if (!cancelled) { setAccess(prev => ({ ...prev, [t.key]: { status: 'ok' } })); } },
        (e: unknown) => { if (!cancelled) { setAccess(prev => ({ ...prev, [t.key]: accessStatus(e) })); } }
      );
    });
    return () => { cancelled = true; };
  }, [service, externalSig, reloadTick]);
  const blocked = externalTables.filter(t => access[t.key] && ['denied', 'missing', 'error'].indexOf(access[t.key].status) >= 0);
  const isLocked = (key: string): boolean => !!access[key] && access[key].status === 'denied' && externalTables.some(t => t.key === key);

  const state: ITableState | undefined = activeTable ? data[activeTable.key] : undefined;
  const rawRecords = state ? state.records : NO_RECORDS;
  const isDevTable = !!activeTable && activeTable.key === DEV_ENV_KEY;
  const records = React.useMemo(
    () => (isDevTable ? rawRecords.map(r => withNotifyInfo(r, notifyLog)) : rawRecords),
    [rawRecords, isDevTable, notifyLog]
  );
  // Aktionen: Einrichtung (Gruppe, Liste, Mitgliedschaft) prüfen und Protokoll laden
  React.useEffect(() => {
    if (!actionService) {
      setActionSetup(undefined);
      return;
    }
    let cancelled = false;
    actionService.getSetupState(props.actionsGroup).then(st => {
      if (cancelled) {
        return;
      }
      setActionSetup(st);
      if (st.listExists) {
        refreshActions();
      }
    }, () => { if (!cancelled) { setActionSetup({ listExists: false, isMember: false }); } });
    return () => { cancelled = true; };
  }, [actionService, props.actionsGroup, props.actionsVersion, reloadTick]);

  // Versandprotokoll laden (beim Start, beim Aktualisieren und beim Öffnen des Reiters)
  React.useEffect(() => {
    if (service && props.showDevEnvironments && isDevTable) {
      refreshNotifyLog().catch(() => undefined);
    }
  }, [service, props.showDevEnvironments, isDevTable, reloadTick, refreshNotifyLog]);
  const loading = !!service && !!activeTable && !activeTable.unavailable && (!state || (state.status === 'loading' && !state.partial));
  /** Erste Seiten sind da, weitere werden noch geladen (große Tabellen). */
  const partial = !!state && state.status === 'loading' && !!state.partial;
  /** Exakte Gesamtzahl laut Dataverse (falls bekannt) – für Fortschritt und Hinweis bei Begrenzung. */
  const activeKpi = activeTable ? kpis[activeTable.key] : undefined;
  const serverTotal = activeKpi && activeKpi.status === 'ready' && activeTable && activeKpi.loadKey === keyFor(activeTable) ? activeKpi : undefined;

  const hiddenSet = React.useMemo(() => {
    const set: { [f: string]: boolean } = {};
    if (activeTable) {
      const stored = hidden[activeTable.key];
      if (stored) {
        stored.forEach(f => { set[f] = true; });
      } else {
        activeTable.columns.forEach(c => { if (c.hidden) { set[c.field] = true; } });
      }
    }
    return set;
  }, [activeTable, hidden]);

  const allColumns: IColumnConfig[] = activeTable ? activeTable.columns.filter(c => !!c.field) : [];
  const visibleColumns = allColumns.filter(c => !hiddenSet[c.field]);
  const columnByField: { [field: string]: IColumnConfig } = {};
  allColumns.forEach(c => { columnByField[c.field] = c; });
  const activeFilterFields = Object.keys(filters).filter(f => isFilterActive(filters[f]) && !!columnByField[f]);

  /** Suche + alle Spaltenfilter, optional ohne den Filter einer Spalte (für deren Werteliste). */
  const columnsSig = allColumns.map(c => c.field + c.type).join('|');
  /** Kleingeschriebener Suchtext je Datensatz – einmal pro Datenstand statt bei jedem Tastendruck. */
  const searchIndex = React.useMemo(() => {
    const map = new Map<IRecord, string>();
    records.forEach(r => {
      map.set(r, allColumns.map(c => displayValue(r, c.field)).join('\u0001').toLowerCase());
    });
    return map;
  }, [records, columnsSig]);

  const applyFilters = (rows: IRecord[], exceptField?: string): IRecord[] => {
    const q = search.trim().toLowerCase();
    const fields = activeFilterFields.filter(f => f !== exceptField);
    return rows.filter(r => {
      for (let i = 0; i < fields.length; i++) {
        if (!matchesFilter(r, columnByField[fields[i]], filters[fields[i]])) {
          return false;
        }
      }
      if (!q) {
        return true;
      }
      const text = searchIndex.get(r);
      return text !== undefined
        ? text.indexOf(q) >= 0
        : allColumns.some(c => displayValue(r, c.field).toLowerCase().indexOf(q) >= 0);
    });
  };

  const filtered = React.useMemo(() => {
    let rows = applyFilters(records);
    const sortCol = sort ? allColumns.filter(c => c.field === sort.field)[0] : undefined;
    if (sort && sortCol) {
      const dir = sort.desc ? -1 : 1;
      // Schlüssel einmal berechnen (statt in jedem Vergleich) – wichtig bei zehntausenden Einträgen.
      const keyed = rows.map(r => ({ r, v: sortValue(r, sortCol) }));
      keyed.sort((a, b) => {
        if (typeof a.v === 'number' && typeof b.v === 'number') {
          return (a.v - b.v) * dir;
        }
        return COLLATOR.compare(String(a.v), String(b.v)) * dir;
      });
      rows = keyed.map(k => k.r);
    }
    return rows;
  }, [records, searchIndex, search, filters, sort, columnsSig]);

  /** Datensätze für die Werteliste eines Spaltenfilters – gemerkt, solange sich Daten, Suche und Filter nicht ändern (DataTable fragt bei jedem Render) */
  // je Spalte gemerkt (Schnellfilter-Reiter und Spaltenfilter fragen bei jedem Render mehrere Spalten ab)
  const filterSourceRef = React.useRef<{ records: IRecord[]; filters: unknown; search: string; rows: { [field: string]: IRecord[] } } | undefined>(undefined);
  const filterSource = (field: string): IRecord[] => {
    let c = filterSourceRef.current;
    if (!c || c.records !== records || c.filters !== filters || c.search !== search) {
      c = { records, filters, search, rows: {} };
      filterSourceRef.current = c;
    }
    if (!c.rows.hasOwnProperty(field)) {
      c.rows[field] = applyFilters(records, field);
    }
    return c.rows[field];
  };

  const pageCount = Math.max(1, Math.ceil(filtered.length / pageSize));
  const safePage = Math.min(page, pageCount - 1);
  const pageRows = filtered.slice(safePage * pageSize, safePage * pageSize + pageSize);
  const activeFilterCount = activeFilterFields.length + (search ? 1 : 0);
  /** Schnellfilter-Reiter neben der Anzahl (siehe QUICK_FILTERS – sofern die Spalten konfiguriert sind) */
  const quickFields = (activeTable && !activeTable.virtual && activeTable.logicalName && QUICK_FILTERS.hasOwnProperty(activeTable.logicalName)
    ? QUICK_FILTERS[activeTable.logicalName] : [])
    .filter(q => !!columnByField[q.field] && !isDateColumn(columnByField[q.field]));

  const setColumnFilter = (field: string, filter: IColumnFilter | undefined): void => {
    setFilters(prev => {
      const next = { ...prev };
      if (filter && isFilterActive(filter)) {
        next[field] = filter;
      } else {
        delete next[field];
      }
      return next;
    });
    setPage(0);
  };

  const onSort = (field: string): void => {
    setSort(prev => (prev && prev.field === field ? { field, desc: !prev.desc } : { field, desc: false }));
    setPage(0);
  };

  const toggleColumn = (field: string): void => {
    if (!activeTable) {
      return;
    }
    const current = Object.keys(hiddenSet).filter(f => hiddenSet[f]);
    const next = current.indexOf(field) >= 0 ? current.filter(f => f !== field) : current.concat([field]);
    const value = { ...hidden, [activeTable.key]: next };
    setHidden(value);
    writeHidden(storageKey, value);
  };

  // ---------- Sammel-Aktionen (mehrere Datensätze der Tabelle) ----------
  const bulkIdField = state && state.meta ? state.meta.primaryId : '';
  const bulkType = activeTable && !activeTable.environmentUrl ? (resourceOf(activeTable.logicalName, {}) || { type: undefined }).type : undefined;
  const bulkCodes = (bulkType ? BULK_CODES[bulkType] || [] : []).filter(c => c !== 'solpurgeflow' || !!props.purgeFlow);
  const bulkEnabled = canAct && !!bulkIdField && bulkCodes.length > 0;
  const bulkKey = (r: IRecord): string => String(r[bulkIdField] || '');
  // nur sichtbare (gefilterte) Einträge – was ein Filter ausblendet, bleibt ausgewählt, wird aber nicht bearbeitet
  const bulkRows = bulkEnabled ? filtered.filter(r => !!bulkSel[bulkKey(r)]) : [];
  const BULK_MAX = 250;

  /** Aktionsfelder der ausgewählten Datensätze nachladen (Solution-Kennzeichen, Quarantäne, Zustand …) – in 25er-Blöcken, 4 parallel. */
  const enrichForBulk = async (logical: string, rows: IRecord[]): Promise<IRecord[]> => {
    const fields = ACTION_FIELDS[logical];
    if (!service || !fields || !activeTable || activeTable.virtual) {
      return rows;
    }
    const extra: { [id: string]: IRecord } = {};
    const ids = rows.map(bulkKey).filter(id => /^[0-9a-f-]{36}$/i.test(id));
    const parts: string[][] = [];
    for (let i = 0; i < ids.length; i += 25) {
      parts.push(ids.slice(i, i + 25));
    }
    const columns = fields.filter(f => f !== bulkIdField).map(f => ({ field: f, label: f, type: 'text' as const }));
    let next = 0;
    const worker = async (): Promise<void> => {
      while (next < parts.length) {
        const part = parts[next++];
        const res = await service.getRecords({ key: '_bulk', title: 'Auswahl', logicalName: logical, icon: 'Table', strictFilter: true,
          filter: part.map(id => `${bulkIdField} eq ${id}`).join(' or '), columns }, part.length).catch(() => undefined);
        (res ? res.records : []).forEach(r => { extra[String(r[bulkIdField] || '').toLowerCase()] = r; });
      }
    };
    await Promise.all([worker(), worker(), worker(), worker()]);
    // Solutions: Dataverse-Adresse des Environments (für „Solution löschen“)
    const envUrls: { [id: string]: string } = {};
    if (logical === 'admin_solution') {
      const envIds = Object.keys(extra).map(k => String(extra[k]._admin_solutionenvironment_value || '').toLowerCase()).filter((v, i, a) => !!v && a.indexOf(v) === i);
      for (let i = 0; i < envIds.length; i += 25) {
        const part = envIds.slice(i, i + 25);
        const res = await service.getRecords({ key: '_bulkenv', title: 'Environments', logicalName: 'admin_environment', icon: 'Globe', strictFilter: true,
          filter: part.map(id => `admin_environmentid eq ${id}`).join(' or '), columns: [{ field: 'admin_environmentcdsinstanceurl', label: 'URL', type: 'text' }] }, part.length).catch(() => undefined);
        (res ? res.records : []).forEach(e => { envUrls[String(e.admin_environmentid || '').toLowerCase()] = String(e.admin_environmentcdsinstanceurl || '').replace(/\/+$/, ''); });
      }
    }
    return rows.map(r => {
      const x = extra[bulkKey(r).toLowerCase()];
      // nicht nachgeladen (Drosselung/Zeitüberschreitung): im Sammel-Plan mit Grund überspringen statt mit unvollständigen Daten prüfen
      const merged: IRecord = x ? { ...r, ...x } : { ...r, __bulkUnchecked: true };
      if (logical === 'admin_solution') {
        merged.__envurl = envUrls[String(merged._admin_solutionenvironment_value || '').toLowerCase()] || '';
      }
      return merged;
    });
  };

  const openBulk = (code: ActionCode): void => {
    if (!activeTable) {
      return;
    }
    const logical = activeTable.logicalName;
    const rows = bulkRows.slice(0, BULK_MAX);
    setBulkLoading(true);
    enrichForBulk(logical, rows).then(
      records => { setBulk({ code, records, total: bulkRows.length, logicalName: logical }); setBulkLoading(false); },
      () => { setBulk({ code, records: rows.map(r => ({ ...r, __bulkUnchecked: true })), total: bulkRows.length, logicalName: logical }); setBulkLoading(false); }
    );
  };

  /** Menü „Aktionen für Auswahl“ – nach Themen gruppiert */
  const bulkMenu: IContextualMenuItem[] = ACTION_GROUP_ORDER
    .map(g => ({ g, codes: bulkCodes.filter(c => ACTION_GROUP[c] === g) }))
    .filter(x => x.codes.length > 0)
    .map(x => ({
      key: `grp-${x.g}`,
      itemType: ContextualMenuItemType.Section,
      sectionProps: {
        title: x.g,
        items: x.codes.map(c => ({ key: c, text: ACTION_LABEL[c], iconProps: { iconName: ACTION_ICON[c] }, onClick: () => { openBulk(c); } }))
      }
    }));

  const exportCsv = (): void => {
    if (!activeTable) {
      return;
    }
    const stamp = new Date().toISOString().substring(0, 10);
    downloadText(`${activeTable.title.replace(/[^\w\-äöüÄÖÜß ]/g, '')}_${stamp}.csv`, toCsv(filtered, visibleColumns), 'text/csv;charset=utf-8');
  };

  const columnMenu: IContextualMenuItem[] = allColumns.map(c => ({
    key: c.field,
    text: c.label,
    canCheck: true,
    checked: !hiddenSet[c.field],
    onClick: (ev?: React.MouseEvent<HTMLElement> | React.KeyboardEvent<HTMLElement>) => {
      if (ev) { ev.preventDefault(); }
      toggleColumn(c.field);
      return false;
    }
  }));

  const countFor = (t: ITableConfig): string | undefined => {
    const k = kpis[t.key];
    if (k && k.status === 'ready' && k.total !== undefined && k.loadKey === keyFor(t)) {
      return formatCount(k.total, k.totalAtLeast);
    }
    const d = data[t.key];
    if (d && d.status === 'ready' && d.loadKey === keyFor(t)) {
      return formatNumber(d.records.length) + (d.truncated ? '+' : '');
    }
    return undefined;
  };

  /**
   * Anzahl der angezeigten Einträge – gut sichtbar neben dem Suchfeld.
   * Gefiltert/gesucht: „9 von 571 Einträgen“ (hervorgehoben), sonst „571 Einträge“.
   */
  const renderResultBadge = (): JSX.Element => {
    const narrowed = activeFilterCount > 0;
    const more = state && state.truncated ? '+' : '';
    let content: React.ReactNode;
    if (loading) {
      content = 'Wird geladen …';
    } else if (partial) {
      content = `Lädt … ${formatNumber(records.length)}${serverTotal && serverTotal.total !== undefined ? ` von ${formatCount(Math.min(serverTotal.total, maxRecords), serverTotal.totalAtLeast && serverTotal.total < maxRecords)}` : ''}`;
    } else if (narrowed) {
      content = <><strong>{formatNumber(filtered.length)}</strong> von {formatNumber(records.length)}{more} {records.length === 1 ? 'Eintrag' : 'Einträgen'}</>;
    } else {
      content = <><strong>{formatNumber(records.length)}{more}</strong> {records.length === 1 ? 'Eintrag' : 'Einträge'}</>;
    }
    return (
      <span
        className={`${styles.resultBadge} ${narrowed && !loading && !partial ? styles.resultBadgeActive : ''}`}
        role="status"
        aria-live="polite"
        title={narrowed ? 'Angezeigte Einträge (nach Suche und Filtern) von allen geladenen Einträgen' : 'Geladene Einträge'}
      >
        {narrowed && !loading && !partial && <Icon iconName="Filter" />}
        {content}
      </span>
    );
  };


  /** Hinweis: Bereiche außerhalb des CoE, die mit den aktuellen Rechten nicht sichtbar sind. */
  const renderAccessNotice = (): JSX.Element | null => {
    if (!blocked.length || accessDismissed) {
      return null;
    }
    const areaOf = (t: ITableConfig): string => (isDefaultEnvKey(t.key) ? 'Default Environment' : t.key.indexOf(PIPELINE_KEY_PREFIX) === 0 ? GROUP_ALM : t.group || 'Weitere Umgebung');
    const groups: { area: string; host: string; titles: string[]; status: IAccessState['status'] }[] = [];
    blocked.forEach(t => {
      const area = areaOf(t);
      const host = hostOf(t.environmentUrl || '');
      let g = groups.filter(x => x.area === area && x.host === host)[0];
      if (!g) {
        g = { area, host, titles: [], status: access[t.key].status };
        groups.push(g);
      }
      g.titles.push(t.title);
      if (access[t.key].status === 'denied') {
        g.status = 'denied';
      }
    });
    const anyDenied = groups.some(g => g.status === 'denied');
    const reason = (g: { area: string; status: IAccessState['status'] }): string => (g.status === 'denied'
      ? 'kein Zugriff mit deinem aktuellen Konto'
      : g.status === 'missing'
        ? (g.area === GROUP_ALM ? 'Pipelines-Tabellen nicht gefunden – ist das richtige Host-Environment gewählt?' : 'Tabelle in dieser Umgebung nicht gefunden')
        : 'nicht erreichbar');
    return (
      <div className={styles.accessNotice} role="status">
        <span className={styles.accessIcon}><Icon iconName={anyDenied ? 'Lock' : 'Info'} /></span>
        <div className={styles.accessText}>
          <div className={styles.accessTitle}>
            {anyDenied ? 'Power-Platform-Adminrolle erforderlich – folgende Bereiche sind gerade nicht sichtbar' : 'Einige Bereiche sind nicht verfügbar'}
          </div>
          <ul className={styles.accessList}>
            {groups.map(g => (
              <li key={`${g.area}|${g.host}`}>
                <strong>{g.area}</strong> · {g.titles.join(', ')} <span className={styles.accessHost}>({g.host})</span> – {reason(g)}
              </li>
            ))}
          </ul>
          {anyDenied && <div className={styles.accessHint}>{ADMIN_ROLE_HINT}</div>}
        </div>
        <div className={styles.accessActions}>
          <DefaultButton text="Erneut prüfen" iconProps={{ iconName: 'Refresh' }} onClick={refreshEverything} />
          <IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel="Hinweis ausblenden" title="Hinweis ausblenden" onClick={() => setAccessDismissed(true)} />
        </div>
      </div>
    );
  };

  /** Zugang zum CoE-Dataverse wird geprüft bzw. fehlt: statt des Cockpits eine Erklärung, was zu tun ist. */
  const renderAccessGate = (): JSX.Element => {
    const host = hostOf(props.environmentUrl);
    if (coeAccess.status === 'checking') {
      return (
        <div className={styles.state} data-access-gate="checking">
          <Spinner size={SpinnerSize.large} label="Zugriff auf das CoE-Inventar wird geprüft …" />
        </div>
      );
    }
    const denied = coeAccess.status === 'denied';
    const missing = coeAccess.status === 'missing';
    const consent = /AADSTS65001|consent|zustimm/i.test(coeAccess.message || '');
    return (
      <div className={styles.state} data-access-gate={coeAccess.status}>
        <div className={`${styles.stateIcon} ${styles.stateIconDanger}`}><Icon iconName={denied ? 'Lock' : missing ? 'Database' : 'PlugDisconnected'} /></div>
        <p className={styles.stateTitle}>
          {denied ? 'Kein Zugriff auf das CoE-Inventar' : missing ? 'CoE-Inventar in dieser Umgebung nicht gefunden' : 'Verbindung zum CoE-Inventar nicht möglich'}
        </p>
        <p className={styles.stateText}>
          {denied
            ? `Das CoE Cockpit zeigt die Daten aus dem CoE-Dataverse (${host}). Dein Konto darf diese Daten nicht lesen – deshalb wird das Cockpit nicht angezeigt. Rechte auf diese SharePoint-Seite allein reichen dafür nicht aus.`
            : missing
              ? `In der Umgebung ${host} gibt es die Tabellen des CoE Starter Kits nicht. Bitte die Umgebungs-URL in den Webpart-Einstellungen prüfen.`
              : 'Der Lesezugriff auf das CoE-Dataverse konnte nicht bestätigt werden. Aus Sicherheitsgründen wird das Cockpit erst angezeigt, wenn der Zugriff bestätigt ist.'}
        </p>
        {denied && (
          <div className={styles.steps}>
            <div className={styles.step}>
              <span className={styles.stepNo}>1</span>
              <span className={styles.stepTitle}>Sicherheitsrolle im CoE-Environment</span>
              Ein Administrator des CoE-Environments weist dir die Rolle „Power Platform Admin SR“ (aus dem CoE Starter Kit) zu – Power Platform Admin Center → Environments → {host} → Benutzer.
            </div>
            <div className={styles.step}>
              <span className={styles.stepNo}>2</span>
              <span className={styles.stepTitle}>Sicherheitsgruppe</span>
              Ist das CoE-Environment mit einer Sicherheitsgruppe geschützt, musst du Mitglied dieser Gruppe sein.
            </div>
            <div className={styles.step}>
              <span className={styles.stepNo}>3</span>
              <span className={styles.stepTitle}>Rolle über PIM</span>
              Hängt dein Zugriff an der Rolle „Power Platform Administrator“, aktiviere sie unter „Meine Rollen“ und prüfe danach erneut.
            </div>
          </div>
        )}
        {consent && (
          <p className={styles.stateText}>Hinweis: Der API-Zugriff „Dynamics CRM“ ist für SharePoint vermutlich noch nicht genehmigt (SharePoint Admin Center → Erweitert → API-Zugriff).</p>
        )}
        {coeAccess.message && <p className={`${styles.stateText} ${styles.mono}`}>{coeAccess.message}</p>}
        <div className={styles.stateActions}>
          <PrimaryButton text="Erneut prüfen" iconProps={{ iconName: 'Refresh' }} onClick={() => setAccessTick(t => t + 1)} />
          {denied && props.aadTokenProviderFactory && props.showMyRoles !== false && (
            <DefaultButton text="Meine Rollen" iconProps={{ iconName: 'Permissions' }} onClick={() => setRolesOpen(true)} />
          )}
          {isEditMode && <DefaultButton text="Webpart-Einstellungen" iconProps={{ iconName: 'Settings' }} onClick={openSettings} />}
        </div>
      </div>
    );
  };

  const renderOnboarding = (): JSX.Element => (
    <div className={styles.state}>
      <div className={styles.stateIcon}><Icon iconName="PlugConnected" /></div>
      <p className={styles.stateTitle}>Mit der CoE-Umgebung verbinden</p>
      <p className={styles.stateText}>
        Das Cockpit liest die Tabellen des CoE Starter Kits direkt aus Dataverse. Trage dazu die URL deiner CoE-Umgebung in den Webpart-Eigenschaften ein.
      </p>
      <div className={styles.steps}>
        <div className={styles.step}>
          <span className={styles.stepNo}>1</span>
          <span className={styles.stepTitle}>Umgebungs-URL eintragen</span>
          z. B. https://contoso-coe.crm4.dynamics.com
        </div>
        <div className={styles.step}>
          <span className={styles.stepNo}>2</span>
          <span className={styles.stepTitle}>API-Zugriff genehmigen</span>
          SharePoint Admin Center → Erweitert → API-Zugriff → „Dynamics CRM“ genehmigen
        </div>
        <div className={styles.step}>
          <span className={styles.stepNo}>3</span>
          <span className={styles.stepTitle}>Tabellen anpassen</span>
          Apps, Flows, Environments und Maker sind vorkonfiguriert – weitere Tabellen per Editor ergänzen.
        </div>
      </div>
      {isEditMode && (
        <div className={styles.stateActions}>
          <PrimaryButton text="Webpart-Einstellungen" iconProps={{ iconName: 'Settings' }} onClick={openSettings} />
        </div>
      )}
    </div>
  );

  const renderDefaultEnvironment = (): JSX.Element => {
    if (defaultEnv.status === 'idle' || defaultEnv.status === 'loading') {
      return (
        <div className={styles.envBanner}>
          <div className={styles.envBannerInfo}>
            <div className={styles.envBannerIcon}><Icon iconName="Home" /></div>
            <div style={{ flex: '1 1 auto' }}>
              <span className={styles.skeleton} style={{ width: 120, marginBottom: 8 }} />
              <span className={styles.skeleton} style={{ width: 260, height: 16 }} />
            </div>
          </div>
        </div>
      );
    }
    if (defaultEnv.status === 'error' || defaultEnv.status === 'notfound' || !defaultEnv.env) {
      const configured = !!(props.defaultEnvironmentId || '').trim();
      return (
        <div className={styles.state}>
          <div className={`${styles.stateIcon} ${defaultEnv.status === 'error' ? styles.stateIconDanger : ''}`}><Icon iconName="Home" /></div>
          <p className={styles.stateTitle}>Default Environment {defaultEnv.status === 'error' ? 'konnte nicht ermittelt werden' : 'nicht gefunden'}</p>
          <p className={styles.stateText}>
            {defaultEnv.status === 'error'
              ? 'Die Umgebungen konnten nicht aus dem CoE-Inventar gelesen werden.'
              : configured
                ? 'Die in den Webpart-Eigenschaften gewählte Umgebung ist im CoE-Inventar nicht (mehr) vorhanden.'
                : 'Im CoE-Inventar gibt es keine Umgebung vom Typ „Default“. Wähle das Default Environment in den Webpart-Eigenschaften aus.'}
          </p>
          {defaultEnv.error && <p className={`${styles.stateText} ${styles.mono}`}>{defaultEnv.error}</p>}
          {isEditMode && (
            <div className={styles.stateActions}>
              <PrimaryButton text="Webpart-Einstellungen" iconProps={{ iconName: 'Settings' }} onClick={openSettings} />
            </div>
          )}
        </div>
      );
    }

    const env = defaultEnv.env;
    const linkId = environmentLinkId(env);
    const dataverseUrl = (props.defaultEnvironmentDataverseUrl || '').trim() || env.dataverseUrl;
    const autoDetected = !(props.defaultEnvironmentId || '').trim();

    return (
      <>
        <div className={styles.envBanner}>
          <div className={styles.envBannerInfo}>
            <div className={styles.envBannerIcon}><Icon iconName="Home" /></div>
            <div style={{ minWidth: 0, flex: '1 1 auto' }}>
              <div className={styles.envBannerEyebrow}>
                Default Environment{autoDetected ? ' · automatisch erkannt' : ''}
              </div>
              <div className={styles.envBannerTitle}>{env.name}</div>
              <div className={styles.envBannerMeta}>
                <span className={styles.envChip} title="Umgebungs-ID">{linkId}</span>
                {dataverseUrl && <span className={styles.envChip} title="Dataverse">{hostOf(dataverseUrl)}</span>}
              </div>
            </div>
            <a
              className={styles.envBannerLink}
              href={ppacEnvironmentUrl(linkId, dataverseUrl)}
              target="_blank"
              rel="noopener noreferrer"
            >
              Im Admin Center öffnen <Icon iconName="OpenInNewWindow" />
            </a>
          </div>
          <div className={styles.envStats} role="tablist" aria-label="Default Environment">
            {defaultTables.map(t => {
              const k = kpis[t.key];
              const active = t.key === activeKey;
              return (
                <button
                  key={t.key}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  className={`${styles.envStat} ${active ? styles.envStatActive : ''}`}
                  onClick={() => setActiveKey(t.key)}
                >
                  <span className={styles.envStatIcon}><Icon iconName={t.icon || 'Table'} /></span>
                  <span className={styles.envStatText}>
                    <span className={styles.envStatLabel}>{t.title}</span>
                    {!k || k.status === 'loading'
                      ? <span className={styles.skeleton} style={{ width: 48, height: 18, marginTop: 3 }} />
                      : <span className={styles.envStatValue}>{k.status === 'error' || k.total === undefined ? '–' : formatCount(k.total, k.totalAtLeast)}</span>}
                  </span>
                </button>
              );
            })}
          </div>
        </div>
        {renderBody()}
      </>
    );
  };

  /** Wechselt den Reiter und setzt dort Filter (z. B. aus der Übersicht). */
  const navigate = (tableKey: string, nextFilters?: { [field: string]: IColumnFilter }): void => {
    pendingSearchRef.current = undefined;
    if (tableKey === activeKey) {
      setFilters(nextFilters || {});
      setSearch('');
      setPage(0);
      return;
    }
    pendingFiltersRef.current = nextFilters;
    setActiveKey(tableKey);
  };

  /** Konfigurierte Tabelle zu einem logischen Namen (für das Durchklicken). */
  const tableForLogical = (logical: string): ITableConfig | undefined =>
    tables.filter(t => t.logicalName === logical && !t.environmentUrl)[0] || pipelineTables.filter(t => t.logicalName === logical)[0];

  /** Verknüpften Datensatz in der Detailansicht öffnen (vollständig nachladen, dann „durchklicken“). */
  const openRelated = (logical: string, id: string): void => {
    const t = tableForLogical(logical);
    const svc = serviceFor(t);
    if (!t || !svc) {
      return;
    }
    svc.getEntityMeta(t.logicalName)
      .then(meta => svc.getRecords({ ...t, key: `_open_${t.key}`, strictFilter: true, filter: `${meta.primaryId} eq ${id}` }, 1)
        .then(res => {
          if (res.records.length) {
            setPanelStack(prev => prev.concat([{ table: t, record: res.records[0], meta: res.meta }]));
          }
        }))
      .catch(() => undefined);
  };

  // Datensatz aus einem geteilten Link einmalig öffnen
  React.useEffect(() => {
    const r = initialViewRef.current && initialViewRef.current.r;
    if (!service || !r || !r.l || !r.id) {
      return;
    }
    initialViewRef.current = { ...initialViewRef.current, r: undefined };
    openRelated(r.l, r.id);
  }, [service]);

  // Aktuelle Ansicht in die Adresse schreiben (teilbarer Link)
  React.useEffect(() => {
    const f: { [field: string]: IColumnFilter } = {};
    activeFilterFields.forEach(field => { f[field] = filters[field]; });
    const top = panelStack.length ? panelStack[panelStack.length - 1] : undefined;
    const topId = top && top.meta ? String(top.record[top.meta.primaryId] || '') : '';
    writeViewState({
      t: activeKey,
      f,
      q: search,
      r: top && topId && !top.table.virtual ? { l: top.table.logicalName, id: topId } : undefined
    });
  }, [activeKey, filters, search, panelStack]);

  /** Datensatz aus Übersicht, Sicherheit oder Suche in der Detailansicht öffnen. */
  const openRecord = (t: ITableConfig, record: IRecord, primaryId: string, meta?: IEntityMeta): void => setPanelStack([{
    table: t, record,
    meta: meta || { logicalName: t.logicalName, entitySetName: '', primaryId, primaryName: (t.columns[0] && t.columns[0].field) || '', displayName: t.title }
  }]);

  /** Reiter wechseln und dort suchen (aus der Suche über alle Bereiche). */
  const navigateSearch = (tableKey: string, query: string): void => {
    if (tableKey === activeKey) {
      setFilters({});
      setSearch(query);
      setPage(0);
      return;
    }
    pendingFiltersRef.current = undefined;
    pendingSearchRef.current = query;
    setActiveKey(tableKey);
  };

  const inOverview = props.showOverview && activeKey === OVERVIEW_KEY;
  const inSecurity = props.showSecurity && activeKey === SECURITY_KEY;
  const inActionLog = props.showActions && activeKey === ACTION_LOG_KEY;
  const inTenant = props.showActions && activeKey === TENANT_KEY;
  const inCredits = props.showCopilotCredits && (activeKey === CREDITS_KEY || activeKey === BILLING_KEY);
  const inPremium = props.showPremium2027 !== false && activeKey === PREMIUM_KEY;
  const inUserLicenses = props.showUserLicenses !== false && activeKey === USER_LICENSES_KEY;
  const inOrphans = props.showOrphans !== false && activeKey === ORPHANS_KEY;
  const inConnections = props.showConnections !== false && activeKey === CONNECTIONS_KEY;
  /** Tabelle „Connectors“ (Ziel des Zurück-Knopfs in „Verbindungen“) */
  const connectorsTable = tables.filter(t => t.logicalName === 'admin_connector')[0];
  const inSolutionCleanup = solutionCleanup && !!activeTable && activeTable.logicalName === 'admin_solution' && !activeTable.unavailable;
  const inactiveMonths = inactiveMonthsOf(props.inactiveMonths);
  const inEmptyEnvs = subView === 'emptyEnvs' && !!activeTable && activeTable.logicalName === 'admin_environment' && !activeTable.unavailable && !activeTable.environmentUrl;
  const inUnusedAgents = subView === 'unusedAgents' && !!activeTable && activeTable.logicalName === 'admin_pva' && !activeTable.unavailable && !activeTable.environmentUrl;
  const inLicenseOpt = props.showLicenseOptimization !== false && activeKey === LICENSE_OPT_KEY;
  const inStorage = props.showStorage !== false && activeKey === STORAGE_KEY;
  const inMessages = props.showMessageCenter !== false && activeKey === MESSAGES_KEY;
  const inDlp = props.showDlp !== false && activeKey === DLP_KEY;
  const inPipelineHosts = props.showPipelineHosts !== false && activeKey === PIPELINES_KEY;
  const inHelp = activeKey === HELP_KEY;
  /** Warum „Verwaiste Ressourcen“ nicht neu zuweisen darf (leer = darf). */
  const orphanActHint = canAct ? '' : !props.showActions ? 'Aktionen sind in den Webpart-Einstellungen ausgeschaltet.'
    : !isGroupMember ? `Neu zuweisen, deaktivieren und löschen dürfen Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ mit aktiver Rolle „Power Platform Administrator“.`
      : !adminRoleActive ? 'Neu zuweisen, Deaktivieren und Löschen sind ausgeblendet, weil die Rolle „Power Platform Administrator“ gerade nicht aktiv ist (PIM).'
        : 'Die Aktionsliste ist noch nicht eingerichtet (Webpart-Einstellungen → Aktionen).';
  /** Warum Verbindungen bzw. Solutions nicht gelöscht werden dürfen (leer = dürfen). */
  const deleteActHint = canAct ? '' : !props.showActions ? 'Aktionen sind in den Webpart-Einstellungen ausgeschaltet.'
    : !isGroupMember ? `Löschen dürfen Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ mit aktiver Rolle „Power Platform Administrator“.`
      : !adminRoleActive ? 'Löschen ist ausgeblendet, weil die Rolle „Power Platform Administrator“ gerade nicht aktiv ist (PIM).'
        : 'Die Aktionsliste ist noch nicht eingerichtet (Webpart-Einstellungen → Aktionen).';
  /** Warum Copilot-Credits nicht zugewiesen werden dürfen (leer = dürfen). */
  const creditActHint = canAct ? '' : !props.showActions ? 'Aktionen sind in den Webpart-Einstellungen ausgeschaltet.'
    : !isGroupMember ? `Zuweisungen ändern dürfen Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ mit aktiver Rolle „Power Platform Administrator“.`
      : !adminRoleActive ? 'Ändern ist gesperrt, weil die Rolle „Power Platform Administrator“ gerade nicht aktiv ist (PIM).'
        : 'Die Aktionsliste ist noch nicht eingerichtet (Webpart-Einstellungen → Aktionen).';
  /** Warum „Mich als Systemadministrator hinzufügen“ nicht geht (leer = geht). */
  const selfAdminActHint = canAct ? '' : !props.showActions ? 'Aktionen sind in den Webpart-Einstellungen ausgeschaltet.'
    : !isGroupMember ? `Rollen zuweisen dürfen Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ mit aktiver Rolle „Power Platform Administrator“.`
      : !adminRoleActive ? 'Gesperrt, weil die Rolle „Power Platform Administrator“ gerade nicht aktiv ist (PIM).'
        : 'Die Aktionsliste ist noch nicht eingerichtet (Webpart-Einstellungen → Aktionen).';
  /** Pipelines aller Hosts – für die Februar-Auswertung (Pipeline-Ziele müssen Managed bleiben) */
  const loadPipelines = React.useCallback(
    () => (service ? loadPipelineIndex(props.aadHttpClientFactory, service, props.pipelinesHostUrl || '', undefined, props.platformHostUrl || '')
      : Promise.reject(new Error('Kein CoE-Environment'))),
    [service, props.aadHttpClientFactory, props.pipelinesHostUrl, props.platformHostUrl]
  );
  // Pipelines-Hosts im Hintergrund vorladen: Die Suche über alle Environments dauert, das Ergebnis bleibt einen Tag im Browser.
  // Nur mit aktiver Adminrolle – ohne Rolle verweigern die meisten Environments den Zugriff, die Suche liefe dann bei jedem Start.
  const pipelinesPrefetched = React.useRef<string>('');
  React.useEffect(() => {
    if (!service || props.showPipelineHosts === false || !adminRoleActive) {
      return undefined;
    }
    const key = `${service.baseUrl}|${props.pipelinesHostUrl || ''}|${props.platformHostUrl || ''}`;
    if (pipelinesPrefetched.current === key) {
      return undefined;
    }
    // etwas später starten, damit Übersicht und Tabellen zuerst laden; nur, wenn noch kein gültiges Suchergebnis im Browser liegt
    const t = window.setTimeout(() => {
      pipelinesPrefetched.current = key;
      if (!readHostScan()) {
        loadPipelines().catch(() => undefined);
      }
    }, 15000);
    return () => window.clearTimeout(t);
  }, [service, props.showPipelineHosts, props.pipelinesHostUrl, props.platformHostUrl, adminRoleActive, loadPipelines]);
  /** Warum die DLP-Ansicht nicht speichern darf (leer = darf). */
  const dlpActHint = canAct ? '' : !props.showActions ? 'Bearbeiten, Kopieren und Löschen sind aus, weil die Aktionen in den Webpart-Einstellungen ausgeschaltet sind.'
    : !isGroupMember ? `Bearbeiten, Kopieren und Löschen dürfen Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ mit aktiver Rolle „Power Platform Administrator“.`
      : !adminRoleActive ? 'Bearbeiten, Kopieren und Löschen sind ausgeblendet, weil die Rolle „Power Platform Administrator“ gerade nicht aktiv ist (PIM).'
        : 'Die Aktionsliste ist noch nicht eingerichtet (Webpart-Einstellungen → Aktionen).';
  const devState = data[DEV_ENV_KEY];
  const devAffected = devState && devState.status === 'ready'
    ? {
      count: devState.records.length,
      empty: devState.records.filter(r => r[DEV_FIELDS.recommendation] === RECOMMENDATION.empty).length,
      disabled: devState.records.filter(r => r[DEV_FIELDS.state] === 'Deaktiviert').length
    }
    : undefined;
  /**
   * Kennzahlenleiste: zusätzliche Abweichung bei Environments aus der bereits geladenen Auswertung –
   * bis zur Sperre „vor Sperre“, danach „vor Löschung“ (wie Übersicht und Banner der Ansicht).
   */
  const kpiEnvTable = tables.filter(t => t.logicalName === 'admin_environment')[0];
  const kpiExtras = kpiEnvTable && devAffected && devAffected.count > 0
    ? {
      [kpiEnvTable.key]: {
        value: devAffected.count, label: devEnvDeadline().key === 'devDelete' ? 'vor Löschung' : 'vor Sperre', tone: 'danger' as const,
        onClick: () => navigate(devTables.length ? devTables[0].key : kpiEnvTable.key)
      }
    }
    : undefined;
  /**
   * Abweichung einer Kennzahl („718 verwaist“): Tabelle mit passendem Spaltenfilter öffnen (dieselben Filter wie die Kacheln der
   * Übersicht). Ist zum OData-Filter der Kennzahl kein Spaltenfilter bekannt (eigene Kennzahl), bleibt die Abweichung reiner Text.
   */
  const kpiHighlightAction = (key: string): (() => void) | undefined => {
    const t = tables.filter(x => x.key === key)[0];
    const f = t && t.kpi ? quickFilterFor(t.kpi.highlightFilter) : undefined;
    return f ? () => navigate(key, f) : undefined;
  };

  const renderMain = (): JSX.Element => (inHelp
    ? (
      <HelpView
        themeVars={themeVars}
        nav={navItems.map((n): IHelpNavItem => ({ key: n.key, title: n.title, group: n.group, icon: n.icon, open: n.onClick }))}
        focusKey={helpFrom}
        access={{
          coeHost: envValid ? hostOf(props.environmentUrl) : '',
          groupName: props.actionsGroup || DEFAULT_ACTION_GROUP,
          isGroupMember: actionSetup ? isGroupMember : undefined,
          roleState: roleStatus ? roleStatus.state : undefined,
          roleChecking,
          actionsEnabled: !!props.showActions,
          listExists: actionSetup ? actionSetup.listExists : undefined,
          canAct
        }}
        onOpenRoles={props.aadTokenProviderFactory && props.showMyRoles !== false ? () => setRolesOpen(true) : undefined}
      />
    )
    : inMessages
    ? <MessageCenterView graphFactory={props.msGraphClientFactory} reloadKey={String(refreshTick)} roleKey={String(roleTick)} />
    : inPipelineHosts && service
    ? (
      <PipelinesView
        service={service}
        factory={props.aadHttpClientFactory}
        configuredHost={props.pipelinesHostUrl || ''}
        platformHost={props.platformHostUrl || ''}
        reloadKey={String(reloadTick)}
        onOpenEnvironment={id => openRelated('admin_environment', id)}
      />
    )
    : inDlp && service
    ? (
      <DlpView
        service={service}
        factory={props.aadHttpClientFactory}
        maxRecords={50000}
        reloadKey={String(reloadTick)}
        canAct={canAct}
        actHint={dlpActHint}
        actions={actionService}
        requestedBy={props.currentUser.displayName}
        onOpen={(logical, id) => openRelated(logical, id)}
        onActionsChanged={refreshActions}
      />
    )
    : inStorage && service
    ? (
      <StorageView
        service={service}
        ppApi={ppApi}
        reloadKey={String(reloadTick)}
        onOpenEnvironment={id => openRelated('admin_environment', id)}
        factory={props.aadHttpClientFactory}
        themeVars={themeVars}
        act={props.showActions ? {
          canAct, actHint: selfAdminActHint, actions: actionService, direct: directActions, requestedBy: props.currentUser.displayName,
          tokenFactory: props.aadTokenProviderFactory, onActionsChanged: refreshActions
        } : undefined}
      />
    )
    : inLicenseOpt && service
    ? <LicenseOptimizationView service={service} graphFactory={props.msGraphClientFactory} reloadKey={String(refreshTick)} />
    : inOrphans && service
    ? (
      <OrphansView
        service={service}
        maxRecords={maxRecords}
        reloadKey={String(reloadTick)}
        canAct={canAct}
        actHint={orphanActHint}
        actions={actionService}
        direct={directActions}
        requestedBy={props.currentUser.displayName}
        onOpen={(logical, id) => openRelated(logical, id)}
        onActionsChanged={refreshActions}
        deleteRequiresStop={props.deleteRequiresStop}
            purgeFlow={props.purgeFlow}
        openActions={actionItems}
      />
    )
    : inConnections && service
    ? (
      <ConnectionsView
        service={service}
        factory={props.aadHttpClientFactory}
        tokenFactory={props.aadTokenProviderFactory}
        reloadKey={String(reloadTick)}
        inactiveMonths={inactiveMonths}
        initialFilter={connJump.filter}
        filterSeq={connJump.seq}
        roleActive={adminRoleActive}
        canAct={canAct}
        actHint={deleteActHint}
        actions={actionService}
        direct={directActions}
        requestedBy={props.currentUser.displayName}
        openActions={actionItems}
        onActionsChanged={refreshActions}
        onOpenEnvironment={id => openRelated('admin_environment', id)}
        onBack={connectorsTable ? () => setActiveKey(connectorsTable.key) : undefined}
        backLabel={connectorsTable ? connectorsTable.title : undefined}
        onNotifyOwners={isGroupMember ? (rows, labelOf) => openOwnerMail('connerror', connErrorGroups(rows, labelOf)) : undefined}
        onFullScan={kpiHistory ? n => { kpiHistory.saveToday({ ConnErrors: n }, props.currentUser.displayName, ['ConnErrors']).catch(() => undefined); } : undefined}
      />
    )
    : inUserLicenses
    ? <UserLicensesView graphFactory={props.msGraphClientFactory} reloadKey={String(refreshTick)} refreshAt={refreshAt} />
    : inPremium && service
    ? (
      <PremiumView
        service={service}
        graphFactory={props.msGraphClientFactory}
        ppApi={props.showCopilotCredits ? ppApi : undefined}
        managedField={props.devEnvManagedField}
        reloadKey={String(refreshTick)}
        pipelinesKey={`${refreshTick}|${roleTick}`}
        roleActive={adminRoleActive}
        onOpenApp={id => openRelated('admin_app', id)}
        loadPipelines={props.showPipelineHosts !== false ? loadPipelines : undefined}
      />
    )
    : inCredits
    ? (
      <CopilotCreditsView
        api={ppApi}
        mode={activeKey === BILLING_KEY ? 'billing' : 'credits'}
        reloadKey={String(reloadTick)}
        onSwitch={m => setActiveKey(m === 'billing' ? BILLING_KEY : CREDITS_KEY)}
        edit={props.showActions ? {
          canAct, actHint: creditActHint, actions: actionService, direct: directActions, requestedBy: props.currentUser.displayName,
          tokenFactory: props.aadTokenProviderFactory, onActionsChanged: refreshActions
        } : undefined}
      />
    )
    : inOverview && service
    ? (
      <OverviewView
        service={service}
        tables={tables}
        reloadKey={`${mainKey}|${msKey}`}
        devAffected={devAffected}
        premium={props.showPremium2027 !== false ? { managedField: props.devEnvManagedField } : undefined}
        showDevEnvironments={props.showDevEnvironments}
        onOpenSecurity={props.showSecurity ? () => setActiveKey(SECURITY_KEY) : undefined}
        onNavigate={navigate}
        onOpenRecord={openRecord}
        history={kpiHistory ? { service: kpiHistory, ppApi: props.showCopilotCredits ? ppApi : undefined, by: props.currentUser.displayName } : undefined}
      />
    )
    : inSecurity && service
      ? <SecurityView service={service} tables={tables} reloadKey={`${mainKey}|${msKey}`} onNavigate={navigate} onOpenRecord={openRecord} />
      : inTenant
        ? (
          <TenantSettingsView
            direct={directActions}
            actions={actionService}
            canAct={canAct}
            actHint={canAct ? '' : orphanActHint.replace('Neu zuweisen, deaktivieren und löschen dürfen', 'Ändern dürfen').replace('Neu zuweisen, Deaktivieren und Löschen sind', 'Ändern ist')}
            requestedBy={props.currentUser.displayName}
            tokenFactory={props.aadTokenProviderFactory}
            themeVars={themeVars}
            onChanged={refreshActions}
          />
        )
      : inActionLog
        ? <ActionLogView items={actionItems} loading={actionLoading} problem={actionProblem || (actionSetup && !actionSetup.listExists ? 'Die Liste „CoE Cockpit Aktionen“ ist noch nicht eingerichtet (Webpart-Eigenschaften → Aktionen).' : '')} onRefresh={refreshActions} />
        : inSolutionCleanup && service
          ? (
            <SolutionCleanupView
              service={service}
              factory={props.aadHttpClientFactory}
              tokenFactory={props.aadTokenProviderFactory}
              maxRecords={maxRecords}
              reloadKey={String(reloadTick)}
              inactiveMonths={inactiveMonths}
              roleActive={adminRoleActive}
              canAct={canAct}
              actHint={deleteActHint}
              actions={actionService}
              direct={directActions}
              requestedBy={props.currentUser.displayName}
              openActions={actionItems}
              onActionsChanged={refreshActions}
              onOpen={(logical, id) => openRelated(logical, id)}
              onBack={() => setSolutionCleanup(false)}
              onDataChanged={() => setReloadTick(t => t + 1)}
            />
          )
        : inEmptyEnvs && service
          ? (
            <EmptyEnvironmentsView
              service={service}
              reloadKey={String(reloadTick)}
              inactiveMonths={inactiveMonths}
              hideMicrosoftApps={props.hideMicrosoftApps !== false}
              onOpen={(logical, id) => openRelated(logical, id)}
              onBack={() => setSubView('')}
            />
          )
        : inUnusedAgents && service
          ? (
            <UnusedAgentsView
              service={service}
              ppApi={props.showCopilotCredits ? ppApi : undefined}
              reloadKey={String(reloadTick)}
              onOpen={(logical, id) => openRelated(logical, id)}
              onBack={() => setSubView('')}
            />
          )
        : inDevView ? renderDevEnvironments() : inDefaultView ? renderDefaultEnvironment() : renderBody());

  /** Reiter „Betroffen ab 15.12.“: Hinweis-Banner mit Frist, Kacheln als Schnellfilter, darunter die Tabelle. */
  const renderDevEnvironments = (): JSX.Element => {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const days = Math.round((DEV_ENV_DEADLINES.block.getTime() - today.getTime()) / 86400000);
    const deleteDays = Math.round((DEV_ENV_DEADLINES.delete.getTime() - today.getTime()) / 86400000);
    const countdown = days > 1 ? `noch ${formatNumber(days)} Tage` : days === 1 ? 'noch 1 Tag' : days === 0 ? 'heute'
      : deleteDays > 0 ? `gesperrt – Löschung in ${formatNumber(deleteDays)} Tagen` : 'Löschung läuft';
    const devState = data[DEV_ENV_KEY];
    const ready = !!devState && devState.status === 'ready';
    const rows = ready ? devState.records : [];
    const isFilter = (field: string, value: string): boolean => !!filters[field] && !!filters[field].values && filters[field].values!.length === 1 && filters[field].values![0] === value;
    const allActive = activeFilterFields.length === 0 && !search;
    const byRec = (rec: string, label: string, icon: string): { key: string; label: string; value: number; icon: string; active: boolean; onClick: () => void } => ({
      key: rec, label, icon,
      value: rows.filter(r => r[DEV_FIELDS.recommendation] === rec).length,
      active: isFilter(DEV_FIELDS.recommendation, rec) && activeFilterFields.length === 1,
      onClick: () => { setFilters({ [DEV_FIELDS.recommendation]: { values: [rec] } }); setSearch(''); setPage(0); }
    });
    // Adressen der Maker aller aktuell gefilterten Environments (ohne Doppelte)
    const mailTargets: string[] = [];
    (ready ? filtered : []).forEach(r => String(r[DEV_FIELDS.makerEmails] || '').split(',').map(x => x.trim()).filter(x => !!x)
      .forEach(a => { if (mailTargets.indexOf(a) < 0) { mailTargets.push(a); } }));
    const tiles = [
      { key: 'all', label: 'Betroffen', value: rows.length, icon: 'Warning', active: allActive,
        onClick: () => { setFilters({}); setSearch(''); setPage(0); } },
      byRec(RECOMMENDATION.inUse, 'In Nutzung', 'Rocket'),
      byRec(RECOMMENDATION.inactive, 'Inaktiv > 90 Tage', 'Clock'),
      byRec(RECOMMENDATION.empty, 'Leer', 'Inbox'),
      byRec(RECOMMENDATION.disabled, 'Deaktiviert', 'Blocked2'),
      // nur wenn die Aktivität für einzelne Environments nicht ermittelt werden konnte
      ...(rows.some(r => r[DEV_FIELDS.recommendation] === RECOMMENDATION.unknown) ? [byRec(RECOMMENDATION.unknown, 'Unbekannt', 'Unknown')] : []),
      {
        key: 'notnotified', label: 'Noch nicht verständigt', icon: 'Mail',
        value: rows.filter(r => !notifyLog[String(r.admin_environmentid || '').toLowerCase()]).length,
        active: isFilter(DEV_FIELDS.notified, NOTIFIED.no) && activeFilterFields.length === 1,
        onClick: () => { setFilters({ [DEV_FIELDS.notified]: { values: [NOTIFIED.no] } }); setSearch(''); setPage(0); }
      }
    ];
    return (
      <>
        <div className={`${styles.envBanner} ${styles.devBanner}`}>
          <div className={styles.envBannerInfo}>
            <div className={`${styles.envBannerIcon} ${styles.devBannerIcon}`}><Icon iconName="Warning" /></div>
            <div style={{ minWidth: 0, flex: '1 1 auto' }}>
              <div className={styles.envBannerEyebrow}>Microsoft-Änderung · Developer-Environments</div>
              <div className={styles.envBannerTitle}>Ab 15.12.2026 werden nicht verwaltete Developer-Environments gesperrt</div>
              <div className={styles.devBannerText}>
                Ab 15.01.2027 werden sie gelöscht. Managed Developer-Environments sind nicht betroffen.
                Ein Environment bleibt erhalten, wenn es auf Managed umgestellt wird – dann braucht aber jeder,
                der dort Apps nutzt, eine Premium-Lizenz (ab Februar 2027 werden Apps für User ohne Lizenz blockiert); für Agents (Copilot Studio)
                gilt auch eine Copilot-Studio-Lizenz bzw. Microsoft 365 Copilot.
              </div>
            </div>
            <span className={styles.devCountdown} title="Sperre am 15.12.2026">
              <Icon iconName="Clock" /> {countdown}
            </span>
          </div>
          {isGroupMember && (
          <div className={styles.devActions}>
            <span className={styles.devActionsText}>
              <Icon iconName="Mail" /> Maker verständigen: einzeln über das Brief-Symbol in der Zeile oder alle gefilterten auf einmal – je Environment eine eigene E-Mail.
            </span>
            <span className={styles.grow} />
            <PrimaryButton
              text={`Alle gefilterten verständigen (${formatNumber(ready ? filtered.length : 0)})`}
              iconProps={{ iconName: 'Send' }}
              disabled={!ready || filtered.length === 0}
              onClick={() => {
                const list = filtered.slice();
                refreshNotifyLog().catch(() => undefined).then(() => setBulkRecords(list), () => setBulkRecords(list));
              }}
            />
            <DefaultButton
              text={addressesCopied || `E-Mail-Adressen kopieren (${formatNumber(mailTargets.length)})`}
              iconProps={{ iconName: addressesCopied ? 'CheckMark' : 'Copy' }}
              disabled={!ready || mailTargets.length === 0}
              title="Adressen aller Maker der gefilterten Environments kopieren – z. B. für eine Sammelmail in BCC"
              onClick={() => copyText(mailTargets.join('; ')).then(ok => {
                setAddressesCopied(ok ? `${formatNumber(mailTargets.length)} Adressen kopiert` : 'Kopieren nicht möglich');
                window.setTimeout(() => setAddressesCopied(''), 2500);
              })}
            />
          </div>
          )}
          <div className={`${styles.envStats} ${styles.devStats}`} role="group" aria-label="Schnellfilter">
            {tiles.map(t => (
              <button
                key={t.key}
                type="button"
                aria-pressed={t.active}
                className={`${styles.envStat} ${t.active ? styles.envStatActive : ''}`}
                onClick={t.onClick}
              >
                <span className={styles.envStatIcon}><Icon iconName={t.icon} /></span>
                <span className={styles.envStatText}>
                  <span className={styles.envStatLabel}>{t.label}</span>
                  {ready
                    ? <span className={styles.envStatValue}>{formatNumber(t.value)}</span>
                    : <span className={styles.skeleton} style={{ width: 48, height: 18, marginTop: 3 }} />}
                </span>
              </button>
            ))}
          </div>
        </div>
        {renderBody()}
      </>
    );
  };

  const renderBody = (): JSX.Element => {
    if (!activeTable) {
      return (
        <div className={styles.state}>
          <div className={styles.stateIcon}><Icon iconName="Table" /></div>
          <p className={styles.stateTitle}>Keine Tabellen konfiguriert</p>
          <p className={styles.stateText}>Öffne den Tabellen-Editor, um Dataverse-Tabellen hinzuzufügen.</p>
          {isEditMode && <div className={styles.stateActions}><PrimaryButton text="Tabellen verwalten" onClick={() => setEditorOpen(true)} /></div>}
        </div>
      );
    }
    if (activeTable.unavailable) {
      return (
        <div className={styles.state}>
          <div className={styles.stateIcon}><Icon iconName="Info" /></div>
          <p className={styles.stateTitle}>{activeTable.title} nicht verfügbar</p>
          <p className={styles.stateText}>{activeTable.unavailable}</p>
          {isEditMode && (
            <div className={styles.stateActions}>
              <DefaultButton text="Webpart-Einstellungen" iconProps={{ iconName: 'Settings' }} onClick={openSettings} />
            </div>
          )}
        </div>
      );
    }
    if (state && state.status === 'error') {
      return (
        <div className={styles.state}>
          <div className={`${styles.stateIcon} ${styles.stateIconDanger}`}><Icon iconName="ErrorBadge" /></div>
          <p className={styles.stateTitle}>{activeTable.title} konnten nicht geladen werden</p>
          <p className={styles.stateText}>{state.errorHint}</p>
          <p className={`${styles.stateText} ${styles.mono}`}>{state.error}</p>
          <div className={styles.stateActions}>
            <DefaultButton text="Erneut versuchen" iconProps={{ iconName: 'Refresh' }} onClick={refreshEverything} />
          </div>
        </div>
      );
    }
    // Default Environment und „Betroffen ab 15.12.“ haben ein eigenes Banner: kein Seitentitel der Mandanten-Tabelle, keine Mandanten-Kennzahlen
    const special = !!inDefaultView || !!inDevView;
    return (
      <div className={styles.pageMain}>
        {!special && (
          <div className={styles.pageHead}>
            <div className={styles.pageHeadText}>
              {activeTable.group && <div className={styles.crumb}>{activeTable.group}<Icon iconName="ChevronRightSmall" /></div>}
              <h1 className={styles.pageTitle}>{activeTable.title}</h1>
            </div>
          </div>
        )}
        {showKpis && !special && !(kpiFolded && design.kpiLayout === 'bar') && (
          <KpiStrip
            tables={tables}
            kpis={kpis}
            activeKey={activeKey}
            onSelect={setActiveKey}
            highlightAction={kpiHighlightAction}
            extras={kpiExtras}
            onFold={design.kpiLayout === 'bar' ? () => { kpiFocusRef.current = 'fold'; setKpiFolded(true); } : undefined}
          />
        )}
        {showKpis && !special && kpiFolded && design.kpiLayout === 'bar' && tables.some(t => t.showInKpis !== false && !!t.logicalName) && (
          <KpiFoldedBar onUnfold={() => { kpiFocusRef.current = 'unfold'; setKpiFolded(false); }} />
        )}
        <section className={styles.tableCard} aria-label={activeTable.title}>
        <div className={styles.toolbar}>
          <SearchBox
            placeholder={`${activeTable.title} durchsuchen`}
            value={search}
            onChange={(_e, v) => { setSearch(v || ''); setPage(0); }}
            styles={{ root: { width: 240, height: 30, borderRadius: 'var(--coe-r-6, 6px)' } }}
          />
          {renderResultBadge()}
          {/* Chip nur, wenn ein Reiter den Filter nicht schon zeigt (ein einzelner Wert); mehrere Werte aus dem Spaltenfilter bleiben als Chip sichtbar */}
          {activeFilterFields.filter(f => !quickFields.some(q => q.field === f) || !filters[f].values || filters[f].values!.length !== 1).map(f => (
            <button
              key={f}
              type="button"
              className={styles.filterChip}
              onClick={() => setColumnFilter(f, undefined)}
              title="Filter entfernen"
            >
              <Icon iconName="FilterSolid" className={styles.filterChipIcon} />
              <span className={styles.ellipsis}>{describeFilter(columnByField[f], filters[f])}</span>
              <Icon iconName="Cancel" className={styles.filterChipClose} />
            </button>
          ))}
          {activeFilterCount > 0 && (
            <button type="button" className={styles.textButton} onClick={() => { setFilters({}); setSearch(''); setPage(0); }}>
              Alle zurücksetzen
            </button>
          )}
          {activeTable.logicalName === 'admin_connector' && props.showConnections !== false && (
            <ActionButton className={styles.toolButton} iconProps={{ iconName: 'PlugDisconnected' }} data-conn-unused-link="1"
              title="Verbindungen live prüfen: welche werden in keinem Flow, keiner App und keiner Solution mehr verwendet?"
              onClick={() => { setConnJump(j => ({ filter: 'unused', seq: j.seq + 1 })); setActiveKey(CONNECTIONS_KEY); }}>
              Nicht mehr genutzte Verbindungen
            </ActionButton>
          )}
          {activeTable.logicalName === 'admin_flow' && !activeTable.environmentUrl && !activeTable.virtual && isGroupMember && (
            <ActionButton className={styles.toolButton} iconProps={{ iconName: 'Mail' }} data-flow-susp-notify="1"
              title="Alle gesperrten Flows (nicht nur die geladene Seite) nach Besitzer gruppieren und jeder Person eine Sammel-Mail mit Sperrgrund und Link senden"
              disabled={ownerMailBusy}
              onClick={notifySuspendedOwners}>
              {ownerMailBusy ? 'Lädt gesperrte Flows …' : 'Gesperrte: Besitzer benachrichtigen'}
            </ActionButton>
          )}
          {activeTable.logicalName === 'admin_environment' && !activeTable.environmentUrl && !activeTable.virtual && (
            <ActionButton className={styles.toolButton} iconProps={{ iconName: 'Broom' }} data-empty-envs-open="1"
              title={`Environments ohne Apps, Flows, Agents, Desktop Flows und Power Pages – Kandidaten zum Aufräumen (inaktiv seit über ${inactiveMonths} Monaten)`}
              onClick={() => setSubView('emptyEnvs')}>
              Leere Environments
            </ActionButton>
          )}
          {activeTable.logicalName === 'admin_pva' && !activeTable.environmentUrl && !activeTable.virtual && (
            <ActionButton className={styles.toolButton} iconProps={{ iconName: 'Blocked2' }} data-unused-agents-open="1"
              title="Agents ohne Unterhaltungen im Zeitraum – mit Copilot-Credits-Verbrauch je Agent"
              onClick={() => setSubView('unusedAgents')}>
              Ohne Nutzung
            </ActionButton>
          )}
          {activeTable.logicalName === 'admin_solution' && (
            <ActionButton className={styles.toolButton} iconProps={{ iconName: 'UserRemove' }} data-sol-cleanup-open="1"
              title={`Solutions ohne (gültigen) Besitzer bzw. Maker, die seit über ${inactiveMonths} Monaten nicht mehr genutzt wurden`}
              onClick={() => setSolutionCleanup(true)}>
              Ohne gültigen Besitzer
            </ActionButton>
          )}
          {activeTable.logicalName === 'admin_app' && !activeTable.environmentUrl && !activeTable.virtual && props.hideMicrosoftApps !== false && (
            <ActionButton className={styles.toolButton} iconProps={{ iconName: msAppsShown ? 'Hide3' : 'View' }} data-msapps-toggle={msAppsShown ? 'shown' : 'hidden'}
              aria-pressed={msAppsShown}
              title={msAppsShown
                ? 'Microsoft-Standard-Apps wieder ausblenden'
                : 'Ausgeblendet: Apps mit Besitzer „SYSTEM“ (von Microsoft installiert, z. B. „Dynamics 365 App for Outlook“) und bekannte Microsoft-Apps (z. B. „Kanalintegrationsframework“). Klicken zum Einblenden.'}
              onClick={() => { setMsAppsShown(v => !v); setPage(0); }}>
              {msAppsShown ? 'Microsoft-Apps ausblenden' : 'Microsoft-Apps einblenden'}
            </ActionButton>
          )}
          {quickFields.map(f => (
            <QuickFilter key={`q-${f.field}`} column={columnByField[f.field]} records={filterSource(f.field)} filter={filters[f.field]}
              emptyLabel={f.emptyLabel} onChange={flt => setColumnFilter(f.field, flt)} />
          ))}
          <span className={styles.grow} />
          <TooltipHost content={`Zeilenhöhe: ${density === 'compact' ? 'Kompakt' : density === 'standard' ? 'Standard' : 'Komfortabel'}${densityOverride ? ' – nur für Sie' : ''}`}>
            <IconButton
              iconProps={{ iconName: 'LineSpacing' }}
              ariaLabel="Zeilenhöhe"
              onRenderMenuIcon={() => null}
              menuProps={{
                shouldFocusOnMount: true,
                items: [
                  { key: 'compact', text: 'Kompakt (32 px)', canCheck: true, checked: density === 'compact', onClick: () => chooseDensity('compact') },
                  { key: 'standard', text: 'Standard (40 px)', canCheck: true, checked: density === 'standard', onClick: () => chooseDensity('standard') },
                  { key: 'comfortable', text: 'Komfortabel (44 px)', canCheck: true, checked: density === 'comfortable', onClick: () => chooseDensity('comfortable') },
                  { key: 'div', itemType: 1 },
                  { key: 'page', text: 'Standard der Seite verwenden', disabled: !densityOverride, onClick: () => chooseDensity(undefined) }
                ]
              }}
            />
          </TooltipHost>
          <TooltipHost content="Spalten ein-/ausblenden">
            {wide === '' && !narrow
              ? <ActionButton className={styles.toolButton} iconProps={{ iconName: 'ColumnOptions' }} ariaLabel="Spalten" menuProps={{ items: columnMenu, shouldFocusOnMount: true }} onRenderMenuIcon={() => null}>Spalten</ActionButton>
              : <IconButton iconProps={{ iconName: 'ColumnOptions' }} ariaLabel="Spalten" menuProps={{ items: columnMenu, shouldFocusOnMount: true }} onRenderMenuIcon={() => null} />}
          </TooltipHost>
          <TooltipHost content="Als CSV exportieren (Excel)">
            {wide === '' && !narrow
              ? <ActionButton className={styles.toolButton} iconProps={{ iconName: 'ExcelDocument' }} ariaLabel="Export" onClick={exportCsv} disabled={loading || filtered.length === 0}>Excel</ActionButton>
              : <IconButton iconProps={{ iconName: 'ExcelDocument' }} ariaLabel="Export" onClick={exportCsv} disabled={loading || filtered.length === 0} />}
          </TooltipHost>
        </div>

        {ownerMailNote && activeTable.logicalName === 'admin_flow' && (
          <div className={styles.notices}>
            <MessageBar messageBarType={ownerMailNote.type === 'error' ? MessageBarType.error : MessageBarType.info} isMultiline={true} onDismiss={() => setOwnerMailNote(undefined)} dismissButtonAriaLabel="Schließen">
              {ownerMailNote.text}
            </MessageBar>
          </div>
        )}
        {state && (state.warnings.length > 0 || state.truncated) && (
          <div className={styles.notices}>
            {state.truncated && (
              <MessageBar messageBarType={MessageBarType.info} isMultiline={false}>
                Geladen sind die ersten {formatNumber(records.length)}
                {serverTotal && serverTotal.total !== undefined ? ` von ${formatCount(serverTotal.total, serverTotal.totalAtLeast)} Einträgen` : ' Einträge'}
                {activeTable.defaultSort ? ' (nach der Standardsortierung)' : ''}. Suche und Spaltenfilter berücksichtigen nur diese Einträge.
                Das Limit lässt sich in den Webpart-Eigenschaften erhöhen (bis {formatNumber(50000)}).
              </MessageBar>
            )}
            {state.warnings.length > 0 && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
                {state.warnings.map(w => <div key={w}>{w}</div>)}
              </MessageBar>
            )}
          </div>
        )}

        {/* Auswahlleiste nur bei Auswahl – Sammel-Aktionen an genau einer Stelle */}
        {bulkEnabled && bulkRows.length > 0 && (
          <div className={styles.bulkBar} data-bulk-bar="1">
            <Icon iconName="CheckMark" className={styles.bulkCheck} />
            <span><b>{formatNumber(bulkRows.length)}</b> von {formatNumber(filtered.length)} ausgewählt</span>
            {bulkRows.length < filtered.length && (
              <button type="button" className={styles.textButton} disabled={!filtered.length}
                onClick={() => {
                  setBulkSel(prev => { const n = { ...prev }; filtered.forEach(r => { const k = bulkKey(r); if (k) { n[k] = true; } }); return n; });
                  // die Schaltfläche verschwindet danach – Fokus auf „Aktionen für Auswahl“, damit er nicht an den Seitenanfang fällt
                  // (ist sie gesperrt, auf die nächste bedienbare Schaltfläche der Leiste)
                  focusLater(() => {
                    if (bulkActionsRef.current) {
                      bulkActionsRef.current.focus();
                    }
                    const bar = rootRef.current && rootRef.current.querySelector<HTMLElement>('[data-bulk-bar]');
                    if (bar && !bar.contains(document.activeElement)) {
                      const next = bar.querySelector<HTMLElement>('button:not([disabled])');
                      if (next) {
                        next.focus();
                      }
                    }
                  });
                }}>
                Alle {formatNumber(filtered.length)} gefilterten auswählen
              </button>
            )}
            <span className={styles.grow} />
            <PrimaryButton
              componentRef={bulkActionsRef}
              text={bulkLoading ? 'Auswahl wird geprüft …' : `Aktionen für Auswahl (${formatNumber(bulkRows.length)})`}
              iconProps={{ iconName: 'LightningBolt' }}
              disabled={bulkLoading || !actionService}
              menuProps={{ items: bulkMenu }}
              data-bulk-menu="1"
              className={styles.bulkPrimary}
            />
            <TooltipHost content="Auswahl aufheben">
              <IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel="Auswahl aufheben" onClick={() => {
                setBulkSel({});
                // die Leiste verschwindet – Fokus auf „Alle auf dieser Seite auswählen“ der Tabelle
                focusLater(() => {
                  const el = rootRef.current && rootRef.current.querySelector<HTMLElement>('[data-select-page]');
                  if (el) {
                    el.focus();
                  }
                });
              }} />
            </TooltipHost>
          </div>
        )}

        <DataTable
          columns={visibleColumns}
          records={pageRows}
          selection={bulkEnabled ? {
            isSelected: r => !!bulkSel[bulkKey(r)],
            onToggle: r => setBulkSel(prev => { const n = { ...prev }; const k = bulkKey(r); if (n[k]) { delete n[k]; } else if (k) { n[k] = true; } return n; }),
            onTogglePage: (rows, select) => setBulkSel(prev => { const n = { ...prev }; rows.forEach(r => { const k = bulkKey(r); if (!k) { return; } if (select) { n[k] = true; } else { delete n[k]; } }); return n; })
          } : undefined}
          idField={state && state.meta ? state.meta.primaryId : ''}
          loading={loading}
          compact={compact}
          sort={sort}
          filters={filters}
          themeVars={themeVars}
          getFilterSource={filterSource}
          onSort={onSort}
          onSetSort={(field, desc) => { setSort({ field, desc }); setPage(0); }}
          onFilterChange={setColumnFilter}
          onOpen={r => activeTable && setPanelStack([{ table: activeTable, record: r, meta: state ? state.meta : undefined }])}
          rowAction={inDevView && isGroupMember ? {
            icon: 'Mail',
            label: 'Maker per E-Mail verständigen',
            isDisabled: r => !r[DEV_FIELDS.makerEmails],
            onClick: r => { refreshNotifyLog().catch(() => undefined); setNotifyRecord(r); }
          } : undefined}
        />

        {!loading && filtered.length === 0 && (
          <div className={styles.state}>
            <div className={styles.stateIcon}><Icon iconName={records.length ? 'SearchIssue' : 'Inbox'} /></div>
            <p className={styles.stateTitle}>{records.length ? 'Keine Treffer' : 'Keine Einträge'}</p>
            <p className={styles.stateText}>
              {records.length ? 'Passe die Suche oder die Filter an.' : 'Diese Tabelle enthält (mit dem aktuellen Filter) keine Datensätze.'}
            </p>
            {records.length > 0 && activeFilterCount > 0 && (
              <div className={styles.stateActions}>
                <DefaultButton text="Alle Filter zurücksetzen" iconProps={{ iconName: 'ClearFilter' }} onClick={() => { setFilters({}); setSearch(''); setPage(0); }} />
              </div>
            )}
          </div>
        )}

        {!loading && filtered.length > 0 && (
          <TableFooter
            page={safePage}
            pageCount={pageCount}
            pageSize={pageSize}
            pageSizes={PAGE_SIZES}
            total={filtered.length}
            onPage={setPage}
            onPageSize={n => { setPageSize(n); setPage(0); }}
          />
        )}
        </section>
      </div>
    );
  };

  /**
   * Environment im Panel: Datensatz inkl. der erledigten Cockpit-Aktionen, die das CoE-Inventar noch nicht zeigt, und das
   * Wissen für die Aktionen (Protokoll für die 30-Tage-Regel beim Löschen, CoE-Environment). undefined = kein Environment.
   */
  const panelEnvState = (): { record: IRecord; id: string; applied: IActionItem[]; ctx: { history?: IActionItem[] | null; coeHost?: string } } | undefined => {
    if (!panel || panel.table.logicalName !== 'admin_environment') {
      return undefined;
    }
    const base = actionRecord() || panel.record;
    const res = resourceOf('admin_environment', base);
    if (!res || !res.id) {
      return undefined;
    }
    const key = res.id.toLowerCase();
    const logged = envHistory[key];
    // Gezielt gelesene Einträge + die neuesten aus der allgemeinen Liste (dort stehen gerade erledigte schon drin)
    const recent = (actionItems || []).filter(i => i.resourceType === 'environment' && i.resourceId.toLowerCase() === key);
    const merged: IActionItem[] = [];
    const seen: { [id: number]: boolean } = {};
    (logged || []).concat(recent).forEach(i => { if (!seen[i.id]) { seen[i.id] = true; merged.push(i); } });
    const overlay = withEnvActions(base, merged, res.id);
    return {
      record: overlay.record, id: res.id, applied: overlay.applied,
      ctx: { history: logged === undefined ? undefined : logged === null ? null : merged, coeHost: envValid ? hostOf(props.environmentUrl).toLowerCase() : undefined }
    };
  };

  /** Hinweis, wenn erledigte Environment-Aktionen im CoE-Inventar noch nicht zu sehen sind. */
  const panelEnvInfo = (): string | undefined => {
    const env = canAct ? panelEnvState() : undefined;
    if (!env || !env.applied.length) {
      return undefined;
    }
    const dt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });
    const list = env.applied.map(i => `${ACTION_LABEL[i.action]} (${dt.format(new Date(i.completedAt || i.created))}, ${i.requestedBy})`).join('; ');
    return `Laut Aktionsprotokoll erledigt: ${list}. Das CoE-Inventar zeigt das erst nach dem nächsten Sync – die Schaltflächen berücksichtigen es schon.`;
  };

  // Protokoll „deaktivieren/aktivieren“ des geöffneten Environments lesen (30-Tage-Regel beim Löschen)
  const panelEnvId = panel && panel.table.logicalName === 'admin_environment' && canAct && actionService
    ? (() => { const r = resourceOf('admin_environment', actionRecord() || panel.record); return r && r.id ? r.id : ''; })()
    : '';
  const panelEnvKey = panelEnvId.toLowerCase();
  React.useEffect(() => {
    if (!panelEnvKey || !actionService) {
      return;
    }
    let cancelled = false;
    actionService.listFor(panelEnvId, ['envdisable', 'envenable']).then(
      items => { if (!cancelled) { setEnvHistory(prev => ({ ...prev, [panelEnvKey]: items || null })); } },
      () => { if (!cancelled) { setEnvHistory(prev => ({ ...prev, [panelEnvKey]: null })); } }
    );
    return () => { cancelled = true; };
  }, [panelEnvKey, actionService, envHistoryTick]);

  /** Schaltflächen im Bereich „Aktionen“: Mail + Environment (Betroffen ab 15.12.) bzw. Apps und Flows. */
  const panelActions = (): { key: string; text: string; icon: string; disabled?: boolean; title?: string; group?: string; onClick: () => void }[] | undefined => {
    if (!panel) {
      return undefined;
    }
    if (!isGroupMember) {
      return undefined;
    }
    const out: { key: string; text: string; icon: string; disabled?: boolean; title?: string; group?: string; onClick: () => void }[] = [];
    const isDev = panel.table.key === DEV_ENV_KEY;
    // „Nachfrage Verwendung“: Mail an den Besitzer (für alle Inventar-Bereiche, unabhängig von der Aktionsliste)
    if (!panel.table.virtual && usageSupported(panel.table.logicalName)) {
      const pid = (panel.meta && panel.meta.primaryId) || `${panel.table.logicalName}id`;
      const asked = notifyLog[usageLogKey(panel.table.logicalName, String(panel.record[pid] || ''))];
      out.push({
        key: 'usage', text: 'Nachfrage Verwendung', icon: 'Mail', group: GROUP_COMMUNICATION,
        title: asked ? `Bereits nachgefragt – ${describeEntry(asked)}` : 'E-Mail an den Besitzer: Wird die Komponente noch benötigt?',
        onClick: () => { refreshNotifyLog().catch(() => undefined); setUsageTarget({ table: panel.table, record: panel.record, primaryId: pid }); }
      });
    }
    if (isDev) {
      out.push({
        key: 'mail', text: 'Maker per E-Mail verständigen', icon: 'Mail', group: GROUP_COMMUNICATION,
        disabled: !panel.record[DEV_FIELDS.makerEmails],
        title: panel.record[DEV_FIELDS.makerEmails] ? undefined : 'Im CoE ist kein Maker mit E-Mail-Adresse erfasst.',
        onClick: () => { refreshNotifyLog().catch(() => undefined); setNotifyRecord(panel.record); }
      });
    }
    // Aktionen für Apps, Flows, Solutions und Environments (Environments: Tabelle „Environments“ und „Betroffen ab 15.12.“)
    const env = panelEnvState();
    const rec = env ? env.record : actionRecord() || panel.record;
    const res = canAct ? resourceOf(panel.table.logicalName, rec) : undefined;
    // gelöschte Flows: nur „Wiederherstellen“ (actionsFor liefert dann nur diese Aktion)
    if (res && !isDeletedInCoe(res.type, rec)) {
      // „In Arbeit“ länger als 15 Minuten (Aufträge an den Flow: 90 Minuten) bzw. „Angefordert“ länger als 30 Minuten (Flow aus, noch nicht
      // eingerichtet oder auf einer anderen Website) gilt als hängengeblieben und sperrt nicht mehr
      const pending = hasOpenRequest(actionItems, res.id);
      // dieselbe Environment-Aktion 60 Minuten nach „Erledigt“ nicht noch einmal anbieten (gemeinsame Regel mit den Sammel-Aktionen)
      const recentEnv = (code: ActionCode): IActionItem | undefined => (res.type === 'environment' ? recentEnvAction(actionItems, res.id, code) : undefined);
      const fmtTime = (iso: string): string => new Intl.DateTimeFormat('de-AT', { hour: '2-digit', minute: '2-digit' }).format(new Date(iso));
      actionsFor(res.type, rec, props.deleteRequiresStop, env ? { id: res.id, ctx: env.ctx } : undefined, props.purgeFlow).forEach(a => {
        const recent = recentEnv(a.code);
        out.push({
          key: a.code,
          text: ACTION_LABEL[a.code].replace(' (Benutzer)', '').replace(' (Mitbesitzer)', ''),
          icon: ACTION_ICON[a.code],
          group: ACTION_GROUP[a.code],
          disabled: !!a.disabled || pending || actionExtraPending || !!recent,
          title: actionExtraPending ? 'Daten für die Aktionen werden geladen …' : pending ? 'Für diese Ressource läuft bereits ein Auftrag.'
            : recent ? `Bereits um ${fmtTime(recent.completedAt || recent.created)} ausgeführt (${recent.requestedBy}) – Microsoft setzt die Änderung im Hintergrund um.`
              : a.disabled,
          onClick: () => { setActionSeq(n => n + 1); setActionTarget({ logicalName: panel.table.logicalName, record: rec, code: a.code }); }
        });
      });
    }
    return out.length ? out : undefined;
  };

  /** Warum im Bereich „Aktionen“ nichts angeboten wird. */
  const panelActionsNote = (): string => {
    if (!isGroupMember) {
      return isEditMode
        ? `Aktionen sind nur für Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ sichtbar (Webpart-Einstellungen → Aktionen). Andere sehen diesen Abschnitt nicht.`
        : '';
    }
    if (!panel || !(panel.table.logicalName === 'admin_app' || panel.table.logicalName === 'admin_flow' || panel.table.logicalName === 'admin_solution' || panel.table.logicalName === 'admin_environment')) {
      return 'Für diesen Bereich gibt es keine Aktionen.';
    }
    if (!props.showActions) {
      return 'Aktionen sind in den Webpart-Eigenschaften ausgeschaltet.';
    }
    if (!actionSetup) {
      return 'Berechtigung wird geprüft …';
    }
    if (!actionSetup.listExists) {
      return 'Aktionen sind noch nicht eingerichtet: in den Webpart-Eigenschaften unter „Aktionen für Apps und Flows“ Gruppe anlegen und Aktionsliste einrichten.';
    }
    if (!actionSetup.isMember) {
      return `Aktionen dürfen nur Mitglieder der SharePoint-Gruppe „${props.actionsGroup}“ auslösen.`;
    }
    if (!adminRoleActive) {
      return roleNote();
    }
    return 'Für diesen Datensatz gibt es keine Aktionen.';
  };

  /** Hinweis für Gruppenmitglieder, wenn die Admin-Aktionen wegen der Rolle ausgeblendet sind. */
  const roleNote = (): string => roleChecking && !roleStatus
    ? 'Die Admin-Rolle wird geprüft …'
    : 'Die Aktionen (Quarantäne, Löschen, Besitzer, Freigaben …) sind ausgeblendet, weil die Rolle „Power Platform Administrator“ gerade nicht aktiv ist. '
      + 'In PIM aktivieren und danach rechts oben beim Rollen-Abzeichen „Erneut prüfen“.';

  /** Zusätzlicher Hinweis unter den (Mail-)Schaltflächen, wenn Admin-Aktionen nur wegen der Rolle fehlen. */
  const panelRoleInfo = (): string | undefined => {
    if (!panel || adminRoleActive || !isGroupMember || !props.showActions || !actionSetup || !actionSetup.listExists) {
      return undefined;
    }
    const actionable = panel.table.logicalName === 'admin_app' || panel.table.logicalName === 'admin_flow' || panel.table.logicalName === 'admin_solution' || panel.table.logicalName === 'admin_environment';
    return actionable ? roleNote() : undefined;
  };

  // Aktionsfelder des geöffneten Datensatzes direkt laden (alle Spalten, damit ältere CoE-Versionen ohne einzelne Felder nicht scheitern)
  React.useEffect(() => {
    if (!actionExtraKey || !service || !props.showActions) {
      return;
    }
    let cancelled = false;
    const sep = actionExtraKey.indexOf(':');
    const logical = actionExtraKey.substring(0, sep);
    const id = actionExtraKey.substring(sep + 1);
    const done = (rec: IRecord): void => {
      if (!cancelled) {
        setActionExtra(prev => ({ ...prev, [actionExtraKey]: rec }));
      }
    };
    if (!id) {
      done({});
      return;
    }
    service.getRecord(logical, id).then(async full => {
      const picked: IRecord = {};
      ACTION_FIELDS[logical].forEach(f => {
        if (f in full) {
          picked[f] = full[f];
        }
        // formatierter Wert (z. B. Auswahlspalte „Environment Type“ älterer CoE-Versionen)
        const fv = `${f}@OData.Community.Display.V1.FormattedValue`;
        if (fv in full) {
          picked[fv] = full[fv];
        }
      });
      // Solution: Dataverse-URL des Environments (für „Solution löschen“)
      const envId = logical === 'admin_solution' ? String(full._admin_solutionenvironment_value || '') : '';
      if (envId) {
        try {
          const env = await service.getRecord('admin_environment', envId);
          picked.__envurl = String(env.admin_environmentcdsinstanceurl || '').replace(/\/+$/, '');
        } catch {
          // ohne URL bleibt „Solution löschen“ gesperrt
        }
      }
      done(picked);
    }, () => done({}));
    return () => { cancelled = true; };
  }, [actionExtraKey, service, props.showActions, actionExtraTick]);

  /** Geöffneten Datensatz neu laden (nach einer Aktion); gelöschte schließen das Panel. */
  const refreshPanelRecord = (finished?: IActionItem): void => {
    const top = panel;
    if (finished && finished.resourceType === 'environment') {
      setEnvHistoryTick(t => t + 1);
    }
    if (actionExtraKey) {
      setActionExtra(prev => {
        const next = { ...prev };
        delete next[actionExtraKey];
        return next;
      });
      setActionExtraTick(t => t + 1);
    }
    if (top && top.table.virtual) {
      // Berechnete Tabelle (Betroffen ab 15.12.): Zustand lokal nachführen, Tabelle neu laden
      if (finished && finished.status === 'Erledigt') {
        const patchFields: IRecord = finished.action === 'envmanaged' ? { [DEV_FIELDS.managed]: 'Ja' }
          : finished.action === 'envunmanaged' ? { [DEV_FIELDS.managed]: 'Nein' }
            : finished.action === 'envdisable' ? { [DEV_FIELDS.state]: 'Deaktiviert' }
              : finished.action === 'envenable' ? { [DEV_FIELDS.state]: 'Aktiv' } : {};
        setPanelStack(prev => prev.map(e => (e.record === top.record ? { ...e, record: { ...e.record, ...patchFields } } : e)));
        setReloadTick(t => t + 1);
      }
      return;
    }
    const svc = top ? serviceFor(top.table) : undefined;
    if (!top || !svc || !top.meta || !top.meta.primaryId) {
      return;
    }
    const id = String(top.record[top.meta.primaryId] || '');
    svc.getRecords({ ...top.table, key: `_reopen_${top.table.key}`, strictFilter: true, filter: `${top.meta.primaryId} eq ${id}` }, 1).then(r => {
      setPanelStack(prev => {
        if (!prev.length || prev[prev.length - 1].record !== top.record) {
          return prev;
        }
        return r.records.length
          ? prev.slice(0, prev.length - 1).concat([{ ...top, record: r.records[0] }])
          : prev.slice(0, prev.length - 1);
      });
      setReloadTick(t => t + 1);
    }, () => undefined);
  };

  /** Letzte Aufträge zur geöffneten App bzw. zum geöffneten Flow. */
  /** Letzte erledigte Cockpit-Aktion zum geöffneten Datensatz (aus dem bereits geladenen Aktionsprotokoll) */
  const panelLastAction = (): { code: string; label: string; date: string; by: string; reason?: string; status?: string } | undefined => {
    const rec = actionRecord();
    const res = panel && rec && canAct ? resourceOf(panel.table.logicalName, rec) : undefined;
    const it = res ? itemsFor(actionItems, res.id).filter(i => i.status === 'Erledigt')[0] : undefined;
    return it ? { code: it.action, label: ACTION_LABEL[it.action] || it.action, date: it.completedAt || it.created, by: it.requestedBy, reason: it.reason, status: it.status } : undefined;
  };
  /**
   * Auftrag, der den aktuellen Zustand gesetzt hat (Quarantäne bzw. Environment deaktiviert) – für die Ursachen-Box, auch wenn
   * danach andere Aktionen liefen. Gilt nur, wenn danach nicht schon das Gegenteil (Aufheben bzw. Aktivieren) erledigt wurde.
   */
  const panelStateAction = (): { code: string; label: string; date: string; by: string; reason?: string; status?: string } | undefined => {
    const pair: ActionCode[] | undefined = !panel ? undefined
      : panel.table.logicalName === 'admin_app' ? ['quarantine', 'unquarantine']
        : panel.table.logicalName === 'admin_environment' ? ['envdisable', 'envenable'] : undefined;
    const rec = actionRecord();
    const res = pair && panel && rec && canAct ? resourceOf(panel.table.logicalName, rec) : undefined;
    // Liste ist nach Zeit absteigend sortiert: erster passender Eintrag = jüngster
    const it = res && pair ? itemsFor(actionItems, res.id).filter(i => i.status === 'Erledigt' && pair.indexOf(i.action) >= 0)[0] : undefined;
    return it && pair && it.action === pair[0]
      ? { code: it.action, label: ACTION_LABEL[it.action] || it.action, date: it.completedAt || it.created, by: it.requestedBy, reason: it.reason, status: it.status }
      : undefined;
  };
  const panelActionHistory = (): JSX.Element | undefined => {
    const rec = actionRecord();
    const res = panel && rec && canAct ? resourceOf(panel.table.logicalName, rec) : undefined;
    const list = res ? itemsFor(actionItems, res.id).slice(0, 3) : [];
    if (!list.length) {
      return undefined;
    }
    const dt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' });
    return (
      <div className={styles.actionHistory} style={themeVars}>
        {list.map(i => (
          <React.Fragment key={i.id}>
            <div className={styles.actionHistoryRow}>
              <Icon iconName={ACTION_ICON[i.action] || 'Settings'} />
              <span>{ACTION_LABEL[i.action]}{i.targetName ? ` – ${i.targetName}` : ''}</span>
              <span className={styles.metaText}>{dt.format(new Date(i.created))} · {i.requestedBy}</span>
              <span className={`${styles.actionHistoryStatus} ${i.status === 'Erledigt' ? styles.bulkOk : i.status === 'Fehler' || i.status === 'Abgelehnt' ? styles.bulkErr : styles.bulkInfo}`}>{i.status}</span>
            </div>
            {/* für alle Einträge: lädt offene nach und hält die Rückmeldung nach „Auftrag zurückziehen“ sichtbar (auch wenn der Status dann endgültig ist) */}
            <PendingRequestHint item={i} actions={actionService} by={props.currentUser.displayName} onChanged={refreshActions} />
          </React.Fragment>
        ))}
      </div>
    );
  };

  // ---------- Navigation (Reiter bzw. gruppierte Seitenleiste wie in der CoE Admin View) ----------
  interface INavItem { key: string; title: string; icon: string; group: string; count?: string; active: boolean; danger?: boolean; locked?: boolean; hint?: { tone?: string; label: string }; onClick: () => void }
  const navItems: INavItem[] = (props.showOverview
    ? [{ key: OVERVIEW_KEY, title: 'Übersicht', icon: 'ViewDashboard', group: START_GROUP, active: !!inOverview, onClick: () => setActiveKey(OVERVIEW_KEY) }]
    : [] as INavItem[]).concat(props.showMessageCenter !== false
    ? [{ key: MESSAGES_KEY, title: 'Was ändert Microsoft?', icon: 'Megaphone', group: START_GROUP, active: !!inMessages, onClick: () => setActiveKey(MESSAGES_KEY) }]
    : []).concat(tables.map(t => ({
    key: t.key, title: t.title, icon: t.icon || 'Table', group: t.group || DEFAULT_GROUP,
    count: countFor(t), active: t.key === activeKey, onClick: () => { setSolutionCleanup(false); setSubView(''); setActiveKey(t.key); },
    // Hinweis-Punkt bei Handlungsbedarf (nur bereits geladene Kennzahlen, keine zusätzlichen Abfragen)
    hint: design.navHints && t.kpi && kpis[t.key] && (kpis[t.key].highlight || 0) > 0
      ? { tone: t.kpi.tone, label: `${formatCount(kpis[t.key].highlight || 0)} ${t.kpi.highlightLabel || ''}`.trim() }
      : undefined
  })));
  if (props.showConnections !== false) {
    // direkt hinter „Connectors“ (gleiche Gruppe), sonst ans Ende des Inventars
    const connTable = tables.filter(t => t.logicalName === 'admin_connector')[0];
    const connItem: INavItem = {
      key: CONNECTIONS_KEY, title: 'Verbindungen', icon: 'PlugConnected', group: (connTable && connTable.group) || DEFAULT_GROUP,
      active: !!inConnections, onClick: () => setActiveKey(CONNECTIONS_KEY)
    };
    const at = connTable ? navItems.map(n => n.key).indexOf(connTable.key) : -1;
    if (at >= 0) {
      navItems.splice(at + 1, 0, connItem);
    } else {
      navItems.push(connItem);
    }
  }
  if (props.showDefaultEnvironment) {
    navItems.push({ key: '_default', title: 'Default Environment', icon: 'Home', group: ANALYSIS_GROUP, active: !!inDefaultView, onClick: () => setActiveKey(lastDefaultKey) });
  }
  devTables.forEach(t => navItems.push({
    key: t.key, title: t.title, icon: 'Warning', group: ANALYSIS_GROUP, count: countFor(t), active: !!inDevView, danger: true, onClick: () => setActiveKey(t.key)
  }));
  recycleTables.forEach(t => navItems.push({
    key: t.key, title: t.title, icon: t.icon || 'RecycleBin', group: ANALYSIS_GROUP, active: t.key === activeKey, onClick: () => setActiveKey(t.key)
  }));
  if (props.showPremium2027 !== false) {
    navItems.push({ key: PREMIUM_KEY, title: 'Betroffen ab Februar 2027', icon: 'Permissions', group: ANALYSIS_GROUP, active: !!inPremium, danger: true, onClick: () => setActiveKey(PREMIUM_KEY) });
  }
  if (props.showOrphans !== false) {
    navItems.push({ key: ORPHANS_KEY, title: 'Verwaiste Ressourcen', icon: 'UserRemove', group: ANALYSIS_GROUP, active: !!inOrphans, onClick: () => setActiveKey(ORPHANS_KEY) });
  }
  if (props.showSecurity) {
    navItems.push({ key: SECURITY_KEY, title: 'Sicherheit & Freigaben', icon: 'Shield', group: ANALYSIS_GROUP, active: !!inSecurity, onClick: () => setActiveKey(SECURITY_KEY) });
  }
  if (props.showCopilotCredits) {
    navItems.push({ key: CREDITS_KEY, title: 'Copilot-Credits', icon: 'AllCurrency', group: GROUP_LICENSING, active: activeKey === CREDITS_KEY, onClick: () => setActiveKey(CREDITS_KEY) });
    navItems.push({ key: BILLING_KEY, title: 'Abrechnungspläne', icon: 'Bank', group: GROUP_LICENSING, active: activeKey === BILLING_KEY, onClick: () => setActiveKey(BILLING_KEY) });
  }
  if (props.showUserLicenses !== false) {
    navItems.push({ key: USER_LICENSES_KEY, title: 'Lizenzen je Benutzer', icon: 'ContactCard', group: GROUP_LICENSING, active: !!inUserLicenses, onClick: () => setActiveKey(USER_LICENSES_KEY) });
  }
  if (props.showLicenseOptimization !== false) {
    navItems.push({ key: LICENSE_OPT_KEY, title: 'Lizenz-Optimierung', icon: 'Savings', group: GROUP_LICENSING, active: !!inLicenseOpt, onClick: () => setActiveKey(LICENSE_OPT_KEY) });
  }
  if (props.showStorage !== false) {
    navItems.push({ key: STORAGE_KEY, title: 'Dataverse-Speicher', icon: 'Database', group: GROUP_LICENSING, active: !!inStorage, onClick: () => setActiveKey(STORAGE_KEY) });
  }
  if (props.showDlp !== false) {
    navItems.push({ key: DLP_KEY, title: 'DLP-Auswirkungsanalyse', icon: 'ShieldAlert', group: GROUP_GOVERNANCE, active: !!inDlp, onClick: () => setActiveKey(DLP_KEY) });
  }
  if (props.showActions && actionSetup && actionSetup.listExists && isGroupMember) {
    navItems.push({ key: ACTION_LOG_KEY, title: 'Aktionsprotokoll', icon: 'History', group: GROUP_GOVERNANCE, active: !!inActionLog, onClick: () => setActiveKey(ACTION_LOG_KEY) });
    navItems.push({ key: TENANT_KEY, title: 'Tenant-Einstellungen', icon: 'Settings', group: GROUP_GOVERNANCE, active: !!inTenant, onClick: () => setActiveKey(TENANT_KEY) });
  }
  if (props.showPipelineHosts !== false) {
    navItems.push({ key: PIPELINES_KEY, title: 'Pipelines-Hosts', icon: 'Rocket', group: GROUP_ALM, active: !!inPipelineHosts, onClick: () => setActiveKey(PIPELINES_KEY) });
  }
  pipelineTables.forEach(t => navItems.push({
    key: t.key, title: t.title, icon: isLocked(t.key) ? 'Lock' : t.icon, group: GROUP_ALM, count: countFor(t),
    active: t.key === activeKey, locked: isLocked(t.key), onClick: () => setActiveKey(t.key)
  }));
  navItems.push({ key: HELP_KEY, title: 'Hilfe & Anleitung', icon: 'Help', group: HELP_GROUP, active: inHelp, onClick: () => openHelp() });
  const navGroups: { name: string; items: INavItem[] }[] = [];
  navItems.forEach(n => {
    let g = navGroups.filter(x => x.name === n.group)[0];
    if (!g) {
      g = { name: n.group, items: [] };
      navGroups.push(g);
    }
    g.items.push(n);
  });
  // Seitenleiste, sobald es mehr Einträge gibt, als in eine Reiterzeile passen (oder Gruppen konfiguriert sind)
  const useSideNav = navItems.length > MAX_TABS || pipelineTables.length > 0 || tables.some(t => !!t.group && t.group !== DEFAULT_GROUP);
  /** Seitenleiste als schmale Symbolleiste (eingeklappt) */
  const navRail = design.navCollapsible && navFolded && useSideNav && !narrow;

  /**
   * Name des Reiters immer ausdrücklich (auch in der eingeklappten Leiste, wo nur das Symbol und ggf. der Hinweis-Punkt
   * zu sehen sind): Titel, Zahl, Hinweis, Sperre – sonst würde z. B. nur „718 verwaist“ vorgelesen.
   */
  const navItemName = (n: INavItem): string => [
    n.title,
    n.count !== undefined ? (n.danger ? `${n.count} betroffen` : n.count) : '',
    n.hint ? n.hint.label : '',
    n.locked ? 'kein Zugriff (Adminrolle aktivieren)' : ''
  ].filter(x => !!x).join(', ');

  const renderNavItem = (n: INavItem, side: boolean): JSX.Element => {
    /** Tooltip für die Maus (in der eingeklappten Leiste mit Zahl, weil dort nur das Symbol zu sehen ist) */
    const tip = n.locked ? `${n.title} – kein Zugriff (Adminrolle aktivieren)` : `${n.title}${n.count !== undefined && navRail ? ` · ${n.count}` : ''}`;
    return (
      <button
        key={n.key}
        type="button"
        role="tab"
        aria-selected={n.active}
        className={side ? `${styles.sideItem} ${n.active ? styles.sideItemActive : ''}` : `${styles.tab} ${n.active ? styles.tabActive : ''}`}
        onClick={n.onClick}
        title={navRail ? undefined : tip}
        aria-label={navItemName(n)}
      >
        {/* Eingeklappte Leiste: Tooltip über eine für Screenreader verborgene Fläche – am Reiter selbst würde der title neben
            dem Namen (aria-label) als zweite, fast gleiche Beschreibung vorgelesen */}
        {navRail && <span className={styles.tipLayer} aria-hidden="true" title={tip} />}
        <Icon iconName={n.locked ? 'Lock' : n.icon} className={side ? styles.sideItemIcon : styles.tabIcon} />
        <span className={side ? styles.sideItemText : undefined}>{n.title}</span>
        {n.hint && <span className={styles.navHint} title={n.hint.label}><StatusShape kind={shapeForTone(n.hint.tone)} size={7} title={n.hint.label} /></span>}
        {/* Handlungsbedarf (z. B. Betroffen ab 15.12.) als gelbe Marke – nie Rot neben der roten aktiven Markierung */}
        {n.count !== undefined && <span className={n.danger ? styles.navAttention : styles.badge}>{n.count}</span>}
      </button>
    );
  };

  const lastLoaded = state && state.loadedAt;
  // Begrüßung (optional) mit Vorname
  const greeting = design.greeting ? greetingFor(design.greeting, firstNameOf(props.currentUser.displayName)) : '';
  // Signallinie: über der Navigation, volle Breite oder aus; ohne Seitenleiste trägt die aktive Markierung das Signal
  const signalLine: AccentLine = design.accentLine === 'none' ? 'none'
    : !service ? 'full'
      : narrow || !useSideNav ? 'none'
        : navRail && design.accentLine === 'nav' ? 'nav' : design.accentLine;
  /** Bearbeitungsleiste (nur Bearbeitungsmodus): Tabellen und Webpart-Einstellungen */
  const editBar = isEditMode ? (
    <div className={styles.editBar}>
      <span className={styles.editTag}><Icon iconName="Edit" />Bearbeitungsmodus</span>
      {/* innerer Text: wird ausgeblendet, wenn weniger als 120 px frei sind (_frame.scss, .editText) */}
      <span className={styles.editText}><span>Tabellen und Design gelten für alle Besucher dieser Seite.</span></span>
      <span className={styles.grow} />
      <DefaultButton text="Tabellen verwalten" iconProps={{ iconName: 'Table' }} onClick={() => setEditorOpen(true)} className={styles.editButton} />
      <DefaultButton text="Webpart-Einstellungen" iconProps={{ iconName: 'Settings' }} onClick={openSettings} className={styles.editButton} />
    </div>
  ) : null;
  /** Hinweise oberhalb des Inhalts */
  const renderPageTop = (): JSX.Element | null => {
    const notice = renderAccessNotice();
    return notice ? <div className={styles.pageTop}>{notice}</div> : null;
  };

  return (
    <ThemeProvider theme={designTheme.theme as unknown as PartialTheme} applyTo="none">
      <DesignContext.Provider value={designCtx}>
      <section
        ref={rootRef}
        className={[
          styles.root,
          narrow ? styles.narrow : '',
          look.backdrop ? styles.dBackdrop : '',
          look.headerDark ? styles.dHeaderDark : '',
          design.headerSize === 'banner' ? styles.dBanner : '',
          design.cardStyle === 'raised' ? styles.dRaised : '',
          design.cardStyle === 'glass' ? styles.dGlass : '',
          design.navStyle !== 'light' ? styles.dNavCustom : '',
          design.navStyle === 'chrome' ? styles.dNavChrome : '',
          design.headerStyle === 'chrome' ? styles.dChrome : '',
          design.headerSize === 'compact' ? styles.dHdCompact : '',
          look.workspace === 'light' ? styles.dWsLight : look.workspace === 'dark' ? styles.dWsDark : '',
          look.headerLight ? styles.dHeaderLight : '',
          design.overviewHero === 'lagebild' ? styles.dHeroLight : '',
          navRail ? styles.dNavRail : '',
          wide === 'l' ? styles.wL : wide === 'm' ? styles.wM : ''
        ].filter(c => !!c).join(' ')}
        style={themeVars}
        data-design={design.preset}
      >
        <header className={styles.header}>
          {signalLine !== 'none' && <span className={`${styles.signal} ${signalLine === 'nav' ? styles.signalNav : ''}`} aria-hidden="true" />}
          <div className={styles.brand}>
            {design.logo === 'oebb' && (
              <span className={`${styles.brandWordmark} ${look.wordmark.plate ? styles.brandLogoPlate : ''}`}>
                <OebbLogo color={look.wordmark.color} height={narrow ? 16 : look.wordmark.height} />
              </span>
            )}
            {design.logo === 'custom' && design.logoUrl && logoFailed !== design.logoUrl && (
              <span className={`${styles.brandLogo} ${look.logoPlate ? styles.brandLogoPlate : ''}`}>
                <img src={design.logoUrl} alt="Logo" style={{ height: look.logoHeight }} onError={() => setLogoFailed(design.logoUrl)} />
              </span>
            )}
            {(design.logo === 'symbol' || (design.logo === 'custom' && (!design.logoUrl || logoFailed === design.logoUrl))) && (
              <span className={styles.brandMark}><Icon iconName="Org" /></span>
            )}
            {design.logo !== 'none' && <span className={styles.brandDivider} aria-hidden="true" />}
            <div className={styles.brandText}>
              <h2 className={styles.title} title={props.title || 'CoE Cockpit'}>{props.title || 'CoE Cockpit'}</h2>
              {design.headerSize !== 'compact' && (greeting || props.subtitle) && (
                <div className={styles.subtitle}>
                  {greeting && <span className={styles.greet}>{greeting}</span>}
                  {greeting && props.subtitle ? ' · ' : ''}
                  {props.subtitle}
                </div>
              )}
            </div>
          </div>
          {/* Mitte: Motiv und Suche in einer Rasterzelle – die Marke bekommt ihren Platz vor dem Wachsen der Suche (_frame.scss) */}
          <div className={styles.headerMid}>
            <span className={styles.headerMotif} aria-hidden="true" />
            {service && (
              <GlobalSearch
                tables={searchTables}
                serviceFor={serviceFor}
                themeVars={themeVars}
                onOpenRecord={(t, record, meta) => openRecord(t, record, meta.primaryId, meta)}
                onShowAll={(t, q) => navigateSearch(t.key, q)}
              />
            )}
            {/* ohne Suche (kein CoE-Zugriff) bleibt ihr Platz frei – das Motiv reicht nicht bis an die Aktionen */}
            {!service && <span className={styles.headerSearchSpacer} aria-hidden="true" />}
          </div>
          <div className={styles.headerActions}>
            <TooltipHost content={envValid ? `CoE-Dataverse: ${props.environmentUrl}${lastLoaded ? ` · Daten von ${formatTime(lastLoaded)}` : ''}` : 'Mit keiner CoE-Umgebung verbunden'}>
              <span className={styles.sourcePill} tabIndex={0} role="group" aria-label="Datenquelle">
                <span className={`${styles.envDot} ${envValid ? '' : styles.envDotOff}`} />
                <span className={styles.sourceHost}>{envValid ? hostOf(props.environmentUrl).replace(/\.dynamics\.com$/i, '') : 'Nicht verbunden'}</span>
                {lastLoaded && <span className={styles.sourceSep} aria-hidden="true" />}
                {lastLoaded && <span className={styles.metaText}>Stand <b>{formatTime(lastLoaded)}</b></span>}
              </span>
            </TooltipHost>
            {service && (
              <TooltipHost content={inHelp ? 'Hilfe & Anleitung' : 'Hilfe & Anleitung – Erklärung zu dieser Seite'}>
                <IconButton iconProps={{ iconName: 'Help' }} ariaLabel="Hilfe" data-help-button="1" onClick={() => openHelp(inHelp ? helpFrom : activeKey)} />
              </TooltipHost>
            )}
            {service && (
              <TooltipHost content={linkCopied ? 'Link kopiert' : 'Link zu dieser Ansicht kopieren (inkl. Filter)'}>
                <IconButton
                  iconProps={{ iconName: linkCopied ? 'CheckMark' : 'Link' }}
                  ariaLabel="Link kopieren"
                  onClick={() => copyCurrentLink().then(ok => { if (ok) { setLinkCopied(true); window.setTimeout(() => setLinkCopied(false), 2000); } })}
                />
              </TooltipHost>
            )}
            {service && (
              <TooltipHost content="Daten neu laden">
                <IconButton iconProps={{ iconName: 'Refresh' }} ariaLabel="Aktualisieren" onClick={refreshEverything} disabled={loading} />
              </TooltipHost>
            )}
            {props.aadTokenProviderFactory && <span className={styles.headerSep} aria-hidden="true" />}
            {props.aadTokenProviderFactory && (
              <RoleBadge
                status={roleStatus}
                checking={roleChecking}
                onRecheck={() => checkRole(true)}
                actionsHint={isGroupMember && !!props.showActions}
                themeVars={themeVars}
                onManageRoles={props.showMyRoles !== false ? () => setRolesOpen(true) : undefined}
              />
            )}
          </div>
        </header>

        <div className={styles.stage}>
        {!service && editBar}
        {!coeService && renderOnboarding()}
        {coeService && !service && renderAccessGate()}

        {service && (
          <>
            {!useSideNav && editBar}
            {navItems.length > 0 && !useSideNav && (
              <nav className={styles.tabs} role="tablist" aria-label="Tabellen">
                {navItems.map((n, i) => (
                  <React.Fragment key={n.key}>
                    {i > 0 && n.group !== navItems[i - 1].group && (n.group === ANALYSIS_GROUP || n.group === GROUP_ALM || n.group === GROUP_LICENSING) && <span className={styles.tabDivider} aria-hidden="true" />}
                    {renderNavItem(n, false)}
                  </React.Fragment>
                ))}
              </nav>
            )}

            {useSideNav
              ? (
                <div className={styles.layout}>
                  <nav className={styles.sideNav} role="tablist" aria-label="Tabellen" aria-orientation="vertical">
                    {navGroups.map(g => {
                      // Eingeklappte Leiste und schmales Webpart (waagrechte Reiterleiste): Gruppen immer offen – der Gruppenkopf ist
                      // dort nur eine Trennlinie bzw. ausgeblendet und damit nicht bedienbar. Der gemerkte Zustand bleibt erhalten
                      // und gilt wieder, sobald die Seitenleiste ausgeklappt bzw. das Webpart breit genug ist.
                      const hasActive = g.items.some(n => n.active);
                      // Akkordeon: nur die Gruppe der aktiven Seite (und zum Durchsehen geöffnete) ist offen
                      const isCollapsed = !navRail && !narrow && !hasActive && (design.navAccordion ? !peekGroups[g.name] : !!collapsedGroups[g.name]);
                      return (
                        <div key={g.name} className={styles.sideGroup}>
                          {navRail
                            ? <div className={styles.sideGroupHead} aria-hidden="true" />
                            : (
                              <button
                                type="button"
                                className={styles.sideGroupHead}
                                aria-expanded={!isCollapsed}
                                onClick={() => (design.navAccordion
                                  ? setPeekGroups(prev => ({ ...prev, [g.name]: isCollapsed }))
                                  : setCollapsedGroups(prev => ({ ...prev, [g.name]: !isCollapsed })))}
                              >
                                <span>{g.name}</span>
                                <Icon iconName={isCollapsed ? 'ChevronDown' : 'ChevronUp'} />
                              </button>
                            )}
                          {!isCollapsed && g.items.map(n => renderNavItem(n, true))}
                        </div>
                      );
                    })}
                    {design.navCollapsible && !narrow && (
                      <button type="button" className={styles.navFoot} onClick={toggleNavFold} aria-label={navRail ? 'Seitenleiste ausklappen' : 'Seitenleiste einklappen'} title={navRail ? 'Seitenleiste ausklappen' : 'Seitenleiste einklappen'}>
                        <Icon iconName={navRail ? 'DoubleChevronRight' : 'DoubleChevronLeft'} />
                        <span className={styles.sideItemText}>{navRail ? 'Ausklappen' : 'Seitenleiste einklappen'}</span>
                      </button>
                    )}
                  </nav>
                  <div className={styles.layoutMain}>
                    {editBar}
                    {renderPageTop()}
                    {renderMain()}
                  </div>
                </div>
              )
              : (
                <>
                  {renderPageTop()}
                  {renderMain()}
                </>
              )}
          </>
        )}
        </div>

        <RecordPanel
          record={panel ? panel.record : undefined}
          table={panel ? panel.table : undefined}
          meta={panel ? panel.meta : undefined}
          service={serviceFor(panel ? panel.table : undefined)}
          themeVars={themeVars}
          onDismiss={ev => {
            // Ein Klick in einen Dialog über dem Panel (Aktion, E-Mail) schließt das Panel nicht
            if (actionTarget || notifyRecord || usageTarget) {
              if (ev && 'preventDefault' in ev) {
                ev.preventDefault();
              }
              return;
            }
            setPanelStack([]);
          }}
          canOpen={logical => !!tableForLogical(logical)}
          onOpenRelated={openRelated}
          onBack={panelStack.length > 1 ? () => setPanelStack(prev => prev.slice(0, prev.length - 1)) : undefined}
          backLabel={panelStack.length > 1 ? panelStack[panelStack.length - 2].table.title : undefined}
          actions={panelActions()}
          headerExtra={panelActionHistory()}
          lastAction={panelLastAction()}
          stateAction={panelStateAction()}
          actionsNote={panelActionsNote()}
          actionsInfo={[panelRoleInfo(), panelEnvInfo()].filter(t => !!t).join(' ') || undefined}
          hideActions={!isGroupMember && !isEditMode}
          extraSection={panel && service && panel.table.logicalName === 'admin_solution' && !panel.table.environmentUrl
            ? {
              title: 'Inhalt der Solution',
              content: (
                <SolutionContents
                  key={String(panel.record[(panel.meta && panel.meta.primaryId) || 'admin_solutionid'])}
                  coe={service}
                  serviceFor={serviceForUrl}
                  solutionId={String(panel.record[(panel.meta && panel.meta.primaryId) || 'admin_solutionid'])}
                  record={panel.record}
                  canOpen={logical => !!tableForLogical(logical)}
                  onOpenRelated={openRelated}
                />
              )
            }
            : undefined}
        />

        {rolesOpen && (
          <MyRolesPanel
            graphFactory={props.msGraphClientFactory}
            themeVars={themeVars}
            onDismiss={() => setRolesOpen(false)}
            onChanged={rolesChanged}
          />
        )}

        {bulk && actionService && (
          <BulkActionDialog
            code={bulk.code}
            logicalName={bulk.logicalName}
            records={bulk.records}
            total={bulk.total}
            actionItems={actionItems}
            deleteRequiresStop={props.deleteRequiresStop}
            purgeFlow={props.purgeFlow}
            coeHost={envValid ? hostOf(props.environmentUrl).toLowerCase() : undefined}
            actions={actionService}
            direct={directActions}
            dataverse={service}
            graphFactory={props.msGraphClientFactory}
            tokenFactory={props.aadTokenProviderFactory}
            requestedBy={props.currentUser.displayName}
            themeVars={themeVars}
            onItemDone={() => undefined}
            onClose={(changed, processed) => {
              const doneKeys = processed.map(bulkKey);
              setBulk(undefined);
              if (doneKeys.length) {
                // nur die bearbeiteten Einträge abwählen – nach „Anhalten“ und bei mehr als 250 bleibt der Rest ausgewählt
                setBulkSel(prev => { const n = { ...prev }; doneKeys.forEach(k => { delete n[k]; }); return n; });
              }
              if (changed) {
                // Protokoll und Tabelle neu laden (das CoE-Inventar ist nachgezogen)
                refreshActions();
                setEnvHistoryTick(t => t + 1);
                setReloadTick(t => t + 1);
              }
            }}
          />
        )}

        <ActionDialog
          key={`action-${actionSeq}`}
          target={actionTarget}
          actions={actionService as ActionService}
          direct={directActions}
          tokenFactory={props.aadTokenProviderFactory}
          dataverse={service}
          graphFactory={props.msGraphClientFactory}
          requestedBy={props.currentUser.displayName}
          themeVars={themeVars}
          onFinished={it => { refreshActions(); refreshPanelRecord(it); }}
          onDismiss={() => { setActionTarget(undefined); refreshActions(); }}
        />

        <NotifyDialog
          record={notifyRecord}
          settings={props.notify}
          themeVars={themeVars}
          accent={accentColor}
          mailService={mailService}
          notified={notifyRecord ? notifyLog[String(notifyRecord.admin_environmentid || '').toLowerCase()] : undefined}
          logProblem={notifyLogProblem}
          onLogged={logNotification}
          onDismiss={() => setNotifyRecord(undefined)}
        />

        <UsageNotify
          target={usageTarget}
          service={usageTarget ? serviceFor(usageTarget.table) : undefined}
          settings={props.notify}
          themeVars={themeVars}
          accent={accentColor}
          mailService={mailService}
          log={notifyLog}
          logProblem={notifyLogProblem}
          onLogged={logUsage}
          onDismiss={() => setUsageTarget(undefined)}
        />

        <BulkNotifyPanel
          records={bulkRecords}
          settings={props.notify}
          accent={accentColor}
          themeVars={themeVars}
          mailService={mailService}
          log={notifyLog}
          logProblem={notifyLogProblem}
          refreshLog={refreshNotifyLog}
          onLogged={(it, method, subject, to) => (it.record ? logNotification(it.record, method, subject, to) : Promise.reject(new Error('Kein Environment.')))}
          onDismiss={() => setBulkRecords(undefined)}
        />

        <BulkNotifyPanel
          items={ownerMail ? ownerMail.items : undefined}
          headerText={ownerMail ? ownerMail.headerText : undefined}
          intro={ownerMail ? ownerMail.intro : undefined}
          itemLabel="Person"
          settings={props.notify}
          accent={accentColor}
          themeVars={themeVars}
          mailService={mailService}
          log={notifyLog}
          logProblem={notifyLogProblem}
          refreshLog={refreshNotifyLog}
          onLogged={(it, method, subject, to) => logUsage(it.id, it.name, method, subject, to)}
          onDismiss={() => setOwnerMail(undefined)}
        />

        <TableEditor
          isOpen={editorOpen}
          tables={props.tables}
          service={service}
          themeVars={themeVars}
          onDismiss={() => setEditorOpen(false)}
          onSave={t => { props.onTablesChanged(t); setEditorOpen(false); }}
        />

        {props.settings && (
          <SettingsPanel
            isOpen={settingsOpen}
            settings={{
              ...props.settings,
              onOpenTableEditor: () => { setSettingsOpen(false); setEditorOpen(true); },
              onOpenPropertyPane: () => { setSettingsOpen(false); props.settings!.onOpenPropertyPane(); }
            }}
            themeVars={themeVars}
            accent={accentColor}
            siteAccent={(theme && theme.palette && theme.palette.themePrimary) || '#0f6cbd'}
            siteTheme={theme}
            onDismiss={() => setSettingsOpen(false)}
          />
        )}
      </section>
    </DesignContext.Provider>
    </ThemeProvider>
  );
};

export default CoeCockpit;
