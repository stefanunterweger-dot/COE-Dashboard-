import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import { IRecord, ITableConfig } from '../models/ITableConfig';
import { DataverseService, ICountResult } from '../services/DataverseService';
import { IColumnFilter } from '../utils/filters';
import { formatNumber, formatTime } from '../utils/format';
import { translateValue } from '../utils/valueLabels';
import {
  count, daysAgoIso, distribution, environmentsOverview, IMonth, lastMonths, monthlyCounts, monthlyCountsAny, numberOf, textOf, topAppsByLaunches, topRecords
} from '../models/overview';
import { DEV_ENV_DEADLINES } from '../models/devEnvironments';
import { devEnvDeadline, formatDay, formatDayShort, IDeadline, premiumDeadline } from '../models/deadlines';
import { browserCacheGet, IPremiumData, PREMIUM_KEY, premiumCacheKey } from '../models/premiumLicensing';
import { BarList, compactNumber, IBarItem, IPart, SegmentedBar, shareText, Sparkline, TrendChart } from './Charts';
import { useDesign } from './DesignContext';
import { StatusKind, StatusShape } from './StatusShape';
import { KpiHistoryCard } from './KpiHistoryCard';
import { KpiHistoryError, KpiHistoryService } from '../services/KpiHistoryService';
import { PowerPlatformApiService } from '../services/PowerPlatformApiService';
import { kpiCountDefs, recordKpiSnapshot } from '../models/kpiSnapshot';

export interface IOverviewProps {
  service: DataverseService;
  tables: ITableConfig[];
  /** Lädt neu, wenn sich der Wert ändert (Aktualisieren-Schaltfläche). */
  reloadKey: string;
  /** Betroffene Developer-Environments (aus dem Reiter „Betroffen ab 15.12.“), undefined = lädt. */
  devAffected: { count: number; empty: number; disabled: number } | undefined;
  showDevEnvironments: boolean;
  /**
   * „Betroffen ab Februar 2027“ ist eingeschaltet: Frist im Lagebild. Die Zahl kommt nur aus dem Browser-Zwischenspeicher
   * der letzten Auswertung (keine zusätzliche Abfrage); ohne Auswertung führt der Link zur Ansicht.
   */
  premium?: { managedField: string };
  /** Zusätzliche Elemente rechts im Seitenkopf des Lagebilds (z. B. Abweichungs-Chips der Datenquellen). */
  headExtra?: React.ReactNode;
  /** Öffnet die Ansicht „Sicherheit & Freigaben“ (falls eingeschaltet). */
  onOpenSecurity?: () => void;
  onNavigate: (tableKey: string, filters?: { [field: string]: IColumnFilter }) => void;
  onOpenRecord: (table: ITableConfig, record: IRecord, primaryId: string) => void;
  /** „Verlauf der Kennzahlen“ (SharePoint-Liste); undefined = ausgeschaltet bzw. keine Website */
  history?: { service: KpiHistoryService; ppApi?: PowerPlatformApiService; by: string };
}

interface ISection<T> {
  status: 'loading' | 'ready' | 'error';
  data?: T;
  error?: string;
}

const loading = <T,>(): ISection<T> => ({ status: 'loading' });

/** Zwischenspeicher der Übersicht (pro Browser-Sitzung, 10 Minuten) – „Aktualisieren“ lädt immer neu. */
const CACHE_TTL = 10 * 60 * 1000;
interface ICache { time: number; reloadKey: string; data: { [section: string]: unknown } }
function readCache(key: string): ICache | undefined {
  try {
    const raw = window.sessionStorage.getItem(key);
    return raw ? JSON.parse(raw) as ICache : undefined;
  } catch {
    return undefined;
  }
}
function writeCache(key: string, value: ICache): void {
  try {
    window.sessionStorage.setItem(key, JSON.stringify(value));
  } catch {
    // Speicher voll oder gesperrt – dann eben ohne Zwischenspeicher
  }
}

/** Zeitraum des Diagramms „Neu erstellt pro Monat“ (pro Person gemerkt). */
const SPAN_KEY = 'coe-cockpit:trend-months';
function readSpan(): 12 | 24 {
  try {
    return window.localStorage.getItem(SPAN_KEY) === '24' ? 24 : 12;
  } catch {
    return 12;
  }
}

/** Feste Farbzuordnung je Kategorie – die Farbe folgt dem Wert, nicht dem Rang. */
const APP_TYPE_SLOT: { [k: string]: number } = { 'Canvas': 1, 'Model Driven': 2, 'Custom Page': 3, 'SharePointFormApp': 4, 'Component Library': 5 };
const ENV_TYPE_SLOT: { [k: string]: number } = { 'Production': 1, 'Sandbox': 2, 'Developer': 3, 'Default': 4, 'Trial': 5, 'Teams': 6 };
const FLOW_STATE: { [k: string]: { color: string; label: string } } = {
  'Started': { color: 'var(--coe-status-good)', label: 'Aktiv' },
  'Stopped': { color: 'var(--coe-status-neutral)', label: 'Angehalten' },
  'Suspended': { color: 'var(--coe-status-critical)', label: 'Gesperrt' }
};
/** Anzeigewert „Ja“ (CoE speichert „Yes“, das Webpart zeigt deutsch an). */
const YES = ['Ja'];
/**
 * Gefilterte Ziele im Handlungsbedarf und in den Kachel-Füßen: OData-Filter der Zählung und der passende Spaltenfilter der
 * Tabelle (dieselben Filter wie die Tabellen-Schnellfilter). Auch für die Abweichungen der Kennzahlen („718 verwaist“) genutzt.
 */
export const QUICK_FILTERS: { [k: string]: { odata: string; columns: { [field: string]: IColumnFilter } } } = {
  orphanApps: { odata: "cr5d5_appisorphaned eq 'Yes'", columns: { cr5d5_appisorphaned: { values: YES } } },
  orphanFlows: { odata: "cr5d5_flowisorphaned eq 'Yes'", columns: { cr5d5_flowisorphaned: { values: YES } } },
  suspended: { odata: "admin_flowstate eq 'Suspended'", columns: { admin_flowstate: { values: [translateValue('admin_flowstate', 'Suspended')] } } }
};

/** Filter für „Handlungsbedarf“ (Übersicht und tägliche Momentaufnahme des Verlaufs). */
function govFilters(): { orphanApps: string; orphanFlows: string; suspended: string; unused: string; guests: string } {
  return {
    orphanApps: QUICK_FILTERS.orphanApps.odata,
    orphanFlows: QUICK_FILTERS.orphanFlows.odata,
    suspended: QUICK_FILTERS.suspended.odata,
    unused: `(admin_applastlaunchedon lt ${daysAgoIso(90)} or admin_applastlaunchedon eq null)`,
    guests: 'admin_userisguest eq true'
  };
}

/** Spaltenfilter zu einem OData-Filter (z. B. Abweichung einer Kennzahl) – undefined, wenn keiner der bekannten Filter passt. */
export function quickFilterFor(odata: string | undefined): { [field: string]: IColumnFilter } | undefined {
  const norm = (odata || '').replace(/\s+/g, ' ').trim().toLowerCase();
  const hit = Object.keys(QUICK_FILTERS).filter(k => QUICK_FILTERS[k].odata.toLowerCase() === norm)[0];
  return hit ? QUICK_FILTERS[hit].columns : undefined;
}
/** Monatskürzel (österreichisch) für die Achse */
const MONTH_AXIS = ['Jän', 'Feb', 'Mär', 'Apr', 'Mai', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez'];
const pctFmt = new Intl.NumberFormat('de-AT', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
/** Lagebild-Kacheln: Mindestbreite je Kachel für eine Reihe (darunter zwei Reihen) und Abstand (wie .ovLagebild .ovTiles) */
const LAGE_TILE_MIN = 170;
const LAGE_TILE_GAP = 10;

/** Dringlichkeit im Lagebild (Handlungsbedarf, Kachel-Fuß, Fristen); 'ok' = nichts zu tun (Wert 0). */
type Sev = 'crit' | 'serious' | 'warn' | 'info' | 'ok';
const SEV_ORDER: { [k in Sev]: number } = { crit: 0, serious: 1, warn: 2, info: 3, ok: 4 };
const SEV_SHAPE: { [k in Sev]: StatusKind } = { crit: 'crit', serious: 'serious', warn: 'warn', info: 'info', ok: 'ok' };
const SEV_CLASS: { [k in Sev]: string } = {
  crit: styles.ovSevCrit, serious: styles.ovSevSerious, warn: styles.ovSevWarn, info: styles.ovSevInfo, ok: styles.ovSevOk
};
/** Stufe als Text für Screenreader (Name der Form im Handlungsbedarf und im Kachel-Fuß) – Form und Farbe allein reichen nicht (WCAG 1.3.1). */
const SEV_LABEL: { [k in Sev]: string } = { crit: 'kritisch', serious: 'ernst', warn: 'Warnung', info: 'Hinweis', ok: 'in Ordnung' };
const SEV_SUM: { sev: Sev; one: string; many: string }[] = [
  { sev: 'crit', one: 'kritisch', many: 'kritisch' },
  { sev: 'serious', one: 'ernst', many: 'ernst' },
  { sev: 'warn', one: 'Warnung', many: 'Warnungen' },
  { sev: 'info', one: 'Hinweis', many: 'Hinweise' }
];

interface IGovItem {
  key: string; label: string; hint: string; icon: string; tone: string; sev: Sev; onClick?: () => void;
  value?: number; atLeast?: boolean; loading: boolean; failed: boolean;
  /** Bezug, z. B. „von 22“ oder „6,9 %“ (nur wenn die Gesamtzahl geladen ist) */
  ref?: string;
}

/** Fuß einer Kachel: Ausnahme (Form + Zahl in Tonfarbe + Text, gefiltert), ruhiger Text oder lädt. */
type TileFoot =
  | { kind: 'status'; sev: Sev; count: number; atLeast?: boolean; text: string; onClick?: () => void }
  | { kind: 'quiet'; text: string }
  | { kind: 'loading' };

function slotColor(slot: number | undefined): string {
  return slot ? `var(--coe-series-${slot})` : 'var(--coe-status-neutral)';
}

/** Höchstens 6 Teile: Rest wird zu „Andere“. */
function toParts(
  dist: { label: string; value: number }[], color: (label: string) => string, onClick: (label: string) => void,
  display: (label: string) => string = l => l, max: number = 6
): IPart[] {
  const head = dist.slice(0, dist.length > max ? max - 1 : max);
  const rest = dist.slice(head.length);
  const parts: IPart[] = head.map(d => ({
    key: d.label, label: display(d.label), value: d.value, color: color(d.label), onClick: () => onClick(d.label)
  }));
  if (rest.length) {
    parts.push({ key: '_other', label: `Andere (${rest.length})`, value: rest.reduce((s, r) => s + r.value, 0), color: 'var(--coe-status-neutral)' });
  }
  return parts;
}

export const Card: React.FC<{
  title: string; subtitle?: string; icon: string; action?: { label: string; onClick: () => void }; className?: string;
  /** Weitere Bedienelemente im Kartenkopf (vor der Aktion), z. B. Zeitraum-Umschalter */
  extra?: React.ReactNode;
}> = props => (
  <section className={`${styles.ovCard} ${props.className || ''}`}>
    <header className={styles.ovCardHead}>
      <span className={styles.ovCardIcon}><Icon iconName={props.icon} /></span>
      <div className={styles.ovCardHeadText}>
        <h3 className={styles.ovCardTitle}>{props.title}</h3>
        {props.subtitle && <div className={styles.ovCardSub}>{props.subtitle}</div>}
      </div>
      {props.extra}
      {props.action && (
        <button type="button" className={styles.ovCardAction} onClick={props.action.onClick}>
          {props.action.label} <Icon iconName="ChevronRight" />
        </button>
      )}
    </header>
    <div className={styles.ovCardBody}>{props.children}</div>
  </section>
);

export const Skeleton: React.FC<{ rows?: number; height?: number }> = ({ rows = 3, height = 14 }) => (
  <div className={styles.ovSkeleton}>
    {Array.from({ length: rows }, (_x, i) => <span key={i} className={styles.skeleton} style={{ height, width: `${90 - i * 12}%` }} />)}
  </div>
);

export const Failed: React.FC<{ text?: string }> = ({ text }) => (
  <div className={styles.ovFailed}><Icon iconName="Info" /> Nicht verfügbar{text ? ` – ${text}` : ''}</div>
);

/** Kreis für „laufender Monat“ (wie der Hohlpunkt im Diagramm) */
const RingKey: React.FC = () => (
  <svg width={10} height={10} aria-hidden="true" focusable="false" className={styles.chartRingKey}>
    <circle cx={5} cy={5} r={3.6} />
  </svg>
);

export const OverviewView: React.FC<IOverviewProps> = props => {
  const { service, tables, onNavigate, onOpenRecord } = props;
  const design = useDesign();
  const lage = design.overviewHero === 'lagebild';
  // 12 volle Monate + der laufende Monat (unvollständig, im Diagramm als Hohlpunkt)
  const months = React.useMemo<IMonth[]>(() => lastMonths(13), [props.reloadKey]);
  // 24 Monate: die 12 älteren Monate werden erst beim Umschalten geladen
  const months25 = React.useMemo<IMonth[]>(() => lastMonths(25), [props.reloadKey]);
  const olderMonths = months25.slice(0, 12);
  const byLogical = (logical: string): ITableConfig | undefined => tables.filter(t => t.logicalName === logical)[0];
  const T = {
    apps: byLogical('admin_app'), flows: byLogical('admin_flow'), envs: byLogical('admin_environment'), makers: byLogical('admin_maker'),
    bots: byLogical('admin_pva'), connectors: byLogical('admin_connector'), rpa: byLogical('admin_rpa'), pages: byLogical('admin_portal')
  };

  /** Reihen für „Neu erstellt pro Monat“ (Datumsfelder je CoE-Version; „createdon“ = erstmals im CoE erfasst). */
  const TREND_SERIES: { key: string; label: string; table?: ITableConfig; fields: string[]; color: string; note?: string }[] = [
    { key: 'apps', label: 'Apps', table: T.apps, fields: ['admin_appcreatedon'], color: 'var(--coe-series-1)' },
    { key: 'flows', label: 'Flows', table: T.flows, fields: ['admin_flowcreatedon'], color: 'var(--coe-series-2)' },
    { key: 'bots', label: 'Bots', table: T.bots, fields: ['admin_pvacreatedon', 'createdon'], color: 'var(--coe-series-3)' },
    { key: 'rpa', label: 'Desktop Flows', table: T.rpa, fields: ['admin_rpacreatedon', 'admin_desktopflowcreatedon', 'createdon'], color: 'var(--coe-series-4)' },
    { key: 'pages', label: 'Power Pages', table: T.pages, fields: ['admin_portalcreatedon', 'createdon'], color: 'var(--coe-series-5)' },
    { key: 'envs', label: 'Environments', table: T.envs, fields: ['admin_environmentcreatedon', 'createdon'], color: 'var(--coe-series-6)' },
    { key: 'makers', label: 'Neue Maker', table: T.makers, fields: ['createdon'], color: 'var(--coe-series-7)', note: 'erstmals im CoE erfasst' }
  ].filter(s => !!s.table);

  const [counts, setCounts] = React.useState<{ [k: string]: ISection<ICountResult> }>({});
  const [trend, setTrend] = React.useState<ISection<{ apps: number[]; flows: number[] }>>(loading());
  /** Diagramm „Neu erstellt pro Monat“: ausgewählte Reihen (Apps und Flows vorab, weitere bei Bedarf). */
  const [shown, setShown] = React.useState<string[]>(() => {
    try {
      const v = JSON.parse(window.localStorage.getItem('coe-cockpit:trend-series') || 'null') as string[] | null;
      return Array.isArray(v) && v.length ? v : ['apps', 'flows'];
    } catch {
      return ['apps', 'flows'];
    }
  });
  const [extra, setExtra] = React.useState<{ [key: string]: ISection<{ values: number[]; field: string }> }>({});
  /** Ältere 12 Monate je Reihe (nur im Zeitraum „24 Monate“) */
  const [older, setOlder] = React.useState<{ [key: string]: ISection<number[]> }>({});
  const [span, setSpan] = React.useState<12 | 24>(readSpan);
  const [tableView, setTableView] = React.useState<boolean>(false);
  const [appTypes, setAppTypes] = React.useState<ISection<{ label: string; value: number }[]>>(loading());
  const [flowStates, setFlowStates] = React.useState<ISection<{ label: string; value: number }[]>>(loading());
  const [envs, setEnvs] = React.useState<ISection<{ records: IRecord[]; primaryId: string; byType: { label: string; value: number }[] }>>(loading());
  const [topApps, setTopApps] = React.useState<ISection<{ records: IRecord[]; primaryId: string; valueField: string; source: 'field' | 'audit'; days: number }>>(loading());
  const [topConnectors, setTopConnectors] = React.useState<ISection<{ records: IRecord[]; primaryId: string }>>(loading());
  const [topMakers, setTopMakers] = React.useState<ISection<{ records: IRecord[]; primaryId: string }>>(loading());
  const [gov, setGov] = React.useState<{ [k: string]: ISection<ICountResult> }>({});
  const [loadedAt, setLoadedAt] = React.useState<{ time: number; cached: boolean } | undefined>(undefined);
  /** Personen ohne Premium-Lizenz aus der letzten Auswertung „Betroffen ab Februar 2027“ (nur Browser-Zwischenspeicher) */
  const [premiumCount, setPremiumCount] = React.useState<{ value: number; atLeast: boolean } | undefined>(undefined);
  const cacheKey = `coe-cockpit:overview:${service.baseUrl}`;

  React.useEffect(() => {
    let cancelled = false;
    // Aus dem Zwischenspeicher, wenn er zu diesem Stand passt und jünger als 10 Minuten ist
    const cache = readCache(cacheKey);
    if (cache && cache.reloadKey === props.reloadKey && Date.now() - cache.time < CACHE_TTL) {
      const d = cache.data as { [k: string]: never };
      setCounts(d.counts || {}); setTrend(d.trend); setAppTypes(d.appTypes); setFlowStates(d.flowStates); setEnvs(d.envs);
      setTopApps(d.topApps); setTopConnectors(d.topConnectors); setTopMakers(d.topMakers); setGov(d.gov || {});
      setLoadedAt({ time: cache.time, cached: true });
      return () => { cancelled = true; };
    }
    setLoadedAt(undefined);
    const guard = <T,>(set: (s: ISection<T>) => void, p: Promise<T>): void => {
      set({ status: 'loading' });
      p.then(data => { if (!cancelled) { set({ status: 'ready', data }); } }, (e: Error) => { if (!cancelled) { set({ status: 'error', error: e.message }); } });
    };
    // Kennzahlen
    const countKeys: { [k: string]: ITableConfig | undefined } = T;
    Object.keys(countKeys).forEach(k => {
      const t = countKeys[k];
      if (t) {
        guard<ICountResult>(s => setCounts(prev => ({ ...prev, [k]: s })), count(service, t));
      }
    });
    // Verlauf
    if (T.apps && T.flows) {
      guard(setTrend, Promise.all([
        monthlyCounts(service, T.apps, 'admin_appcreatedon', months),
        monthlyCounts(service, T.flows, 'admin_flowcreatedon', months)
      ]).then(([apps, flows]) => ({ apps, flows })));
    } else {
      setTrend({ status: 'error' });
    }
    // Verteilungen
    // App-Typ (Auswahlfeld des CoE): Anzeigetexte als Rückfall, falls Dataverse sie bei Gruppierungen nicht mitliefert
    const appTypeLabels = { '597910000': 'Canvas', '597910001': 'Model Driven', '597910002': 'SharePointFormApp', '597910003': 'Custom Page', '597910004': 'Component Library' };
    if (T.apps) { guard(setAppTypes, distribution(service, T.apps, 'admin_powerappstype', appTypeLabels)); } else { setAppTypes({ status: 'error' }); }
    if (T.flows) { guard(setFlowStates, distribution(service, T.flows, 'admin_flowstate')); } else { setFlowStates({ status: 'error' }); }
    if (T.envs) { guard(setEnvs, environmentsOverview(service, T.envs)); } else { setEnvs({ status: 'error' }); }
    // Ranglisten
    if (T.apps) { guard(setTopApps, topAppsByLaunches(service, T.apps, 8)); } else { setTopApps({ status: 'error' }); }
    if (T.connectors) { guard(setTopConnectors, topRecords(service, T.connectors, 'admin_numapps', 8, ['admin_numapps', 'admin_numflows'])); } else { setTopConnectors({ status: 'error' }); }
    if (T.makers) { guard(setTopMakers, topRecords(service, T.makers, 'admin_numberofapps', 8, ['admin_numberofapps', 'admin_numberofflows'])); } else { setTopMakers({ status: 'error' }); }
    // Handlungsbedarf
    const g = govFilters();
    const govQueries: { [k: string]: [ITableConfig | undefined, string] } = {
      orphanApps: [T.apps, g.orphanApps],
      orphanFlows: [T.flows, g.orphanFlows],
      suspended: [T.flows, g.suspended],
      unused: [T.apps, g.unused],
      guests: [T.makers, g.guests]
    };
    Object.keys(govQueries).forEach(k => {
      const [t, f] = govQueries[k];
      if (t) {
        guard<ICountResult>(s => setGov(prev => ({ ...prev, [k]: s })), count(service, t, f));
      }
    });
    return () => { cancelled = true; };
  }, [service, props.reloadKey, tables.map(t => t.key + t.logicalName).join('|')]);

  // Fertig geladen? Dann Zeitpunkt merken und zwischenspeichern
  const sectionsDone = [trend, appTypes, flowStates, envs, topApps, topConnectors, topMakers].every(x => x.status !== 'loading')
    && Object.keys(counts).every(k => counts[k].status !== 'loading') && Object.keys(gov).every(k => gov[k].status !== 'loading')
    && Object.keys(counts).length > 0;
  React.useEffect(() => {
    if (!sectionsDone || (loadedAt && loadedAt.cached)) {
      return;
    }
    const time = Date.now();
    setLoadedAt({ time, cached: false });
    writeCache(cacheKey, { time, reloadKey: props.reloadKey, data: { counts, trend, appTypes, flowStates, envs, topApps, topConnectors, topMakers, gov } });
    // Tägliche Momentaufnahme für den Verlauf (einmal je Tag; Fehler nur als Hinweis in der Karte)
    const h = props.history;
    if (h) {
      recordKpiSnapshot(h.service, service, h.ppApi, kpiCountDefs(govFilters()), h.by).then(
        r => { if (r === 'saved') { setHistoryTick(t => t + 1); } },
        // ohne Schreibrechte (Besucher der Website) still – der Verlauf ist trotzdem lesbar
        (e: unknown) => { if (!(e instanceof KpiHistoryError && (e.status === 401 || e.status === 403))) { setHistoryNote(`Heutige Momentaufnahme nicht gespeichert: ${e instanceof Error ? e.message : String(e)}`); } }
      );
    }
  }, [sectionsDone]);
  const [historyTick, setHistoryTick] = React.useState<number>(0);
  const [historyNote, setHistoryNote] = React.useState<string>('');
  const historyCard = props.history
    ? <KpiHistoryCard service={props.history.service} reloadKey={`${props.reloadKey}|${historyTick}`} saveNote={historyNote} />
    : null;

  // Weitere Reihen (und im Zeitraum „24 Monate“ die älteren Monate) erst laden, wenn sie gebraucht werden. Begonnene
  // Abfragen laufen weiter (auch beim schnellen Umschalten); verworfen werden sie nur, wenn die Übersicht neu geladen
  // wird (neue Generation).
  const trendGen = React.useRef<{ gen: string; requested: { [key: string]: true }; older: { [key: string]: true } }>({ gen: '', requested: {}, older: {} });
  React.useEffect(() => {
    try {
      window.localStorage.setItem('coe-cockpit:trend-series', JSON.stringify(shown));
    } catch {
      // ohne Speicher bleibt die Auswahl nur für diese Sitzung
    }
    const gen = `${service.baseUrl}|${props.reloadKey}`;
    if (trendGen.current.gen !== gen) {
      trendGen.current = { gen, requested: {}, older: {} };
      setExtra({});
      setOlder({});
    }
    TREND_SERIES.filter(s => s.key !== 'apps' && s.key !== 'flows' && shown.indexOf(s.key) >= 0 && !trendGen.current.requested[s.key]).forEach(s => {
      trendGen.current.requested[s.key] = true;
      setExtra(prev => ({ ...prev, [s.key]: { status: 'loading' } }));
      monthlyCountsAny(service, s.table!, s.fields, months).then(
        data => { if (trendGen.current.gen === gen) { setExtra(prev => ({ ...prev, [s.key]: { status: 'ready', data } })); } },
        (e: Error) => { if (trendGen.current.gen === gen) { setExtra(prev => ({ ...prev, [s.key]: { status: 'error', error: e.message } })); } }
      );
    });
    if (span === 24) {
      TREND_SERIES.filter(s => shown.indexOf(s.key) >= 0 && !trendGen.current.older[s.key]).forEach(s => {
        trendGen.current.older[s.key] = true;
        setOlder(prev => ({ ...prev, [s.key]: { status: 'loading' } }));
        monthlyCountsAny(service, s.table!, s.fields, olderMonths).then(
          data => { if (trendGen.current.gen === gen) { setOlder(prev => ({ ...prev, [s.key]: { status: 'ready', data: data.values } })); } },
          (e: Error) => { if (trendGen.current.gen === gen) { setOlder(prev => ({ ...prev, [s.key]: { status: 'error', error: e.message } })); } }
        );
      });
    }
  }, [shown.join('|'), service, props.reloadKey, span]);

  // Premium-Frist: Zahl nur aus dem Browser-Zwischenspeicher der Auswertung (lokal, keine Anfrage) – etwas verzögert,
  // damit die Zählungen der Übersicht zuerst starten
  const premiumField = props.premium ? props.premium.managedField : undefined;
  React.useEffect(() => {
    setPremiumCount(undefined);
    if (!lage || premiumField === undefined) {
      return;
    }
    let alive = true;
    const timer = window.setTimeout(() => {
      browserCacheGet<IPremiumData>(premiumCacheKey(service.baseUrl, premiumField)).then(hit => {
        const d = hit && hit.value;
        if (!alive || !d || !Array.isArray(d.users) || d.licenseState !== 'ok') {
          return;
        }
        setPremiumCount({
          value: d.users.filter(u => u.license === 'none' || u.license === 'perApp').length,
          atLeast: (d.warnings || []).some(w => /Personen nicht geprüft/.test(w))
        });
      }, () => undefined);
    }, 600);
    return () => { alive = false; window.clearTimeout(timer); };
  }, [lage, premiumField, service.baseUrl, props.reloadKey]);

  // Lagebild-Kacheln: reicht die Breite nicht für alle Kacheln nebeneinander (je mind. LAGE_TILE_MIN px), zwei Reihen –
  // sonst werden Bezeichnung, „neu im …“ und die Status-Wörter im Fuß („verwaist“, „gesperrt“) abgeschnitten.
  // Gemessen wird die Kachelreihe selbst (hängt von Seitenleiste bzw. Symbolleiste ab, nicht nur von der Webpart-Breite).
  const tilesRef = React.useRef<HTMLDivElement>(null);
  const [tilesSplit, setTilesSplit] = React.useState<boolean>(false);
  React.useEffect(() => {
    const el = tilesRef.current;
    if (!lage || !el) {
      return;
    }
    const update = (): void => {
      const n = Math.max(1, el.children.length);
      setTilesSplit((el.getBoundingClientRect().width - LAGE_TILE_GAP * (n - 1)) / n < LAGE_TILE_MIN);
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
  }, [lage]);

  /** Werte einer Reihe über 13 Monate (Apps/Flows aus dem Verlauf, übrige nachgeladen). */
  const seriesValues = (key: string): number[] | undefined => {
    if (key === 'apps' || key === 'flows') {
      return trend.status === 'ready' && trend.data ? trend.data[key] : undefined;
    }
    const x = extra[key];
    return x && x.status === 'ready' && x.data ? x.data.values : undefined;
  };
  const seriesState = (key: string): 'loading' | 'ready' | 'error' => {
    if (key === 'apps' || key === 'flows') {
      return trend.status;
    }
    const x = extra[key];
    return !x ? 'loading' : x.status;
  };
  /** Werte im gewählten Zeitraum (24 Monate = ältere + jüngere 13) */
  const valuesFor = (key: string): number[] | undefined => {
    const recent = seriesValues(key);
    if (span === 12 || !recent) {
      return recent;
    }
    const o = older[key];
    return o && o.status === 'ready' && o.data ? o.data.concat(recent) : undefined;
  };
  const stateFor = (key: string): 'loading' | 'ready' | 'error' => {
    const a = seriesState(key);
    if (span === 12) {
      return a;
    }
    const o = older[key];
    const b = !o ? 'loading' : o.status;
    return a === 'error' || b === 'error' ? 'error' : a === 'loading' || b === 'loading' ? 'loading' : 'ready';
  };
  const toggleSeries = (key: string): void => {
    setShown(prev => (prev.indexOf(key) >= 0 ? (prev.length > 1 ? prev.filter(k => k !== key) : prev) : prev.concat([key])));
  };
  const chooseSpan = (m: 12 | 24): void => {
    setSpan(m);
    try {
      window.localStorage.setItem(SPAN_KEY, String(m));
    } catch {
      // ohne Speicher gilt die Wahl nur bis zum Neuladen
    }
  };

  const value = (k: string): ICountResult | undefined => (counts[k] && counts[k].status === 'ready' ? counts[k].data : undefined);
  const resources = ['apps', 'flows', 'bots', 'rpa', 'pages'].map(value);
  const resourcesReady = resources.filter(r => !!r).length;
  const total = resources.reduce((s, r) => s + (r ? r.value : 0), 0);
  const anyAtLeast = resources.some(r => !!r && r.atLeast);

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const daysToBlock = Math.round((DEV_ENV_DEADLINES.block.getTime() - today.getTime()) / 86400000);
  const devDl = devEnvDeadline(today);
  /** Letzter vollständiger Monat (für „neu im …“). */
  const monthName = months.length > 1 ? months[months.length - 2].long.split(' ')[0] : '';
  const complete = (vals: number[] | undefined): number[] | undefined => (vals ? vals.slice(0, vals.length - 1) : undefined);

  const nav = (t: ITableConfig | undefined, filters?: { [field: string]: IColumnFilter }): (() => void) | undefined =>
    (t ? () => onNavigate(t.key, filters) : undefined);
  const open = (t: ITableConfig | undefined, r: IRecord, pk: string): (() => void) | undefined =>
    (t ? () => onOpenRecord(t, r, pk) : undefined);

  // Gefilterte Ziele (dieselben Filter wie in den Tabellen-Schnellfiltern)
  const navSuspended = nav(T.flows, QUICK_FILTERS.suspended.columns);
  const navOrphanApps = nav(T.apps, QUICK_FILTERS.orphanApps.columns);
  const navOrphanFlows = nav(T.flows, QUICK_FILTERS.orphanFlows.columns);
  const navUnused = nav(T.apps, { admin_applastlaunchedon: { date: 'older90' } });
  const navGuests = nav(T.makers, { admin_userisguest: { values: ['Ja'] } });

  // ---------- Kacheln ----------
  const devCount = envs.data ? (envs.data.byType.filter(t => t.label === 'Developer')[0] || { value: 0 }).value : undefined;
  const guestCount = gov.guests && gov.guests.data ? gov.guests.data.value : undefined;
  const tiles: { key: string; label: string; icon: string; table?: ITableConfig; trend?: number[]; hint?: string }[] = [
    { key: 'apps', label: 'Apps', icon: 'AppIconDefault', table: T.apps, trend: complete(trend.data ? trend.data.apps : undefined) },
    { key: 'flows', label: 'Flows', icon: 'Flow', table: T.flows, trend: complete(trend.data ? trend.data.flows : undefined) },
    { key: 'envs', label: 'Environments', icon: 'Globe', table: T.envs, hint: devCount !== undefined ? `davon ${formatNumber(devCount)} Developer` : undefined },
    { key: 'makers', label: 'Maker', icon: 'People', table: T.makers, hint: guestCount !== undefined ? `davon ${formatNumber(guestCount)} Gäste` : undefined },
    { key: 'bots', label: 'Bots', icon: 'Robot', table: T.bots },
    { key: 'connectors', label: 'Connectors', icon: 'PlugConnected', table: T.connectors }
  ];

  // ---------- Handlungsbedarf ----------
  /** Anteil an der Gesamtzahl der Tabelle („6,9 %“) – nur, wenn die Gesamtzahl exakt geladen ist */
  const pctOf = (s: ISection<ICountResult> | undefined, baseKey: string): string | undefined => {
    const base = value(baseKey);
    return s && s.data && base && !base.atLeast && !s.data.atLeast && base.value > 0 ? `${pctFmt.format((s.data.value / base.value) * 100)} %` : undefined;
  };
  const makersTotal = value('makers');
  const govItems: IGovItem[] = [];
  const pushGov = (k: string, label: string, hint: string, icon: string, tone: string, sev: Sev, onClick?: () => void, ref?: string): void => {
    const s = gov[k];
    govItems.push({
      key: k, label, hint, icon, tone, sev, onClick, ref,
      value: s && s.data ? s.data.value : undefined, atLeast: s && s.data ? s.data.atLeast : false,
      loading: !s || s.status === 'loading', failed: !!s && s.status === 'error'
    });
  };
  const devPhase = devDl.key === 'devDelete' ? 'Löschung' : 'Sperre';
  if (props.showDevEnvironments) {
    govItems.push({
      key: 'dev',
      label: lage ? `Developer-Environments vor ${devPhase}` : 'Developer-Environments betroffen',
      hint: lage
        ? `${devPhase} am ${formatDay(devDl.date)}${props.devAffected ? ` · ${formatNumber(props.devAffected.empty)} davon leer` : ''}`
        : `Sperre am 15.12.2026${props.devAffected ? ` · ${props.devAffected.empty} leer` : ''}`,
      icon: 'Warning', tone: styles.ovToneCritical, sev: devDl.severity, onClick: () => onNavigate('devenv:affected'),
      value: props.devAffected ? props.devAffected.count : undefined, loading: !props.devAffected, failed: false,
      ref: devCount !== undefined ? `von ${formatNumber(devCount)}` : undefined
    });
  }
  pushGov('suspended', 'Gesperrte Flows', lage ? 'Status „Gesperrt“ (DLP, ungültige Verbindung)' : 'Status „Gesperrt“ (z. B. DLP, ungültige Verbindung)', 'Blocked2',
    styles.ovToneCritical, 'crit', navSuspended, pctOf(gov.suspended, 'flows'));
  pushGov('orphanApps', 'Verwaiste Apps', 'Besitzer nicht mehr im Unternehmen', 'UserWarning', styles.ovToneSerious, 'serious', navOrphanApps, pctOf(gov.orphanApps, 'apps'));
  pushGov('orphanFlows', 'Verwaiste Flows', 'Besitzer nicht mehr im Unternehmen', 'UserWarning', styles.ovToneSerious, 'serious', navOrphanFlows, pctOf(gov.orphanFlows, 'flows'));
  pushGov('unused', 'Apps seit 90 Tagen nicht gestartet', 'Kandidaten zum Aufräumen', 'HourGlass', styles.ovToneWarning, 'warn', navUnused, pctOf(gov.unused, 'apps'));
  pushGov('guests', 'Gast-Maker', 'Externe Konten, die Ressourcen erstellen', 'Contact', styles.ovToneInfo, 'info', navGuests,
    makersTotal && !makersTotal.atLeast ? `von ${formatNumber(makersTotal.value)}` : undefined);

  // ---------- Diagramm „Neu erstellt pro Monat“ (beide Darstellungen) ----------
  const chartMonths = span === 24 ? months25 : months;
  const currentMonth = chartMonths[chartMonths.length - 1].long.split(' ')[0];
  const trendSwitch = (
    <>
      <div className={styles.segSwitch} role="group" aria-label="Zeitraum">
        {([12, 24] as (12 | 24)[]).map(m => (
          <button key={m} type="button" className={`${styles.segSwitchBtn} ${span === m ? styles.segSwitchOn : ''}`} aria-pressed={span === m} onClick={() => chooseSpan(m)}>
            {m} Monate
          </button>
        ))}
      </div>
      <button type="button" className={`${styles.ovCardAction} ${styles.ovTableToggle}`} onClick={() => setTableView(v => !v)}>
        <Icon iconName={tableView ? 'AreaChart' : 'Table'} /> {tableView ? 'Als Diagramm' : 'Als Tabelle'}
      </button>
    </>
  );
  const trendBody = (): JSX.Element => {
    if (trend.status === 'loading') {
      return <Skeleton rows={5} height={18} />;
    }
    if (trend.status === 'error' || !trend.data) {
      return <Failed text={trend.error} />;
    }
    const active = TREND_SERIES.filter(s => shown.indexOf(s.key) >= 0 && !!valuesFor(s.key));
    const pending = TREND_SERIES.filter(s => shown.indexOf(s.key) >= 0 && stateFor(s.key) === 'loading');
    const longLabels = chartMonths.map((m, i) => (i === chartMonths.length - 1 ? `${m.long} (bis heute)` : m.long));
    return (
      <>
        <div className={styles.trendChips} role="group" aria-label="Datenreihen">
          {TREND_SERIES.map(s => {
            const on = shown.indexOf(s.key) >= 0;
            const vals = valuesFor(s.key);
            const st = stateFor(s.key);
            const sum = vals ? complete(vals)!.reduce((a, b) => a + b, 0) : undefined;
            const usedCreated = s.key !== 'makers' && extra[s.key] && extra[s.key].data && extra[s.key].data!.field === 'createdon';
            return (
              <button
                key={s.key}
                type="button"
                className={`${styles.trendChip} ${on ? styles.trendChipOn : ''}`}
                aria-pressed={on}
                title={on && shown.length === 1 ? 'Mindestens eine Reihe bleibt eingeblendet'
                  : `${s.label}${s.note ? ` (${s.note})` : ''}${usedCreated ? ' – Datum: erstmals im CoE erfasst' : ''}`}
                onClick={() => toggleSeries(s.key)}
              >
                <span className={`${styles.legendKey} ${on ? '' : styles.trendKeyOff}`} style={on ? { background: s.color } : undefined} />
                {s.label}
                {on && st === 'loading' && <span className={styles.trendChipSum}>…</span>}
                {on && st === 'error' && <span className={styles.trendChipSum}>nicht verfügbar</span>}
                {on && sum !== undefined && <span className={styles.trendChipSum}>{formatNumber(sum)}</span>}
              </button>
            );
          })}
          <span className={styles.chartLegendNote}>
            <RingKey /> {currentMonth} = laufender Monat{lage ? '' : ` · Zahl = ${span} Monate`}
          </span>
        </div>
        {active.length > 0 && !tableView && (
          <TrendChart
            height={lage ? 250 : 300}
            partialLast={true}
            areas={!lage && active.length <= 2}
            endNames={lage}
            labels={chartMonths.map(m => MONTH_AXIS[m.start.getMonth()])}
            subLabels={chartMonths.map(m => String(m.start.getFullYear()))}
            longLabels={longLabels}
            series={active.map(s => ({ key: s.key, label: s.label, color: s.color, values: valuesFor(s.key)! }))}
          />
        )}
        {active.length > 0 && tableView && (
          <div className={styles.ovTrendTableWrap} style={{ maxHeight: lage ? 250 : 300 }}>
            <table className={styles.ovTrendTable}>
              <caption className={styles.ovSrOnly}>Neu erstellt pro Monat, letzte {span} Monate und laufender Monat</caption>
              <thead>
                <tr>
                  <th scope="col">Monat</th>
                  {active.map(s => <th key={s.key} scope="col">{s.label}</th>)}
                  {active.length > 1 && <th scope="col">Summe</th>}
                </tr>
              </thead>
              <tbody>
                {chartMonths.map((m, i) => i).reverse().map(i => (
                  <tr key={i}>
                    <th scope="row">{longLabels[i]}</th>
                    {active.map(s => <td key={s.key}>{formatNumber(valuesFor(s.key)![i])}</td>)}
                    {active.length > 1 && <td>{formatNumber(active.reduce((sum, s) => sum + (valuesFor(s.key)![i] || 0), 0))}</td>}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        {active.length === 0 && pending.length > 0 && <Skeleton rows={5} height={18} />}
      </>
    );
  };
  const trendCard = (
    <Card className={styles.ovWide} title="Neu erstellt pro Monat" icon="AreaChart" extra={trendSwitch}
      subtitle={lage ? 'abgeschlossene Monate' : `Neue Ressourcen der letzten ${span} Monate`}>
      {trendBody()}
    </Card>
  );

  // ---------- Verteilungen (untere Reihe) ----------
  const distributions = (
    <div className={styles.ovRow3}>
      <Card title="Apps nach Typ" icon="AppIconDefault" action={T.apps ? { label: 'Apps', onClick: () => onNavigate(T.apps!.key) } : undefined}>
        {appTypes.status === 'loading' && <Skeleton rows={2} height={28} />}
        {appTypes.status === 'error' && <Failed />}
        {appTypes.data && (
          <SegmentedBar thin={lage} label="Apps nach Typ" parts={toParts(
            appTypes.data,
            l => slotColor(APP_TYPE_SLOT[l]),
            l => T.apps && onNavigate(T.apps.key, { admin_powerappstype: { values: [translateValue('admin_powerappstype', l)] } }),
            l => translateValue('admin_powerappstype', l)
          )} />
        )}
      </Card>
      <Card title="Flows nach Status" icon="Flow" action={T.flows ? { label: 'Flows', onClick: () => onNavigate(T.flows!.key) } : undefined}>
        {flowStates.status === 'loading' && <Skeleton rows={2} height={28} />}
        {flowStates.status === 'error' && <Failed />}
        {flowStates.data && (
          <SegmentedBar
            thin={lage}
            label="Flows nach Status"
            parts={flowStates.data.map(d => ({
              key: d.label,
              label: FLOW_STATE[d.label] ? FLOW_STATE[d.label].label : d.label,
              value: d.value,
              color: FLOW_STATE[d.label] ? FLOW_STATE[d.label].color : 'var(--coe-status-neutral)',
              onClick: () => T.flows && onNavigate(T.flows.key, { admin_flowstate: { values: [translateValue('admin_flowstate', d.label)] } })
            }))}
          />
        )}
      </Card>
      <Card title="Environments nach Typ" icon="Globe" action={T.envs ? { label: 'Environments', onClick: () => onNavigate(T.envs!.key) } : undefined}>
        {envs.status === 'loading' && <Skeleton rows={2} height={28} />}
        {envs.status === 'error' && <Failed />}
        {envs.data && (
          <SegmentedBar thin={lage} label="Environments nach Typ" parts={toParts(
            envs.data.byType,
            l => slotColor(ENV_TYPE_SLOT[l]),
            l => T.envs && onNavigate(T.envs.key, { admin_environmentsku: { values: [translateValue('admin_environmentsku', l)] } }),
            l => translateValue('admin_environmentsku', l)
          )} />
        )}
      </Card>
    </div>
  );

  // ---------- Ranglisten ----------
  const rankings = (
    <div className={styles.ovRow2}>
      <Card
        title="Meistgenutzte Apps"
        subtitle={topApps.data
          ? `Starts in den letzten ${topApps.data.days} Tagen${topApps.data.source === 'audit' ? ' (aus dem CoE-Audit-Log)' : ''}`
          : 'Starts in den letzten 30 Tagen'}
        icon="Trophy2"
      >
        {topApps.status === 'loading' && <Skeleton rows={6} />}
        {topApps.status === 'error' && <Failed />}
        {topApps.data && topApps.data.records.filter(r => numberOf(r, topApps.data!.valueField) > 0).length === 0 && (
          <div className={styles.ovFailed}>
            <Icon iconName="Info" /> Keine Startdaten im CoE – die Zählung braucht den CoE-Audit-Log-Sync bzw. die Spalte „Launches in the past 30 days“.
          </div>
        )}
        {topApps.data && (
          <BarList unit="Starts" items={topApps.data.records.filter(r => numberOf(r, topApps.data!.valueField) > 0).map((r, i): IBarItem => ({
            key: String(r[topApps.data!.primaryId] || i),
            label: textOf(r, 'admin_displayname'),
            sub: `${textOf(r, '_admin_appowner_value')} · ${textOf(r, '_admin_appenvironment_value')}`,
            value: numberOf(r, topApps.data!.valueField),
            onClick: open(T.apps, r, topApps.data!.primaryId)
          }))} />
        )}
      </Card>
      <Card title="Größte Environments" subtitle="nach Anzahl Apps" icon="Globe">
        {envs.status === 'loading' && <Skeleton rows={6} />}
        {envs.status === 'error' && <Failed />}
        {envs.data && (
          <BarList unit="Apps" items={envs.data.records.slice().sort((a, b) => numberOf(b, 'admin_numberofapps') - numberOf(a, 'admin_numberofapps')).slice(0, 8).map((r, i): IBarItem => ({
            key: String(r[envs.data!.primaryId] || i),
            label: textOf(r, 'admin_displayname'),
            sub: `${textOf(r, 'admin_environmentsku')} · ${formatNumber(numberOf(r, 'admin_numberofflows'))} Flows`,
            value: numberOf(r, 'admin_numberofapps'),
            onClick: open(T.envs, r, envs.data!.primaryId)
          }))} />
        )}
      </Card>
      <Card title="Top-Connectors" subtitle="Verwendung in Apps" icon="PlugConnected">
        {topConnectors.status === 'loading' && <Skeleton rows={6} />}
        {topConnectors.status === 'error' && <Failed />}
        {topConnectors.data && (
          <BarList unit="Apps" items={topConnectors.data.records.map((r, i): IBarItem => ({
            key: String(r[topConnectors.data!.primaryId] || i),
            label: textOf(r, 'admin_displayname'),
            sub: `${textOf(r, 'admin_tier')} · ${formatNumber(numberOf(r, 'admin_numflows'))} Flows`,
            value: numberOf(r, 'admin_numapps'),
            onClick: open(T.connectors, r, topConnectors.data!.primaryId)
          }))} />
        )}
      </Card>
      <Card title="Aktivste Maker" subtitle="nach Anzahl Apps" icon="People">
        {topMakers.status === 'loading' && <Skeleton rows={6} />}
        {topMakers.status === 'error' && <Failed />}
        {topMakers.data && (
          <BarList unit="Apps" items={topMakers.data.records.map((r, i): IBarItem => ({
            key: String(r[topMakers.data!.primaryId] || i),
            label: textOf(r, 'admin_displayname'),
            sub: `${textOf(r, 'admin_department') || textOf(r, 'admin_userprincipalname')} · ${formatNumber(numberOf(r, 'admin_numberofflows'))} Flows`,
            value: numberOf(r, 'admin_numberofapps'),
            onClick: open(T.makers, r, topMakers.data!.primaryId)
          }))} />
        )}
      </Card>
    </div>
  );

  // =====================================================================================================
  // Farbbanner (bisherige Darstellung, über die --coe-hero-*-Variablen eingefärbt)
  // =====================================================================================================
  if (!lage) {
    return (
      <div className={styles.ov}>
        {/* ---------- Kopfbereich ---------- */}
        <section className={styles.ovHero}>
          <div className={styles.ovHeroGlow} aria-hidden="true" />
          <div className={styles.ovHeroMain}>
            <div className={styles.ovHeroEyebrow}>
              <Icon iconName="ViewDashboard" /> Power Platform · Übersicht des Mandanten
              {loadedAt && <span className={styles.ovHeroStamp}>Stand {formatTime(new Date(loadedAt.time))}{loadedAt.cached ? ' (zwischengespeichert)' : ''}</span>}
            </div>
            <div className={styles.ovHeroValue}>
              {resourcesReady === 0 ? <span className={`${styles.skeleton} ${styles.ovHeroSkeleton}`} /> : `${formatNumber(total)}${anyAtLeast ? '+' : ''}`}
            </div>
            <div className={styles.ovHeroLabel}>
              Ressourcen
              {value('envs') ? <> in <strong>{formatNumber(value('envs')!.value)}</strong> Environments</> : null}
              {value('makers') ? <> von <strong>{formatNumber(value('makers')!.value)}</strong> Makern</> : null}
            </div>
            <div className={styles.ovHeroChips}>
              {[['apps', 'Apps', T.apps], ['flows', 'Flows', T.flows], ['bots', 'Bots', T.bots], ['rpa', 'Desktop Flows', T.rpa], ['pages', 'Power Pages', T.pages]].map(([k, l, t]) => {
                const v = value(k as string);
                return (
                  <button key={k as string} type="button" className={styles.ovHeroChip} onClick={nav(t as ITableConfig | undefined)} disabled={!t}>
                    <strong>{v ? compactNumber(v.value) : '…'}</strong> {l as string}
                  </button>
                );
              })}
            </div>
          </div>
          {props.showDevEnvironments && (
            <button type="button" className={styles.ovCountdown} onClick={() => onNavigate('devenv:affected')}>
              <span className={styles.ovCountdownTop}><Icon iconName="Clock" /> Sperre nicht verwalteter Developer-Environments</span>
              <span className={styles.ovCountdownDays}>{daysToBlock > 0 ? formatNumber(daysToBlock) : '0'}</span>
              <span className={styles.ovCountdownUnit}>{daysToBlock === 1 ? 'Tag' : 'Tage'} bis 15.12.2026</span>
              <span className={styles.ovCountdownFoot}>
                {props.devAffected ? <><strong>{formatNumber(props.devAffected.count)}</strong> Environments betroffen</> : 'Betroffene werden ermittelt …'}
                <Icon iconName="ChevronRight" />
              </span>
            </button>
          )}
        </section>

        {/* ---------- Kennzahl-Kacheln ---------- */}
        <div className={styles.ovTiles}>
          {tiles.map(t => {
            const s = counts[t.key];
            const v = s && s.data;
            const newThisMonth = t.trend ? t.trend[t.trend.length - 1] : undefined;
            return (
              <button key={t.key} type="button" className={styles.ovTile} onClick={nav(t.table)} disabled={!t.table}>
                <span className={styles.ovTileTop}>
                  <span className={styles.ovTileIcon}><Icon iconName={t.icon} /></span>
                  <span className={styles.ovTileLabel}>{t.label}</span>
                </span>
                <span className={styles.ovTileValue}>
                  {!s || s.status === 'loading' ? <span className={styles.skeleton} style={{ width: 72, height: 26 }} /> : v ? `${formatNumber(v.value)}${v.atLeast ? '+' : ''}` : '–'}
                </span>
                <span className={styles.ovTileFoot}>
                  {newThisMonth !== undefined
                    ? <span className={styles.ovDelta}><Icon iconName="Up" /> {formatNumber(newThisMonth)} neu im {monthName}</span>
                    : <span className={styles.ovTileHint}>{t.hint || 'Alle anzeigen'}</span>}
                </span>
                {t.trend && <Sparkline values={t.trend} label={t.label} />}
              </button>
            );
          })}
        </div>

        {/* ---------- Verlauf + Handlungsbedarf ---------- */}
        <div className={styles.ovRow}>
          {trendCard}
          <Card title="Handlungsbedarf" subtitle="Governance auf einen Blick" icon="ShieldAlert"
            action={props.onOpenSecurity ? { label: 'Sicherheit', onClick: props.onOpenSecurity } : undefined}>
            <ul className={styles.govList}>
              {govItems.map(g => (
                <li key={g.key}>
                  <button type="button" className={styles.govItem} onClick={g.onClick} disabled={!g.onClick}>
                    <span className={`${styles.govIcon} ${g.tone}`}><Icon iconName={g.icon} /></span>
                    <span className={styles.govText}>
                      <span className={styles.govLabel}>{g.label}</span>
                      <span className={styles.govHint}>{g.hint}</span>
                    </span>
                    <span className={styles.govValue}>
                      {g.loading ? <span className={styles.skeleton} style={{ width: 36, height: 18 }} /> : g.failed || g.value === undefined ? '–' : `${formatNumber(g.value)}${g.atLeast ? '+' : ''}`}
                    </span>
                    <Icon iconName="ChevronRight" className={styles.govChevron} />
                  </button>
                </li>
              ))}
            </ul>
          </Card>
        </div>

        {historyCard}
        {distributions}
        {rankings}
      </div>
    );
  }

  // =====================================================================================================
  // Lagebild (ÖBB Leitstand): ruhige Karte statt Banner, Ausnahmen mit Form + Farbe + Text
  // =====================================================================================================

  // Zusammensetzung
  const RES: { key: string; label: string; table?: ITableConfig; color: string }[] = [
    { key: 'apps', label: 'Apps', table: T.apps, color: 'var(--coe-series-1)' },
    { key: 'flows', label: 'Flows', table: T.flows, color: 'var(--coe-series-2)' },
    { key: 'bots', label: 'Bots', table: T.bots, color: 'var(--coe-series-3)' },
    { key: 'rpa', label: 'Desktop Flows', table: T.rpa, color: 'var(--coe-series-4)' },
    { key: 'pages', label: 'Power Pages', table: T.pages, color: 'var(--coe-series-5)' }
  ].filter(r => !!r.table);
  const resValues = RES.map(r => ({ ...r, v: value(r.key) }));
  const ranked = resValues.filter(r => !!r.v && r.v.value > 0).sort((a, b) => b.v!.value - a.v!.value);
  const topTwo = ranked.slice(0, 2);
  const restValue = ranked.slice(2).reduce((s, r) => s + r.v!.value, 0);
  const sharesLine = total > 0 && resourcesReady === RES.length
    ? topTwo.map(r => `${r.label} ${shareText(r.v!.value, total)}`).concat(restValue > 0 ? [`übrige ${shareText(restValue, total)}`] : []).join(' · ')
    : '';

  // Fristen
  const deadlines: { dl: IDeadline; link: React.ReactNode; onClick: () => void }[] = [];
  if (props.showDevEnvironments) {
    deadlines.push({
      dl: devDl,
      onClick: () => onNavigate('devenv:affected'),
      link: props.devAffected ? `${formatNumber(props.devAffected.count)} betroffen` : <span className={styles.skeleton} style={{ width: 64, height: 12 }} />
    });
  }
  if (props.premium) {
    deadlines.push({
      dl: premiumDeadline(today),
      onClick: () => onNavigate(PREMIUM_KEY),
      link: premiumCount ? `${premiumCount.atLeast ? 'mind. ' : ''}${formatNumber(premiumCount.value)} betroffen` : 'Auswertung'
    });
  }
  const urgent = deadlines.filter(d => d.dl.severity === 'crit').length;

  // Kachel-Fuß: Ausnahme (Form + Zahl in Tonfarbe + Text, gefiltert) oder ruhiger Text
  const govFoot = (k: string, sev: Sev, text: string, none: string, onClick?: () => void): TileFoot => {
    const s = gov[k];
    if (!s || s.status === 'loading') {
      return { kind: 'loading' };
    }
    if (s.status === 'error' || !s.data) {
      return { kind: 'quiet', text: 'Alle anzeigen' };
    }
    return s.data.value > 0 ? { kind: 'status', sev, count: s.data.value, atLeast: s.data.atLeast, text, onClick } : { kind: 'quiet', text: none };
  };
  const prodCount = envs.data ? (envs.data.byType.filter(t => t.label === 'Production')[0] || { value: 0 }).value : undefined;
  const envFoot: TileFoot = props.showDevEnvironments
    ? !props.devAffected ? { kind: 'loading' }
      : props.devAffected.count > 0
        // kurz wie in der Kennzahlenleiste („14 vor Sperre“) – passt auch in schmale Kacheln ohne Abschneiden
        ? { kind: 'status', sev: devDl.severity, count: props.devAffected.count, text: `vor ${devPhase}`, onClick: () => onNavigate('devenv:affected') }
        : { kind: 'quiet', text: `keine vor ${devPhase}` }
    : prodCount !== undefined ? { kind: 'quiet', text: `${formatNumber(prodCount)} Produktion` } : { kind: 'quiet', text: 'Alle anzeigen' };
  const makerTrend = complete(seriesValues('makers'));
  const upSub = (n: number | undefined): React.ReactNode =>
    (n !== undefined ? <><b className={styles.ovUp}>↑ {formatNumber(n)}</b> neu im {monthName}</> : undefined);
  const lageTiles: { key: string; label: string; icon: string; table?: ITableConfig; trend?: number[]; sub: React.ReactNode; foot: TileFoot }[] = [
    {
      key: 'apps', label: 'Apps', icon: 'AppIconDefault', table: T.apps, trend: tiles[0].trend,
      sub: upSub(tiles[0].trend ? tiles[0].trend[tiles[0].trend.length - 1] : undefined) || 'Power Apps',
      foot: govFoot('orphanApps', 'serious', 'verwaist', 'keine verwaisten Apps', navOrphanApps)
    },
    {
      key: 'flows', label: 'Flows', icon: 'Flow', table: T.flows, trend: tiles[1].trend,
      sub: upSub(tiles[1].trend ? tiles[1].trend[tiles[1].trend.length - 1] : undefined) || 'Cloud Flows',
      foot: govFoot('suspended', 'crit', 'gesperrt', 'keine gesperrten Flows', navSuspended)
    },
    {
      key: 'envs', label: 'Environments', icon: 'Globe', table: T.envs,
      sub: devCount !== undefined ? `davon ${formatNumber(devCount)} Developer` : 'Umgebungen im Mandanten', foot: envFoot
    },
    {
      key: 'makers', label: 'Maker', icon: 'People', table: T.makers,
      sub: upSub(makerTrend ? makerTrend[makerTrend.length - 1] : undefined) || 'Ersteller von Ressourcen',
      foot: govFoot('guests', 'info', 'Gast-Konten', 'keine Gast-Konten', navGuests)
    },
    { key: 'bots', label: 'Bots', icon: 'Robot', table: T.bots, sub: 'Copilot Studio', foot: { kind: 'quiet', text: 'Agents und Chatbots' } },
    { key: 'connectors', label: 'Connectors', icon: 'PlugConnected', table: T.connectors, sub: 'Standard und Premium', foot: { kind: 'quiet', text: 'in Apps und Flows' } }
  ];

  // Handlungsbedarf als Störungsliste: nach Dringlichkeit, Wert 0 = erledigt (ruhig, am Ende)
  const effSev = (g: IGovItem): Sev => (!g.loading && !g.failed && g.value === 0 ? 'ok' : g.sev);
  const sortedGov = govItems.map((g, i) => ({ g, i, sev: effSev(g) })).sort((a, b) => SEV_ORDER[a.sev] - SEV_ORDER[b.sev] || a.i - b.i);
  const sevCounts: { [k in Sev]: number } = { crit: 0, serious: 0, warn: 0, info: 0, ok: 0 };
  sortedGov.forEach(x => { if (!x.g.loading && !x.g.failed && x.g.value !== undefined && x.g.value > 0) { sevCounts[x.sev]++; } });
  const govLoaded = govItems.every(g => !g.loading);

  return (
    <div className={`${styles.ov} ${styles.ovLagebild}`}>
      {/* ---------- Seitenkopf ---------- */}
      <div className={styles.ovHead}>
        <div className={styles.ovHeadTitle}>
          <div className={styles.ovCrumb}>Start</div>
          <h1 className={styles.ovTitle}>Übersicht</h1>
        </div>
        <span className={styles.grow} />
        {props.headExtra}
        {loadedAt && (
          <span className={styles.ovStamp} title={loadedAt.cached ? 'Aus dem Zwischenspeicher dieser Sitzung (höchstens 10 Minuten alt) – „Aktualisieren“ lädt neu' : undefined}>
            <Icon iconName="Clock" /> Stand {formatTime(new Date(loadedAt.time))}{loadedAt.cached ? ' · zwischengespeichert' : ''}
          </span>
        )}
      </div>

      {/* ---------- Lagebild ---------- */}
      <section className={`${styles.ovLage} ${deadlines.length ? '' : styles.ovLageTwo}`} aria-label="Lagebild">
        <div className={styles.ovLageCell}>
          <div className={styles.ovEyebrow}>Lagebild · gesamter Mandant</div>
          <div className={styles.ovLageValue}>
            {resourcesReady === 0 ? <span className={styles.skeleton} style={{ display: 'inline-block', width: 160, height: 36 }} /> : `${formatNumber(total)}${anyAtLeast ? '+' : ''}`}
          </div>
          <div className={styles.ovLageLabel}>
            Ressourcen
            {value('envs') ? <> in <b>{formatNumber(value('envs')!.value)}</b> Environments</> : null}
            {value('makers') ? <><br />von <b>{formatNumber(value('makers')!.value)}</b> Makern</> : null}
          </div>
        </div>

        <div className={styles.ovLageCell}>
          <div className={styles.ovEyebrow}>
            Zusammensetzung
            {sharesLine && <span className={styles.ovLageShares}>{sharesLine}</span>}
          </div>
          {total > 0
            ? (
              <div className={styles.ovLageBar} role="img"
                aria-label={`Zusammensetzung: ${ranked.map(r => `${r.label} ${formatNumber(r.v!.value)} (${shareText(r.v!.value, total)})`).join(', ')}`}>
                {resValues.filter(r => r.v && r.v.value > 0).map(r => (
                  <span key={r.key} style={{ flex: `${Math.max(r.v!.value / total, 0.006)} 1 0px`, background: r.color }} title={`${r.label}: ${formatNumber(r.v!.value)} (${shareText(r.v!.value, total)})`} />
                ))}
              </div>
            )
            : <div className={`${styles.ovLageBar} ${styles.ovLageBarEmpty}`} aria-hidden="true" />}
          <div className={styles.ovLageLegend}>
            {resValues.map(r => (
              <button key={r.key} type="button" className={styles.ovLageLegendItem} onClick={nav(r.table)} disabled={!r.table}>
                <span className={styles.ovLageKey} style={{ background: r.color }} />
                {r.label}
                <b>{r.v ? `${formatNumber(r.v.value)}${r.v.atLeast ? '+' : ''}` : counts[r.key] && counts[r.key].status === 'error' ? '–' : '…'}</b>
                {r.v && total > 0 && <span className={styles.ovLageShare}>{shareText(r.v.value, total)}</span>}
              </button>
            ))}
          </div>
        </div>

        {deadlines.length > 0 && (
          <div className={`${styles.ovLageCell} ${styles.ovDeadlines}`}>
            <div className={styles.ovDeadlinesHead}>
              <span className={styles.ovEyebrow}><Icon iconName="Clock" /> Fristen</span>
              {urgent > 0 && <span className={styles.ovUrgent}><StatusShape kind="crit" size={9} />{urgent} dringend</span>}
            </div>
            {deadlines.map(d => (
              <button key={d.dl.key} type="button" className={`${styles.ovDeadline} ${SEV_CLASS[d.dl.severity]}`} onClick={d.onClick}>
                <span className={styles.ovDeadlineDays}>
                  <span className={styles.ovDeadlineNum}>{formatNumber(d.dl.days)}</span>
                  <span className={styles.ovDeadlineUnit}>{d.dl.days === 1 ? 'Tag' : 'Tage'}</span>
                </span>
                <span className={styles.ovDeadlineBody}>
                  <span className={styles.ovDeadlineTitle}>
                    <span className={styles.ovDeadlineName}>{d.dl.title}</span>
                    <span className={styles.ovDeadlineGo}>{d.link}<Icon iconName="ChevronRightSmall" /></span>
                  </span>
                  <span className={styles.ovTrack} role="presentation"><span className={styles.ovTrackFill} style={{ width: `${Math.round(d.dl.progress * 100)}%` }} /></span>
                  <span className={styles.ovDeadlineEnds}><span>Fenster ab {formatDayShort(d.dl.windowStart)}</span><span>{d.dl.endLabel}</span></span>
                </span>
              </button>
            ))}
          </div>
        )}
      </section>

      {/* ---------- Kennzahl-Kacheln (Kachel ungefiltert, Fuß gefiltert) ---------- */}
      <div ref={tilesRef} className={`${styles.ovTiles} ${tilesSplit ? styles.ovTilesSplit : ''}`}>
        {lageTiles.map(t => {
          const s = counts[t.key];
          const v = s && s.data;
          const f = t.foot;
          return (
            <div key={t.key} className={styles.ovTile}>
              <button type="button" className={styles.ovTileMain} onClick={nav(t.table)} disabled={!t.table}>
                <span className={styles.ovTileTop}>
                  <Icon iconName={t.icon} className={styles.ovTileIcon} />
                  <span className={styles.ovTileLabel}>{t.label}</span>
                  <Icon iconName="ChevronRightSmall" className={styles.ovTileChev} />
                </span>
                <span className={styles.ovTileMid}>
                  <span className={styles.ovTileValue}>
                    {!s || s.status === 'loading' ? <span className={styles.skeleton} style={{ display: 'inline-block', width: 72, height: 24 }} /> : v ? `${formatNumber(v.value)}${v.atLeast ? '+' : ''}` : '–'}
                  </span>
                  {t.trend && <Sparkline values={t.trend} label={t.label} width={72} height={24} fit={true} />}
                </span>
                <span className={styles.ovTileSub}>{t.sub}</span>
              </button>
              {f.kind === 'status' && (
                <button type="button" className={`${styles.ovTileStatus} ${styles.ovTileStatusLink} ${SEV_CLASS[f.sev]}`} onClick={f.onClick} disabled={!f.onClick} title={`${formatNumber(f.count)}${f.atLeast ? '+' : ''} ${f.text}`}>
                  <StatusShape kind={SEV_SHAPE[f.sev]} size={9} title={SEV_LABEL[f.sev]} />
                  <b className={styles.ovSevInk}>{formatNumber(f.count)}{f.atLeast ? '+' : ''}</b>
                  <span className={styles.ovTileStatusText}>{f.text}</span>
                  <Icon iconName="ChevronRightSmall" className={styles.ovTileChev} />
                </button>
              )}
              {f.kind === 'quiet' && <div className={styles.ovTileStatus}><span className={styles.ovTileStatusText}>{f.text}</span></div>}
              {f.kind === 'loading' && <div className={styles.ovTileStatus}><span className={styles.skeleton} style={{ display: 'inline-block', width: 96, height: 12 }} /></div>}
            </div>
          );
        })}
      </div>

      {/* ---------- Verlauf + Handlungsbedarf ---------- */}
      <div className={styles.ovRow}>
        {trendCard}
        <Card title="Handlungsbedarf" icon="ShieldAlert" className={styles.ovGovCard}
          action={props.onOpenSecurity ? { label: 'Sicherheit', onClick: props.onOpenSecurity } : undefined}>
          <div className={styles.ovSevSum}>
            {SEV_SUM.filter(x => sevCounts[x.sev] > 0).map(x => (
              <span key={x.sev} className={`${styles.ovSevChip} ${SEV_CLASS[x.sev]}`}>
                <StatusShape kind={SEV_SHAPE[x.sev]} size={9} />{sevCounts[x.sev]} {sevCounts[x.sev] === 1 ? x.one : x.many}
              </span>
            ))}
            {govLoaded && SEV_SUM.every(x => sevCounts[x.sev] === 0) && (
              <span className={`${styles.ovSevChip} ${SEV_CLASS.ok}`}><StatusShape kind="ok" size={9} />Nichts offen</span>
            )}
          </div>
          <ul className={`${styles.govList} ${styles.govListSev}`}>
            {sortedGov.map(({ g, sev }) => (
              <li key={g.key}>
                <button type="button" className={`${styles.govItem} ${SEV_CLASS[sev]}`} onClick={g.onClick} disabled={!g.onClick}>
                  <span className={styles.govShape}><StatusShape kind={SEV_SHAPE[sev]} size={14} title={SEV_LABEL[sev]} /></span>
                  <span className={styles.govText}>
                    <span className={styles.govLabel}>{g.label}</span>
                    <span className={styles.govHint}>{g.hint}</span>
                  </span>
                  <span className={styles.govValue}>
                    {g.loading ? <span className={styles.skeleton} style={{ display: 'inline-block', width: 36, height: 18 }} /> : g.failed || g.value === undefined ? '–' : `${formatNumber(g.value)}${g.atLeast ? '+' : ''}`}
                    {!g.loading && g.ref && <span className={styles.govRef}>{g.ref}</span>}
                  </span>
                  <Icon iconName="ChevronRightSmall" className={styles.govChevron} />
                </button>
              </li>
            ))}
          </ul>
        </Card>
      </div>

      {historyCard}
      {distributions}
      {rankings}
    </div>
  );
};
