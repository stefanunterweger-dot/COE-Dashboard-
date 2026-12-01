import * as React from 'react';
import { MSGraphClientFactory } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { DefaultButton } from '@fluentui/react/lib/Button';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { IColumn, SortTable, Tile } from './CopilotCreditsView';
import { Tone } from '../models/ITableConfig';
import {
  browserCacheGet, browserCacheSet, IAccess, IPremiumApp, IPremiumData, IPremiumEnv, IPremiumUser, LICENSE_LABEL, LicenseStatus, loadPremiumImpact,
  PREMIUM_DEADLINE, PREMIUM_INFO_URL, premiumCacheKey, USAGE_DAYS
} from '../models/premiumLicensing';
import { DataverseService } from '../services/DataverseService';
import { IPipelineIndex, pipelineInfo } from '../models/pipelineHosts';
import { PowerPlatformApiService, PPAPI_VERSIONS } from '../services/PowerPlatformApiService';
import { downloadText, formatDate, formatNumber, ppacEnvironmentUrl } from '../utils/format';

/**
 * Ansicht „Betroffen ab Februar 2027“: Apps in Managed Environments öffnen dann nur noch mit Premium-Lizenz.
 * Zeigt alle Berechtigten der Apps (Besitzer, Mitbesitzer, Benutzer, Mitglieder – auch verschachtelter – Gruppen),
 * ihre Lizenzen (live über Microsoft Graph) und wer die Apps in den letzten 30 Tagen geöffnet hat.
 * Das letzte Ergebnis bleibt im Browser (IndexedDB) und wird beim Öffnen sofort angezeigt („Stand: …“);
 * „Aktualisieren“ wertet im Hintergrund neu aus, die bisherigen Zahlen bleiben bis dahin sichtbar.
 */
export interface IPremiumViewProps {
  service: DataverseService;
  graphFactory?: MSGraphClientFactory;
  ppApi?: PowerPlatformApiService;
  managedField: string;
  reloadKey: string;
  onOpenApp: (appId: string) => void;
  /** Pipelines aller Hosts (Environments, die Ziel einer Pipeline sind, müssen Managed bleiben) */
  loadPipelines?: () => Promise<IPipelineIndex>;
  /** ändert sich bei „Aktualisieren“ und nach einem Rollenwechsel – dann werden (nur) die Pipelines neu gelesen */
  pipelinesKey?: string;
  /** Admin-Rolle aktiv: fehlte Pay-as-you-go in einem Ergebnis ohne aktive Rolle, wird einmal neu ausgewertet */
  roleActive?: boolean;
}

// Zwischenspeicher über Ansichtswechsel hinweg (zusätzlich IndexedDB über das Neuladen der Seite hinweg)
let cache: { key: string; reloadKey: string; data: IPremiumData } | undefined;

/** Laufende Auswertung – ein Wechsel der Ansicht startet keine zweite. */
interface IRunning { key: string; promise: Promise<IPremiumData>; progress: string; listeners: (() => void)[] }
let running: IRunning | undefined;

/** Nur für Tests/Vorschau: Zwischenspeicher leeren. */
export function resetPremiumCache(): void {
  cache = undefined;
}

/** Ist das gespeicherte Ergebnis älter, wird es beim Öffnen automatisch im Hintergrund aktualisiert. */
const AUTO_REFRESH_MS = 12 * 3600000;
const PAGE = 300;

const LICENSE_TONE: { [k in LicenseStatus]: Tone } = { premium: 'success', trial: 'warning', perApp: 'warning', none: 'danger', notfound: 'neutral', unknown: 'neutral' };
const isBlocked = (u: IPremiumUser): boolean => u.license === 'none' || u.license === 'perApp';

type Mode = 'users' | 'envs' | 'apps';
type UserFilter = 'all' | 'blocked' | 'premium' | 'other' | 'used';

const USER_FILTERS: { key: UserFilter; label: string; test: (u: IPremiumUser) => boolean }[] = [
  { key: 'all', label: 'Alle', test: () => true },
  { key: 'blocked', label: 'Ohne Premium', test: isBlocked },
  { key: 'premium', label: 'Premium', test: u => u.license === 'premium' },
  { key: 'other', label: 'Testversion / ungeprüft', test: u => u.license === 'trial' || u.license === 'unknown' || u.license === 'notfound' },
  { key: 'used', label: `Geöffnet (${USAGE_DAYS} Tage)`, test: u => u.launches > 0 }
];

/** Zeile der Personen-Tabelle: Werte einmal je Ergebnis berechnet (nicht je Render, Vergleich oder Tastendruck). */
interface IUserRow {
  u: IPremiumUser;
  key: string;
  /** verschiedene App-Namen */
  appCount: number;
  /** verschiedene Environment-Namen */
  envNames: string[];
  /** dieselben, durch Komma getrennt */
  envText: string;
  /** Suchtext ohne App-Namen (die werden über die Apps gesucht) */
  hay: string;
}

/**
 * Pay-as-you-go für Power Apps je Environment (über die Power Platform API, falls freigegeben).
 * Abgeschnittene Listen (sehr viele Seiten) landen als Hinweis in warnings – „Ohne Premium“ wäre dann zu hoch.
 */
async function payGoEnvironments(api: PowerPlatformApiService, warnings: string[]): Promise<{ [envId: string]: string }> {
  const out: { [envId: string]: string } = {};
  const truncatedHint = 'Pay-as-you-go: Die Liste der Abrechnungspläne bzw. ihrer Environments war sehr lang und wurde abgeschnitten – über Pay-as-you-go gedeckte Environments können fehlen („Ohne Premium“ ist dann zu hoch).';
  const plans = await api.getAllInfo<{ id?: string; name?: string; payGoEntitlements?: { productCategory?: string; payAsYouGoState?: boolean }[] }>('/licensing/billingPolicies', PPAPI_VERSIONS.billing);
  let truncated = plans.truncated;
  await Promise.all(plans.items.filter(p => (p.payGoEntitlements || []).some(e => !!e.payAsYouGoState && /powerapps/i.test(e.productCategory || ''))).map(async p => {
    const envs = await api.getAllInfo<{ environmentId?: string }>(`/licensing/billingPolicies/${encodeURIComponent(String(p.id))}/environments`, PPAPI_VERSIONS.billing)
      .catch(() => ({ items: [] as { environmentId?: string }[], truncated: false }));
    truncated = truncated || envs.truncated;
    envs.items.forEach(e => { if (e.environmentId) { out[String(e.environmentId).toLowerCase()] = String(p.name || p.id); } });
  }));
  if (truncated) {
    warnings.push(truncatedHint);
  }
  return out;
}

/** Auswertung starten (oder die laufende weiterverwenden); Fortschritt höchstens alle 500 ms an die Ansicht. */
function startLoad(key: string, props: IPremiumViewProps): IRunning {
  if (running && running.key === key) {
    return running;
  }
  const reloadKey = props.reloadKey;
  const r: IRunning = { key, progress: '', listeners: [], promise: Promise.resolve(undefined as unknown as IPremiumData) };
  let last = 0;
  let timer = 0;
  const notify = (): void => {
    last = Date.now();
    r.listeners.slice().forEach(l => l());
  };
  const finish = (): void => {
    if (timer) {
      window.clearTimeout(timer);
      timer = 0;
    }
    if (running === r) {
      running = undefined;
    }
  };
  const payGoWarnings: string[] = [];
  r.promise = loadPremiumImpact(props.service, props.graphFactory, {
    managedField: props.managedField,
    payGoWarnings,
    onProgress: t => {
      r.progress = t;
      if (Date.now() - last >= 500) {
        notify();
      } else if (!timer) {
        timer = window.setTimeout(() => { timer = 0; notify(); }, 500);
      }
    },
    payGo: props.ppApi ? () => payGoEnvironments(props.ppApi!, payGoWarnings) : undefined,
    roleActive: !!props.roleActive
  }).then(d => {
    finish();
    cache = { key, reloadKey, data: d };
    browserCacheSet(key, d).catch(() => undefined);
    return d;
  }, (e: Error) => {
    finish();
    throw e;
  });
  running = r;
  return r;
}

export const PremiumView: React.FC<IPremiumViewProps> = props => {
  const key = premiumCacheKey(props.service.baseUrl, props.managedField);
  const [data, setData] = React.useState<IPremiumData | undefined>(cache && cache.key === key ? cache.data : undefined);
  const [error, setError] = React.useState<string>('');
  const [progress, setProgress] = React.useState<string>('');
  const [loading, setLoading] = React.useState<boolean>(false);
  const [mode, setMode] = React.useState<Mode>('users');
  const [filter, setFilter] = React.useState<UserFilter>('all');
  const [search, setSearch] = React.useState<string>('');
  const [q, setQ] = React.useState<string>('');
  const [open, setOpen] = React.useState<string>('');
  const [limit, setLimit] = React.useState<number>(PAGE);
  const [pipes, setPipes] = React.useState<IPipelineIndex | undefined>(undefined);
  const [pipeState, setPipeState] = React.useState<'off' | 'loading' | 'ready' | 'error'>(props.loadPipelines ? 'loading' : 'off');
  const [pipeProblem, setPipeProblem] = React.useState<string>('');
  const [onlyPipelineEnvs, setOnlyPipelineEnvs] = React.useState<boolean>(false);
  const mounted = React.useRef<boolean>(true);
  const keyRef = React.useRef<string>(key);
  keyRef.current = key;
  React.useEffect(() => () => { mounted.current = false; }, []);

  // Suche entprellen (250 ms) – sonst filtert jeder Tastendruck alle Personen
  React.useEffect(() => {
    const t = window.setTimeout(() => setQ(search.trim().toLowerCase()), 250);
    return () => window.clearTimeout(t);
  }, [search]);
  React.useEffect(() => { setLimit(PAGE); }, [q, filter, mode, onlyPipelineEnvs]);

  /** An eine (laufende) Auswertung anhängen: Fortschritt anzeigen, am Ende die Daten tauschen. */
  const attach = (r: IRunning): void => {
    setLoading(true);
    setError('');
    setProgress(r.progress);
    const l = (): void => { if (mounted.current && keyRef.current === r.key) { setProgress(r.progress); } };
    r.listeners.push(l);
    const detach = (): void => {
      const i = r.listeners.indexOf(l);
      if (i >= 0) {
        r.listeners.splice(i, 1);
      }
    };
    r.promise.then(d => {
      detach();
      if (mounted.current && keyRef.current === r.key) {
        setData(d);
        setLoading(false);
      }
    }, (e: Error) => {
      detach();
      if (mounted.current && keyRef.current === r.key) {
        setError(e && e.message ? e.message : String(e));
        setLoading(false);
      }
    });
  };
  const refresh = (): void => attach(startLoad(key, props));

  // Rolle (jetzt) aktiv, das Ergebnis entstand aber ohne sie und Pay-as-you-go fehlte: einmal neu auswerten
  // (auch nach dem Neuladen der Seite; ein mit aktiver Rolle entstandenes Ergebnis löst das nicht erneut aus)
  React.useEffect(() => {
    if (props.roleActive && data && data.payGoMissing && !data.payGoRole && !(running && running.key === key)) {
      refresh();
    }
  }, [props.roleActive, data]);

  React.useEffect(() => {
    let alive = true;
    if (running && running.key === key) {
      if (cache && cache.key === key) {
        setData(cache.data);
      }
      attach(running);
      return;
    }
    if (cache && cache.key === key) {
      setData(cache.data);
      setLoading(false);
      // „Aktualisieren“ im Cockpit: im Hintergrund neu auswerten, bisherige Zahlen bleiben sichtbar
      if (cache.reloadKey !== props.reloadKey) {
        refresh();
      }
      return;
    }
    // Nach dem Neuladen der Seite: letztes Ergebnis aus dem Browser sofort zeigen
    setData(undefined);
    setLoading(true);
    browserCacheGet<IPremiumData>(key).then(hit => {
      if (!alive) {
        return;
      }
      if (hit && hit.value && Array.isArray(hit.value.users)) {
        cache = { key, reloadKey: props.reloadKey, data: hit.value };
        setData(hit.value);
        setLoading(false);
        if (Date.now() - hit.at > AUTO_REFRESH_MS) {
          refresh();
        }
      } else {
        refresh();
      }
    });
    return () => { alive = false; };
  }, [key, props.reloadKey]);

  // Pipelines erst lesen, wenn Daten da sind (konkurrieren sonst mit der Auswertung um Dataverse-Anfragen)
  const hasData = !!data;
  React.useEffect(() => {
    if (!props.loadPipelines) {
      setPipeState('off');
      return;
    }
    if (!hasData) {
      return;
    }
    let alive = true;
    setPipeState('loading');
    props.loadPipelines().then(ix => { if (alive) { setPipes(ix); setPipeState('ready'); } },
      (e: Error) => { if (alive) { setPipeProblem(e.message); setPipeState('error'); } });
    return () => { alive = false; };
  }, [props.loadPipelines, props.pipelinesKey, hasData]);

  // ---------- Ansichtsmodell: einmal je Ergebnis ----------
  const vm = React.useMemo(() => {
    if (!data) {
      return undefined;
    }
    const appById: { [id: string]: IPremiumApp } = {};
    data.apps.forEach(a => { appById[a.id] = a; });
    const rows: IUserRow[] = data.users.map(u => {
      const names: { [n: string]: boolean } = {};
      const envSeen: { [n: string]: boolean } = {};
      const envs: string[] = [];
      let appCount = 0;
      for (let i = 0; i < u.access.length; i++) {
        const app = appById[u.access[i].appId];
        const name = app ? app.name : u.access[i].appId;
        if (!names[name]) {
          names[name] = true;
          appCount++;
        }
        const env = app ? app.envName : '';
        if (env && !envSeen[env]) {
          envSeen[env] = true;
          envs.push(env);
        }
      }
      return { u, key: u.upn || u.id, appCount, envNames: envs, envText: envs.join(', '), hay: `${u.name} ${u.upn} ${envs.join(' ')}`.toLowerCase() };
    });
    const counts: { [k in UserFilter]: number } = { all: 0, blocked: 0, premium: 0, other: 0, used: 0 };
    data.users.forEach(u => USER_FILTERS.forEach(f => { if (f.test(u)) { counts[f.key]++; } }));
    return {
      appById, rows, counts,
      usedApps: data.apps.filter(a => a.userCount > 0).length,
      envsWithImpact: data.envs.filter(e => e.unlicensed > 0).length,
      envsWithApps: data.envs.filter(e => e.apps > 0).length
    };
  }, [data]);

  const visibleUsers = React.useMemo((): IUserRow[] => {
    if (!vm || !data) {
      return [];
    }
    const test = USER_FILTERS.filter(f => f.key === filter)[0].test;
    if (!q) {
      return filter === 'all' ? vm.rows : vm.rows.filter(r => test(r.u));
    }
    // Apps, deren Name passt – Personen mit Zugriff darauf passen ebenfalls
    const appHit: { [id: string]: boolean } = {};
    let anyApp = false;
    data.apps.forEach(a => { if (a.name.toLowerCase().indexOf(q) >= 0) { appHit[a.id] = true; anyApp = true; } });
    return vm.rows.filter(r => {
      if (!test(r.u)) {
        return false;
      }
      if (r.hay.indexOf(q) >= 0) {
        return true;
      }
      if (anyApp) {
        for (let i = 0; i < r.u.access.length; i++) {
          if (appHit[r.u.access[i].appId]) {
            return true;
          }
        }
      }
      return false;
    });
  }, [vm, data, filter, q]);

  const visibleApps = React.useMemo((): IPremiumApp[] => (data ? data.apps.filter(a => !q || `${a.name} ${a.envName} ${a.owner}`.toLowerCase().indexOf(q) >= 0) : []), [data, q]);

  const pipeOf = (e: IPremiumEnv): ReturnType<typeof pipelineInfo> => pipelineInfo(pipes, e.id);
  const isPipelineTarget = (e: IPremiumEnv): boolean => { const i = pipeOf(e); return !!i && i.target.length > 0; };
  const visibleEnvs = React.useMemo((): IPremiumEnv[] => (data ? data.envs.filter(e => (!q || e.name.toLowerCase().indexOf(q) >= 0) && (!onlyPipelineEnvs || isPipelineTarget(e))) : []),
    [data, q, onlyPipelineEnvs, pipes]);

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const days = Math.round((PREMIUM_DEADLINE.getTime() - today.getTime()) / 86400000);

  const hero = (
    <section className={`${styles.ovHero} ${styles.secHero}`}>
      <div className={styles.ovHeroGlow} aria-hidden="true" />
      <div className={styles.ovHeroMain}>
        <div className={styles.ovHeroEyebrow}><Icon iconName="Permissions" /> Lizenzpflicht in Managed Environments</div>
        <div className={styles.secHeroTitle}>Betroffen ab Februar 2027</div>
        <div className={styles.ovHeroLabel}>
          Ab Februar 2027 öffnen Apps in <b>Managed Environments</b> nur noch für Personen mit Premium-Lizenz (Power Apps Premium, Power Automate Premium
          oder Dynamics 365 Enterprise) – auch Standard-Apps. Angezeigt werden alle Berechtigten der Apps und ihre Lizenzen.
        </div>
        <div className={styles.ovHeroChips}>
          <button type="button" className={styles.ovHeroChip} onClick={refresh} disabled={loading}><Icon iconName="Refresh" /> {loading ? 'Lädt …' : 'Aktualisieren'}</button>
          <a className={styles.ovHeroChip} href={PREMIUM_INFO_URL} target="_blank" rel="noopener noreferrer"><Icon iconName="OpenInNewWindow" /> Information von Microsoft</a>
          {data && <span className={styles.ccStamp}>Stand: {formatDate(new Date(data.loadedAt), true)}</span>}
          {data && loading && <span className={styles.ccStamp} role="status"><Icon iconName="Sync" /> Wird im Hintergrund aktualisiert{progress ? ` – ${progress}` : ' …'}</span>}
        </div>
      </div>
      <div className={styles.ovCountdown}>
        <span className={styles.ovCountdownTop}><Icon iconName="Clock" /> Sperre ohne Premium-Lizenz</span>
        <span className={styles.ovCountdownDays}>{days > 0 ? formatNumber(days) : '0'}</span>
        <span className={styles.ovCountdownUnit}>{days === 1 ? 'Tag' : 'Tage'} bis Februar 2027</span>
        <span className={styles.ovCountdownFoot}>{data && vm
          ? data.licenseState !== 'ok' ? 'Lizenzen nicht geprüft'
            : <><strong>{data.warnings.some(w => /Personen nicht geprüft/.test(w)) ? 'mind. ' : ''}{formatNumber(vm.counts.blocked)}</strong>&nbsp;Personen ohne Premium</>
          : 'laut Microsoft „ab Februar 2027“'}</span>
      </div>
    </section>
  );

  if (!data || !vm) {
    return (
      <div className={styles.ov}>
        {hero}
        <div className={styles.ovCard}>
          {error
            ? <div className={styles.ovFailed}><Icon iconName="Error" /> {error}</div>
            : <div className={styles.ccLoading}><span className={styles.skeleton} style={{ width: '40%', height: 14 }} /><span className={styles.muted}>{progress || 'Wird geladen …'}</span></div>}
        </div>
      </div>
    );
  }

  const appById = vm.appById;

  const notices = (
    <>
      {error && (
        <div className={styles.accessNotice} role="alert">
          <span className={styles.accessIcon}><Icon iconName="Warning" /></span>
          <div className={styles.ccNoticeText}>
            <strong>Aktualisieren fehlgeschlagen</strong>
            <span>Angezeigt wird weiterhin der Stand vom {formatDate(new Date(data.loadedAt), true)}.</span>
            <span className={styles.ccDetail}>Technisch: {error}</span>
          </div>
        </div>
      )}
      {data.licenseState === 'error' && (
        <div className={styles.accessNotice} role="alert">
          <span className={styles.accessIcon}><Icon iconName="Warning" /></span>
          <div className={styles.ccNoticeText}>
            <strong>Lizenzprüfung abgebrochen</strong>
            <span>„Ohne Premium“ ist deshalb nicht aussagekräftig – bitte später „Aktualisieren“.</span>
            {data.licenseProblem && <span className={styles.ccDetail}>Technisch: {data.licenseProblem}</span>}
          </div>
        </div>
      )}
      {(data.licenseState === 'forbidden' || data.licenseState === 'consent') && (
        <div className={styles.accessNotice} role="alert">
          <span className={styles.accessIcon}><Icon iconName="Lock" /></span>
          <div className={styles.ccNoticeText}>
            <strong>Lizenzen konnten nicht geprüft werden</strong>
            <span>Das Webpart braucht die Berechtigung „Microsoft Graph – User.Read.All“ (für Gruppen zusätzlich „GroupMember.Read.All“). Ein Admin setzt sie mit dem Skript <code>scripts/Grant-CoeCockpitPermissions.ps1 -Licenses</code>.</span>
            {data.licenseProblem && <span className={styles.ccDetail}>Technisch: {data.licenseProblem}</span>}
          </div>
        </div>
      )}
      {data.unresolvedGroups.length > 0 && (
        <div className={styles.ccWarnings}>
          <div className={styles.muted}><Icon iconName="Info" /> {formatNumber(data.unresolvedGroups.length)} Gruppe(n) mit Freigaben konnten nicht aufgelöst werden
            {data.groupState === 'forbidden' ? ' (Berechtigung „GroupMember.Read.All“ fehlt)' : ''}: {data.unresolvedGroups.slice(0, 6).map(g => `${g.name}${g.size ? ` (${formatNumber(g.size)})` : ''}`).join(', ')}{data.unresolvedGroups.length > 6 ? ' …' : ''}</div>
        </div>
      )}
      {(!data.usageAvailable || data.warnings.length > 0) && (
        <div className={styles.ccWarnings}>
          {!data.usageAvailable && <div className={styles.muted}><Icon iconName="Info" /> App-Starts sind ohne CoE-Audit-Log nicht verfügbar – angezeigt werden die Berechtigungen.</div>}
          {data.warnings.map((w, i) => <div key={i} className={styles.muted}><Icon iconName="Info" /> {w}</div>)}
        </div>
      )}
    </>
  );

  // Listen je Person (verschiedene Werte über Objekt-Maps) – nur für Tooltip, Aufklappen und CSV
  const uniq = (values: string[]): string[] => {
    const seen: { [v: string]: boolean } = {};
    const out: string[] = [];
    values.forEach(v => {
      if (v && !seen[v]) {
        seen[v] = true;
        out.push(v);
      }
    });
    return out;
  };
  const appNames = (u: IPremiumUser): string[] => uniq(u.access.map(a => (appById[a.appId] ? appById[a.appId].name : a.appId)));
  const viaLabel = (a: IAccess): string => (a.via === 'direkt' ? a.role : a.via === 'geöffnet' ? 'ohne Freigabe geöffnet' : a.via === 'Organisation' ? 'Organisation (für alle freigegeben)' : `${a.role} über ${a.via}`);
  const viaText = (u: IPremiumUser): string => uniq(u.access.map(viaLabel)).join(', ');

  const userCols: IColumn<IUserRow>[] = [
    { key: 'name', label: 'Person', sort: r => r.u.name.toLowerCase(), render: r => <span className={styles.ccName} title={r.u.upn}><b>{r.u.name}</b>{r.u.guest ? ' (Gast)' : ''}<br /><span className={styles.muted}>{r.u.upn}</span></span> },
    { key: 'license', label: 'Lizenz', sort: r => LICENSE_LABEL[r.u.license], render: r => <Pill tone={LICENSE_TONE[r.u.license]}>{LICENSE_LABEL[r.u.license]}</Pill> },
    { key: 'licenses', label: 'Zugewiesene Lizenzen', sort: r => r.u.licenses.join(', '), render: r => <span className={styles.ccName} title={r.u.licenses.join(', ')}>{r.u.licenses.length ? r.u.licenses.join(', ') : '–'}</span> },
    { key: 'apps', label: 'Apps', numeric: true, sort: r => r.appCount, render: r => <span title={appNames(r.u).join('\n')}>{formatNumber(r.appCount)}</span> },
    { key: 'envs', label: 'Environments', sort: r => r.envText, render: r => <span className={styles.ccName} title={r.envNames.join('\n')}>{r.envText}</span> },
    { key: 'launches', label: `Geöffnet (${USAGE_DAYS} T.)`, numeric: true, sort: r => r.u.launches, render: r => (data.usageAvailable ? formatNumber(r.u.launches) : '–') }
  ];
  /** Nicht alle Hosts geprüft: „keine Pipeline“ ist dann nicht sicher */
  const pipesIncomplete = !!pipes && (pipes.notChecked > 0 || pipes.unreadable.length > 0);
  const pipelineTargets = pipeState === 'ready' ? data.envs.filter(isPipelineTarget) : [];
  const envCols: IColumn<IPremiumEnv>[] = ([
    { key: 'name', label: 'Environment', sort: e => e.name.toLowerCase(), render: e => <a className={`${styles.link} ${styles.ccName}`} href={ppacEnvironmentUrl(e.id)} target="_blank" rel="noopener noreferrer">{e.name}</a> },
    { key: 'type', label: 'Typ', sort: e => e.type, render: e => e.type || '–' },
    { key: 'apps', label: 'Apps', numeric: true, sort: e => e.apps, render: e => formatNumber(e.apps) },
    { key: 'users', label: 'Berechtigte', numeric: true, sort: e => e.userCount, render: e => formatNumber(e.userCount) },
    {
      key: 'unlicensed', label: 'Ohne Premium', numeric: true, sort: e => e.unlicensed,
      render: e => (e.payGo ? <span className={styles.muted} title={`Pay-as-you-go über „${e.payGo}“`}>gedeckt (PAYG)</span>
        : data.licenseState !== 'ok' ? <span className={styles.muted} title="Lizenzen nicht geprüft">–</span>
        : <span className={styles.ccConsumed}><b>{formatNumber(e.unlicensed)}</b>
          {e.userCount > 0 && <span className={styles.ccMeter} title={`${formatNumber(Math.round((e.unlicensed / e.userCount) * 100))} % ohne Premium`}><span className={`${styles.ccMeterFill} ${styles.ccMeterFull}`} style={{ width: `${(e.unlicensed / e.userCount) * 100}%` }} /></span>}
        </span>)
    }
  ] as IColumn<IPremiumEnv>[]).concat(pipeState === 'off' ? [] : [{
    key: 'pipelines', label: 'Pipelines', title: 'Ziel einer Pipeline: Managed lässt sich nicht zurücknehmen (Microsoft verlangt Managed für Pipeline-Ziele)',
    sort: (e: IPremiumEnv) => { const i = pipeOf(e); return i ? i.target.length * 100 + i.dev.length + (i.host ? 1 : 0) : -1; },
    render: (e: IPremiumEnv) => {
      if (pipeState === 'loading') {
        return <span className={styles.muted}>…</span>;
      }
      const i = pipeOf(e);
      if (!i) {
        return pipeState === 'error' ? <span className={styles.muted}>–</span>
          : pipesIncomplete ? <span className={styles.muted} title="Nicht alle Pipelines-Hosts konnten geprüft werden – siehe Hinweis unter der Tabelle">keine gefunden (?)</span>
            : <span className={styles.muted}>keine</span>;
      }
      return (
        <span className={styles.dlpChips}>
          {i.target.length > 0 && <Pill tone="danger" title={`Ziel in: ${i.target.join(', ')} – muss Managed bleiben`}>Ziel in {formatNumber(i.target.length)} Pipeline{i.target.length === 1 ? '' : 's'} – bleibt Managed</Pill>}
          {i.dev.length > 0 && <Pill tone="neutral" title={`Entwicklung in: ${i.dev.join(', ')}`}>Entwicklung ({formatNumber(i.dev.length)})</Pill>}
          {i.host && <Pill tone="info">Pipelines-Host</Pill>}
        </span>
      );
    }
  }]);
  const appCols: IColumn<IPremiumApp>[] = [
    { key: 'name', label: 'App', sort: a => a.name.toLowerCase(), render: a => <button type="button" className={`${styles.textButton} ${styles.ccName}`} onClick={e => { e.stopPropagation(); props.onOpenApp(a.id); }}>{a.name}</button> },
    { key: 'env', label: 'Environment', sort: a => a.envName, render: a => <span className={styles.ccName}>{a.envName}</span> },
    { key: 'owner', label: 'Besitzer', sort: a => a.owner, render: a => a.owner || '–' },
    { key: 'users', label: 'Berechtigte', numeric: true, sort: a => a.userCount, render: a => (a.tenantShared ? <span title="Für alle in der Organisation freigegeben">{formatNumber(a.userCount)} + Organisation</span> : formatNumber(a.userCount)) },
    { key: 'unlicensed', label: 'Ohne Premium', numeric: true, sort: a => a.unlicensed, render: a => (data.licenseState === 'ok' ? <b>{formatNumber(a.unlicensed)}</b> : <span className={styles.muted} title="Lizenzen nicht geprüft">–</span>) },
    { key: 'launches', label: `Starts (${USAGE_DAYS} T.)`, numeric: true, sort: a => a.launches, render: a => (data.usageAvailable ? formatNumber(a.launches) : '–') }
  ];

  const exportUsers = (): void => {
    const cell = (c: string): string => `"${String(c).replace(/"/g, '""')}"`;
    const lines = [['Person', 'UPN', 'Lizenzstatus', 'Zugewiesene Lizenzen', 'Apps', 'Environments', 'Berechtigt als', `Geöffnet (${USAGE_DAYS} Tage)`].map(cell).join(';')];
    visibleUsers.forEach(r => {
      lines.push([r.u.name, r.u.upn, LICENSE_LABEL[r.u.license], r.u.licenses.join(', '), appNames(r.u).join(', '), r.envText, viaText(r.u), String(r.u.launches)].map(cell).join(';'));
    });
    downloadText(`Betroffen_Februar_2027_${new Date().toISOString().substring(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const more = (shown: number, total: number): JSX.Element | false => total > shown && (
    <div className={styles.ccFoot}>
      <span>{formatNumber(shown)} von {formatNumber(total)} angezeigt.</span>
      <button type="button" className={styles.textButton} onClick={() => setLimit(limit + PAGE)}>Weitere {formatNumber(Math.min(PAGE, total - shown))} anzeigen</button>
    </div>
  );

  return (
    <div className={styles.ov}>
      {hero}
      {notices}
      <div className={styles.ccGrid}>
        <Tile label="Managed Environments" hint={`davon ${formatNumber(vm.envsWithApps)} mit Apps`} icon="Shield" tone={styles.ovToneInfo} value={formatNumber(data.envs.length)} onClick={() => { setMode('envs'); setOnlyPipelineEnvs(false); }} active={mode === 'envs' && !onlyPipelineEnvs} />
        <Tile label="Apps" hint={`${formatNumber(vm.usedApps)} mit Berechtigten`} icon="AppIconDefault" tone={styles.ovToneInfo} value={formatNumber(data.apps.length)} onClick={() => setMode('apps')} active={mode === 'apps'} />
        <Tile label="Berechtigte Personen" hint={data.usageAvailable ? `${formatNumber(vm.counts.used)} haben in ${USAGE_DAYS} Tagen eine App geöffnet` : 'Besitzer, Mitbesitzer, Benutzer, Gruppen'} icon="People" tone={styles.ovToneInfo} value={formatNumber(data.users.length)} onClick={() => { setMode('users'); setFilter('all'); }} active={mode === 'users' && filter === 'all'} />
        {pipeState !== 'off' && (
          <Tile label="Ziel einer Pipeline" hint={pipeState === 'loading' ? 'Pipelines werden gelesen …' : pipeState === 'error' ? 'Pipelines nicht lesbar' : 'Managed lässt sich hier nicht zurücknehmen'}
            icon="Rocket" tone={pipelineTargets.length ? styles.ovToneSerious : styles.ovToneInfo} value={pipeState === 'ready' ? formatNumber(pipelineTargets.length) : '–'}
            onClick={pipeState === 'ready' ? () => { setMode('envs'); setOnlyPipelineEnvs(true); } : undefined} active={mode === 'envs' && onlyPipelineEnvs} />
        )}
        <Tile label="Ohne Premium-Lizenz" hint={data.licenseState === 'ok' ? `in ${formatNumber(vm.envsWithImpact)} Environment(s) – wären ab Februar 2027 gesperrt` : 'Lizenzen nicht geprüft'} icon="Blocked2" tone={vm.counts.blocked ? styles.ovToneCritical : styles.ovToneInfo} value={data.licenseState === 'ok' ? formatNumber(vm.counts.blocked) : '–'} onClick={() => { setMode('users'); setFilter('blocked'); }} active={mode === 'users' && filter === 'blocked'} />
      </div>
      <section className={styles.ovCard}>
        <div className={styles.toolbar}>
          <div className={styles.ccSegments} role="group" aria-label="Ansicht">
            {([['users', 'Personen'], ['envs', 'Environments'], ['apps', 'Apps']] as [Mode, string][]).map(([k, l]) => (
              <button key={k} type="button" className={`${styles.ccSegment} ${mode === k ? styles.ccSegmentActive : ''}`} aria-pressed={mode === k} onClick={() => setMode(k)}>{l}</button>
            ))}
          </div>
          <SearchBox placeholder="Person, App oder Environment suchen" value={search} onChange={(_e, v) => setSearch(v || '')} styles={{ root: { width: 280, borderRadius: 6 } }} />
          {mode === 'users' && (
            <span className={`${styles.resultBadge} ${filter !== 'all' || q ? styles.resultBadgeActive : ''}`} role="status">
              <strong>{formatNumber(visibleUsers.length)}</strong> von {formatNumber(data.users.length)} Personen
            </span>
          )}
          <span className={styles.grow} />
          {mode === 'users' && <DefaultButton text="Liste exportieren (CSV)" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportUsers} disabled={!visibleUsers.length} />}
        </div>
        {mode === 'users' && (
          <div className={styles.toolbar} style={{ paddingTop: 0 }}>
            <div className={styles.ccSegments} role="group" aria-label="Filter">
              {USER_FILTERS.map(f => (
                <button key={f.key} type="button" className={`${styles.ccSegment} ${filter === f.key ? styles.ccSegmentActive : ''}`} aria-pressed={filter === f.key} onClick={() => setFilter(f.key)}>
                  {f.label} <span className={styles.ccSegmentCount}>{formatNumber(vm.counts[f.key])}</span>
                </button>
              ))}
            </div>
          </div>
        )}
        {mode === 'users' && (
          <SortTable<IUserRow>
            columns={userCols}
            rows={visibleUsers}
            rowKey={r => r.key}
            initial={{ key: 'apps', desc: true }}
            empty="Keine Personen für diesen Filter."
            limit={limit}
            onRow={r => setOpen(open === r.key ? '' : r.key)}
            expanded={r => open === r.key && (
              <ul className={styles.ccEnvList}>
                {r.u.access.map((a, i) => (
                  <li key={i}>
                    <button type="button" className={styles.textButton} onClick={e => { e.stopPropagation(); props.onOpenApp(a.appId); }}>{appById[a.appId] ? appById[a.appId].name : a.appId}</button>
                    <span className={styles.muted}> · {appById[a.appId] ? appById[a.appId].envName : ''} · {viaLabel(a)}{a.via !== 'geöffnet' && r.u.launchedApps.indexOf(a.appId) >= 0 ? ' · geöffnet' : ''}</span>
                  </li>
                ))}
              </ul>
            )}
          />
        )}
        {mode === 'users' && more(Math.min(limit, visibleUsers.length), visibleUsers.length)}
        {mode === 'envs' && (
          <SortTable<IPremiumEnv>
            columns={envCols}
            rows={visibleEnvs}
            rowKey={e => e.id}
            initial={{ key: 'unlicensed', desc: true }}
            empty={onlyPipelineEnvs ? 'Kein Managed Environment ist Ziel einer Pipeline.' : 'Keine Managed Environments gefunden.'}
          />
        )}
        {mode === 'envs' && pipeState !== 'off' && (
          <div className={styles.ccFoot}>
            {pipeState === 'error'
              ? <span><Icon iconName="Warning" /> Pipelines nicht lesbar: {pipeProblem}</span>
              : <span>
                {pipesIncomplete && pipes && <><Icon iconName="Warning" /> <b>Ergebnis unvollständig:</b>
                  {pipes.notChecked > 0 ? ` ${formatNumber(pipes.notChecked)} Environments konnten bei der Host-Suche nicht geprüft werden (ohne Zugriff oder nicht erreichbar)` : ''}
                  {pipes.unreadable.length ? `${pipes.notChecked > 0 ? ';' : ''} nicht lesbar: ${pipes.unreadable.join(', ')}` : ''}
                  {' '}– „keine gefunden (?)“ heißt dann nicht sicher „keine Pipeline“. Details und „Hosts neu suchen“ in der Ansicht „Pipelines“.<br /></>}
                „Pipelines“: live aus {pipesIncomplete ? 'den lesbaren' : 'allen'} Pipelines-Hosts{pipes ? ` (${formatNumber(pipes.hosts)} Hosts${pipes.platformReadable ? ', inkl. Platform host' : ''})` : ''}.
                {pipes && !pipes.platformHost && !pipes.platformConflict && <> <b>Persönliche Pipelines (Platform host) sind nicht eingebunden</b> – deren Ziele fehlen hier; Adresse in den Webpart-Einstellungen (ALM-Pipelines) eintragen.</>}
                {pipes && pipes.platformConflict && <> <b>Platform host: Die eingetragene Adresse gehört zu „{pipes.platformConflict}“</b> (eigener Host) – persönliche Pipelines fehlen hier; Adresse in den Webpart-Einstellungen prüfen.</>}
                {pipes && pipes.platformHost && !pipes.platformReadable && <> <b>Platform host eingetragen, aber nicht lesbar</b> – Ziele persönlicher Pipelines fehlen hier (Rolle aktiv? Adresse richtig?).</>}
                {' '}Ziel-Environments einer Pipeline müssen Managed sein – Managed lässt sich dort nicht zurücknehmen. Entwicklungs-Environments müssen nicht Managed sein.</span>}
            {onlyPipelineEnvs && <button type="button" className={styles.textButton} onClick={() => setOnlyPipelineEnvs(false)}>Alle Managed Environments zeigen</button>}
          </div>
        )}
        {mode === 'apps' && (
          <SortTable<IPremiumApp>
            columns={appCols}
            rows={visibleApps}
            rowKey={a => a.id}
            initial={{ key: 'unlicensed', desc: true }}
            empty="Keine Apps in Managed Environments."
            limit={limit}
          />
        )}
        {mode === 'apps' && more(Math.min(limit, visibleApps.length), visibleApps.length)}
        <div className={styles.ccFoot}>
          Managed laut Spalte „{data.managedField}“ im CoE. Berechtigte: Besitzer, Mitbesitzer, Benutzer und Mitglieder freigegebener Gruppen (inkl. verschachtelter Gruppen).
          Lizenzen live über Microsoft Graph; als ausreichend gelten Power Apps Premium, Power Automate Premium und Dynamics 365 Enterprise mit Power-Apps-Rechten.
          Per-App-Pässe am Environment werden nicht erkannt; Pay-as-you-go (Power Apps) nur, wenn die Power Platform API freigegeben ist.
          Microsofts eigene Liste: Admin Center → Lizenzierung → Power Apps → „Bericht herunterladen“ → „Users requiring licenses in Managed Environments“.
        </div>
      </section>
    </div>
  );
};
