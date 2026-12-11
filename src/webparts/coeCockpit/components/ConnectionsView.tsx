import * as React from 'react';
import { AadHttpClientFactory, AadTokenProviderFactory } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ProgressIndicator } from '@fluentui/react/lib/ProgressIndicator';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { IColumn, SortTable, Tile } from './CopilotCreditsView';
import { hasOpenRequest, IActionItem, logResourceId } from '../models/actions';
import {
  cachedScan, clearConnFailures, connectionDeleteRequest, connectorLabels, connJobRunning, connJobState, connScanFailure, ConnScanStopped, ConnUsage,
  dropConnectionCache, IConnEnvRef, IConnRow, IConnScan, IConnVerdict, IScanControl, loadConnEnvs, noteConnRole, reclassify, scanIsFresh, scanOutdated,
  connScopePaused, memScanNow, pauseConnScope, scanSuperseded, startConnJob, stoppable, stopConnJob, verifyConnections, watchConnJob
} from '../models/connections';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionService } from '../services/DirectActionService';
import { refreshActionTokens, runLoggedAction } from '../services/actionRunner';
import { PPAPI_RESOURCE } from '../services/PowerPlatformApiService';
import { checkAdminRole } from '../services/RoleCheckService';
import { downloadText, formatDate, formatNumber } from '../utils/format';
import { dayKey } from '../services/KpiHistoryService';

/**
 * „Verbindungen“ (Inventar, live): Verbindungen (Connections) eines oder aller Environments mit Nutzungsprüfung.
 * „Nicht mehr genutzt“ heißt: in keinem Flow, keiner App und keiner Verbindungsreferenz verwendet und seit der eingestellten
 * Frist nicht geändert. Nur solche Verbindungen lassen sich (einzeln oder gesammelt) löschen – unmittelbar vorher prüft das Cockpit
 * jede Verbindung noch einmal frisch. Alles, was sich nicht sicher prüfen lässt, bleibt „nicht prüfbar“ und ist nie löschbar.
 */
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
  /** Zurück zur Tabelle „Connectors“ (Knopf im Kopfbereich; fehlt, wenn es die Tabelle nicht gibt) */
  onBack?: () => void;
  /** Titel der Tabelle für den Zurück-Knopf (Standard „Connectors“) */
  backLabel?: string;
  /** Alle Environments geprüft: Anzahl fehlerhafter Verbindungen (für den Verlauf der Kennzahlen) */
  onFullScan?: (errors: number) => void;
  /** Sammel-Mail an die Besitzer fehlerhafter Verbindungen (fehlt = nicht angeboten, z. B. nicht in der Admin-Gruppe) */
  onNotifyOwners?: (rows: IConnRow[], connectorLabel: (connector: string) => string) => void;
}

const PAGE = 300;
const MAX_RUN = 100;
/** Umfang „Alle Environments“ im Auswahlfeld */
const ALL = '*';
/** Letzte Wahl des Umfangs (je Browser) */
const SCOPE_STORE = 'coe-cockpit:connections-env';
type Filter = 'all' | ConnUsage | 'error';

const STATUS_LABEL: { [s in ConnUsage]: string } = { unused: 'Nicht mehr genutzt', used: 'In Verwendung', recent: 'Ungenutzt, jung', unknown: 'Nicht prüfbar' };
const STATUS_TONE: { [s in ConnUsage]: 'warning' | 'success' | 'info' | 'neutral' } = { unused: 'warning', used: 'success', recent: 'info', unknown: 'neutral' };
const STATUS_ORDER: { [s in ConnUsage]: number } = { unused: 0, recent: 1, unknown: 2, used: 3 };

/** Ergebnis je Verbindung im Löschlauf: ok = gelöscht, skipped = übersprungen, gone = gibt es nicht mehr (Zeile entfernen) */
interface IRunResult {
  key: string; ok: boolean; skipped: boolean; text: string; gone: boolean; envId: string;
  /** Frisches Prüfergebnis, wenn es von der Liste abweicht (z. B. inzwischen verwendet) – wird in die Zeile übernommen */
  verdict?: { status: ConnUsage; reasons: string[] };
}

const errText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
const isError = (r: IConnRow): boolean => r.state.toLowerCase() === 'error';
const dateOf = (iso: string): number => { const t = Date.parse(iso); return isNaN(t) ? 0 : t; };

/**
 * Zuletzt angewendeter Schnellfilter aus „Connectors“ (filterSeq): gilt nur für das Öffnen über den Knopf – wer die Ansicht danach
 * über die Navigation öffnet, sieht wieder alle Verbindungen. filterSeq 0 = neue Cockpit-Instanz (Zähler beginnt von vorn).
 */
let appliedSeq = 0;

function takeJump(seq: number): boolean {
  if (seq <= 0) {
    appliedSeq = 0;
    return false;
  }
  if (seq === appliedSeq) {
    return false;
  }
  appliedSeq = seq;
  return true;
}

function readScope(): string {
  try {
    return window.localStorage.getItem(SCOPE_STORE) || '';
  } catch {
    return '';
  }
}

function writeScope(v: string): void {
  try {
    window.localStorage.setItem(SCOPE_STORE, v);
  } catch {
    // ohne Speicher: Wahl gilt nur bis zum Neuladen
  }
}

export const ConnectionsView: React.FC<IConnectionsViewProps> = props => {
  const months = props.inactiveMonths;
  const [envs, setEnvs] = React.useState<IConnEnvRef[] | undefined>(undefined);
  const [envError, setEnvError] = React.useState<string>('');
  const [labels, setLabels] = React.useState<{ [connector: string]: string }>({});
  const [scope, setScope] = React.useState<string>(readScope);
  const [scans, setScans] = React.useState<{ [envId: string]: IConnScan }>({});
  /** Environments, deren Ergebnis aus dem Zwischenspeicher kommt */
  const [fromCache, setFromCache] = React.useState<{ [envId: string]: true }>({});
  const [envErrors, setEnvErrors] = React.useState<{ [envId: string]: string }>({});
  const [busy, setBusy] = React.useState<{ done: number; total: number; text: string } | undefined>(undefined);
  const [filter, setFilter] = React.useState<Filter>(() => (takeJump(props.filterSeq) && props.initialFilter === 'unused' ? 'unused' : 'all'));
  const [search, setSearch] = React.useState<string>('');
  const [selected, setSelected] = React.useState<{ [key: string]: true }>({});
  const [done, setDone] = React.useState<{ [key: string]: IRunResult }>({});
  const [limit, setLimit] = React.useState<number>(PAGE);
  const [batch, setBatch] = React.useState<{ items: IConnRow[]; total: number } | undefined>(undefined);
  /** Neueste Ladung des Zwischenspeichers (start): ältere Antworten werden verworfen */
  const loadSeq = React.useRef<number>(0);

  // Schnellfilter aus „Connectors“ („Nicht mehr genutzte Verbindungen“)
  React.useEffect(() => {
    if (takeJump(props.filterSeq)) {
      setFilter(props.initialFilter === 'unused' ? 'unused' : 'all');
    }
  }, [props.filterSeq]);

  // Environments und Connector-Namen aus dem CoE
  React.useEffect(() => {
    let alive = true;
    setEnvError('');
    loadConnEnvs(props.service).then(list => {
      if (!alive) {
        return;
      }
      setEnvs(list);
      // gespeicherte Wahl, die es nicht mehr gibt, aufheben
      setScope(s => (s && s !== ALL && !list.some(e => e.envId === s) ? '' : s));
    }, (e: unknown) => { if (alive) { setEnvError(errText(e)); } });
    connectorLabels(props.service).then(m => { if (alive) { setLabels(m); } }, () => undefined);
    return () => { alive = false; };
  }, [props.service, props.reloadKey]);

  /** Umfang, zu dem Ereignisse des Prüflaufs gehören (aktueller Stand für das Abo) */
  const scopeRef = React.useRef<string>(scope);
  scopeRef.current = scope;

  /** Fortschrittsanzeige aus dem Prüflauf des Moduls (nur für den gewählten Umfang) */
  const syncBusy = (): void => {
    const j = connJobState();
    setBusy(j && j.running && j.scope === scopeRef.current
      ? { done: j.done, total: j.total, text: j.text }
      : undefined);
  };

  // Prüflauf abonnieren. Beim Verlassen nur abmelden – der Lauf geht im Hintergrund weiter, beim Zurückkommen hängt sich die
  // Ansicht wieder an (nichts wird doppelt abgefragt, halb geprüfte Environments gehen nicht verloren).
  React.useEffect(() => {
    syncBusy();
    const off = watchConnJob(ev => {
      const j = connJobState();
      if (ev.envId && j && j.scope === scopeRef.current) {
        const id = ev.envId;
        if (ev.scan) {
          const scan = ev.scan;
          setScans(prev => ({ ...prev, [id]: scan }));
          setFromCache(prev => { if (!prev[id]) { return prev; } const n = { ...prev }; delete n[id]; return n; });
          setEnvErrors(prev => { if (!prev[id]) { return prev; } const n = { ...prev }; delete n[id]; return n; });
        } else if (ev.error) {
          const text = ev.error;
          setEnvErrors(prev => ({ ...prev, [id]: text }));
        }
      }
      syncBusy();
    });
    // eine beim Verlassen noch laufende Ladung des Zwischenspeichers darf danach nichts mehr starten oder setzen
    return () => { loadSeq.current++; off(); };
  }, []);

  const targetsOf = (s: string, list: IConnEnvRef[] | undefined): IConnEnvRef[] =>
    !s || !list ? [] : s === ALL ? list : list.filter(e => e.envId === s);

  /**
   * Prüfen: zuerst Zwischenspeicher zeigen (außer fresh), dann fehlende Environments live prüfen (nur mit aktiver Rolle). Läuft für
   * diesen Umfang schon ein Prüflauf, wird er nur angezeigt, nicht neu gestartet. Environments, deren Prüfung vor Kurzem
   * fehlschlug, werden nicht automatisch wiederholt (nur über „Aktualisieren“).
   */
  const start = (s: string, list: IConnEnvRef[] | undefined, fresh: boolean): void => {
    const seq = ++loadSeq.current;
    noteConnRole(props.roleActive);
    const targets = targetsOf(s, list);
    // anderer Umfang, keine Rolle oder ausdrücklich neu: laufende Prüfung anhalten
    if (fresh || !props.roleActive || !connJobRunning(s)) {
      stopConnJob();
    }
    if (fresh) {
      clearConnFailures(targets.map(e => e.envId));
      pauseConnScope(s, false);
    }
    setEnvErrors({});
    syncBusy();
    if (!targets.length) {
      return;
    }
    Promise.all(targets.map(e => (fresh ? Promise.resolve(undefined) : cachedScan(e.envId).catch(() => undefined)))).then(cached => {
      if (seq !== loadSeq.current) {
        return;
      }
      const hit: { [envId: string]: IConnScan } = {};
      const old: { [envId: string]: true } = {};
      const failed: { [envId: string]: string } = {};
      const need: IConnEnvRef[] = [];
      targets.forEach((e, i) => {
        // während des Lesens vom Prüflauf fertig geworden: Ergebnis aus dem Modulspeicher (synchron)
        let c = cached[i] || (fresh ? undefined : memScanNow(e.envId));
        // ein Prüflauf dieser Sitzung hat inzwischen ein neueres Ergebnis geliefert: das neuere nehmen (Modulspeicher), nie das ältere
        // darüberschreiben; ist es nicht (mehr) im Modulspeicher, steht es schon in der Ansicht – dann nichts tun, nicht neu prüfen
        if (c && scanSuperseded(c)) {
          c = memScanNow(e.envId);
          if (!c || scanSuperseded(c)) {
            return;
          }
        }
        const f = fresh ? undefined : connScanFailure(e.envId);
        if (c && !scanOutdated(c)) {
          hit[e.envId] = c;
          if (!scanIsFresh(c)) {
            old[e.envId] = true;
          }
        } else if (f) {
          failed[e.envId] = f;
        } else {
          need.push(e);
        }
      });
      if (Object.keys(hit).length) {
        setScans(prev => ({ ...prev, ...hit }));
        setFromCache(prev => {
          const n = { ...prev };
          Object.keys(hit).forEach(id => { if (old[id]) { n[id] = true; } else { delete n[id]; } });
          return n;
        });
      }
      if (Object.keys(failed).length) {
        setEnvErrors(prev => ({ ...prev, ...failed }));
      }
      // abgebrochener Umfang: nur anzeigen, nicht von selbst weiterprüfen
      if (!props.roleActive || connJobRunning(s) || connScopePaused(s)) {
        syncBusy();
        return;
      }
      startConnJob(props.factory, props.service, s, need, months);
      syncBusy();
    }, () => undefined);
  };

  // Umfang, Rolle oder Neuladen: anzeigen bzw. prüfen (Zwischenspeicher zuerst). Eine geänderte Frist „Monate ohne Nutzung“ stuft
  // nur lokal neu ein (reclassify) – keine neue Prüfung aller Environments.
  React.useEffect(() => {
    start(scope, envs, false);
  }, [scope, envs, props.roleActive, props.reloadKey]);
  React.useEffect(() => { setLimit(PAGE); }, [filter, search, scope]);

  const cancel = (): void => {
    pauseConnScope(scope, true);
    stopConnJob();
    setBusy(undefined);
  };

  /** Nur noch nicht bzw. fehlerhaft geprüfte Environments prüfen (fertige bleiben aus dem Zwischenspeicher) */
  const resume = (): void => {
    clearConnFailures(targetsOf(scope, envs).map(e => e.envId));
    pauseConnScope(scope, false);
    start(scope, envs, false);
  };

  const changeScope = (v: string): void => {
    writeScope(v);
    setSelected({});
    setScope(v);
  };

  // Zeilen des gewählten Umfangs
  const targets = targetsOf(scope, envs);
  const shownScans = targets.map(e => scans[e.envId]).filter((x): x is IConnScan => !!x);
  // Einstufung mit der aktuellen Frist (Ergebnisse können mit einer anderen Frist geprüft worden sein)
  const rows = React.useMemo(() => {
    const out: IConnRow[] = [];
    // jede Verbindung nur einmal (auch ältere, zwischengespeicherte Ergebnisse können Doppelte enthalten)
    const seen: { [key: string]: true } = {};
    shownScans.forEach(s => s.rows.forEach(r => {
      if (!seen[r.key]) {
        seen[r.key] = true;
        out.push(reclassify(r, months));
      }
    }));
    return out;
  }, [scans, scope, envs, months]);
  const labelOf = (c: string): string => labels[c] || c;
  const q = search.trim().toLowerCase();
  const haystack = React.useMemo(() => rows.map(r => `${r.displayName} ${r.name} ${r.connector} ${labels[r.connector] || ''} ${r.createdBy} ${r.createdByUpn} ${r.envName}`.toLowerCase()),
    [rows, labels]);
  const visible = React.useMemo(() => rows.filter((r, n) => (filter === 'all' || (filter === 'error' ? isError(r) : r.status === filter))
    && (!q || haystack[n].indexOf(q) >= 0)), [rows, haystack, filter, q]);

  const gone = (r: IConnRow): boolean => !!done[r.key] && (done[r.key].ok || done[r.key].gone);
  const openRequest = (r: IConnRow): boolean => hasOpenRequest(props.openActions, logResourceId(r.name));
  const selectable = (r: IConnRow): boolean => props.canAct && r.status === 'unused' && !gone(r) && !openRequest(r);
  const selectedRows = visible.filter(r => selected[r.key] && selectable(r));
  const pickable = visible.filter(selectable);
  const allPicked = pickable.length > 0 && pickable.slice(0, MAX_RUN).every(r => selected[r.key]);

  const count = (s: ConnUsage): number => rows.filter(r => r.status === s).length;
  const errors = rows.filter(isError).length;
  const visibleErrors = visible.filter(isError);
  // Abgeschlossener Prüflauf über alle Environments in dieser Sitzung: jedes frisch geprüft (kein älteres Ergebnis aus dem
  // Zwischenspeicher, kein abgebrochener Lauf); höchstens wenige (2 %, mind. 1) „nicht prüfbar“ – sonst wäre die Zahl nur eine
  // Untergrenze. Dann die Anzahl fehlerhafter Verbindungen für den Verlauf melden.
  const unscannable = targets.filter(e => !scans[e.envId] && !!envErrors[e.envId]).length;
  const fullScan = scope === ALL && targets.length > 0 && shownScans.length > 0 && !busy && !connScopePaused(scope)
    && targets.every(e => (!!scans[e.envId] && scanIsFresh(scans[e.envId])) || (!scans[e.envId] && !!envErrors[e.envId]))
    && unscannable <= Math.max(1, Math.floor(targets.length * 0.02))
    // nur Ergebnisse von heute und höchstens 2 Stunden alt (offen gebliebener Tab vom Vortag zählt nicht)
    && shownScans.every(x => dayKey(new Date(x.at)) === dayKey() && Date.now() - x.at < 2 * 3600000);
  React.useEffect(() => {
    if (fullScan && props.onFullScan) {
      props.onFullScan(errors);
    }
  }, [fullScan, errors]);
  /** Schon ein Ergebnis im gewählten Umfang? Vorher zeigen die Kacheln „–“ statt „0“ (0 hieße: geprüft, keine gefunden). */
  const scanned = shownScans.length > 0;
  const tileValue = (n: number): string => (scanned ? formatNumber(n) : '–');
  const notes: string[] = [];
  shownScans.forEach(s => s.notes.forEach(n => notes.push(targets.length > 1 ? `${s.env.displayName}: ${n}` : n)));
  const failures = targets.filter(e => !!envErrors[e.envId]).map(e => `${e.displayName}: ${envErrors[e.envId]}`);
  const stamp = shownScans.length ? shownScans.reduce((m, s) => Math.min(m, s.at), Number.MAX_VALUE) : 0;
  const cachedShown = shownScans.some(s => !!fromCache[s.env.envId]);
  const missingEnvs = targets.filter(e => !scans[e.envId]).length;
  const pausedScope = !!scope && connScopePaused(scope);
  /** Hinweis mit „Offene prüfen“: noch nicht bzw. fehlerhaft geprüfte Environments (z. B. nach „Abbrechen“ oder Fehlern) */
  const showResume = !!envs && !busy && missingEnvs > 0 && props.roleActive && (shownScans.length > 0 || failures.length > 0 || pausedScope);
  // Anzahl gelesener Flows (Hinweis: zeigt, dass auch große Environments vollständig gelesen wurden)
  const flowScans = shownScans.filter(s => typeof s.flowsRead === 'number');
  const flowsRead = flowScans.reduce((n, s) => n + (s.flowsRead || 0), 0);
  const flowsFetched = flowScans.reduce((n, s) => n + (s.flowsFetched || 0), 0);
  const flowInfo = flowScans.length
    ? `Flows gelesen: ${formatNumber(flowsRead)}${targets.length > 1 ? ` in ${formatNumber(flowScans.length)} Environments` : ''}`
      + (flowsFetched ? ` (davon ${formatNumber(flowsFetched)} einzeln auf ihre Verbindungen geprüft)` : '')
    : '';

  const toggleAll = (): void => {
    setSelected(prev => {
      const next = { ...prev };
      if (allPicked) {
        visible.forEach(r => { delete next[r.key]; });
      } else {
        pickable.slice(0, MAX_RUN).forEach(r => { next[r.key] = true; });
      }
      return next;
    });
  };

  const openDelete = (items: IConnRow[]): void => {
    const doable = items.filter(selectable);
    if (doable.length) {
      setBatch({ items: doable.slice(0, MAX_RUN), total: doable.length });
    }
  };

  const exportCsv = (): void => {
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = ['Verbindung;Name (technisch);Connector;Environment;Erstellt von;UPN;Erstellt;Geändert;Zustand;Nutzung;Gründe;Ergebnis'].concat(visible.map(r => [
      r.displayName, r.name, labelOf(r.connector), r.envName, r.createdBy, r.createdByUpn,
      dateOf(r.created) ? formatDate(new Date(dateOf(r.created))) : '', dateOf(r.modified) ? formatDate(new Date(dateOf(r.modified))) : '',
      isError(r) ? 'Fehler' : r.state, STATUS_LABEL[r.status], r.reasons.join(' | '), done[r.key] ? done[r.key].text : ''
    ].map(esc).join(';')));
    downloadText(`Verbindungen_${new Date().toISOString().slice(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const small = { fontSize: 12 };
  const cols: IColumn<IConnRow>[] = ([] as IColumn<IConnRow>[]).concat(props.canAct ? [{
    key: 'sel', label: '', sort: (r: IConnRow) => (selected[r.key] ? 0 : 1),
    render: (r: IConnRow) => (
      <input type="checkbox" aria-label={`${r.displayName} auswählen`} disabled={!selectable(r)} checked={!!selected[r.key] && selectable(r)}
        title={r.status !== 'unused' ? 'Nur nicht mehr genutzte Verbindungen lassen sich löschen.' : openRequest(r) ? 'Für diese Verbindung läuft bereits ein Auftrag.' : undefined}
        onClick={e => e.stopPropagation()}
        onChange={() => setSelected(prev => { const n = { ...prev }; if (n[r.key]) { delete n[r.key]; } else { n[r.key] = true; } return n; })} />
    )
  }] : []).concat([
    {
      key: 'name', label: 'Verbindung', sort: r => r.displayName.toLowerCase(),
      render: r => <span><b>{r.displayName}</b><div className={styles.muted} style={small}>{r.name}</div></span>
    },
    {
      key: 'connector', label: 'Connector', sort: r => labelOf(r.connector).toLowerCase(),
      render: r => <span>{labelOf(r.connector) || <span className={styles.muted}>–</span>}{labels[r.connector] && <div className={styles.muted} style={small}>{r.connector}</div>}</span>
    },
    {
      key: 'env', label: 'Environment', sort: r => r.envName.toLowerCase(),
      render: r => (r.coeEnvId && props.onOpenEnvironment
        ? <button type="button" className={styles.linkButton} onClick={e => { e.stopPropagation(); props.onOpenEnvironment!(r.coeEnvId!); }}>{r.envName}</button>
        : r.envName)
    },
    {
      key: 'by', label: 'Erstellt von', sort: r => r.createdBy.toLowerCase(),
      render: r => (r.createdBy
        ? <span>{r.createdBy}{r.createdByUpn && r.createdByUpn !== r.createdBy && <div className={styles.muted} style={small}>{r.createdByUpn}</div>}</span>
        : <span className={styles.muted}>–</span>)
    },
    { key: 'created', label: 'Erstellt', sort: r => dateOf(r.created), render: r => (dateOf(r.created) ? formatDate(new Date(dateOf(r.created))) : <span className={styles.muted}>–</span>) },
    { key: 'modified', label: 'Geändert', sort: r => dateOf(r.modified), render: r => (dateOf(r.modified) ? formatDate(new Date(dateOf(r.modified))) : <span className={styles.muted}>–</span>) },
    {
      key: 'state', label: 'Zustand', sort: r => (isError(r) ? 0 : 1),
      render: r => (isError(r)
        ? <Pill tone="danger" title={r.stateText || 'Die Verbindung meldet einen Fehler (z. B. abgelaufene Anmeldung).'}>Fehler</Pill>
        : r.state.toLowerCase() === 'connected' ? <Pill tone="success">Verbunden</Pill>
          : r.state ? <Pill tone="neutral">{r.state}</Pill> : <span className={styles.muted}>–</span>)
    },
    {
      key: 'usage', label: 'Nutzung', sort: r => STATUS_ORDER[r.status],
      render: r => (
        <span data-conn-status={r.status}>
          <Pill tone={STATUS_TONE[r.status]} title={r.reasons.join('\n')}>{STATUS_LABEL[r.status]}</Pill>
          {r.reasons.slice(0, 2).map((t, i) => <div key={i} className={styles.muted} style={small}>{t}</div>)}
          {r.reasons.length > 2 && <div className={styles.muted} style={small} title={r.reasons.slice(2).join('\n')}>+{r.reasons.length - 2} weitere</div>}
        </span>
      )
    },
    {
      key: 'result', label: 'Ergebnis', sort: r => (done[r.key] ? (done[r.key].ok ? 0 : done[r.key].skipped ? 1 : 2) : 3),
      render: r => {
        const d = done[r.key];
        if (!d) {
          return <span className={styles.muted}>–</span>;
        }
        return <Pill tone={d.ok ? 'success' : d.skipped ? 'warning' : 'danger'} title={d.text}>{d.ok ? 'Gelöscht' : d.skipped ? 'Übersprungen' : 'Fehler'}</Pill>;
      }
    }
  ]).concat(props.canAct ? [{
    key: 'act', label: '', sort: (r: IConnRow) => (selectable(r) ? 0 : 1),
    render: (r: IConnRow) => (selectable(r)
      ? <button type="button" className={styles.textButton} data-conn-delete-row="1" aria-label={`${r.displayName} löschen`}
        onClick={e => { e.stopPropagation(); openDelete([r]); }} disabled={!props.actions || !!busy}
        title={busy ? 'Während einer Prüfung nicht möglich – bitte das Ende abwarten.' : undefined}>Löschen</button>
      : <span />)
  }] : []);

  const narrowed = visible.length !== rows.length;
  const scopeOptions: IDropdownOption[] = [{ key: ALL, text: 'Alle Environments (dauert länger)' }].concat((envs || []).map(e => ({ key: e.envId, text: e.displayName })));
  const filterTile = (f: Filter): (() => void) => () => setFilter(filter === f ? 'all' : f);

  return (
    <div className={styles.ov} data-connections-view="1">
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="PlugConnected" /> Inventar · live</div>
          <div className={styles.secHeroTitle}>Verbindungen</div>
          <div className={styles.ovHeroLabel}>
            Verbindungen (Connections) je Environment – live bei Microsoft geprüft, ob sie noch in Flows, Apps oder Verbindungsreferenzen
            (Solutions, Copilot Studio) verwendet werden. Löschen lassen sich nur Verbindungen, die nachweislich nirgends verwendet werden;
            unmittelbar vorher prüft das Cockpit jede Verbindung erneut.
          </div>
          <div className={styles.ovHeroChips}>
            {props.onBack && (
              <button type="button" className={styles.ovHeroChip} onClick={props.onBack} data-conn-back="1" title={`Zurück zur Tabelle „${props.backLabel || 'Connectors'}“`}>
                <Icon iconName="Back" /> Zurück zu {props.backLabel || 'Connectors'}
              </button>
            )}
            <button type="button" className={styles.ovHeroChip} onClick={() => start(scope, envs, true)} disabled={!scope || !envs || !!busy || !props.roleActive}
              title={!props.roleActive ? 'Die Admin-Schnittstellen verlangen die aktive Rolle „Power Platform Administrator“.' : undefined}>
              <Icon iconName="Refresh" /> {busy ? 'Prüft …' : 'Aktualisieren'}
            </button>
            {stamp > 0 && <span className={styles.ccStamp}>Stand: {formatDate(new Date(stamp), true)}{cachedShown ? ' (zwischengespeichert)' : ''}</span>}
          </div>
        </div>
      </section>
      {envError && <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>Die Environments konnten nicht aus dem CoE geladen werden: {envError}</MessageBar>}
      {!props.roleActive && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
          Die Admin-Schnittstellen von Power Apps und Power Automate verlangen die aktive Rolle „Power Platform Administrator“ (PIM) – ohne sie
          wird nicht geprüft. {shownScans.length ? 'Angezeigt wird das zuletzt zwischengespeicherte Ergebnis.' : 'Bitte die Rolle aktivieren.'}
        </MessageBar>
      )}
      {!envs && !envError && <div className={styles.ovCard}><div className={styles.ccLoading}><span className={styles.skeleton} style={{ width: '40%', height: 14 }} /><span className={styles.muted}>Environments werden aus dem CoE geladen …</span></div></div>}
      {envs && (
        <>
          <div className={styles.ccGrid}>
            <Tile label="Alle" hint="Verbindungen im gewählten Umfang" icon="PlugConnected" tone={styles.ovToneInfo} value={tileValue(rows.length)}
              active={filter === 'all'} onClick={() => setFilter('all')} />
            <Tile label="Nicht mehr genutzt" hint={`nirgends verwendet, älter als ${months} Monate – löschbar`} icon="PlugDisconnected"
              tone={count('unused') ? styles.ovToneWarning : styles.ovToneInfo} value={tileValue(count('unused'))} active={filter === 'unused'} onClick={filterTile('unused')} />
            <Tile label="In Verwendung" hint="in Flows, Apps oder Verbindungsreferenzen" icon="PlugConnected" tone={styles.ovToneGood} value={tileValue(count('used'))}
              active={filter === 'used'} onClick={filterTile('used')} />
            <Tile label={`Ungenutzt, jünger als ${months} Monate`} hint="bleiben vorerst stehen" icon="Clock" tone={styles.ovToneInfo} value={tileValue(count('recent'))}
              active={filter === 'recent'} onClick={filterTile('recent')} />
            <Tile label="Nicht prüfbar" hint="nie löschbar – Grund steht in der Zeile" icon="Unknown" tone={count('unknown') ? styles.ovToneSerious : styles.ovToneInfo}
              value={tileValue(count('unknown'))} active={filter === 'unknown'} onClick={filterTile('unknown')} />
            <Tile label="Fehlerhaft" hint="Zustand „Fehler“ laut Microsoft (z. B. Anmeldung abgelaufen)" icon="PlugDisconnected" tone={errors ? styles.ovToneCritical : styles.ovToneInfo}
              value={tileValue(errors)} active={filter === 'error'} onClick={filterTile('error')} />
          </div>
          {busy && (
            <div className={styles.ovCard} data-conn-progress="1">
              <ProgressIndicator
                label={busy.total > 1 ? `${formatNumber(busy.done)} von ${formatNumber(busy.total)} Environments geprüft` : `Prüft ${targets.length === 1 ? targets[0].displayName : ''} …`}
                description={busy.text || (busy.total > 1 ? 'Teilergebnisse erscheinen sofort in der Tabelle.' : undefined)}
                percentComplete={busy.total > 1 ? busy.done / busy.total : undefined}
              />
              <DefaultButton text="Abbrechen" iconProps={{ iconName: 'Cancel' }} onClick={cancel} />
            </div>
          )}
          {(notes.length > 0 || failures.length > 0 || !!flowInfo || showResume) && (
            <div className={styles.ccWarnings} data-conn-notes="1">
              {failures.slice(0, 10).map((f, i) => <div key={`f${i}`} className={styles.muted}><Icon iconName="Warning" /> Nicht geprüft – {f}</div>)}
              {failures.length > 10 && <div className={styles.muted}>… und {formatNumber(failures.length - 10)} weitere Environments nicht geprüft</div>}
              {notes.slice(0, 10).map((n, i) => <div key={`n${i}`} className={styles.muted}><Icon iconName="Info" /> {n}</div>)}
              {notes.length > 10 && <div className={styles.muted}>… und {formatNumber(notes.length - 10)} weitere Hinweise</div>}
              {flowInfo && <div className={styles.muted} data-conn-flows="1"><Icon iconName="Flow" /> {flowInfo}</div>}
              {showResume && (
                <div className={styles.muted} data-conn-resume="1">
                  <Icon iconName="Info" /> {missingEnvs === 1 ? '1 Environment' : `${formatNumber(missingEnvs)} Environments`} noch nicht geprüft
                  {pausedScope ? ' (Prüfung abgebrochen)' : ''} –{' '}
                  <button type="button" className={styles.linkButton} onClick={resume} data-conn-resume-btn="1">Offene prüfen</button>
                  {' '}(fertige Environments werden nicht erneut abgefragt); „Aktualisieren“ prüft alle neu.
                </div>
              )}
            </div>
          )}

          <section className={styles.ovCard}>
            <div className={styles.toolbar}>
              <SearchBox placeholder="Verbindung, Connector, Ersteller oder Environment" value={search} onChange={(_e, v) => setSearch(v || '')} styles={{ root: { width: 260, borderRadius: 6 } }} />
              <Dropdown
                ariaLabel="Environment"
                placeholder="Environment wählen …"
                options={scopeOptions}
                selectedKey={scope || null}
                onChange={(_e, o) => changeScope(o ? String(o.key) : '')}
                styles={{ root: { width: 280 }, dropdown: { borderRadius: 6 } }}
                data-conn-scope="1"
              />
              <span className={`${styles.resultBadge} ${narrowed ? styles.resultBadgeActive : ''}`} role="status" aria-live="polite">
                {narrowed && <Icon iconName="Filter" />}
                {scanned
                  ? <><strong>{formatNumber(visible.length)}</strong> von {formatNumber(rows.length)} Verbindungen</>
                  : busy ? 'Wird geprüft …' : 'Noch nicht geprüft'}
              </span>
              {(narrowed || filter !== 'all') && (
                <button type="button" className={styles.textButton} onClick={() => { setSearch(''); setFilter('all'); }}>Filter zurücksetzen</button>
              )}
              <span className={styles.grow} />
              {props.onNotifyOwners && filter === 'error' && (
                <DefaultButton
                  text={`Besitzer benachrichtigen (${formatNumber(visibleErrors.length)})`}
                  iconProps={{ iconName: 'Mail' }}
                  title="Eine Sammel-Mail je Person mit allen ihren fehlerhaften Verbindungen (Liste wie gefiltert) und Link zum Neu-Anmelden"
                  disabled={!visibleErrors.length}
                  onClick={() => props.onNotifyOwners && props.onNotifyOwners(visibleErrors, labelOf)}
                  data-conn-notify="1"
                />
              )}
              {props.canAct && (
                <>
                  <button type="button" className={styles.textButton} onClick={toggleAll} disabled={!pickable.length}>
                    {allPicked ? 'Auswahl aufheben' : `Alle gefilterten auswählen (max. ${MAX_RUN})`}
                  </button>
                  <DefaultButton
                    text={`Löschen (${formatNumber(selectedRows.length)})`}
                    iconProps={{ iconName: 'Delete' }}
                    title="Ausgewählte, nicht mehr genutzte Verbindungen löschen (vorher erneute Live-Prüfung)"
                    disabled={!selectedRows.length || !props.actions || !!busy}
                    onClick={() => openDelete(selectedRows)}
                    data-conn-delete="1"
                  />
                </>
              )}
              <DefaultButton text="CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!visible.length} />
            </div>
            {!props.canAct && props.actHint && <div className={styles.ccWarnings}><div className={styles.muted}><Icon iconName="Info" /> {props.actHint}</div></div>}
            {!scope ? (
              <div className={styles.ccLoading} data-conn-hint="1">
                <span className={styles.muted}>
                  <Icon iconName="PlugConnected" /> {filter === 'unused' ? 'Welche Verbindungen nicht mehr genutzt werden, zeigt erst eine Live-Prüfung – bisher ist nichts geprüft. ' : 'Noch nichts geprüft. '}
                  Die Verbindungen werden live bei Microsoft geprüft (Flows, Apps, Verbindungsreferenzen). „Alle Environments prüfen“ prüft alle nacheinander
                  und dauert bei vielen Environments entsprechend länger – Teilergebnisse erscheinen sofort. Alternativ oben ein einzelnes Environment wählen.
                </span>
                <PrimaryButton text="Alle Environments prüfen" iconProps={{ iconName: 'Play' }} onClick={() => changeScope(ALL)} disabled={!envs.length || !props.roleActive}
                  title={!props.roleActive ? 'Die Admin-Schnittstellen verlangen die aktive Rolle „Power Platform Administrator“.' : undefined} data-conn-scan-all="1"
                  styles={{ root: { alignSelf: 'flex-start' } }} />
              </div>
            ) : (
              <>
                <SortTable<IConnRow>
                  columns={cols}
                  rows={visible}
                  rowKey={r => r.key}
                  initial={{ key: 'usage', desc: false }}
                  empty={busy && !rows.length ? 'Wird geprüft …' : rows.length ? 'Keine Verbindungen für diesen Filter.' : shownScans.length ? 'Keine Verbindungen in diesem Umfang.'
                    : props.roleActive ? 'Noch nicht geprüft.' : 'Noch nicht geprüft – dafür wird die aktive Admin-Rolle gebraucht.'}
                  limit={limit}
                />
                {visible.length > limit && (
                  <div className={styles.ccFoot}>
                    <span>{formatNumber(limit)} von {formatNumber(visible.length)} angezeigt.</span>
                    <button type="button" className={styles.textButton} onClick={() => setLimit(limit + PAGE)}>Weitere anzeigen</button>
                  </div>
                )}
              </>
            )}
            <div className={styles.ccFoot}>
              „Nicht mehr genutzt“ = in keinem Flow, keiner Canvas-App (Apps nutzen je Connector die Verbindung der jeweiligen Person – jede Verbindung
              eines verwendeten Connectors gilt deshalb als verwendet) und keiner Verbindungsreferenz verwendet und seit mehr als {months} Monaten
              nicht geändert. Unvollständige Listen, fehlende organisationsweite Leserechte im Dataverse des Environments (Verbindungsreferenzen,
              Copilot-Agenten) oder nicht lesbare Flows und Apps (auch „nicht gefunden“ direkt nach dem Auflisten) machen die betroffenen
              Verbindungen „nicht prüfbar“ – die lassen sich nie löschen. Ergebnisse bleiben 15 Minuten (im Browser bis 6 Stunden) zwischengespeichert
              und werden beim erneuten Öffnen nicht noch einmal abgefragt; eine laufende Prüfung geht weiter, wenn du die Ansicht verlässt
              (anhalten mit „Abbrechen“). Fehlgeschlagene Environments wiederholt das Cockpit erst nach 15 Minuten oder über „Offene prüfen“.
              Löschen prüft immer frisch.
            </div>
          </section>
        </>
      )}
      {batch && props.actions && (
        <ConnDeleteDialog
          items={batch.items}
          total={batch.total}
          envs={envs || []}
          service={props.service}
          factory={props.factory}
          tokenFactory={props.tokenFactory}
          months={months}
          actions={props.actions}
          direct={props.direct}
          requestedBy={props.requestedBy}
          openActions={props.openActions}
          onResult={r => setDone(prev => ({ ...prev, [r.key]: r }))}
          onClose={results => {
            setBatch(undefined);
            if (!results.length) {
              return;
            }
            const removed: { [key: string]: true } = {};
            const changed: { [key: string]: { status: ConnUsage; reasons: string[] } } = {};
            const touched: { [envId: string]: true } = {};
            results.forEach(r => {
              if (r.ok || r.gone) {
                removed[r.key] = true;
                touched[r.envId] = true;
              } else if (r.verdict) {
                changed[r.key] = r.verdict;
                touched[r.envId] = true;
              }
            });
            // gelöschte Zeilen lokal entfernen, frische Prüfergebnisse übernehmen, Zwischenspeicher der Environments verwerfen;
            // noch laufende, vorher begonnene Prüfungen dieser Environments dürfen die Anzeige danach nicht überschreiben
            Object.keys(touched).forEach(id => { dropConnectionCache(id); });
            setScans(prev => {
              const n = { ...prev };
              Object.keys(touched).forEach(id => {
                if (n[id]) {
                  n[id] = { ...n[id], rows: n[id].rows.filter(r => !removed[r.key]).map(r => (changed[r.key] ? { ...r, ...changed[r.key] } : r)) };
                }
              });
              return n;
            });
            setSelected(prev => { const n = { ...prev }; Object.keys(removed).concat(Object.keys(changed)).forEach(k => { delete n[k]; }); return n; });
            props.onActionsChanged();
          }}
        />
      )}
    </div>
  );
};

/** Löschen ausgewählter Verbindungen: Rollenprüfung, frische Live-Prüfung je Environment, dann nur „nicht mehr genutzte“ löschen. */
const ConnDeleteDialog: React.FC<{
  items: IConnRow[]; total: number; envs: IConnEnvRef[]; service: DataverseService; factory: AadHttpClientFactory; tokenFactory?: AadTokenProviderFactory;
  months: number; actions: ActionService; direct: DirectActionService; requestedBy: string; openActions?: IActionItem[];
  onResult: (r: IRunResult) => void; onClose: (results: IRunResult[]) => void;
}> = props => {
  const [reason, setReason] = React.useState<string>(`Verbindung wird seit mehr als ${props.months} Monaten nirgends verwendet – wird aufgeräumt.`);
  const [confirm, setConfirm] = React.useState<string>('');
  const [phase, setPhase] = React.useState<'edit' | 'running' | 'done'>('edit');
  const [stage, setStage] = React.useState<string>('');
  const [results, setResults] = React.useState<IRunResult[]>([]);
  const stopRef = React.useRef<boolean>(false);
  /** Stopp auch während der Live-Prüfung eines Environments (verifyConnections) */
  const ctlRef = React.useRef<IScanControl>({ stop: false });
  const outRef = React.useRef<IRunResult[]>([]);
  const n = props.items.length;

  const run = async (): Promise<void> => {
    setPhase('running');
    stopRef.current = false;
    ctlRef.current = { stop: false };
    const out = outRef.current;
    const names: { [key: string]: string } = {};
    props.items.forEach(r => { names[r.key] = r.displayName; });
    const push = (r: IConnRow, ok: boolean, text: string, extra: { skipped?: boolean; gone?: boolean; verdict?: IConnVerdict } = {}): void => {
      const res: IRunResult = {
        key: r.key, ok, skipped: !!extra.skipped, gone: !!extra.gone, text, envId: r.envId,
        verdict: extra.verdict ? { status: extra.verdict.status, reasons: extra.verdict.reasons } : undefined
      };
      out.push(res);
      props.onResult(res);
      setResults(out.slice());
    };
    const skipAll = (list: IConnRow[], text: string): void => list.forEach(r => push(r, false, text, { skipped: true }));

    // 1. frische Tokens und Rolle (wie die Einzel-Aktion)
    setStage('Admin-Rolle wird geprüft …');
    await refreshActionTokens(props.tokenFactory);
    if (props.tokenFactory) {
      const role = await checkAdminRole(props.tokenFactory, ['https://graph.microsoft.com', PPAPI_RESOURCE], false).then(st => st.state, () => 'unknown');
      if (role === 'inactive') {
        skipAll(props.items, 'Die Rolle „Power Platform Administrator“ ist nicht aktiv (PIM) – nichts gelöscht.');
        setPhase('done');
        return;
      }
    }

    // 2. je Environment frisch prüfen, dann nur „nicht mehr genutzte“ löschen
    const groups: { env: IConnEnvRef; rows: IConnRow[] }[] = [];
    props.items.forEach(r => {
      let g = groups.filter(x => x.env.envId === r.envId)[0];
      if (!g) {
        const env = props.envs.filter(e => e.envId === r.envId)[0] || { envId: r.envId, url: '', displayName: r.envName, coeId: r.coeEnvId };
        g = { env, rows: [] };
        groups.push(g);
      }
      g.rows.push(r);
    });
    for (let gi = 0; gi < groups.length && !stopRef.current; gi++) {
      const g = groups[gi];
      if (!props.envs.some(e => e.envId === g.env.envId)) {
        skipAll(g.rows, 'Das Environment ist nicht mehr im CoE-Inventar – nicht gelöscht.');
        continue;
      }
      setStage(`Live-Prüfung in „${g.env.displayName}“ (Flows, Apps, Verbindungsreferenzen) …`);
      let verdicts: IConnVerdict[];
      try {
        // „Anhalten“ wirkt sofort: auf laufende Abrufe wird nicht gewartet (ihr Ergebnis wird verworfen, gelöscht wird nichts)
        const check = verifyConnections(props.factory, props.service, g.env, g.rows.map(r => r.name), props.months, ctlRef.current);
        verdicts = await stoppable(check, ctlRef.current);
      } catch (e) {
        if (e instanceof ConnScanStopped || stopRef.current) {
          break; // angehalten – unten als „übersprungen“ gemeldet
        }
        // ohne frische Prüfung wird nichts gelöscht (zählt als Fehler, im Protokoll steht nichts – es wurde nichts versucht)
        g.rows.forEach(r => push(r, false, `Live-Prüfung nicht möglich (${errText(e)}) – nicht gelöscht.`));
        continue;
      }
      const byName: { [name: string]: IConnVerdict } = {};
      verdicts.forEach(v => { byName[v.name.toLowerCase()] = v; });
      setStage(`Löschen in „${g.env.displayName}“ …`);
      for (let i = 0; i < g.rows.length; i++) {
        const r = g.rows[i];
        if (stopRef.current) {
          break;
        }
        const v = byName[r.name.toLowerCase()];
        if (hasOpenRequest(props.openActions, logResourceId(r.name))) {
          push(r, false, 'Für diese Verbindung läuft bereits ein Auftrag (Aktionsprotokoll) – nicht gelöscht.', { skipped: true });
          continue;
        }
        if (!v) {
          push(r, false, 'Kein Prüfergebnis – nicht gelöscht.', { skipped: true });
          continue;
        }
        if (v.missing) {
          push(r, false, 'Die Verbindung gibt es nicht mehr – nichts zu tun.', { skipped: true, gone: true });
          continue;
        }
        if (v.status !== 'unused') {
          const why = v.reasons.join('; ');
          push(r, false, v.status === 'used' ? `Inzwischen verwendet: ${why} – nicht gelöscht.`
            : v.status === 'recent' ? `Inzwischen geändert: ${why} – nicht gelöscht.`
              : `Nicht sicher prüfbar: ${why} – nicht gelöscht.`, { skipped: true, verdict: v });
          continue;
        }
        const req = connectionDeleteRequest({ name: r.name, connector: v.connector || r.connector, displayName: r.displayName, envId: r.envId }, reason.trim());
        try {
          const o = await runLoggedAction(req, { actions: props.actions, direct: props.direct, requestedBy: props.requestedBy, tokenFactory: props.tokenFactory },
            { skipTokenRefresh: true });
          const logNote = o.logProblem ? ` (Aktionsprotokoll nicht abgeschlossen: ${o.logProblem})` : '';
          push(r, o.status === 'Erledigt', `${o.status === 'Erledigt' ? '' : `${o.status}: `}${o.result}${logNote}`);
        } catch (e) {
          push(r, false, `Protokolleintrag nicht möglich – nicht gelöscht: ${errText(e)}`);
        }
      }
    }
    if (stopRef.current) {
      const handled: { [key: string]: true } = {};
      out.forEach(x => { handled[x.key] = true; });
      skipAll(props.items.filter(r => !handled[r.key]), 'Angehalten – nicht gelöscht.');
    }
    setStage('');
    setPhase('done');
  };

  const okCount = results.filter(r => r.ok).length;
  const failed = results.filter(r => !r.ok && !r.skipped);
  const skipped = results.filter(r => r.skipped);
  const issues = failed.concat(skipped);
  const nameOf: { [key: string]: string } = {};
  props.items.forEach(r => { nameOf[r.key] = `${r.displayName} (${r.envName})`; });
  const canRun = n > 0 && reason.trim().length >= 5 && confirm.trim().toUpperCase() === 'LÖSCHEN';

  return (
    <Dialog
      hidden={false}
      onDismiss={() => phase !== 'running' && props.onClose(outRef.current.slice())}
      minWidth={560}
      maxWidth={680}
      dialogContentProps={{ type: DialogType.normal, title: 'Verbindungen löschen', subText: `${formatNumber(n)} Verbindung${n === 1 ? '' : 'en'} ausgewählt` }}
      modalProps={{ isBlocking: phase === 'running' }}
    >
      <div className={styles.notify} data-conn-dialog="1">
        {props.total > n && (
          <MessageBar messageBarType={MessageBarType.info}>Pro Durchlauf höchstens {MAX_RUN} – die übrigen {formatNumber(props.total - n)} bleiben ausgewählt.</MessageBar>
        )}
        {phase === 'edit' && (
          <>
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline={true}>
              Die Verbindungen werden im jeweiligen Environment endgültig gelöscht – das lässt sich nicht rückgängig machen. Unmittelbar vorher
              prüft das Cockpit jede Verbindung erneut live (Flows, Apps, Verbindungsreferenzen): Was inzwischen verwendet wird oder nicht sicher
              prüfbar ist, wird übersprungen. Jede Löschung steht im Aktionsprotokoll.
            </MessageBar>
            <div className={styles.bulkList}>
              {props.items.slice(0, 8).map(r => <div key={r.key} className={styles.muted}><b>{r.displayName}</b> – {r.connector} – {r.envName}</div>)}
              {n > 8 && <div className={styles.muted}>… und {formatNumber(n - 8)} weitere</div>}
            </div>
            <TextField label="Begründung" required={true} multiline={true} rows={2} value={reason} onChange={(_e, v) => setReason(v || '')}
              errorMessage={reason.trim().length > 0 && reason.trim().length < 5 ? 'Bitte mindestens 5 Zeichen.' : undefined} />
            <TextField label="Zur Bestätigung LÖSCHEN eintippen" required={true} value={confirm} onChange={(_e, v) => setConfirm(v || '')} data-bulk-confirm="1" />
          </>
        )}
        {phase !== 'edit' && (
          <ProgressIndicator
            label={phase === 'running' ? `Löschen … ${formatNumber(results.length)} von ${formatNumber(n)}`
              : `Fertig: ${formatNumber(okCount)} gelöscht, ${formatNumber(failed.length)} Fehler, ${formatNumber(skipped.length)} übersprungen`}
            description={phase === 'running' ? stage : undefined}
            percentComplete={phase === 'running' ? (n ? results.length / n : 1) : 1}
          />
        )}
        {phase === 'done' && issues.length > 0 && (
          <div className={styles.bulkList} data-conn-issues="1">
            {issues.slice(0, 20).map(f => <div key={f.key} className={styles.muted}><b>{nameOf[f.key]}:</b> {f.text}</div>)}
            {issues.length > 20 && <div className={styles.muted}>… und {formatNumber(issues.length - 20)} weitere</div>}
          </div>
        )}
        {phase === 'done' && okCount > 0 && (
          <div className={styles.bulkList}>
            {results.filter(r => r.ok).slice(0, 5).map(r => <div key={r.key} className={styles.muted}><b>{nameOf[r.key]}:</b> {r.text}</div>)}
          </div>
        )}
      </div>
      <DialogFooter>
        {phase === 'edit' && (
          <PrimaryButton text="Löschen" iconProps={{ iconName: 'Delete' }} disabled={!canRun} onClick={() => { run().catch(() => setPhase('done')); }}
            title={confirm.trim().toUpperCase() !== 'LÖSCHEN' ? 'Bitte zur Bestätigung LÖSCHEN eintippen.' : undefined} />
        )}
        {phase === 'running' && (
          <DefaultButton text="Anhalten" iconProps={{ iconName: 'Stop' }} data-conn-stop="1"
            onClick={() => { stopRef.current = true; ctlRef.current.stop = true; setStage('Wird angehalten …'); }} />
        )}
        {phase !== 'running' && <DefaultButton text={phase === 'edit' ? 'Abbrechen' : 'Schließen'} onClick={() => props.onClose(outRef.current.slice())} />}
      </DialogFooter>
    </Dialog>
  );
};
