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
import { Link } from '@fluentui/react/lib/Link';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { IColumn, SortTable, Tile } from './CopilotCreditsView';
import { ACTION_TIMING } from './ActionDialog';
import { hasOpenRequest, IActionItem, IActionRequest, logResourceId } from '../models/actions';
import {
  creatorLabel, evaluateUsage, IFlowRunsInfo, ISolCandidate, ISolCleanupData, IUsageResult, loadSolutionCandidates, REASON_LABEL, REASON_SHORT, SOL_REASONS, SolReason, SolUsage, UNCLEAR_LABEL,
  UNCLEAR_ORDER, USAGE_LABEL
} from '../models/solutionCleanup';
import { dataLossText, executePurge, IPurgeContext, IPurgeOutcome, IPurgePlan, planSummary, previewPurge, PROTOCOL_TEXT_MAX } from '../models/solutionPurge';
import { INoticeRow, purgeNotice } from '../models/solutionNotice';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionService } from '../services/DirectActionService';
import { refreshActionTokens, runLoggedAction } from '../services/actionRunner';
import { checkAdminRole, RoleState } from '../services/RoleCheckService';
import { PIM_URL, PPAPI_RESOURCE } from '../services/PowerPlatformApiService';
import { downloadText, formatDate, formatNumber } from '../utils/format';

/**
 * „Solutions ohne gültigen Besitzer“ (aus der Solutions-Tabelle): Kandidaten aus dem CoE – Ersteller unbekannt, gelöscht oder deaktiviert
 * bzw. eingetragener Besitzer ungültig – mit Nutzungseinschätzung (Monate ohne Nutzung, Einstellung). Ungenutzte lassen sich gesamt löschen
 * (inkl. Inhalt): Live-Vorschau je Solution, Bestätigung, Ausführung mit Protokoll (Aktion „solpurge“).
 */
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
  /** Nach Löschungen: CoE-Daten im Cockpit neu laden (Solutions-Tabelle, Kennzahlen) – lädt über reloadKey auch diese Ansicht neu */
  onDataChanged?: () => void;
}

const PAGE = 300;
/** Höchstens so viele Solutions je Lauf */
const MAX_RUN = 25;
/** Nutzungs-Kacheln zählen nur bearbeitbare Kandidaten; „blocked“ = nicht bearbeitbare (Hinweiszeile) */
type TileFilter = 'all' | SolUsage | 'blocked';
interface IDone { status: IPurgeOutcome['status']; text: string }
const USAGE_TONE: { [u in SolUsage]: 'success' | 'warning' | 'neutral' } = { unused: 'warning', recent: 'success', unclear: 'neutral' };

export const SolutionCleanupView: React.FC<ISolutionCleanupViewProps> = props => {
  const [data, setData] = React.useState<ISolCleanupData | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [loading, setLoading] = React.useState<boolean>(true);
  const [progress, setProgress] = React.useState<string>('');
  const [tile, setTile] = React.useState<TileFilter>('unused');
  const [reason, setReason] = React.useState<SolReason | ''>('');
  const [envFilter, setEnvFilter] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [selected, setSelected] = React.useState<{ [id: string]: true }>({});
  const [done, setDone] = React.useState<{ [id: string]: IDone }>({});
  const [limit, setLimit] = React.useState<number>(PAGE);
  const [batch, setBatch] = React.useState<ISolCandidate[] | undefined>(undefined);

  const load = (): void => {
    setLoading(true);
    setError('');
    setProgress('');
    loadSolutionCandidates(props.service, props.maxRecords, setProgress).then(
      d => {
        setData(d);
        setEnvFilter(f => (f && !d.items.some(i => i.envCoeId === f) ? '' : f));
        setSelected(prev => {
          const n: { [id: string]: true } = {};
          d.items.forEach(i => { if (prev[i.coeId]) { n[i.coeId] = true; } });
          return n;
        });
        setLoading(false);
      },
      (e: unknown) => { setError(e instanceof Error ? e.message : String(e)); setLoading(false); }
    );
  };
  React.useEffect(() => { load(); }, [props.service, props.reloadKey]);
  React.useEffect(() => { setLimit(PAGE); }, [search, tile, reason, envFilter]);

  const items = React.useMemo(() => (data ? data.items : []), [data]);
  /** Nutzung je Solution (rechnet bei geänderter Einstellung „Monate ohne Nutzung“ ohne Neuladen neu) */
  const usage = React.useMemo(() => {
    const m: { [id: string]: IUsageResult } = {};
    items.forEach(i => { m[i.coeId] = evaluateUsage(i, props.inactiveMonths, data ? data.launchesTracked : undefined, undefined, data ? data.launchesSince : '', data ? data.runs : undefined); });
    return m;
  }, [items, props.inactiveMonths, data]);
  const months = props.inactiveMonths;
  const q = search.trim().toLowerCase();
  const haystack = React.useMemo(() => items.map(i => `${i.displayName} ${i.uniqueName} ${i.envName} ${creatorLabel(i)} ${i.creator ? i.creator.upn : ''} ${i.publisher}`.toLowerCase()), [items]);
  const base = React.useMemo(() => items.filter((i, n) => (!reason || i.reasons.indexOf(reason) >= 0)
    && (!envFilter || i.envCoeId === envFilter) && (!q || haystack[n].indexOf(q) >= 0)), [items, haystack, reason, envFilter, q]);
  const visible = React.useMemo(() => base.filter(i => tile === 'all' || (tile === 'blocked' ? !!i.blocked : !i.blocked && usage[i.coeId].usage === tile)),
    [base, tile, usage]);
  /** Nutzungs-Kacheln: nur Kandidaten, die sich bearbeiten lassen – nicht bearbeitbare stehen in der Hinweiszeile */
  const count = (u: SolUsage): number => base.filter(i => !i.blocked && usage[i.coeId].usage === u).length;
  const blockedItems = React.useMemo(() => base.filter(i => !!i.blocked), [base]);
  /** „Nutzung unklar“ nach Grund (macht sichtbar, warum keine Solution als ungenutzt gilt) */
  const unclearBreakdown = React.useMemo(() => {
    const m: { [k: string]: number } = {};
    base.forEach(i => { const u = usage[i.coeId]; if (!i.blocked && u.usage === 'unclear') { const k = u.unclearKind || 'nodate'; m[k] = (m[k] || 0) + 1; } });
    return UNCLEAR_ORDER.filter(k => !!m[k]).map(k => `${UNCLEAR_LABEL[k]}: ${formatNumber(m[k])}`).join(' · ');
  }, [base, usage]);
  const blockedReasons = React.useMemo(() => {
    const m: { [k: string]: number } = {};
    blockedItems.forEach(i => { const k = i.blockedShort || 'sonstiger Grund'; m[k] = (m[k] || 0) + 1; });
    return Object.keys(m).sort((a, b) => m[b] - m[a]).map(k => `${k}: ${formatNumber(m[k])}`).join(', ');
  }, [blockedItems]);

  const openFor = (i: ISolCandidate): boolean => hasOpenRequest(props.openActions, logResourceId(i.envSolutionId));
  const finished = (i: ISolCandidate): boolean => !!done[i.coeId] && done[i.coeId].status === 'Erledigt';
  const whyNot = (i: ISolCandidate): string => {
    if (!props.canAct) {
      return props.actHint || 'Keine Berechtigung für Aktionen.';
    }
    if (!props.actions) {
      return 'Das Aktionsprotokoll ist nicht erreichbar.';
    }
    if (finished(i)) {
      return 'Bereits gelöscht.';
    }
    if (i.blocked) {
      return i.blocked;
    }
    if (usage[i.coeId].usage !== 'unused') {
      return `Nur ungenutzte Solutions lassen sich löschen – ${usage[i.coeId].text}`;
    }
    if (openFor(i)) {
      return 'Für diese Solution läuft bereits ein Auftrag (Aktionsprotokoll).';
    }
    return '';
  };
  const selectable = (i: ISolCandidate): boolean => !whyNot(i);
  const selectedItems = visible.filter(i => selected[i.coeId] && selectable(i));
  const selectableVisible = visible.filter(selectable);
  const allSelected = selectableVisible.length > 0 && selectableVisible.slice(0, MAX_RUN).every(i => selected[i.coeId]);

  const envCounts = React.useMemo(() => {
    const m: { [id: string]: { name: string; n: number } } = {};
    items.forEach(i => {
      m[i.envCoeId] = m[i.envCoeId] || { name: i.envName, n: 0 };
      m[i.envCoeId].n++;
    });
    return m;
  }, [items]);
  const envIds = Object.keys(envCounts).filter(Boolean);
  const envOptions: IDropdownOption[] = [{ key: '', text: `Alle Environments (${formatNumber(envIds.length)})` }].concat(envIds
    .sort((a, b) => envCounts[a].name.localeCompare(envCounts[b].name, 'de'))
    .map(id => ({ key: id, text: `${envCounts[id].name} (${formatNumber(envCounts[id].n)})` })));

  const toggleAll = (): void => {
    setSelected(prev => {
      const next = { ...prev };
      if (allSelected) {
        selectableVisible.forEach(i => { delete next[i.coeId]; });
      } else {
        selectableVisible.slice(0, MAX_RUN).forEach(i => { next[i.coeId] = true; });
      }
      return next;
    });
  };

  const exportCsv = (): void => {
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = ['Solution;Name;Environment;Grund;Ersteller;Typ;Zuletzt genutzt;Was;Apps;Flows;Status;Hinweise;Ergebnis'].concat(visible.map(i => {
      const u = usage[i.coeId];
      return [i.displayName, i.uniqueName, i.envName, i.reasons.map(r => REASON_LABEL[r]).join(', '), creatorLabel(i), i.managed ? 'Verwaltet' : 'Nicht verwaltet',
        u.lastUsed ? formatDate(new Date(u.lastUsed)) : '', u.lastWhat, String(i.apps.length), String(i.flows.length), u.text,
        [i.blocked].concat(i.warnings, u.hint ? [u.hint] : []).filter(Boolean).join(' '),
        done[i.coeId] ? `${done[i.coeId].status}: ${done[i.coeId].text}` : ''].map(esc).join(';');
    }));
    downloadText(`Solutions ohne gültigen Besitzer_${new Date().toISOString().slice(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const cols: IColumn<ISolCandidate>[] = ([] as IColumn<ISolCandidate>[]).concat(props.canAct ? [{
    key: 'sel', label: '', sort: (i: ISolCandidate) => (selected[i.coeId] ? 0 : 1),
    render: (i: ISolCandidate) => (
      <input type="checkbox" aria-label={`${i.displayName} auswählen`} disabled={!selectable(i)} checked={!!selected[i.coeId] && selectable(i)} title={whyNot(i) || undefined}
        onClick={e => e.stopPropagation()}
        onChange={() => setSelected(prev => { const n = { ...prev }; if (n[i.coeId]) { delete n[i.coeId]; } else { n[i.coeId] = true; } return n; })} />
    )
  }] : []).concat([
    {
      key: 'name', label: 'Solution', sort: i => i.displayName.toLowerCase(),
      render: i => (
        <span>
          <button type="button" className={styles.linkButton} onClick={e => { e.stopPropagation(); props.onOpen('admin_solution', i.coeId); }}>{i.displayName || i.uniqueName}</button>
          <br /><span className={styles.muted}>{i.uniqueName}</span>
        </span>
      )
    },
    { key: 'env', label: 'Environment', sort: i => i.envName.toLowerCase(), render: i => i.envName },
    {
      key: 'reason', label: 'Grund', sort: i => i.reasons.map(r => SOL_REASONS.indexOf(r)).join(''),
      render: i => <span className={styles.ulChips}>{i.reasons.map(r => <Pill key={r} tone={r === 'nocreator' ? 'neutral' : 'serious'} title={REASON_LABEL[r]}>{REASON_SHORT[r]}</Pill>)}</span>
    },
    {
      key: 'creator', label: 'Ersteller', sort: i => creatorLabel(i).toLowerCase(),
      render: i => (
        <span title={i.warnings.join(' ') || undefined} data-sol-warn={i.warnings.length ? '1' : undefined}>
          {i.warnings.length > 0 && <Icon iconName="Warning" style={{ color: 'var(--coe-warning, #c19c00)', marginRight: 4 }} />}
          {creatorLabel(i)}
          {i.creator && i.creator.upn && i.creator.upn !== i.creator.name && <><br /><span className={styles.muted}>{i.creator.upn}</span></>}
          {i.creator && i.creator.servicePrincipal && <><br /><span className={styles.muted}>Dienstprinzipal</span></>}
          {i.owner && i.owner.servicePrincipal && <><br /><span className={styles.muted}>Besitzer: Dienstprinzipal{i.owner.name ? ` (${i.owner.name})` : ''}</span></>}
        </span>
      )
    },
    { key: 'type', label: 'Typ', sort: i => (i.managed ? 1 : 0), render: i => (i.managed ? 'Verwaltet' : 'Nicht verwaltet') },
    {
      key: 'last', label: 'Zuletzt genutzt', sort: i => usage[i.coeId].lastUsed,
      render: i => {
        const u = usage[i.coeId];
        return u.lastUsed ? <span>{formatDate(new Date(u.lastUsed))}<br /><span className={styles.muted}>{u.lastWhat}</span></span> : <span className={styles.muted}>unbekannt</span>;
      }
    },
    {
      key: 'content', label: 'Inhalt laut CoE', sort: i => i.apps.length + i.flows.length,
      render: i => (i.contentProblem ? <span className={styles.muted} title={i.contentProblem}>nicht lesbar</span>
        : <span>{formatNumber(i.apps.length)} {i.apps.length === 1 ? 'App' : 'Apps'}, {formatNumber(i.flows.length)} {i.flows.length === 1 ? 'Flow' : 'Flows'}</span>)
    },
    {
      key: 'status', label: 'Status', sort: i => `${usage[i.coeId].usage}${done[i.coeId] ? done[i.coeId].status : ''}`,
      render: i => {
        const u = usage[i.coeId];
        const d = done[i.coeId];
        return (
          <span className={styles.ulChips}>
            <Pill tone={USAGE_TONE[u.usage]} title={u.hint ? `${u.text} – ${u.hint}` : u.text}>{u.usage === 'unused' ? `> ${months} Monate ungenutzt` : USAGE_LABEL[u.usage]}</Pill>
            {i.blocked && !d && <span data-sol-blocked={i.uniqueName} title={i.blocked}><Pill tone="neutral" title={i.blocked}>nicht bearbeitbar</Pill></span>}
            {u.hint && <span className={styles.muted} data-sol-hint="1" title={u.hint}><Icon iconName="Info" /></span>}
            {d && <Pill tone={d.status === 'Erledigt' ? 'success' : d.status === 'Abgelehnt' ? 'warning' : 'danger'} title={d.text}>{d.status === 'Erledigt' ? 'Gelöscht' : d.status}</Pill>}
            {!d && openFor(i) && <Pill tone="info">Auftrag läuft</Pill>}
          </span>
        );
      }
    }
  ]);

  const narrowed = visible.length !== items.length;
  const resetFilters = (): void => { setSearch(''); setReason(''); setEnvFilter(''); setTile('all'); };
  const openRun = (): void => {
    setBatch(selectedItems.slice(0, MAX_RUN));
  };

  return (
    <div className={styles.ov} data-solution-cleanup="1">
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="Package" /> Solutions · Bereinigung</div>
          <div className={styles.secHeroTitle}>Solutions ohne gültigen Besitzer</div>
          <div className={styles.ovHeroLabel}>
            Solutions, deren Ersteller unbekannt, gelöscht oder deaktiviert ist bzw. deren eingetragener Besitzer ungültig ist – und die seit mehr als
            {' '}{months} Monaten nicht genutzt wurden (Solution, Apps und Flows laut CoE). Ungenutzte lassen sich samt Inhalt löschen; das Cockpit prüft
            vorher alles live im Environment.
          </div>
          <div className={styles.ovHeroChips}>
            <button type="button" className={styles.ovHeroChip} onClick={props.onBack} data-sol-back="1"><Icon iconName="Back" /> Zurück zu allen Solutions</button>
            <button type="button" className={styles.ovHeroChip} onClick={load} disabled={loading}><Icon iconName="Refresh" /> {loading ? 'Lädt …' : 'Aktualisieren'}</button>
            {data && <span className={styles.ccStamp}>Stand: {formatDate(data.loadedAt, true)}</span>}
          </div>
        </div>
      </section>
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>Die Kandidaten konnten nicht geladen werden: {error}</MessageBar>}
      {loading && !data && (
        <div className={styles.ovCard}><div className={styles.ccLoading}><span className={styles.skeleton} style={{ width: '40%', height: 14 }} /><span className={styles.muted}>{progress || 'Wird aus dem CoE geladen …'}</span></div></div>
      )}
      {data && (
        <>
          <div className={styles.ccGrid}>
            <Tile label="Alle Kandidaten" hint="Besitzer bzw. Ersteller ungültig" icon="Package" tone={styles.ovToneInfo} value={formatNumber(base.length)}
              active={tile === 'all'} onClick={() => setTile('all')} />
            <Tile label={`Seit > ${months} Monaten ungenutzt`} hint="löschbar nach Live-Prüfung" icon="Delete" tone={count('unused') ? styles.ovToneWarning : styles.ovToneGood}
              value={formatNumber(count('unused'))} active={tile === 'unused'} onClick={() => setTile('unused')} />
            <Tile label="Kürzlich genutzt" hint="nicht löschbar – Besitzer nachtragen" icon="Clock" tone={styles.ovToneInfo} value={formatNumber(count('recent'))}
              active={tile === 'recent'} onClick={() => setTile('recent')} />
            <Tile label="Nutzung unklar" hint="z. B. Flow-Läufe nicht prüfbar – nicht löschbar" icon="Unknown" tone={styles.ovToneInfo} value={formatNumber(count('unclear'))}
              active={tile === 'unclear'} onClick={() => setTile('unclear')} />
          </div>
          <div className={styles.ccWarnings}>
            <div className={styles.muted}><Icon iconName="Info" /> Die CoE-Daten sind bis zu ~7 Tage alt (Maker-Prüfung wöchentlich). Vor dem Löschen prüft das Cockpit jede Solution live im Environment.</div>
            <div className={styles.muted} data-sol-hidden={data.hidden}>
              <Icon iconName="Hide3" /> System-, Microsoft- bzw. CoE-Solutions sind ausgeblendet (nie Kandidaten – schon in der Abfrage ausgeschlossen)
              {data.hidden > 0 ? `; zusätzlich ${formatNumber(data.hidden)} erkannt${data.hiddenNames.length ? `: ${data.hiddenNames.join(', ')}` : ''}` : ''}.
            </div>
            {data.envMissing > 0 && (
              <div className={styles.muted} data-sol-envmissing={data.envMissing}>
                <Icon iconName="Warning" /> {formatNumber(data.envMissing)} {data.envMissing === 1 ? 'Solution liegt' : 'Solutions liegen'} in Environments, die das CoE nicht
                (mehr) kennt (gelöscht?) – nicht in der Liste und nicht in den Kacheln{data.envMissingNames.length ? `: ${data.envMissingNames.join(', ')}` : ''}.
              </div>
            )}
            {unclearBreakdown && (
              <div className={styles.muted} data-sol-unclear-breakdown="1">
                <Icon iconName="Unknown" /> „Nutzung unklar“ nach Grund – {unclearBreakdown}.
              </div>
            )}
            {blockedItems.length > 0 && (
              <div className={styles.muted} data-sol-blocked-count={blockedItems.length}>
                <Icon iconName="Blocked2" /> {formatNumber(blockedItems.length)} nicht bearbeitbar ({blockedReasons}) – nicht in den Nutzungs-Kacheln.{' '}
                <button type="button" className={styles.textButton} onClick={() => setTile('blocked')} data-sol-show-blocked="1">
                  {tile === 'blocked' ? 'werden angezeigt' : 'anzeigen'}
                </button>
              </div>
            )}
            {data.ownerOverrides > 0 && (
              <div className={styles.muted} data-sol-owner-override={data.ownerOverrides}>
                <Icon iconName="Contact" /> {formatNumber(data.ownerOverrides)} {data.ownerOverrides === 1 ? 'Solution hat' : 'Solutions haben'} einen gültigen eingetragenen Besitzer – keine Kandidaten.
              </div>
            )}
            {data.truncated && (
              <div className={styles.muted} data-sol-truncated="1">
                <Icon iconName="Info" /> Sehr viele Einträge – es wurden nur die ersten {formatNumber(props.maxRecords)} je Grund geladen (vor dem Ausblenden, stabil sortiert:
                ältere Solutions zuerst).
              </div>
            )}
            {data.warnings.map((w, i) => <div key={i} className={styles.muted}><Icon iconName="Warning" /> {w}</div>)}
          </div>

          <section className={styles.ovCard}>
            <div className={styles.toolbar}>
              <SearchBox placeholder="Solution, Environment oder Person" value={search} onChange={(_e, v) => setSearch(v || '')} styles={{ root: { width: 240, borderRadius: 6 } }} />
              <Dropdown
                ariaLabel="Environment"
                placeholder="Alle Environments"
                options={envOptions}
                selectedKey={envFilter}
                onChange={(_e, o) => setEnvFilter(o ? String(o.key) : '')}
                styles={{ root: { width: 240 }, dropdown: { borderRadius: 6 } }}
                data-sol-env="1"
              />
              <span className={styles.ulChips} role="group" aria-label="Grund">
                {SOL_REASONS.filter(r => items.some(i => i.reasons.indexOf(r) >= 0)).map(r => (
                  <button key={r} type="button" className={styles.textButton} aria-pressed={reason === r} data-sol-reason={r}
                    onClick={() => setReason(reason === r ? '' : r)} style={reason === r ? { fontWeight: 600, textDecoration: 'underline' } : undefined}>
                    {REASON_SHORT[r]} ({formatNumber(items.filter(i => i.reasons.indexOf(r) >= 0).length)})
                  </button>
                ))}
              </span>
              <span className={`${styles.resultBadge} ${narrowed ? styles.resultBadgeActive : ''}`} role="status" aria-live="polite">
                {narrowed && <Icon iconName="Filter" />}
                {narrowed ? <><strong>{formatNumber(visible.length)}</strong> von {formatNumber(items.length)} Solutions</> : <><strong>{formatNumber(items.length)}</strong> Solutions</>}
              </span>
              {(search || reason || envFilter || tile !== 'all') && <button type="button" className={styles.textButton} onClick={resetFilters}>Filter zurücksetzen</button>}
              <span className={styles.grow} />
              {props.canAct && (
                <>
                  <button type="button" className={styles.textButton} onClick={toggleAll} disabled={!selectableVisible.length} data-sol-select-all="1">
                    {allSelected ? 'Auswahl aufheben' : `Alle gefilterten auswählen (max. ${MAX_RUN})`}
                  </button>
                  <PrimaryButton text={`Gesamt löschen (${formatNumber(Math.min(selectedItems.length, MAX_RUN))})`} iconProps={{ iconName: 'Delete' }}
                    disabled={!selectedItems.length || !props.actions} onClick={openRun} data-sol-purge="1"
                    title="Solution samt Inhalt löschen – mit Live-Vorschau vor der Bestätigung" />
                </>
              )}
              <DefaultButton text="CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!visible.length} />
            </div>
            {!props.canAct && props.actHint && <div className={styles.ccWarnings}><div className={styles.muted}><Icon iconName="Info" /> {props.actHint}</div></div>}
            {props.canAct && selectedItems.length > MAX_RUN && (
              <div className={styles.ccWarnings}><div className={styles.muted}><Icon iconName="Info" /> Pro Lauf höchstens {MAX_RUN} Solutions – die übrigen bleiben ausgewählt.</div></div>
            )}
            <SortTable<ISolCandidate>
              columns={cols}
              rows={visible}
              rowKey={i => i.coeId}
              initial={{ key: 'last', desc: false }}
              empty={items.length ? 'Keine Solutions für diesen Filter.' : 'Keine Solutions ohne gültigen Besitzer – sehr gut.'}
              onRow={i => props.onOpen('admin_solution', i.coeId)}
              limit={limit}
            />
            {visible.length > limit && (
              <div className={styles.ccFoot}>
                <span>{formatNumber(limit)} von {formatNumber(visible.length)} angezeigt.</span>
                <button type="button" className={styles.textButton} onClick={() => setLimit(limit + PAGE)}>Weitere anzeigen</button>
              </div>
            )}
            <div className={styles.ccFoot}>
              Kriterien laut CoE: Ersteller im CoE nicht erfasst (leer), Maker gelöscht („Maker is Orphaned“), Maker deaktiviert („Account Enabled“ = Nein) bzw.
              eingetragener Besitzer ungültig (CoE ab 4.4.8). Ein gültiger eingetragener Besitzer schlägt einen ungültigen Ersteller; Dienstprinzipale
              (Anwendungsbenutzer) zählen als gültige Besitzer. Ungenutzt = Solution, Apps (geändert, gestartet) und Flows (geändert, gelaufen laut „Flow Last Run On“) seit mehr als {months} Monaten
              unverändert; eingeschaltete Flows, deren Läufe nicht prüfbar sind („Flow Last Run On“ fehlt, ist leer, im Tenant bzw. Environment nicht aktuell oder
              nicht lange genug lückenlos befüllt), nicht (aktuell bzw. nicht lange genug) erfasste App-Starts und verwaltete Solutions ohne Apps/Flows laut CoE gelten
              als „Nutzung unklar“; App-Starts zählen erst ab dem Zeitpunkt, ab dem das CoE sie lückenlos erfasst (Audit-Log-Lücken verschieben ihn). Die Nutzungs-Kacheln
              zählen nur bearbeitbare Solutions. Vor dem Löschen prüft das Cockpit live, ob der Ersteller im Environment ein echter, deaktivierter Benutzer ist – auch
              wenn laut CoE nur der eingetragene Besitzer ungültig ist (ist der Ersteller noch aktiv, bitte ihn als Besitzer eintragen). Löschen:
              verwaltete Solutions werden deinstalliert, bei nicht verwalteten löscht das Cockpit nur Inhalt, der ausschließlich zu dieser Solution gehört und von
              nichts anderem verwendet wird; Spalten, Formulare und Ansichten bleibender Tabellen bleiben. Ausführbare Webressourcen (JS, HTML …), N:N-Beziehungen
              und Alternativschlüssel an bleibenden Tabellen sperren. Gehen Daten verloren, ist je Solution eine eigene Bestätigung nötig; Werte von
              Umgebungsvariablen stehen vor dem Löschen im Aktionsprotokoll (Geheimnisse ohne Wert).
            </div>
          </section>
        </>
      )}
      {batch && props.actions && data && (
        <PurgeDialog
          items={batch}
          months={months}
          launchesTracked={data.launchesTracked}
          launchesSince={data.launchesSince}
          runs={data.runs}
          service={props.service}
          factory={props.factory}
          tokenFactory={props.tokenFactory}
          actions={props.actions}
          direct={props.direct}
          requestedBy={props.requestedBy}
          onResult={(id, d) => setDone(prev => ({ ...prev, [id]: d }))}
          onClose={changed => {
            const run = batch;
            setBatch(undefined);
            if (changed) {
              setSelected(prev => { const n = { ...prev }; run.forEach(i => { delete n[i.coeId]; }); return n; });
              props.onActionsChanged();
              if (props.onDataChanged) {
                // lädt das Cockpit (Solutions-Tabelle, Kennzahlen) und über reloadKey auch diese Ansicht neu
                props.onDataChanged();
              } else {
                load();
              }
            }
          }}
        />
      )}
    </div>
  );
};

interface IPlanRow { item: ISolCandidate; plan?: IPurgePlan; step: string }
interface IRunResult {
  item: ISolCandidate;
  status: string;
  text: string;
  /** Löschen bzw. Deinstallation hatte begonnen (bei „Fehler“: ein Teil kann schon gelöscht sein) */
  begun?: boolean;
  /** bei der Ausführung bereits gelöscht – nichts vom Cockpit entfernt */
  alreadyGone?: boolean;
}

const STATE_LABEL: { [s: string]: string } = { ready: 'Löschbar', blocked: 'Gesperrt', gone: 'Bereits gelöscht', norole: 'Rolle fehlt', error: 'Nicht prüfbar' };

/**
 * Dialog: 1. Live-Vorschau für alle ausgewählten, 2. Begründung, Datenverlust je Solution bestätigen, „LÖSCHEN“,
 * 3. Ausführung mit Fortschritt und Ergebnisliste. Während eines Laufs ändert nichts die Phase (kein zweiter Lauf, Anhalten bleibt möglich).
 */
const PurgeDialog: React.FC<{
  items: ISolCandidate[]; months: number; launchesTracked: boolean | undefined; launchesSince: string; runs: IFlowRunsInfo; service: DataverseService; factory: AadHttpClientFactory;
  tokenFactory?: AadTokenProviderFactory; actions: ActionService; direct: DirectActionService; requestedBy: string;
  onResult: (coeId: string, d: IDone) => void; onClose: (changed: boolean) => void;
}> = props => {
  const [rows, setRows] = React.useState<IPlanRow[]>(() => props.items.map(i => ({ item: i, step: 'wartet' })));
  const [phase, setPhase] = React.useState<'check' | 'confirm' | 'running' | 'done'>('check');
  const [checked, setChecked] = React.useState<number>(0);
  const [role, setRole] = React.useState<RoleState | undefined>(undefined);
  const [reason, setReason] = React.useState<string>('Ersteller bzw. Besitzer ungültig und seit langem ungenutzt – Solution wird samt Inhalt entfernt.');
  const [confirm, setConfirm] = React.useState<string>('');
  const [current, setCurrent] = React.useState<{ n: number; name: string; text: string }>({ n: 0, name: '', text: '' });
  const [results, setResults] = React.useState<IRunResult[]>([]);
  const [selfAdmin, setSelfAdmin] = React.useState<{ [envId: string]: string }>({});
  /** „Mich als Systemadministrator hinzufügen“ läuft (samt neuer Vorschau) – so lange kein Löschen */
  const [adminBusy, setAdminBusy] = React.useState<number>(0);
  /** bestätigter Datenverlust je Solution – gilt nur für den Plan mit diesem Hash */
  const [lossOk, setLossOk] = React.useState<{ [coeId: string]: string }>({});
  const [changed, setChanged] = React.useState<boolean>(false);
  const stopRef = React.useRef<boolean>(false);
  /** E-Mail-Benachrichtigung nach dem Lauf (Auftrag an den Flow) – angefordert bzw. nicht möglich */
  const [notice, setNotice] = React.useState<{ ok: boolean; text: string } | undefined>(undefined);
  /** ein Lauf ist aktiv – keine zweite Ausführung, keine Phasenwechsel durch die Vorschau */
  const runningRef = React.useRef<boolean>(false);
  /** Dialog geschlossen – laufende Vorschau nicht fortsetzen */
  const closedRef = React.useRef<boolean>(false);
  const services = React.useRef<{ [url: string]: DataverseService }>({});
  const rowsRef = React.useRef<IPlanRow[]>(rows);
  rowsRef.current = rows;

  const ctx: IPurgeContext = {
    factory: props.factory, coe: props.service, months: props.months, launchesTracked: props.launchesTracked, launchesSince: props.launchesSince, runs: props.runs,
    env: url => (services.current[url] = services.current[url] || new DataverseService(props.factory, url))
  };
  const update = (coeId: string, patch: Partial<IPlanRow>): void => {
    setRows(prev => prev.map(r => (r.item.coeId === coeId ? { ...r, ...patch } : r)));
  };

  /**
   * Vorschau nacheinander (je Environment nie zwei gleichzeitig); während eines Laufs bleibt die Phase unverändert.
   * Jede (auch eine Teil-)Vorschau hebt die LÖSCHEN-Bestätigung auf – sie gilt nur für die Menge, die beim Eintippen zu sehen war.
   */
  const check = async (only?: (r: IPlanRow) => boolean): Promise<void> => {
    if (runningRef.current) {
      return;
    }
    setConfirm('');
    setPhase('check');
    const list = rowsRef.current.filter(r => !only || only(r));
    let n = 0;
    for (const r of list) {
      if (closedRef.current || runningRef.current) {
        return;
      }
      update(r.item.coeId, { plan: undefined, step: 'wird geprüft …' });
      const plan = await previewPurge(ctx, r.item, t => update(r.item.coeId, { step: t }));
      update(r.item.coeId, { plan, step: '' });
      n++;
      setChecked(only ? rowsRef.current.length : n);
    }
    if (!runningRef.current) {
      setPhase('confirm');
    }
  };
  React.useEffect(() => {
    refreshActionTokens(props.tokenFactory)
      .then(() => (props.tokenFactory ? checkAdminRole(props.tokenFactory, ['https://graph.microsoft.com', PPAPI_RESOURCE], false).then(st => setRole(st.state), () => setRole('unknown')) : undefined))
      .catch(() => undefined);
    check().catch(() => { if (!runningRef.current) { setPhase('confirm'); } });
  }, []);

  const addMe = async (r: IPlanRow): Promise<void> => {
    const c = r.item;
    setAdminBusy(n => n + 1);
    setSelfAdmin(prev => ({ ...prev, [c.envId]: 'läuft …' }));
    const req: IActionRequest = {
      action: 'envselfadmin', resourceType: 'environment', resourceId: c.envId, coeRecordId: c.envCoeId, resourceName: c.envName, environmentId: c.envId,
      reason: `Solution gesamt löschen: Systemadministrator-Rolle für die Live-Prüfung von „${c.displayName}“`
    };
    try {
      const out = await runLoggedAction(req, { actions: props.actions, direct: props.direct, requestedBy: props.requestedBy, tokenFactory: props.tokenFactory });
      setChanged(true);
      setSelfAdmin(prev => ({ ...prev, [c.envId]: out.status === 'Erledigt' ? 'Rolle zugewiesen' : `${out.status}: ${out.result}` }));
      if (out.status === 'Erledigt' && !runningRef.current && !closedRef.current) {
        await check(x => x.item.envId === c.envId);
      }
    } catch (e) {
      setSelfAdmin(prev => ({ ...prev, [c.envId]: e instanceof Error ? e.message : String(e) }));
    } finally {
      setAdminBusy(n => Math.max(0, n - 1));
    }
  };

  const lossConfirmed = (r: IPlanRow): boolean => !!r.plan && (!r.plan.dataLoss.length || lossOk[r.item.coeId] === r.plan.hash);
  /** wird endgültig gelöscht bzw. deinstalliert */
  const toDelete = rows.filter(r => r.plan && r.plan.state === 'ready');
  /** bereits gelöscht – nur das CoE-Inventar wird nachgezogen */
  const goneOnly = rows.filter(r => r.plan && r.plan.state === 'gone');
  const runnable = toDelete.filter(lossConfirmed);
  const unconfirmed = toDelete.length - runnable.length;
  /** Reihenfolge des Laufs: wie in der Liste (übersprungene ohne Protokolleintrag) */
  const queue = rows.filter(r => r.plan && (r.plan.state === 'ready' || r.plan.state === 'gone'));
  const runTotal = runnable.length + goneOnly.length;

  /**
   * Nach dem Lauf: Nicht Gelöschtes der Auswahl (gesperrt, nicht prüfbar, abgelehnt, Fehler, übersprungen, nicht gestartet) und gelöschte
   * Solutions mit erhaltenen Komponenten als E-Mail an die Person, die gelöscht hat – als Auftrag „mailnotice“ an den Flow (ab 1.4.0.0).
   * Nicht ausgeführte Solutions der Auswahl kommen mit Grund auch in die Ergebnisliste (und damit in „Ergebnisse als CSV“).
   */
  const sendNotice = async (out: IRunResult[], started: Date): Promise<void> => {
    const res: { [coeId: string]: IRunResult } = {};
    out.forEach(r => { res[r.item.coeId] = r; });
    const extra: IRunResult[] = [];
    const noticeRows: INoticeRow[] = rowsRef.current.map(r => {
      const p = r.plan;
      const base: INoticeRow = { name: r.item.displayName, env: r.item.envName };
      const x = res[r.item.coeId];
      if (x) {
        if (x.status === 'Erledigt') {
          // bei der Ausführung schon gelöscht (z. B. von anderer Seite): nichts vom Cockpit entfernt – keine „erhaltenen“ Komponenten melden
          return { ...base, keeps: p && p.state === 'ready' && !x.alreadyGone ? p.keeps : [] };
        }
        // vor dem Lauf schon gelöscht: nur das CoE-Inventar ließ sich nicht nachziehen (außer die Live-Prüfung fand sie wieder)
        if (p && p.state === 'gone' && x.status !== 'Abgelehnt') {
          return base;
        }
        return { ...base, notDeleted: `${x.status} – ${x.text}`, begun: !!x.begun };
      }
      let status: string;
      let why: string;
      if (!p) {
        status = 'Nicht geprüft';
        why = 'Die Live-Vorschau war noch nicht fertig.';
      } else if (p.state === 'gone') {
        return base;
      } else if (p.state === 'ready') {
        status = 'Nicht gestartet';
        why = 'Der Lauf wurde vorher angehalten.';
      } else {
        status = STATE_LABEL[p.state] || p.state;
        why = p.blocks.join(' ') || (p.state === 'norole' ? 'Dir fehlt die Rolle Systemadministrator im Environment – nicht prüfbar.' : 'Nicht prüfbar.');
      }
      extra.push({ item: r.item, status, text: why });
      return { ...base, notDeleted: `${status} – ${why}` };
    });
    if (extra.length) {
      setResults(out.concat(extra));
    }
    const n = purgeNotice(noticeRows, rowsRef.current.length, started, reason);
    if (!n) {
      return;
    }
    try {
      await props.actions.add({ action: 'mailnotice', resourceType: 'solution', resourceId: '', coeRecordId: '', resourceName: n.subject, environmentId: '', reason: n.body },
        props.requestedBy, 'Angefordert');
      setChanged(true);
      setNotice({
        ok: true, text: 'E-Mail-Benachrichtigung angefordert: Ist der Flow „CoE Cockpit | Aktion ausführen“ ab Version 1.4.0.0 eingerichtet, bekommst du in den '
          + 'nächsten Minuten eine E-Mail mit den nicht gelöschten Solutions bzw. den erhaltenen Komponenten und allen Gründen. Den Stand zeigt der Eintrag '
          + '„E-Mail-Benachrichtigung“ im Aktionsprotokoll – bleibt er auf „Angefordert“, ist der Flow nicht eingerichtet oder ausgeschaltet.'
      });
    } catch (e) {
      setNotice({
        ok: false, text: `E-Mail-Benachrichtigung nicht möglich (Aktionsprotokoll): ${e instanceof Error ? e.message : String(e)} – die Gründe stehen in der `
          + 'Ergebnisliste; vor dem Schließen mit „Ergebnisse als CSV“ sichern.'
      });
    }
  };

  const run = async (): Promise<void> => {
    if (runningRef.current) {
      return;
    }
    runningRef.current = true;
    setPhase('running');
    stopRef.current = false;
    setNotice(undefined);
    const started = new Date();
    const out: IRunResult[] = [];
    try {
      await refreshActionTokens(props.tokenFactory);
      const todo = queue.slice();
      const confirmed: { [coeId: string]: boolean } = {};
      todo.forEach(r => { confirmed[r.item.coeId] = lossConfirmed(r); });
      let n = 0;
      for (let i = 0; i < todo.length && !stopRef.current; i++) {
        const { item, plan } = todo[i];
        if (!plan) {
          continue;
        }
        if (plan.state === 'ready' && !confirmed[item.coeId]) {
          out.push({ item, status: 'Übersprungen', text: 'Datenverlust nicht bestätigt – nicht gelöscht.' });
          setResults(out.slice());
          continue;
        }
        n++;
        setCurrent({ n, name: item.displayName, text: 'Protokolleintrag anlegen …' });
        const req: IActionRequest = {
          action: 'solpurge', resourceType: 'solution', resourceId: item.envSolutionId, coeRecordId: item.coeId, resourceName: item.displayName,
          environmentId: item.envUrl, reason: reason.trim()
        };
        let id = 0;
        try {
          id = await props.actions.add(req, props.requestedBy, 'In Arbeit', 'Wird direkt im CoE Cockpit ausgeführt (Rechte der angemeldeten Person) …');
        } catch (e) {
          out.push({ item, status: 'Fehler', text: `Protokolleintrag nicht möglich – nicht ausgeführt: ${e instanceof Error ? e.message : String(e)}` });
          setResults(out.slice());
          continue;
        }
        setChanged(true);
        const step = n;
        let outcome: IPurgeOutcome;
        try {
          outcome = await executePurge(ctx, plan, {
            reason: reason.trim(), pollMs: ACTION_TIMING.pollMs, onProgress: t => setCurrent({ n: step, name: item.displayName, text: t }),
            runDeps: { actions: props.actions, direct: props.direct, requestedBy: props.requestedBy, tokenFactory: props.tokenFactory },
            dataLossConfirmed: plan.dataLoss.length > 0 && confirmed[item.coeId],
            // Werte der Umgebungsvariablen vor dem ersten Lösch- bzw. Deinstallationsschritt dauerhaft ins Protokoll (Eintrag bleibt „In Arbeit“)
            onEnvValues: t => props.actions.progress(id, ('Wird ausgeführt … ' + t).slice(0, PROTOCOL_TEXT_MAX))
          });
        } catch (e) {
          // Stand unbekannt (der Fehler kann nach einem Löschschritt kommen)
          outcome = { status: 'Fehler', text: e instanceof Error ? e.message : String(e), deleted: [], remaining: [], connections: [], coeUpdated: false, touched: true };
        }
        // Anzeige (Ergebnisliste, Tooltip, CSV) mit dem vollständigen Text; das Protokoll mit der nach Wichtigkeit begrenzten Fassung
        let text = outcome.text;
        const logged = await props.actions.complete(id, outcome.status, (outcome.logText || outcome.text).slice(0, PROTOCOL_TEXT_MAX)).then(() => true, () => false);
        if (!logged) {
          text += ' (Aktionsprotokoll nicht abgeschlossen – Eintrag steht noch auf „In Arbeit“)';
        }
        out.push({ item, status: outcome.status, text, begun: !!outcome.touched, alreadyGone: !!outcome.alreadyGone });
        props.onResult(item.coeId, { status: outcome.status, text });
        setResults(out.slice());
      }
      setCurrent(c => ({ ...c, text: 'E-Mail-Benachrichtigung anfordern …' }));
      await sendNotice(out, started);
    } finally {
      runningRef.current = false;
      setPhase('done');
    }
  };

  /** Ergebnisliste des Dialogs als CSV (vollständige Texte – nach dem Schließen stehen gelöschte Solutions nicht mehr in der Tabelle) */
  const exportResults = (): void => {
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = ['Solution;Name;Environment;Status;Ergebnis'].concat(results.map(r => [r.item.displayName, r.item.uniqueName, r.item.envName, r.status, r.text].map(esc).join(';')));
    downloadText(`Solutions bereinigt – Ergebnisse_${new Date().toISOString().slice(0, 10)}.csv`, '\ufeff' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };
  /** Ergebnisse mit Werten von Umgebungsvariablen – vollständig nur hier (das Protokoll kürzt bei vielen bzw. langen Werten) */
  const hasEnvValues = results.some(r => r.text.indexOf('Umgebungsvariablen (Werte vor dem Löschen):') >= 0);

  const checking = phase === 'check';
  const okCount = results.filter(r => r.status === 'Erledigt').length;
  const confirmOk = confirm.trim().toUpperCase() === 'LÖSCHEN';
  const needsConfirm = runnable.length > 0;
  const canRun = phase === 'confirm' && !runningRef.current && adminBusy === 0 && runTotal > 0 && reason.trim().length >= 5 && (!needsConfirm || confirmOk)
    && role !== 'inactive';
  const records = runnable.reduce((s, r) => s + (r.plan && r.plan.records > 0 ? r.plan.records : 0), 0);
  const runLabel = runnable.length ? `Löschen (${formatNumber(runnable.length)})` : goneOnly.length ? `CoE nachziehen (${formatNumber(goneOnly.length)})` : 'Löschen (0)';
  const runTitle = adminBusy > 0 ? 'Bitte warten, bis die Systemadministrator-Rolle zugewiesen und neu geprüft ist.'
    : !runTotal ? (unconfirmed ? 'Datenverlust nicht bestätigt – nichts auszuführen.' : 'Nichts löschbar.')
      : needsConfirm && !confirmOk ? 'Bitte zur Bestätigung LÖSCHEN eintippen.' : role === 'inactive' ? 'Adminrolle nicht aktiv.' : undefined;

  return (
    <Dialog
      hidden={false}
      onDismiss={() => { if (phase !== 'running' && !runningRef.current) { closedRef.current = true; props.onClose(changed); } }}
      minWidth={640}
      maxWidth={820}
      dialogContentProps={{
        type: DialogType.normal, title: 'Solutions gesamt löschen (inkl. Inhalt)',
        subText: `${formatNumber(props.items.length)} ausgewählt – ${checking ? `Live-Vorschau ${formatNumber(checked)} von ${formatNumber(props.items.length)}`
          : `${formatNumber(toDelete.length)} löschbar${goneOnly.length ? `, ${formatNumber(goneOnly.length)} bereits gelöscht` : ''}`}`
      }}
      modalProps={{ isBlocking: true }}
    >
      <div className={styles.notify} data-sol-dialog={phase}>
        {role === 'inactive' && phase !== 'done' && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
            Deine Rolle „Power Platform Administrator“ ist gerade nicht aktiv – Microsoft würde Teile der Aktion ablehnen.{' '}
            <Link href={PIM_URL} target="_blank" rel="noopener noreferrer">In PIM aktivieren</Link>, danach einige Minuten warten bzw. neu anmelden.
          </MessageBar>
        )}
        {checking && <ProgressIndicator label={`Live-Vorschau … ${formatNumber(checked)} von ${formatNumber(props.items.length)}`} percentComplete={props.items.length ? checked / props.items.length : 1} />}
        {(phase === 'check' || phase === 'confirm') && (
          <div className={styles.bulkList} data-sol-preview="1">
            {rows.map(r => {
              const p = r.plan;
              return (
                <div key={r.item.coeId} data-sol-plan={r.item.uniqueName} data-sol-state={p ? p.state : 'pending'} style={{ padding: '6px 0', borderBottom: '1px solid var(--coe-border, #e1dfdd)' }}>
                  <div>
                    <b>{r.item.displayName}</b> <span className={styles.muted}>({r.item.envName}, {r.item.managed ? 'verwaltet' : 'nicht verwaltet'})</span>{' '}
                    {p ? <Pill tone={p.state === 'ready' ? 'warning' : p.state === 'gone' ? 'neutral' : 'danger'}>{STATE_LABEL[p.state]}</Pill> : <span className={styles.muted}>{r.step}</span>}
                  </div>
                  {p && p.state === 'ready' && (
                    <div className={styles.muted} data-sol-deletes="1">
                      {r.item.managed ? 'wird deinstalliert' : 'wird gelöscht'}: {planSummary(p)}
                      {p.deletes.length > 0 && <> – {p.deletes.slice(0, 12).map(d => d.name).join(', ')}{p.deletes.length > 12 ? ' …' : ''}</>}
                    </div>
                  )}
                  {p && p.keeps.length > 0 && p.state !== 'gone' && (
                    <div className={styles.muted} data-sol-keeps="1">bleibt: {p.keeps.slice(0, 8).map(k => `${k.typeName} „${k.name}“ (${k.reason})`).join('; ')}{p.keeps.length > 8 ? ` und ${p.keeps.length - 8} weitere` : ''}</div>
                  )}
                  {p && p.connections.length > 0 && p.state === 'ready' && (
                    <div className={styles.muted}>Verbindungen danach prüfen: {p.connections.map(x => x.reference).join(', ')} (gelöscht nur, wenn nirgends sonst verwendet)</div>
                  )}
                  {p && p.state === 'ready' && p.warnings.map((w, k) => <div key={k} className={styles.muted} data-sol-warning="1"><Icon iconName="Warning" /> {w}</div>)}
                  {p && p.state === 'ready' && p.dataLoss.length > 0 && (
                    <label data-sol-dataloss={r.item.uniqueName} style={{ display: 'flex', gap: 6, alignItems: 'flex-start', marginTop: 4 }}>
                      <input type="checkbox" checked={lossOk[r.item.coeId] === p.hash} disabled={phase !== 'confirm' || adminBusy > 0}
                        onChange={e => {
                          const on = e.target.checked;
                          setLossOk(prev => { const n = { ...prev }; if (on) { n[r.item.coeId] = p.hash; } else { delete n[r.item.coeId]; } return n; });
                        }} />
                      <span>
                        <b>Ich bestätige:</b> Daten von {dataLossText(p)} werden endgültig gelöscht. Lesende Nutzung (Power BI, Integrationen, Apps außerhalb
                        von Solutions) kann das Cockpit nicht prüfen.
                      </span>
                    </label>
                  )}
                  {p && p.state === 'gone' && p.warnings.map((w, k) => <div key={k} className={styles.muted}>{w}</div>)}
                  {p && p.blocks.length > 0 && (
                    <div className={styles.muted} data-sol-blocks="1"><b>gesperrt:</b> {p.blocks.join(' ')}</div>
                  )}
                  {p && p.state === 'norole' && (
                    <div>
                      <DefaultButton text="Mich als Systemadministrator hinzufügen" iconProps={{ iconName: 'AddFriend' }} data-sol-selfadmin="1"
                        disabled={!!selfAdmin[r.item.envId] || checking || phase !== 'confirm'} onClick={() => { addMe(r).catch(() => undefined); }} />
                      {selfAdmin[r.item.envId] && <span className={styles.muted}> {selfAdmin[r.item.envId]}</span>}
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        )}
        {phase === 'confirm' && runTotal + unconfirmed > 0 && (
          <>
            {toDelete.length > 0 && (
              <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline={true}>
                <span data-sol-confirm-count={runnable.length}>
                  {formatNumber(runnable.length)} {runnable.length === 1 ? 'Solution wird' : 'Solutions werden'} endgültig gelöscht bzw. deinstalliert – samt Inhalt
                  {records > 0 ? ` und ${records.toLocaleString('de-AT')} Datensätzen in eigenen Tabellen` : ''}.
                </span>
                {unconfirmed > 0 && <> {formatNumber(unconfirmed)} {unconfirmed === 1 ? 'weitere wird' : 'weitere werden'} übersprungen, solange der Datenverlust nicht bestätigt ist.</>}
                {' '}Das lässt sich nicht rückgängig machen; Tabellendaten kommen nur über eine Wiederherstellung des Environments zurück. Unmittelbar vorher prüft
                das Cockpit jede Solution noch einmal live – hat sich etwas geändert, wird sie nicht gelöscht.
              </MessageBar>
            )}
            {goneOnly.length > 0 && (
              <MessageBar messageBarType={MessageBarType.info} isMultiline={true}>
                <span data-sol-gone-count={goneOnly.length}>
                  {formatNumber(goneOnly.length)} bereits gelöscht – nur das CoE-Inventar wird nachgezogen.
                </span>
              </MessageBar>
            )}
            <TextField label="Begründung" required={true} multiline={true} rows={2} value={reason} onChange={(_e, v) => setReason(v || '')} />
            {needsConfirm && (
              <TextField label="Zur Bestätigung LÖSCHEN eintippen" required={true} value={confirm} onChange={(_e, v) => setConfirm(v || '')} data-bulk-confirm="1" />
            )}
          </>
        )}
        {phase === 'confirm' && runTotal + unconfirmed === 0 && (
          <MessageBar messageBarType={MessageBarType.info} isMultiline={true}>Keine der ausgewählten Solutions ist nach der Live-Prüfung löschbar.</MessageBar>
        )}
        {(phase === 'running' || phase === 'done') && (
          <ProgressIndicator
            label={phase === 'running' ? `Solution ${formatNumber(current.n)} von ${formatNumber(runTotal)}: ${current.name}`
              : `Fertig: ${formatNumber(okCount)} erledigt, ${formatNumber(results.length - okCount)} nicht gelöscht`}
            description={phase === 'running' ? current.text : undefined}
            percentComplete={runTotal ? (phase === 'done' ? 1 : Math.max(0, current.n - 1) / runTotal) : 1}
          />
        )}
        {results.length > 0 && (
          <div className={styles.bulkList} data-sol-results="1">
            {results.map(r => (
              <div key={r.item.coeId} data-sol-result={r.item.uniqueName} data-sol-status={r.status}>
                <b>{r.item.displayName}:</b>{' '}
                <Pill tone={r.status === 'Erledigt' ? 'success' : r.status === 'Fehler' ? 'danger' : 'warning'}>{r.status === 'Erledigt' ? 'Gelöscht' : r.status}</Pill> {r.text}
              </div>
            ))}
          </div>
        )}
        {phase === 'done' && notice && (
          <MessageBar messageBarType={notice.ok ? MessageBarType.info : MessageBarType.warning} isMultiline={true} data-sol-notice={notice.ok ? 'ok' : 'error'}>
            {notice.text}
          </MessageBar>
        )}
        {phase === 'done' && hasEnvValues && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline={true} data-sol-env-hint="1">
            Die vollständigen Werte der Umgebungsvariablen stehen nur in dieser Ergebnisliste – im Aktionsprotokoll sind sie bei vielen oder langen Werten
            gekürzt, und gelöschte Solutions verschwinden nach dem Schließen aus der Tabelle. Vor dem Schließen mit „Ergebnisse als CSV“ sichern.
          </MessageBar>
        )}
      </div>
      <DialogFooter>
        {(phase === 'check' || phase === 'confirm') && (
          <PrimaryButton text={runLabel} iconProps={{ iconName: runnable.length || !goneOnly.length ? 'Delete' : 'Sync' }} disabled={!canRun} data-sol-run="1"
            onClick={() => { run().catch(() => setPhase('done')); }} title={runTitle} />
        )}
        {phase === 'running' && <DefaultButton text="Nach dieser Solution anhalten" iconProps={{ iconName: 'Stop' }} onClick={() => { stopRef.current = true; }} />}
        {phase !== 'running' && results.length > 0 && (
          <DefaultButton text="Ergebnisse als CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportResults} data-sol-results-csv="1" />
        )}
        {phase !== 'running' && <DefaultButton text={phase === 'done' ? 'Schließen' : 'Abbrechen'} onClick={() => { closedRef.current = true; props.onClose(changed); }} />}
      </DialogFooter>
    </Dialog>
  );
};
