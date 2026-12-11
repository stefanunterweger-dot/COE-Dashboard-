import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { DefaultButton } from '@fluentui/react/lib/Button';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { IColumn, SortTable, Tile } from './CopilotCreditsView';
import { AGENT_STATE_LABEL, AgentState, IAgentUsageData, IAgentUsageRow, loadAgentUsage } from '../models/agentUsage';
import { DataverseService } from '../services/DataverseService';
import { PowerPlatformApiService } from '../services/PowerPlatformApiService';
import { downloadText, formatDate, formatNumber } from '../utils/format';

/**
 * „Agents ohne Nutzung“ (Knopf in der Tabelle Agents): Unterhaltungen je Agent aus dem CoE, Copilot Credits je Agent live.
 */
export interface IUnusedAgentsViewProps {
  service: DataverseService;
  /** Power Platform API für Credits je Agent (undefined = Copilot-Credits-Bereich ausgeschaltet) */
  ppApi?: PowerPlatformApiService;
  reloadKey: string;
  onOpen: (logicalName: string, id: string) => void;
  onBack: () => void;
}

const STATE_TONE: { [s in AgentState]: 'danger' | 'success' | 'neutral' | 'info' } = { unused: 'danger', used: 'success', young: 'info', unknown: 'neutral' };
const STATE_ORDER: AgentState[] = ['unused', 'unknown', 'young', 'used'];
const PAGE = 300;

function credits(v: number): string {
  return formatNumber(Math.round(v * 10) / 10);
}

export const UnusedAgentsView: React.FC<IUnusedAgentsViewProps> = props => {
  const [days, setDays] = React.useState<number>(90);
  const [data, setData] = React.useState<IAgentUsageData | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [progress, setProgress] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [q, setQ] = React.useState<string>('');
  const [state, setState] = React.useState<'all' | AgentState>('unused');
  const [limit, setLimit] = React.useState<number>(PAGE);
  const [tick, setTick] = React.useState<number>(0);
  const loading = !data && !error;

  React.useEffect(() => {
    const stop = { stopped: false };
    setError('');
    setData(undefined);
    loadAgentUsage(props.service, props.ppApi, days, t => { if (!stop.stopped) { setProgress(t); } }, stop).then(
      d => { if (!stop.stopped) { setData(d); setProgress(''); } },
      (e: unknown) => { if (!stop.stopped) { setError(e instanceof Error ? e.message : String(e)); setProgress(''); } }
    );
    // Ansicht verlassen, Zeitraum gewechselt oder neu prüfen: keine weiteren Abfragen des alten Laufs
    return () => { stop.stopped = true; };
  }, [props.service, props.ppApi, props.reloadKey, days, tick]);

  React.useEffect(() => {
    const t = window.setTimeout(() => setQ(search.trim().toLowerCase()), 250);
    return () => window.clearTimeout(t);
  }, [search]);
  React.useEffect(() => { setLimit(PAGE); }, [q, state, days]);

  const rows = data ? data.rows : [];
  const counts = React.useMemo(() => {
    const c: { [s in AgentState]: number } = { unused: 0, used: 0, young: 0, unknown: 0 };
    rows.forEach(r => { c[r.state]++; });
    return c;
  }, [rows]);
  const visible = React.useMemo(() => rows.filter(r => (state === 'all' || r.state === state)
    && (!q || `${r.name} ${r.environment} ${r.owner} ${r.status}`.toLowerCase().indexOf(q) >= 0)), [rows, state, q]);

  const exportCsv = (): void => {
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = [`Agent;Environment;Besitzer;Status;Erstellt;Letzte Unterhaltung;Unterhaltungen (${days} Tage);Copilot Credits (Monat);Einstufung`].concat(visible.map(r => [
      r.name, r.environment, r.owner, r.status, r.created ? formatDate(new Date(r.created)) : '', r.lastConversation ? formatDate(new Date(r.lastConversation)) : '',
      r.conversations === undefined ? '' : String(r.conversations), r.credits === undefined ? '' : String(Math.round(r.credits * 10) / 10), AGENT_STATE_LABEL[r.state]
    ].map(esc).join(';')));
    downloadText(`Agents_ohne_Nutzung_${new Date().toISOString().slice(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const dash = <span className={styles.muted}>–</span>;
  const cols: IColumn<IAgentUsageRow>[] = [
    { key: 'name', label: 'Agent', sort: r => r.name.toLowerCase(), render: r => <b>{r.name}</b> },
    { key: 'env', label: 'Environment', sort: r => r.environment.toLowerCase(), render: r => r.environment || dash },
    { key: 'owner', label: 'Besitzer', sort: r => r.owner.toLowerCase(), render: r => r.owner || dash },
    { key: 'status', label: 'Status', sort: r => r.status.toLowerCase(), render: r => r.status || dash },
    { key: 'created', label: 'Erstellt', sort: r => r.created, render: r => (r.created ? formatDate(new Date(r.created)) : dash) },
    { key: 'last', label: 'Letzte Unterhaltung', sort: r => r.lastConversation, render: r => (r.lastConversation ? formatDate(new Date(r.lastConversation)) : <span className={styles.muted}>{data && data.usageTable ? 'keine' : '–'}</span>) },
    { key: 'conv', label: `Unterhaltungen (${days} Tage)`, numeric: true, sort: r => (r.conversations === undefined ? -1 : r.conversations), render: r => (r.conversations === undefined ? dash : r.conversations ? formatNumber(r.conversations) : <span className={styles.muted}>0</span>) },
    { key: 'credits', label: 'Credits (Monat)', numeric: true, sort: r => (r.credits === undefined ? -1 : r.credits), render: r => (r.credits === undefined ? dash : r.credits ? credits(r.credits) : <span className={styles.muted}>0</span>) },
    { key: 'state', label: 'Einstufung', sort: r => STATE_ORDER.indexOf(r.state), render: r => <Pill tone={STATE_TONE[r.state]}>{AGENT_STATE_LABEL[r.state]}</Pill> }
  ];

  return (
    <div className={styles.ov} data-unused-agents="1">
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="Robot" /> Agents · Nutzung aus dem CoE{props.ppApi ? ' · Copilot Credits live' : ''}</div>
          <div className={styles.secHeroTitle}>Agents ohne Nutzung</div>
          <div className={styles.ovHeroLabel}>
            Copilot-Studio-Agents ohne Unterhaltung im gewählten Zeitraum und ohne Copilot-Credits-Verbrauch im laufenden Monat.
            Agents, die erst im Zeitraum erstellt wurden, gelten als „Neu“. Kandidaten zum Nachfragen oder Aufräumen – Zeile anklicken, um den Agent zu öffnen.
          </div>
          <div className={styles.ovHeroChips}>
            <button type="button" className={styles.ovHeroChip} onClick={props.onBack} data-agents-back="1"><Icon iconName="Back" /> Zurück zu allen Agents</button>
            {[30, 60, 90, 180].map(d => (
              <button key={d} type="button" className={`${styles.ovHeroChip} ${days === d ? styles.loDayActive : ''}`} aria-pressed={days === d} onClick={() => setDays(d)} disabled={loading}>
                {d} Tage
              </button>
            ))}
            <button type="button" className={styles.ovHeroChip} onClick={() => setTick(t => t + 1)} disabled={loading}><Icon iconName="Refresh" /> Neu prüfen</button>
            {data && <span className={styles.ccStamp}>Stand: {formatDate(data.loadedAt, true)}</span>}
          </div>
        </div>
      </section>
      {error && (
        <div className={styles.accessNotice} role="alert">
          <span className={styles.accessIcon}><Icon iconName="Warning" /></span>
          <div className={styles.ccNoticeText}><strong>Agents konnten nicht ausgewertet werden</strong><span>{error}</span></div>
        </div>
      )}
      {loading && (
        <div className={styles.ovCard}><div className={styles.ccLoading}><span className={styles.skeleton} style={{ width: '40%', height: 14 }} />
          <span className={styles.muted} role="status">{progress || 'Agents werden ausgewertet …'}</span></div></div>
      )}
      {data && (
        <>
          <div className={styles.ccGrid}>
            <Tile label="Ohne Nutzung" hint={`keine Unterhaltung in ${data.days} Tagen · von ${formatNumber(rows.length)} Agents`} icon="Blocked2"
              tone={counts.unused ? styles.ovToneCritical : styles.ovToneInfo} value={data.usageTable ? formatNumber(counts.unused) : '–'}
              active={state === 'unused'} onClick={() => setState(state === 'unused' ? 'all' : 'unused')} />
            <Tile label="Genutzt" hint="Unterhaltungen oder Credits-Verbrauch" icon="CheckMark" tone={styles.ovToneInfo} value={formatNumber(counts.used)}
              active={state === 'used'} onClick={() => setState(state === 'used' ? 'all' : 'used')} />
            <Tile label="Neu" hint={`erstellt in den letzten ${data.days} Tagen`} icon="Sprint" tone={styles.ovToneInfo} value={formatNumber(counts.young)}
              active={state === 'young'} onClick={() => setState(state === 'young' ? 'all' : 'young')} />
            <Tile label="Copilot Credits" hint={data.creditsLoaded ? 'Verbrauch aller Agents im laufenden Monat' : 'nicht ermittelt'} icon="Money"
              tone={styles.ovToneInfo} value={data.creditsLoaded ? credits(data.creditsTotal) : '–'} />
          </div>
          {(data.warnings.length > 0 || data.truncated || counts.unknown > 0) && (
            <div className={styles.ccWarnings}>
              {data.truncated && <div className={styles.muted}><Icon iconName="Info" /> Nicht alle Agents geladen – die Liste ist unvollständig.</div>}
              {counts.unknown > 0 && data.usageTable && <div className={styles.muted}><Icon iconName="Info" /> {formatNumber(counts.unknown)} Agents konnten nicht geprüft werden („Nicht prüfbar“).</div>}
              {data.warnings.map((w, i) => <div key={i} className={styles.muted}><Icon iconName="Info" /> {w}</div>)}
            </div>
          )}
          <section className={styles.ovCard}>
            <div className={styles.toolbar}>
              <SearchBox placeholder="Agent, Environment oder Besitzer" value={search} onChange={(_e, v) => setSearch(v || '')} styles={{ root: { width: 280, borderRadius: 6 } }} />
              <div className={styles.ccSegments} role="group" aria-label="Einstufung">
                {(['all', 'unused', 'used', 'young', 'unknown'] as ('all' | AgentState)[]).filter(s => s !== 'unknown' || counts.unknown > 0).map(s => (
                  <button key={s} type="button" className={`${styles.ccSegment} ${state === s ? styles.ccSegmentActive : ''}`} aria-pressed={state === s} onClick={() => setState(s)}>
                    {s === 'all' ? 'Alle' : AGENT_STATE_LABEL[s]} <span className={styles.ccSegmentCount}>{formatNumber(s === 'all' ? rows.length : counts[s])}</span>
                  </button>
                ))}
              </div>
              <span className={`${styles.resultBadge} ${visible.length !== rows.length ? styles.resultBadgeActive : ''}`} role="status" aria-live="polite">
                <strong>{formatNumber(visible.length)}</strong>{visible.length !== rows.length ? ` von ${formatNumber(rows.length)}` : ''} Agents
              </span>
              <span className={styles.grow} />
              <DefaultButton text="CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!visible.length} />
            </div>
            <SortTable<IAgentUsageRow>
              columns={cols}
              rows={visible}
              rowKey={r => r.id}
              initial={{ key: 'created', desc: false }}
              empty={rows.length ? 'Keine Agents für diesen Filter.' : 'Keine Agents im CoE.'}
              onRow={r => props.onOpen('admin_pva', r.id)}
              limit={limit}
            />
            {visible.length > limit && (
              <div className={styles.ccFoot}><span>{formatNumber(limit)} von {formatNumber(visible.length)} angezeigt.</span>
                <button type="button" className={styles.textButton} onClick={() => setLimit(limit + PAGE)}>Weitere anzeigen</button></div>
            )}
            <div className={styles.ccFoot}>
              Unterhaltungen laut CoE-Tabelle „PVA Bot Usage“ (täglich vom CoE gesammelt). Copilot Credits je Agent kommen aus der Power Platform API
              (laufender Monat). Agents in Teams oder mit nur internen Tests können ohne Unterhaltungen erscheinen – vor dem Löschen beim Besitzer nachfragen.
            </div>
          </section>
        </>
      )}
    </div>
  );
};
