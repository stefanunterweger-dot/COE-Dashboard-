import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { DefaultButton } from '@fluentui/react/lib/Button';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { IColumn, SortTable, Tile } from './CopilotCreditsView';
import { EMPTY_STATE_LABEL, EmptyState, IEmptyEnv, IEmptyEnvData, loadEmptyEnvironments } from '../models/emptyEnvironments';
import { DataverseService } from '../services/DataverseService';
import { downloadText, formatDate, formatNumber } from '../utils/format';

/**
 * „Leere Environments“ (Knopf in der Tabelle Environments): Environments ohne Apps, Flows, Agents, Desktop Flows und
 * Power Pages – Kandidaten zum Aufräumen. Löschen geschieht nur über das geöffnete Environment (vorhandene Aktion mit Bestätigung).
 */
export interface IEmptyEnvironmentsViewProps {
  service: DataverseService;
  reloadKey: string;
  inactiveMonths: number;
  onOpen: (logicalName: string, id: string) => void;
  onBack: () => void;
}

const STATE_TONE: { [s in EmptyState]: 'danger' | 'warning' | 'neutral' } = { candidate: 'danger', young: 'neutral', active: 'warning', unknownActivity: 'neutral' };
const STATE_ORDER: EmptyState[] = ['candidate', 'unknownActivity', 'active', 'young'];
const PAGE = 300;

function mb(v: number | undefined): string {
  if (v === undefined) {
    return '';
  }
  return v >= 1024 ? `${formatNumber(Math.round(v / 102.4) / 10)} GB` : `${formatNumber(Math.round(v))} MB`;
}

export const EmptyEnvironmentsView: React.FC<IEmptyEnvironmentsViewProps> = props => {
  const [data, setData] = React.useState<IEmptyEnvData | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [progress, setProgress] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [q, setQ] = React.useState<string>('');
  const [state, setState] = React.useState<'all' | EmptyState>('candidate');
  const [limit, setLimit] = React.useState<number>(PAGE);
  const [tick, setTick] = React.useState<number>(0);

  React.useEffect(() => {
    const stop = { stopped: false };
    setError('');
    setData(undefined);
    loadEmptyEnvironments(props.service, props.inactiveMonths, t => { if (!stop.stopped) { setProgress(t); } }, stop).then(
      d => { if (!stop.stopped) { setData(d); setProgress(''); } },
      (e: unknown) => { if (!stop.stopped) { setError(e instanceof Error ? e.message : String(e)); setProgress(''); } }
    );
    // Ansicht verlassen oder neu prüfen: keine weiteren Abfragen des alten Laufs
    return () => { stop.stopped = true; };
  }, [props.service, props.reloadKey, props.inactiveMonths, tick]);

  React.useEffect(() => {
    const t = window.setTimeout(() => setQ(search.trim().toLowerCase()), 250);
    return () => window.clearTimeout(t);
  }, [search]);
  React.useEffect(() => { setLimit(PAGE); }, [q, state]);

  const items = data ? data.items : [];
  const count = (s: EmptyState): number => items.filter(i => i.state === s).length;
  const visible = React.useMemo(() => items.filter(i => (state === 'all' || i.state === state)
    && (!q || `${i.name} ${i.envId} ${i.type} ${i.maker}`.toLowerCase().indexOf(q) >= 0)), [items, state, q]);
  const withData = items.filter(i => (i.storageMb || 0) > 0).length;

  const exportCsv = (): void => {
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = ['Environment;ID;Typ;Ersteller;Erstellt;Letzte Aktivität;Dataverse-Speicher (MB);Einstufung'].concat(visible.map(i => [
      i.name, i.envId, i.type, i.maker, i.created ? formatDate(new Date(i.created)) : '', i.lastActivity ? formatDate(new Date(i.lastActivity)) : '',
      i.storageMb === undefined ? '' : String(Math.round(i.storageMb)), EMPTY_STATE_LABEL[i.state]
    ].map(esc).join(';')));
    downloadText(`Leere_Environments_${new Date().toISOString().slice(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const cols: IColumn<IEmptyEnv>[] = [
    { key: 'name', label: 'Environment', sort: i => i.name.toLowerCase(), render: i => <span className={styles.ulUser}><b>{i.name}</b><span className={styles.ccSub}>{i.envId}</span></span> },
    { key: 'type', label: 'Typ', sort: i => i.type.toLowerCase(), render: i => i.type || <span className={styles.muted}>–</span> },
    { key: 'maker', label: 'Ersteller', sort: i => i.maker.toLowerCase(), render: i => i.maker || <span className={styles.muted}>–</span> },
    { key: 'created', label: 'Erstellt', sort: i => i.created, render: i => (i.created ? formatDate(new Date(i.created)) : <span className={styles.muted}>–</span>) },
    { key: 'last', label: 'Letzte Aktivität', sort: i => i.lastActivity, render: i => (i.lastActivity ? formatDate(new Date(i.lastActivity)) : <span className={styles.muted}>unbekannt</span>) },
    {
      key: 'storage', label: 'Dataverse-Speicher', numeric: true, sort: i => (i.storageMb === undefined ? -1 : i.storageMb),
      render: i => (i.storageMb === undefined ? <span className={styles.muted} title="Im CoE kein Kapazitäts-Eintrag für dieses Environment">unbekannt</span>
        : i.storageMb > 0 ? <span title="Dataverse belegt Speicher – das Environment kann eigene Tabellen und Daten enthalten, die das CoE nicht zählt. Vor dem Löschen prüfen.">
          <Icon iconName="Warning" /> {mb(i.storageMb)}</span> : '0 MB')
    },
    { key: 'state', label: 'Einstufung', sort: i => STATE_ORDER.indexOf(i.state), render: i => <Pill tone={STATE_TONE[i.state]}>{EMPTY_STATE_LABEL[i.state]}</Pill> }
  ];

  return (
    <div className={styles.ov} data-empty-envs="1">
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="Globe" /> Environments · Daten aus dem CoE</div>
          <div className={styles.secHeroTitle}>Leere Environments</div>
          <div className={styles.ovHeroLabel}>
            Environments ohne Apps, Flows, Agents, Desktop Flows und Power Pages. „Leer und inaktiv“ heißt zusätzlich: älter als {props.inactiveMonths} Monate
            und seither keine Aktivität. Default- und Teams-Environments sind ausgenommen. Gelöscht wird nichts automatisch – Zeile anklicken,
            das Environment prüfen und dort bei Bedarf löschen.
          </div>
          <div className={styles.ovHeroChips}>
            <button type="button" className={styles.ovHeroChip} onClick={props.onBack} data-empty-back="1"><Icon iconName="Back" /> Zurück zu allen Environments</button>
            <button type="button" className={styles.ovHeroChip} onClick={() => setTick(t => t + 1)} disabled={!data && !error}><Icon iconName="Refresh" /> Neu prüfen</button>
            {data && <span className={styles.ccStamp}>Stand: {formatDate(data.loadedAt, true)}</span>}
          </div>
        </div>
      </section>
      {error && (
        <div className={styles.accessNotice} role="alert">
          <span className={styles.accessIcon}><Icon iconName="Warning" /></span>
          <div className={styles.ccNoticeText}><strong>Leere Environments konnten nicht ermittelt werden</strong><span>{error}</span></div>
        </div>
      )}
      {!data && !error && (
        <div className={styles.ovCard}><div className={styles.ccLoading}><span className={styles.skeleton} style={{ width: '40%', height: 14 }} />
          <span className={styles.muted} role="status">{progress || 'Environments werden geprüft …'}</span></div></div>
      )}
      {data && (
        <>
          <div className={styles.ccGrid}>
            <Tile label="Leer und inaktiv" hint={`Kandidaten zum Löschen · von ${formatNumber(data.checked)} geprüften`} icon="Delete"
              tone={count('candidate') ? styles.ovToneCritical : styles.ovToneInfo} value={formatNumber(count('candidate'))}
              active={state === 'candidate'} onClick={() => setState(state === 'candidate' ? 'all' : 'candidate')} />
            <Tile label="Leer, aber aktiv" hint={`Aktivität in den letzten ${props.inactiveMonths} Monaten`} icon="Warning"
              tone={count('active') ? styles.ovToneWarning : styles.ovToneInfo} value={formatNumber(count('active'))}
              active={state === 'active'} onClick={() => setState(state === 'active' ? 'all' : 'active')} />
            <Tile label="Leer, aber jung" hint={`jünger als ${props.inactiveMonths} Monate`} icon="Sprint" tone={styles.ovToneInfo} value={formatNumber(count('young'))}
              active={state === 'young'} onClick={() => setState(state === 'young' ? 'all' : 'young')} />
            <Tile label="Aktivität unbekannt" hint="im CoE keine letzte Aktivität – selbst prüfen" icon="Unknown"
              tone={styles.ovToneInfo} value={formatNumber(count('unknownActivity'))}
              active={state === 'unknownActivity'} onClick={() => setState(state === 'unknownActivity' ? 'all' : 'unknownActivity')} />
            <Tile label="Mit Dataverse-Daten" hint={items.some(i => i.storageMb !== undefined) ? 'belegen Speicher – vor dem Löschen prüfen' : 'Speicher im CoE unbekannt'} icon="Database"
              tone={withData ? styles.ovToneSerious : styles.ovToneInfo} value={items.some(i => i.storageMb !== undefined) || !items.length ? formatNumber(withData) : '–'} />
          </div>
          {(data.warnings.length > 0 || data.unknown > 0 || data.truncated) && (
            <div className={styles.ccWarnings}>
              {data.truncated && <div className={styles.muted}><Icon iconName="Info" /> Nicht alle Environments geladen – die Liste ist unvollständig.</div>}
              {data.unknown > 0 && <div className={styles.muted}><Icon iconName="Info" /> {formatNumber(data.unknown)} Environments konnten nicht sicher geprüft werden und fehlen in der Liste.</div>}
              {data.warnings.map((w, i) => <div key={i} className={styles.muted}><Icon iconName="Info" /> {w}</div>)}
            </div>
          )}
          <section className={styles.ovCard}>
            <div className={styles.toolbar}>
              <SearchBox placeholder="Environment, Typ oder Ersteller" value={search} onChange={(_e, v) => setSearch(v || '')} styles={{ root: { width: 280, borderRadius: 6 } }} />
              <div className={styles.ccSegments} role="group" aria-label="Einstufung">
                {(['all', 'candidate', 'unknownActivity', 'active', 'young'] as ('all' | EmptyState)[]).map(s => (
                  <button key={s} type="button" className={`${styles.ccSegment} ${state === s ? styles.ccSegmentActive : ''}`} aria-pressed={state === s} onClick={() => setState(s)}>
                    {s === 'all' ? 'Alle leeren' : EMPTY_STATE_LABEL[s]} <span className={styles.ccSegmentCount}>{formatNumber(s === 'all' ? items.length : count(s))}</span>
                  </button>
                ))}
              </div>
              <span className={`${styles.resultBadge} ${visible.length !== items.length ? styles.resultBadgeActive : ''}`} role="status" aria-live="polite">
                <strong>{formatNumber(visible.length)}</strong>{visible.length !== items.length ? ` von ${formatNumber(items.length)}` : ''} Environments
              </span>
              <span className={styles.grow} />
              <DefaultButton text="CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!visible.length} />
            </div>
            <SortTable<IEmptyEnv>
              columns={cols}
              rows={visible}
              rowKey={i => i.id}
              initial={{ key: 'last', desc: false }}
              empty={items.length ? 'Keine Environments für diesen Filter.' : 'Kein leeres Environment gefunden.'}
              onRow={i => props.onOpen('admin_environment', i.id)}
              limit={limit}
            />
            {visible.length > limit && (
              <div className={styles.ccFoot}><span>{formatNumber(limit)} von {formatNumber(visible.length)} angezeigt.</span>
                <button type="button" className={styles.textButton} onClick={() => setLimit(limit + PAGE)}>Weitere anzeigen</button></div>
            )}
            <div className={styles.ccFoot}>
              Gezählt werden nur Ressourcen, die das CoE kennt (auch Microsoft-Standard-Apps – ein Environment mit Dynamics-Apps ist nicht leer). Eigene Dataverse-Tabellen, Daten,
              Copilot-Studio-Inhalte außerhalb von Agents oder Model-driven Apps ohne CoE-Eintrag werden nicht erkannt – deshalb vor dem Löschen
              das Environment öffnen und mit dem Ersteller sprechen. Gelöschte Environments lassen sich 7 Tage lang wiederherstellen.
            </div>
          </section>
        </>
      )}
    </div>
  );
};
