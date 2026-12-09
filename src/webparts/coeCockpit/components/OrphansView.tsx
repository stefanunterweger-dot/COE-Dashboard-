import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { ChoiceGroup } from '@fluentui/react/lib/ChoiceGroup';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ProgressIndicator } from '@fluentui/react/lib/ProgressIndicator';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { IColumn, SortTable, Tile } from './CopilotCreditsView';
import { IPickedPerson, PersonPicker } from './PersonPicker';
import { ACTION_HINT, ActionCode, deleteBlocked, hasOpenRequest, IActionItem, IActionRequest, isFlowOn, isQuarantined, resourceOf, solutionDeleteBlocked } from '../models/actions';
import { IOrphan, IOrphanData, loadOrphans } from '../models/orphans';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionError, DirectActionService } from '../services/DirectActionService';
import { downloadText, formatDate, formatNumber } from '../utils/format';

/**
 * „Verwaiste Ressourcen“ (Auswertungen): Apps und Flows, deren Besitzer laut CoE nicht mehr im Unternehmen ist, und
 * nicht verwaltete Solutions ausgeschiedener Ersteller – gruppiert nach ehemaligem Besitzer, filterbar nach Environment.
 * Mitglieder der Admin-Gruppe mit aktiver Rolle bearbeiten ausgewählte Ressourcen gesammelt: neu zuweisen, deaktivieren
 * (App in Quarantäne, Flow ausschalten) oder löschen (Solutions über den Flow) – jede Aktion im Aktionsprotokoll.
 */
export interface IOrphansViewProps {
  service: DataverseService;
  maxRecords: number;
  reloadKey: string;
  /** Darf neu zuweisen (Gruppe + aktive Rolle + Aktionsliste) */
  canAct: boolean;
  /** Warum nicht (Hinweis für alle anderen) */
  actHint: string;
  actions: ActionService | undefined;
  direct: DirectActionService;
  requestedBy: string;
  onOpen: (logicalName: string, id: string) => void;
  onActionsChanged: () => void;
  /** Einstellung „Löschen erst nach Quarantäne bzw. Ausschalten“ */
  deleteRequiresStop?: boolean;
  /** Flow ab 1.5.0.0: Solutions samt ungenutzten Komponenten löschen statt nur die Solution */
  purgeFlow?: boolean;
  /** Aktionsprotokoll (für die Sperre gegen doppelte Aufträge) */
  openActions?: IActionItem[];
}

const PAGE = 300;
const MAX_RUN = 100;
type TypeFilter = 'all' | 'app' | 'flow' | 'solution';
type BulkMode = 'setowner' | 'disable' | 'delete';
/** Ergebnis je Eintrag: ok = ausgeführt (bzw. Auftrag angelegt), skipped = übersprungen (z. B. Teil einer Solution) */
interface IRunResult { key: string; ok: boolean; text: string; mode: BulkMode; skipped?: boolean; queued?: boolean }
const MODE_LABEL: { [m in BulkMode]: string } = { setowner: 'Zugewiesen', disable: 'Deaktiviert', delete: 'Gelöscht' };
const TYPE_LABEL: { [t: string]: string } = { app: 'App', flow: 'Flow', solution: 'Solution' };
const TYPE_ICON: { [t: string]: string } = { app: 'AppIconDefault', flow: 'Flow', solution: 'Package' };

export const OrphansView: React.FC<IOrphansViewProps> = props => {
  const [data, setData] = React.useState<IOrphanData | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [loading, setLoading] = React.useState<boolean>(true);
  const [search, setSearch] = React.useState<string>('');
  const [type, setType] = React.useState<TypeFilter>('all');
  const [owner, setOwner] = React.useState<string>('');
  const [envFilter, setEnvFilter] = React.useState<string>('');
  const [quick, setQuick] = React.useState<'' | 'solution' | 'active'>('');
  const [selected, setSelected] = React.useState<{ [key: string]: true }>({});
  const [done, setDone] = React.useState<{ [key: string]: IRunResult }>({});
  const [limit, setLimit] = React.useState<number>(PAGE);
  const [dialog, setDialog] = React.useState<BulkMode | undefined>(undefined);
  /** Beim Öffnen festgehaltener Durchlauf (die Auswahl schrumpft während der Bearbeitung) */
  const [batch, setBatch] = React.useState<{ items: IOrphan[]; total: number }>({ items: [], total: 0 });

  const load = (): void => {
    setLoading(true);
    setError('');
    loadOrphans(props.service, props.maxRecords).then(
      d => {
        setData(d);
        // Filter auf ein Environment bzw. eine Person, die es nach dem Neuladen nicht mehr gibt, aufheben
        setEnvFilter(f => (f && !d.items.some(i => i.environmentId === f) ? '' : f));
        setOwner(o => (o && !d.items.some(i => (i.ownerId || '—') === o) ? '' : o));
        setLoading(false);
      },
      (e: unknown) => { setError(e instanceof Error ? e.message : String(e)); setLoading(false); }
    );
  };
  React.useEffect(() => { load(); }, [props.service, props.reloadKey]);
  React.useEffect(() => { setLimit(PAGE); }, [search, type, owner, quick, envFilter]);

  const items = React.useMemo(() => (data ? data.items : []), [data]);
  const q = search.trim().toLowerCase();
  // Suchtext je Eintrag einmal vorbereiten; Filter nur neu rechnen, wenn sich Daten oder Filter ändern (nicht bei jedem Häkchen)
  const haystack = React.useMemo(() => items.map(i => `${i.name} ${i.environment} ${i.ownerName}`.toLowerCase()), [items]);
  const visible = React.useMemo(() => items.filter((i, n) => (type === 'all' || i.type === type)
    && (!owner || (i.ownerId || '—') === owner)
    && (!envFilter || i.environmentId === envFilter)
    && (quick !== 'solution' || i.inSolution === true)
    && (quick !== 'active' || (i.type === 'flow' && /aktiv/i.test(i.state)))
    && (!q || haystack[n].indexOf(q) >= 0)), [items, haystack, type, owner, envFilter, quick, q]);
  /** Gelöscht (bzw. als Lösch-Auftrag an den Flow übergeben) oder neu zugewiesen (nicht mehr verwaist) – nicht mehr auswählbar */
  const gone = (i: IOrphan): boolean => !!done[i.key] && done[i.key].ok && (done[i.key].mode === 'delete' || done[i.key].mode === 'setowner');
  const selectable = (i: IOrphan): boolean => props.canAct && !i.blocked && !gone(i);
  // Nur sichtbare Einträge: was ein Filter ausblendet, bleibt zwar ausgewählt, wird aber nicht bearbeitet
  const selectedItems = visible.filter(i => selected[i.key] && selectable(i));
  const allVisibleSelected = visible.filter(selectable).length > 0 && visible.filter(selectable).every(i => selected[i.key]);

  // Ehemalige Besitzer
  interface IOwnerRow { id: string; name: string; apps: number; flows: number; solutions: number }
  const { owners, envCounts } = React.useMemo(() => {
    const ownerRows: IOwnerRow[] = [];
    const byOwner: { [id: string]: IOwnerRow } = {};
    // Environments (Filter)
    const counts: { [id: string]: { name: string; n: number } } = {};
    items.forEach(i => {
      const id = i.ownerId || '—';
      if (!byOwner[id]) {
        byOwner[id] = { id, name: i.ownerName, apps: 0, flows: 0, solutions: 0 };
        ownerRows.push(byOwner[id]);
      }
      if (i.type === 'app') { byOwner[id].apps++; } else if (i.type === 'flow') { byOwner[id].flows++; } else { byOwner[id].solutions++; }
      const env = i.environmentId || '';
      if (!counts[env]) {
        counts[env] = { name: i.environment || '(ohne Environment)', n: 0 };
      }
      counts[env].n++;
    });
    return { owners: ownerRows, envCounts: counts };
  }, [items]);
  const envIds = Object.keys(envCounts).filter(id => !!id);
  const envOptions: IDropdownOption[] = [{ key: '', text: `Alle Environments (${formatNumber(envIds.length)})` }].concat(
    envIds
      .sort((a, b) => envCounts[a].name.localeCompare(envCounts[b].name, 'de'))
      .map(id => ({ key: id, text: `${envCounts[id].name} (${formatNumber(envCounts[id].n)})` })));

  const toggleAll = (): void => {
    setSelected(prev => {
      const next = { ...prev };
      visible.filter(selectable).forEach(i => {
        if (allVisibleSelected) { delete next[i.key]; } else { next[i.key] = true; }
      });
      return next;
    });
  };

  /** Ohne Datum: Apps „nie“ gestartet; bei Flows und Solutions fehlt nur die Angabe im CoE („unbekannt“ – nicht „nie genutzt“) */
  const noDate = (i: IOrphan): string => (i.type === 'app' ? 'nie' : 'unbekannt');

  const exportCsv = (): void => {
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = ['Typ;Name;Environment;Ehemaliger Besitzer;Zuletzt;In Solution;Status;Ergebnis'].concat(visible.map(i => [
      TYPE_LABEL[i.type], i.name, i.environment, i.ownerName, i.last ? formatDate(new Date(i.last)) : noDate(i),
      i.inSolution === undefined ? '' : i.inSolution ? 'Ja' : 'Nein', i.state, done[i.key] ? done[i.key].text : ''
    ].map(esc).join(';')));
    downloadText(`Verwaiste Ressourcen_${new Date().toISOString().slice(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const cols: IColumn<IOrphan>[] = ([] as IColumn<IOrphan>[]).concat(props.canAct ? [{
    key: 'sel', label: '', sort: (i: IOrphan) => (selected[i.key] ? 0 : 1),
    render: (i: IOrphan) => (
      <input type="checkbox" aria-label={`${i.name} auswählen`} disabled={!selectable(i)} checked={!!selected[i.key]} title={i.blocked}
        onClick={e => e.stopPropagation()}
        onChange={() => setSelected(prev => { const n = { ...prev }; if (n[i.key]) { delete n[i.key]; } else { n[i.key] = true; } return n; })} />
    )
  }] : []).concat([
    { key: 'type', label: 'Typ', sort: i => i.type, render: i => <span className={styles.ulSku}><Icon iconName={TYPE_ICON[i.type]} />{TYPE_LABEL[i.type]}</span> },
    {
      key: 'name', label: 'Name', sort: i => i.name.toLowerCase(),
      render: i => <button type="button" className={styles.linkButton} onClick={e => { e.stopPropagation(); props.onOpen(i.logicalName, i.key.split(':')[1]); }}>{i.name || '(ohne Namen)'}</button>
    },
    { key: 'env', label: 'Environment', sort: i => i.environment.toLowerCase(), render: i => i.environment || <span className={styles.muted}>–</span> },
    { key: 'owner', label: 'Ehemaliger Besitzer', sort: i => i.ownerName.toLowerCase(), render: i => i.ownerName },
    {
      key: 'last', label: 'Zuletzt gestartet / gelaufen / geändert', sort: i => i.last,
      render: i => (i.last ? <span title={i.lastWhat} data-orph-last={i.lastWhat ? i.lastWhat.split(' ')[1] : undefined}>{formatDate(new Date(i.last))}</span>
        : <span className={styles.muted} data-orph-nodate={noDate(i)}>{noDate(i)}</span>)
    },
    {
      key: 'flags', label: 'Hinweis', sort: i => `${i.inSolution ? 1 : 0}${i.state}`,
      render: i => (
        <span className={styles.ulChips}>
          {i.inSolution && <Pill tone="warning" title="Teil einer Solution – Besitzerwechsel kann scheitern (dann im Environment über die Solution)">In Solution</Pill>}
          {i.type === 'flow' && i.state && <Pill tone={/aktiv/i.test(i.state) ? 'info' : /gesperrt/i.test(i.state) ? 'danger' : 'neutral'}>{i.state}</Pill>}
          {i.type === 'app' && isQuarantined(i.record) && <Pill tone="neutral">In Quarantäne</Pill>}
        </span>
      )
    },
    {
      key: 'result', label: 'Ergebnis', sort: i => (done[i.key] ? (done[i.key].ok ? 0 : done[i.key].skipped ? 1 : 2) : 3),
      render: i => {
        const d = done[i.key];
        if (!d) {
          return <span className={styles.muted}>–</span>;
        }
        const label = d.ok ? (d.queued ? 'Auftrag an den Flow' : MODE_LABEL[d.mode]) : d.skipped ? 'Übersprungen' : 'Fehler';
        return <Pill tone={d.ok ? 'success' : d.skipped ? 'warning' : 'danger'} title={d.text}>{label}</Pill>;
      }
    }
  ]);

  const ownerCols: IColumn<IOwnerRow>[] = [
    { key: 'name', label: 'Ehemaliger Besitzer', sort: o => o.name.toLowerCase(), render: o => <span className={styles.ulSku}><Icon iconName={owner === o.id ? 'CheckboxComposite' : 'Checkbox'} /><b>{o.name}</b></span> },
    { key: 'apps', label: 'Apps', numeric: true, sort: o => o.apps, render: o => formatNumber(o.apps) },
    { key: 'flows', label: 'Flows', numeric: true, sort: o => o.flows, render: o => formatNumber(o.flows) },
    { key: 'solutions', label: 'Solutions', numeric: true, sort: o => o.solutions, render: o => formatNumber(o.solutions) },
    { key: 'sum', label: 'Gesamt', numeric: true, sort: o => o.apps + o.flows + o.solutions, render: o => <b>{formatNumber(o.apps + o.flows + o.solutions)}</b> }
  ];

  const apps = items.filter(i => i.type === 'app').length;
  const flows = items.filter(i => i.type === 'flow').length;
  const solutionCount = items.filter(i => i.type === 'solution').length;
  const inSolution = items.filter(i => i.inSolution === true).length;
  const activeFlows = items.filter(i => i.type === 'flow' && /aktiv/i.test(i.state)).length;
  const narrowed = visible.length !== items.length;
  const openBulk = (mode: BulkMode): void => {
    // Was sich bearbeiten lässt, zuerst – übersprungene Einträge füllen nur freie Plätze (sonst blockieren sie jeden Durchlauf)
    const stop = !!props.deleteRequiresStop;
    const doable = selectedItems.filter(i => !!planFor(mode, i, stop, props.openActions).code);
    const skip = selectedItems.filter(i => !planFor(mode, i, stop, props.openActions).code);
    setBatch({ items: doable.concat(skip).slice(0, MAX_RUN), total: selectedItems.length });
    setDialog(mode);
  };

  return (
    <div className={styles.ov}>
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="UserRemove" /> Aus dem CoE</div>
          <div className={styles.secHeroTitle}>Verwaiste Ressourcen</div>
          <div className={styles.ovHeroLabel}>
            Apps und Flows, deren Besitzer nicht mehr im Unternehmen ist, und Solutions ausgeschiedener Ersteller. Wählen und einer neuen Person
            zuweisen, deaktivieren oder löschen – das Cockpit führt das direkt aus und vermerkt jede Aktion im Aktionsprotokoll.
          </div>
          <div className={styles.ovHeroChips}>
            <button type="button" className={styles.ovHeroChip} onClick={load} disabled={loading}><Icon iconName="Refresh" /> {loading ? 'Lädt …' : 'Aktualisieren'}</button>
            {data && <span className={styles.ccStamp}>Stand: {formatDate(data.loadedAt, true)}</span>}
          </div>
        </div>
      </section>
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>Verwaiste Ressourcen konnten nicht geladen werden: {error}</MessageBar>}
      {loading && !data && <div className={styles.ovCard}><div className={styles.ccLoading}><span className={styles.skeleton} style={{ width: '40%', height: 14 }} /><span className={styles.muted}>Wird aus dem CoE geladen …</span></div></div>}
      {data && (
        <>
          <div className={styles.ccGrid}>
            <Tile label="Verwaiste Apps" hint="Besitzer nicht mehr im Unternehmen" icon="AppIconDefault" tone={apps ? styles.ovToneWarning : styles.ovToneInfo} value={formatNumber(apps)}
              active={type === 'app'} onClick={() => setType(type === 'app' ? 'all' : 'app')} />
            <Tile label="Verwaiste Flows" hint="laufen mit den Verbindungen des alten Besitzers" icon="Flow" tone={flows ? styles.ovToneWarning : styles.ovToneInfo} value={formatNumber(flows)}
              active={type === 'flow'} onClick={() => setType(type === 'flow' ? 'all' : 'flow')} />
            <Tile label="Davon Flows aktiv" hint="brechen ab, sobald Verbindungen ablaufen" icon="Play" tone={activeFlows ? styles.ovToneCritical : styles.ovToneInfo} value={formatNumber(activeFlows)}
              active={quick === 'active'} onClick={() => setQuick(quick === 'active' ? '' : 'active')} />
            <Tile label="In Solutions" hint="Besitzerwechsel über die Solution" icon="Package" tone={styles.ovToneInfo} value={formatNumber(inSolution)}
              active={quick === 'solution'} onClick={() => setQuick(quick === 'solution' ? '' : 'solution')} />
            <Tile label="Verwaiste Solutions" hint="nicht verwaltet, Ersteller ausgeschieden" icon="Package" tone={solutionCount ? styles.ovToneWarning : styles.ovToneInfo}
              value={formatNumber(solutionCount)} active={type === 'solution'} onClick={() => setType(type === 'solution' ? 'all' : 'solution')} />
            <Tile label="Ehemalige Besitzer" hint="Zeile unten anklicken = filtern" icon="People" tone={styles.ovToneInfo} value={formatNumber(owners.length)} />
          </div>
          {(data.warnings.length > 0 || data.truncated) && (
            <div className={styles.ccWarnings}>
              {data.truncated && <div className={styles.muted}><Icon iconName="Info" /> Sehr viele Einträge – es wurden nur die ersten {formatNumber(props.maxRecords)} je Typ geladen.</div>}
              {data.warnings.map((w, i) => <div key={i} className={styles.muted}><Icon iconName="Info" /> {w}</div>)}
            </div>
          )}

          <section className={styles.ovCard}>
            <div className={styles.ulHead}><b>Nach ehemaligem Besitzer</b><span className={styles.muted}>Zeile anklicken = nur diese Person</span></div>
            <SortTable
              columns={ownerCols}
              rows={owners}
              rowKey={o => o.id}
              initial={{ key: 'sum', desc: true }}
              empty="Keine verwaisten Ressourcen – sehr gut."
              onRow={o => setOwner(owner === o.id ? '' : o.id)}
              rowClass={o => (owner === o.id ? styles.ulRowSelected : undefined)}
              limit={12}
            />
            {owners.length > 12 && <div className={styles.ccFoot}><span>Die 12 Personen mit den meisten Ressourcen – alle findest du über die Suche unten.</span></div>}
          </section>

          <section className={styles.ovCard}>
            <div className={styles.toolbar}>
              <SearchBox placeholder="App, Flow, Solution, Environment oder Person" value={search} onChange={(_e, v) => setSearch(v || '')} styles={{ root: { width: 260, borderRadius: 6 } }} />
              <Dropdown
                ariaLabel="Environment"
                placeholder="Alle Environments"
                options={envOptions}
                selectedKey={envFilter}
                onChange={(_e, o) => setEnvFilter(o ? String(o.key) : '')}
                styles={{ root: { width: 260 }, dropdown: { borderRadius: 6 } }}
                data-orphan-env="1"
              />
              <span className={`${styles.resultBadge} ${narrowed ? styles.resultBadgeActive : ''}`} role="status" aria-live="polite">
                {narrowed && <Icon iconName="Filter" />}
                {narrowed ? <><strong>{formatNumber(visible.length)}</strong> von {formatNumber(items.length)} Einträgen</> : <><strong>{formatNumber(items.length)}</strong> Einträge</>}
              </span>
              {(narrowed || !!owner) && (
                <button type="button" className={styles.textButton} onClick={() => { setSearch(''); setType('all'); setOwner(''); setQuick(''); setEnvFilter(''); }}>Filter zurücksetzen</button>
              )}
              <span className={styles.grow} />
              {props.canAct && (
                <>
                  <button type="button" className={styles.textButton} onClick={toggleAll} disabled={!visible.some(selectable)}>
                    {allVisibleSelected ? 'Auswahl aufheben' : `Alle gefilterten auswählen (${formatNumber(Math.min(visible.filter(selectable).length, MAX_RUN))})`}
                  </button>
                  <PrimaryButton
                    text={`Neuen Besitzer zuweisen (${formatNumber(selectedItems.filter(i => i.type !== 'solution').length)})`}
                    iconProps={{ iconName: 'Contact' }}
                    disabled={!selectedItems.some(i => i.type !== 'solution') || !props.actions}
                    onClick={() => openBulk('setowner')}
                  />
                  <DefaultButton
                    text={`Deaktivieren (${formatNumber(selectedItems.filter(i => i.type !== 'solution').length)})`}
                    iconProps={{ iconName: 'Blocked2' }}
                    title="Apps in Quarantäne stellen, Flows ausschalten (Solutions lassen sich nicht deaktivieren)"
                    disabled={!selectedItems.some(i => i.type !== 'solution') || !props.actions}
                    onClick={() => openBulk('disable')}
                  />
                  <DefaultButton
                    text={`Löschen (${formatNumber(selectedItems.length)})`}
                    iconProps={{ iconName: 'Delete' }}
                    title="Apps, Flows und Solutions löschen (nach den Regeln der Einzel-Aktion)"
                    disabled={!selectedItems.length || !props.actions}
                    onClick={() => openBulk('delete')}
                  />
                </>
              )}
              <DefaultButton text="CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!visible.length} />
            </div>
            {!props.canAct && props.actHint && <div className={styles.ccWarnings}><div className={styles.muted}><Icon iconName="Info" /> {props.actHint}</div></div>}
            <SortTable<IOrphan>
              columns={cols}
              rows={visible}
              rowKey={i => i.key}
              initial={{ key: 'last', desc: false }}
              empty={items.length ? 'Keine Einträge für diesen Filter.' : 'Keine verwaisten Apps, Flows oder Solutions – sehr gut.'}
              limit={limit}
            />
            {visible.length > limit && (
              <div className={styles.ccFoot}>
                <span>{formatNumber(limit)} von {formatNumber(visible.length)} angezeigt.</span>
                <button type="button" className={styles.textButton} onClick={() => setLimit(limit + PAGE)}>Weitere anzeigen</button>
              </div>
            )}
            <div className={styles.ccFoot}>
              Grundlage: CoE-Felder „App is Orphaned“ / „Flow is Orphaned“ bzw. bei Solutions „Account Enabled“ des Erstellers (letzter CoE-Sync).
              Bei Flows wird die neue Person Mitbesitzer – den Ersteller kann Power Automate nicht ändern; danach am besten die Verbindungen des Flows
              auf die neue Person umstellen. Deaktivieren: Apps in Quarantäne, Flows ausschalten. Löschen: nur, was nicht Teil einer Solution ist
              (Solutions: nur nicht verwaltete, über den Flow „CoE Cockpit | Aktion ausführen“).
            </div>
          </section>
        </>
      )}
      {dialog && props.actions && (
        <BulkDialog
          mode={dialog}
          items={batch.items}
          total={batch.total}
          dataverse={props.service}
          actions={props.actions}
          direct={props.direct}
          requestedBy={props.requestedBy}
          deleteRequiresStop={!!props.deleteRequiresStop}
          purgeFlow={!!props.purgeFlow}
          openActions={props.openActions}
          onResult={(r, patch) => {
            setDone(prev => ({ ...prev, [r.key]: r }));
            // Zustand lokal nachführen (Quarantäne/ausgeschaltet) – „Löschen erst nach Quarantäne“ greift so ohne Neuladen
            if (patch) {
              setData(prev => (prev ? { ...prev, items: prev.items.map(i => (i.key === r.key ? { ...i, record: { ...i.record, ...patch }, state: patch.__state ? String(patch.__state) : i.state } : i)) } : prev));
            }
          }}
          onClose={changed => {
            const mode = dialog;
            setDialog(undefined);
            if (changed) {
              // nur erfolgreich bearbeitete Einträge abwählen – fehlgeschlagene, übersprungene und die über dem Limit bleiben ausgewählt
              const processed = batch.items.filter(i => !!done[i.key] && done[i.key].ok && done[i.key].mode === mode).map(i => i.key);
              setSelected(prev => { const n = { ...prev }; processed.forEach(k => { delete n[k]; }); return n; });
              props.onActionsChanged();
            }
          }}
        />
      )}
    </div>
  );
};

/** Was je Eintrag zu tun ist – oder warum er übersprungen wird. */
function planFor(mode: BulkMode, item: IOrphan, deleteRequiresStop: boolean, open?: IActionItem[], purgeFlow?: boolean): { code?: ActionCode; skip?: string; viaFlow?: boolean } {
  const r = item.record;
  const res = resourceOf(item.logicalName, r);
  if (res && hasOpenRequest(open, res.id)) {
    return { skip: 'Für diese Ressource läuft bereits ein Auftrag (Aktionsprotokoll).' };
  }
  if (mode === 'setowner') {
    return item.type === 'solution' ? { skip: 'Solutions haben keinen Besitzer, der sich hier ändern lässt.' } : { code: 'setowner' };
  }
  if (mode === 'disable') {
    if (item.type === 'solution') {
      return { skip: 'Solutions lassen sich nicht deaktivieren – nur löschen.' };
    }
    if (item.type === 'app') {
      return isQuarantined(r) ? { skip: 'Die App ist bereits in Quarantäne.' } : { code: 'quarantine' };
    }
    return isFlowOn(r) ? { code: 'flowoff' } : { skip: 'Der Flow ist bereits ausgeschaltet.' };
  }
  if (item.type === 'solution') {
    const why = solutionDeleteBlocked(r);
    return why ? { skip: why } : { code: purgeFlow ? 'solpurgeflow' : 'soldelete', viaFlow: true };
  }
  const why = deleteBlocked(item.type, r, deleteRequiresStop);
  return why ? { skip: why } : { code: 'delete' };
}

const BULK_TITLE: { [m in BulkMode]: string } = { setowner: 'Neuen Besitzer zuweisen', disable: 'Deaktivieren', delete: 'Löschen' };

/** Sammel-Aktion (zuweisen, deaktivieren, löschen) mit Begründung, Fortschritt und Ergebnisliste. */
const BulkDialog: React.FC<{
  mode: BulkMode; items: IOrphan[]; total: number; dataverse: DataverseService; actions: ActionService; direct: DirectActionService; requestedBy: string;
  deleteRequiresStop: boolean; purgeFlow?: boolean; openActions?: IActionItem[]; onResult: (r: IRunResult, patch?: { [field: string]: unknown }) => void; onClose: (changed: boolean) => void;
}> = props => {
  const { mode } = props;
  const [person, setPerson] = React.useState<IPickedPerson | undefined>(undefined);
  const [reason, setReason] = React.useState<string>(mode === 'setowner' ? 'Besitzer hat das Unternehmen verlassen – Ressource wird übernommen.'
    : mode === 'disable' ? 'Besitzer hat das Unternehmen verlassen – Ressource wird stillgelegt.' : 'Besitzer hat das Unternehmen verlassen – Ressource wird nicht mehr benötigt.');
  const [confirm, setConfirm] = React.useState<string>('');
  const [phase, setPhase] = React.useState<'edit' | 'running' | 'done'>('edit');
  const [progress, setProgress] = React.useState<number>(0);
  const [results, setResults] = React.useState<{ item: IOrphan; ok: boolean; skipped: boolean; text: string }[]>([]);
  const stopRef = React.useRef<boolean>(false);

  /** Solutions: nur der Container (Standard) oder – mit Flow ab 1.5.0.0, ausdrücklich gewählt – samt ungenutzten Komponenten */
  const [solPurge, setSolPurge] = React.useState<boolean>(false);
  // Plan festhalten (das Protokoll ändert sich während des Durchlaufs) – neu nur, wenn die Lösch-Art der Solutions gewechselt wird
  const plans = React.useMemo(() => props.items.map(i => ({ item: i, plan: planFor(mode, i, props.deleteRequiresStop, props.openActions, !!props.purgeFlow && solPurge) })),
    [solPurge]);
  const todo = plans.filter(p => !!p.plan.code);
  const skipped = plans.filter(p => !p.plan.code);
  const count = (t: string): number => todo.filter(p => p.item.type === t).length;

  const run = async (): Promise<void> => {
    setPhase('running');
    stopRef.current = false;
    const out: { item: IOrphan; ok: boolean; skipped: boolean; text: string }[] = [];
    const push = (item: IOrphan, ok: boolean, text: string, extra: { skipped?: boolean; queued?: boolean } = {}, patch?: { [field: string]: unknown }): void => {
      out.push({ item, ok, skipped: !!extra.skipped, text });
      props.onResult({ key: item.key, ok, text, mode, ...extra }, patch);
      setResults(out.slice());
      setProgress(out.length);
    };
    for (let n = 0; n < plans.length && !stopRef.current; n++) {
      const { item, plan } = plans[n];
      if (!plan.code) {
        push(item, false, plan.skip || 'Übersprungen.', { skipped: true });
        continue;
      }
      const res = resourceOf(item.logicalName, item.record);
      if (!res || !res.id || !res.env) {
        push(item, false, 'ID bzw. Environment der Ressource ist im CoE nicht erfasst – übersprungen.', { skipped: true });
        continue;
      }
      const req: IActionRequest = {
        action: plan.code, resourceType: res.type, resourceId: res.id, coeRecordId: res.coeId, resourceName: res.name, environmentId: res.env,
        targetUser: mode === 'setowner' ? person!.id : '', targetName: mode === 'setowner' ? person!.name : '', targetIsGroup: false, reason: reason.trim()
      };
      if (plan.viaFlow) {
        // „Solution löschen“ braucht Rechte im Environment – Auftrag an den Flow (wie die Einzel-Aktion)
        try {
          const id = await props.actions.add(req, props.requestedBy);
          push(item, true, `Auftrag #${id} angelegt – der Flow „CoE Cockpit | Aktion ausführen“ löscht die Solution${plan.code === 'solpurgeflow' ? ' samt ungenutzten Komponenten' : ''} (Stand im Aktionsprotokoll).`, { queued: true });
        } catch (e) {
          push(item, false, `Auftrag konnte nicht angelegt werden: ${e instanceof Error ? e.message : String(e)}`);
        }
        continue;
      }
      let ok = false;
      let text = '';
      try {
        const id = await props.actions.add(req, props.requestedBy, 'In Arbeit', `Sammel-Aktion „Verwaiste Ressourcen“ (${BULK_TITLE[mode]}) – wird direkt ausgeführt …`);
        try {
          const r = await props.direct.run(req);
          ok = true;
          text = `${r.text}${r.note}`;
        } catch (e) {
          text = e instanceof Error ? e.message : String(e);
          const logged = await props.actions.complete(id, e instanceof DirectActionError && e.kind === 'rejected' ? 'Abgelehnt' : 'Fehler', text.slice(0, 4000)).then(() => true, () => false);
          if (!logged) {
            text += ' (Aktionsprotokoll nicht abgeschlossen – Eintrag steht noch auf „In Arbeit“)';
          }
        }
        if (ok) {
          const logged = await props.actions.complete(id, 'Erledigt', text.slice(0, 4000)).then(() => true, () => false);
          if (!logged) {
            text += ' (Aktionsprotokoll nicht abgeschlossen – Eintrag steht noch auf „In Arbeit“)';
          }
        }
      } catch (e) {
        text = `Protokolleintrag nicht möglich – nicht ausgeführt: ${e instanceof Error ? e.message : String(e)}`;
      }
      const patch = ok && plan.code === 'quarantine' ? { admin_appisquarantined: true, admin_quarantineapp: true }
        : ok && plan.code === 'flowoff' ? { admin_flowstate: 'Stopped', __state: 'Angehalten' } : undefined;
      push(item, ok, text, {}, patch);
    }
    setPhase('done');
  };

  const okCount = results.filter(r => r.ok).length;
  const failed = results.filter(r => !r.ok && !r.skipped);
  const skippedDone = results.filter(r => r.skipped);
  const confirmOk = mode !== 'delete' || confirm.trim().toUpperCase() === 'LÖSCHEN';
  const canRun = todo.length > 0 && reason.trim().length >= 5 && (mode !== 'setowner' || !!person) && confirmOk;
  const sub = `${formatNumber(props.items.length)} ausgewählt – ${formatNumber(todo.length)} werden bearbeitet`
    + (skipped.length ? `, ${formatNumber(skipped.length)} übersprungen` : '');

  return (
    <Dialog
      hidden={false}
      onDismiss={() => phase !== 'running' && props.onClose(results.length > 0)}
      minWidth={560}
      maxWidth={680}
      dialogContentProps={{ type: DialogType.normal, title: BULK_TITLE[mode], subText: sub }}
      modalProps={{ isBlocking: phase === 'running' }}
    >
      <div className={styles.notify} data-bulk-mode={mode}>
        {props.total > props.items.length && (
          <MessageBar messageBarType={MessageBarType.info}>Pro Durchlauf höchstens {MAX_RUN} – die übrigen {formatNumber(props.total - props.items.length)} bleiben ausgewählt.</MessageBar>
        )}
        {phase === 'edit' && (
          <>
            <MessageBar messageBarType={mode === 'setowner' ? MessageBarType.warning : MessageBarType.severeWarning} isMultiline={true}>
              {mode === 'setowner' && <>Apps: Die neue Person wird Besitzer. Flows: Die neue Person wird Mitbesitzer (den Ersteller kann Power Automate nicht ändern).{' '}</>}
              {mode === 'disable' && <>{formatNumber(count('app'))} Apps kommen in Quarantäne (Benutzer können sie nicht mehr starten), {formatNumber(count('flow'))} Flows werden ausgeschaltet. Beides lässt sich jederzeit umkehren.{' '}</>}
              {mode === 'delete' && <>{formatNumber(count('app'))} Apps und {formatNumber(count('flow'))} Flows werden im Tenant gelöscht, {formatNumber(count('solution'))} Solutions gehen als Lösch-Auftrag an den Flow ({solPurge
                ? 'samt ausgeschalteten Flows, Umgebungsvariablen und Verbindungsreferenzen, die nur diese Solution nutzt'
                : 'gelöscht wird nur der Solution-Container, die Komponenten bleiben'}). Das lässt sich nicht rückgängig machen.{' '}</>}
              Ausgeführt wird direkt mit deinen Rechten; jede Aktion steht im Aktionsprotokoll.
            </MessageBar>
            {skipped.length > 0 && (
              <div className={styles.bulkList} data-bulk-skipped="1">
                <div className={styles.muted}><b>Werden übersprungen ({formatNumber(skipped.length)}):</b></div>
                {skipped.slice(0, 8).map(p => <div key={p.item.key} className={styles.muted}>{p.item.name}: {p.plan.skip}</div>)}
                {skipped.length > 8 && <div className={styles.muted}>… und {formatNumber(skipped.length - 8)} weitere</div>}
              </div>
            )}
            {mode === 'delete' && props.purgeFlow && props.items.some(i => i.type === 'solution') && (
              <ChoiceGroup
                label="Solutions löschen"
                selectedKey={solPurge ? 'purge' : 'container'}
                onChange={(_e, o) => setSolPurge(!!o && o.key === 'purge')}
                options={[
                  { key: 'container', text: 'Nur die Solution (Komponenten bleiben im Environment)' },
                  { key: 'purge', text: 'Samt ungenutzten Komponenten (Flow ab 1.5.0.0)' }
                ]}
                data-bulk-solmode="1"
              />
            )}
            {mode === 'delete' && solPurge && <div className={styles.muted}>{ACTION_HINT.solpurgeflow}</div>}
            {mode === 'setowner' && <PersonPicker label="Neuer Besitzer" dataverse={props.dataverse} value={person} onChange={setPerson} />}
            <TextField label="Begründung" required={true} multiline={true} rows={2} value={reason} onChange={(_e, v) => setReason(v || '')} />
            {mode === 'delete' && (
              <TextField label="Zur Bestätigung LÖSCHEN eintippen" required={true} value={confirm} onChange={(_e, v) => setConfirm(v || '')} data-bulk-confirm="1" />
            )}
          </>
        )}
        {phase !== 'edit' && (
          <ProgressIndicator
            label={phase === 'running' ? `${BULK_TITLE[mode]} … ${formatNumber(progress)} von ${formatNumber(plans.length)}`
              : `Fertig: ${formatNumber(okCount)} erledigt, ${formatNumber(failed.length)} Fehler, ${formatNumber(skippedDone.length)} übersprungen`}
            percentComplete={plans.length ? progress / plans.length : 1}
          />
        )}
        {phase === 'done' && (failed.length > 0 || skippedDone.length > 0) && (
          <div className={styles.bulkList}>
            {failed.concat(skippedDone).slice(0, 20).map(f => <div key={f.item.key} className={styles.muted}><b>{f.item.name}:</b> {f.text}</div>)}
          </div>
        )}
      </div>
      <DialogFooter>
        {phase === 'edit' && (
          <PrimaryButton text={mode === 'setowner' ? 'Zuweisen' : mode === 'disable' ? 'Deaktivieren' : 'Löschen'} iconProps={{ iconName: 'LightningBolt' }}
            disabled={!canRun} onClick={() => { run().catch(() => setPhase('done')); }}
            title={!todo.length ? 'Nichts zu tun – alle ausgewählten Einträge werden übersprungen.' : !confirmOk ? 'Bitte zur Bestätigung LÖSCHEN eintippen.' : undefined} />
        )}
        {phase === 'running' && <DefaultButton text="Anhalten" iconProps={{ iconName: 'Stop' }} onClick={() => { stopRef.current = true; }} />}
        {phase !== 'running' && <DefaultButton text={phase === 'edit' ? 'Abbrechen' : 'Schließen'} onClick={() => props.onClose(results.length > 0)} />}
      </DialogFooter>
    </Dialog>
  );
};
