import * as React from 'react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ProgressIndicator } from '@fluentui/react/lib/ProgressIndicator';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import { ICreditEditContext } from './CreditAllocationDialog';
import { IActionRequest } from '../models/actions';
import { gb, IEnvStorage } from '../models/storage';
import { ACTIVITY_SUM, analyzeEnvironmentStorage, formatBytes, IStorageAnalysis, ITableUsage, StorageAccessError } from '../models/storageAnalysis';
import { DataverseService } from '../services/DataverseService';
import { runLoggedAction } from '../services/actionRunner';
import { downloadText, formatDate, formatNumber, ppacEnvironmentUrl } from '../utils/format';

/** Gleicher Rahmen wie bei den Copilot-Credits: wer handeln darf und womit */
export type IStorageActContext = ICreditEditContext;

export interface IStorageAnalysisPanelProps {
  env: IEnvStorage;
  factory: AadHttpClientFactory;
  /** Für „Mich als Systemadministrator hinzufügen“ (fehlt = Aktionen ausgeschaltet) */
  act?: IStorageActContext;
  themeVars?: React.CSSProperties;
  onDismiss: () => void;
}

/** Letztes Ergebnis je Environment (bleibt beim Schließen und erneuten Öffnen des Panels erhalten) */
const cache: { [url: string]: IStorageAnalysis } = {};
/** Laufende Analyse je Environment – läuft nach dem Schließen weiter; erneutes Öffnen hängt sich daran statt neu zu starten */
const pending: { [url: string]: { promise: Promise<IStorageAnalysis>; progress?: { done: number; total: number }; listeners: ((p: { done: number; total: number }) => void)[] } } = {};
/** Zeitlimit je Anfrage (große Environments: RetrieveTotalRecordCount und Aggregate können dauern) */
const REQUEST_TIMEOUT_MS = 120000;
/** Zeilen der Tabellenliste vor „Alle anzeigen“ */
const TOP = 25;

const KIND_LABEL: { [k: string]: string } = { Database: 'Datenbank', File: 'Datei', Log: 'Log' };

/**
 * „Was verbraucht den Speicher?“ für ein Environment: zählt live im Dataverse des Environments die Datensätze je Tabelle,
 * summiert Dateianhänge und zeigt das Überwachungsprotokoll – mit Hinweisen, wie sich bekannte Systemtabellen aufräumen lassen.
 * Ohne Rolle im Environment bietet das Panel „Mich als Systemadministrator hinzufügen“ an (protokollierte Aktion).
 */
export const StorageAnalysisPanel: React.FC<IStorageAnalysisPanelProps> = props => {
  const { env, act } = props;
  const [result, setResult] = React.useState<IStorageAnalysis | undefined>(cache[env.url]);
  const [running, setRunning] = React.useState(false);
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>(undefined);
  const [error, setError] = React.useState('');
  const [accessDenied, setAccessDenied] = React.useState<string>('');
  const [adminState, setAdminState] = React.useState<string>('');
  const [adminBusy, setAdminBusy] = React.useState(false);
  const [showAll, setShowAll] = React.useState(false);
  const mounted = React.useRef(true);
  const runId = React.useRef(0);
  React.useEffect(() => () => { mounted.current = false; }, []);

  const run = (fresh?: boolean): void => {
    const id = ++runId.current;
    setRunning(true);
    setError('');
    setAccessDenied('');
    let job = pending[env.url];
    if (!job || fresh) {
      const svc = new DataverseService(props.factory, env.url, 2, REQUEST_TIMEOUT_MS);
      const created: typeof job = { promise: Promise.resolve(undefined as unknown as IStorageAnalysis), listeners: [] };
      created.promise = analyzeEnvironmentStorage(svc, (done, total) => {
        created.progress = { done, total };
        created.listeners.forEach(l => l({ done, total }));
      });
      job = created;
      pending[env.url] = created;
      // nur der jüngste Lauf schreibt das Ergebnis (ein überholter, älterer Lauf nicht)
      created.promise.then(r => {
        if (pending[env.url] === created) {
          cache[env.url] = r;
          delete pending[env.url];
        }
      }, () => {
        if (pending[env.url] === created) {
          delete pending[env.url];
        }
      });
    }
    setProgress(job.progress);
    job.listeners.push(p => {
      if (mounted.current && id === runId.current) {
        setProgress(p);
      }
    });
    job.promise.then(r => {
      if (mounted.current && id === runId.current) {
        setResult(r);
        setRunning(false);
      }
    }, e => {
      if (!mounted.current || id !== runId.current) {
        return;
      }
      setRunning(false);
      if (e instanceof StorageAccessError) {
        setAccessDenied(e.message + (e.detail ? ` Meldung von Dataverse: ${e.detail.length > 300 ? `${e.detail.slice(0, 300)} …` : e.detail}` : ''));
      } else {
        setError(e instanceof Error ? e.message : String(e));
      }
    });
  };
  React.useEffect(() => {
    // ohne Ergebnis starten – oder an eine noch laufende Analyse (z. B. vor dem Schließen gestartet) anhängen
    if (!cache[env.url] || pending[env.url]) {
      run();
    }
  }, [env.url]);

  const addMe = async (): Promise<void> => {
    if (!act || !act.canAct || !act.actions) {
      return;
    }
    const actions = act.actions;
    setAdminBusy(true);
    setAdminState('läuft …');
    const req: IActionRequest = {
      action: 'envselfadmin', resourceType: 'environment', resourceId: env.envId, coeRecordId: env.id, resourceName: env.name, environmentId: env.envId,
      reason: `Dataverse-Speicher: Systemadministrator-Rolle für die Speicheranalyse von „${env.name}“`
    };
    try {
      const out = await runLoggedAction(req, { actions, direct: act.direct, requestedBy: act.requestedBy, tokenFactory: act.tokenFactory });
      act.onActionsChanged();
      if (!mounted.current) {
        return;
      }
      setAdminState(out.status === 'Erledigt' ? 'Rolle zugewiesen – die Analyse startet neu.' : `${out.status}: ${out.result}`);
      if (out.status === 'Erledigt') {
        run(true);
      }
    } catch (e) {
      if (mounted.current) {
        setAdminState(e instanceof Error ? e.message : String(e));
      }
    } finally {
      if (mounted.current) {
        setAdminBusy(false);
      }
    }
  };

  const exportCsv = (): void => {
    if (!result) {
      return;
    }
    const esc = (v: string): string => (/[;"\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const lines = ['Tabelle;Logischer Name;Kapazität;Datensätze;Eigene Tabelle;Hinweis'].concat(result.tables.map(t =>
      [t.name, t.logical, KIND_LABEL[t.kind] || t.kind, String(t.count), t.custom ? 'ja' : 'nein', t.hint || ''].map(esc).join(';')));
    downloadText(`Speicheranalyse_${env.name.replace(/[^\w.-]+/g, '_')}_${new Date().toISOString().slice(0, 10)}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  };

  const dbTables = result ? result.tables.filter(t => t.kind === 'Database') : [];
  const logTables = result ? result.tables.filter(t => t.kind === 'Log') : [];
  const maxRows = dbTables.length ? dbTables[0].count : 1;
  const shown = showAll ? dbTables : dbTables.slice(0, TOP);
  const nameOf: { [l: string]: string } = {};
  if (result) {
    result.tables.forEach(t => { nameOf[t.logical] = t.name; });
  }
  const fileBytes = result ? result.files.reduce((s, f) => s + (f.bytes || 0), 0) : 0;
  /** mindestens eine Quelle ohne Summe (z. B. über 50.000 Einträge) – die Summe ist dann nur eine Untergrenze */
  const filesPartial = !!result && result.files.some(f => f.bytes === undefined);
  const ppac = env.envId ? ppacEnvironmentUrl(env.envId, env.url) : '';

  const tableRow = (t: ITableUsage): JSX.Element => (
    <tr key={t.logical} data-sa-table={t.logical}>
      <td>
        <div className={styles.saName}>{t.name}{t.custom && <span className={styles.saTag}>eigene</span>}</div>
        <div className={styles.saLogical}>{t.logical}</div>
        {t.hint && <div className={styles.saHint}><Icon iconName="Lightbulb" /> {t.hint}</div>}
      </td>
      <td className={styles.saNum}>
        <span className={styles.stBar} aria-hidden="true"><span style={{ width: `${Math.min(100, (t.count / maxRows) * 100)}%` }} /></span>
        {formatNumber(t.count)}
      </td>
      <td className={styles.saNum}>{t.logical === ACTIVITY_SUM ? <span className={styles.muted} title="Summe aller Aktivitätstypen – die einzelnen Typen sind schon gezählt">–</span> : result && result.totalRows ? `${formatNumber(Math.round((t.count / result.totalRows) * 1000) / 10)} %` : '–'}</td>
    </tr>
  );

  return (
    <Panel
      isOpen={true}
      onDismiss={props.onDismiss}
      isLightDismiss={!running && !adminBusy}
      type={PanelType.custom}
      customWidth="760px"
      closeButtonAriaLabel="Schließen"
      headerText={`Speicher: ${env.name}`}
    >
      <div style={props.themeVars} className={`${styles.scope} ${styles.saBody}`} data-storage-analysis={env.id}>
        <div className={styles.creditFacts}>
          <div className={styles.creditFact}><span className={styles.creditFactLabel}>Datenbank (CoE)</span><span className={styles.creditFactValue}>{gb(env.db, 2)} GB</span></div>
          <div className={styles.creditFact}><span className={styles.creditFactLabel}>Datei (CoE)</span><span className={styles.creditFactValue}>{gb(env.file, 2)} GB</span></div>
          <div className={styles.creditFact}><span className={styles.creditFactLabel}>Log (CoE)</span><span className={styles.creditFactValue}>{gb(env.log, 2)} GB</span></div>
          {result && <div className={styles.creditFact}><span className={styles.creditFactLabel}>Datensätze gesamt</span><span className={styles.creditFactValue} data-sa-total>{formatNumber(result.totalRows)}</span></div>}
        </div>
        <div className={styles.muted}>
          Microsoft gibt die Größe je Tabelle in MB nicht über eine Schnittstelle heraus. Das Cockpit zählt deshalb live die Datensätze je Tabelle
          (Momentaufnahme von Microsoft, bis zu 24 Stunden alt) und summiert die Dateigrößen – ein Näherungswert: breite Tabellen brauchen je Zeile mehr Platz.
          {ppac && <> Die exakten MB je Tabelle zeigt das <a className={styles.link} href={ppac} target="_blank" rel="noopener noreferrer">Admin Center</a> (Environment → Kapazität).</>}
        </div>
        <div className={styles.toolbar}>
          <PrimaryButton text={running ? 'Analysiert …' : result ? 'Erneut analysieren' : 'Analysieren'} iconProps={{ iconName: 'Refresh' }} onClick={() => run(true)} disabled={running || adminBusy} data-sa-run />
          {result && <DefaultButton text="Tabellen als CSV" iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={running} />}
          {result && <span className={styles.ccStamp}>Stand: {formatDate(result.checkedAt, true)}</span>}
        </div>
        {running && (
          <ProgressIndicator
            label="Tabellen werden gezählt …"
            description={progress ? `${formatNumber(progress.done)} von ${formatNumber(progress.total)} Tabellen` : 'Tabellenliste wird gelesen …'}
            percentComplete={progress && progress.total ? progress.done / progress.total : undefined}
          />
        )}
        {error && <MessageBar messageBarType={MessageBarType.error} data-sa-error>Analyse nicht möglich: {error}</MessageBar>}
        {accessDenied && (
          <MessageBar messageBarType={MessageBarType.warning} data-sa-denied isMultiline={true}>
            <div>{accessDenied}</div>
            {act && (
              <div className={styles.saActions}>
                <DefaultButton
                  text="Mich als Systemadministrator hinzufügen"
                  iconProps={{ iconName: 'AddFriend' }}
                  onClick={() => { addMe().catch(() => undefined); }}
                  disabled={!act.canAct || adminBusy || !env.envId}
                  title={!act.canAct ? act.actHint : !env.envId ? 'Environment-ID fehlt im CoE.' : 'Weist dir in diesem Environment die Rolle „Systemadministrator“ zu (protokolliert).'}
                  data-sa-selfadmin
                />
                {adminState && <span className={styles.muted} data-sa-selfadmin-state>{adminState}</span>}
              </div>
            )}
          </MessageBar>
        )}
        {result && (
          <>
            {result.problems.map((p, i) => <div key={i} className={styles.muted} data-sa-problem><Icon iconName="Info" /> {p}</div>)}

            <section className={styles.saSection} data-sa-section="db">
              <h3 className={styles.saHeading}><Icon iconName="Database" /> Datenbank – größte Tabellen nach Datensätzen</h3>
              {dbTables.length ? (
                <table className={styles.saTable}>
                  <thead><tr><th>Tabelle</th><th className={styles.saNum}>Datensätze</th><th className={styles.saNum}>Anteil</th></tr></thead>
                  <tbody>{shown.map(tableRow)}</tbody>
                </table>
              ) : <div className={styles.muted}>Keine Tabellen mit Datensätzen gefunden.</div>}
              {dbTables.length > TOP && (
                <DefaultButton text={showAll ? `Nur die größten ${TOP} anzeigen` : `Alle ${formatNumber(dbTables.length)} Tabellen anzeigen`} onClick={() => setShowAll(!showAll)} data-sa-all />
              )}
            </section>

            <section className={styles.saSection} data-sa-section="file">
              <h3 className={styles.saHeading}><Icon iconName="Page" /> Datei – Anhänge und Dateispalten{fileBytes ? ` · ${filesPartial ? 'mindestens ' : ''}${formatBytes(fileBytes)}` : ''}</h3>
              <table className={styles.saTable}>
                <thead><tr><th>Quelle</th><th className={styles.saNum}>Dateien</th><th className={styles.saNum}>Größe</th></tr></thead>
                <tbody>
                  {result.files.map(f => (
                    <tr key={f.logical} data-sa-file={f.logical}>
                      <td>{f.label}{f.note && <div className={styles.saHint}>{f.note}</div>}</td>
                      <td className={styles.saNum}>{f.count !== undefined ? formatNumber(f.count) : '–'}</td>
                      <td className={styles.saNum}>{formatBytes(f.bytes)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {result.bigFiles.length > 0 && (
                <>
                  <div className={styles.saSub}>Größte Notizen-Anhänge</div>
                  <table className={styles.saTable}>
                    <tbody>
                      {result.bigFiles.map((f, i) => (
                        <tr key={i} data-sa-bigfile>
                          <td>{f.name}<div className={styles.saLogical}>{f.table ? (nameOf[f.table] || f.table) : ''}{f.created ? ` · ${formatDate(new Date(f.created))}` : ''}</div></td>
                          <td className={styles.saNum}>{formatBytes(f.bytes)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </>
              )}
              <div className={styles.saHint}><Icon iconName="Lightbulb" /> Alte Anhänge lassen sich mit einer Massenlöschung (Notizen mit Anhang, älter als …) oder durch Auslagern nach SharePoint entfernen.</div>
            </section>

            <section className={styles.saSection} data-sa-section="log">
              <h3 className={styles.saHeading}><Icon iconName="History" /> Log – Überwachung und Ablaufverfolgung</h3>
              <table className={styles.saTable}>
                <tbody>
                  <tr data-sa-audit>
                    <td>Überwachungsprotokoll (Audit)<div className={styles.saHint}><Icon iconName="Lightbulb" /> Alte Einträge im Admin Center löschen (Einstellungen → Überwachung → Protokolle löschen) bzw. Aufbewahrung verkürzen.</div></td>
                    <td className={styles.saNum}>{result.audit ? `${result.audit.atLeast ? 'mehr als ' : ''}${formatNumber(result.audit.count)}` : '–'}</td>
                  </tr>
                  {logTables.filter(t => t.logical !== 'audit').map(t => (
                    <tr key={t.logical}><td>{t.name}{t.hint && <div className={styles.saHint}><Icon iconName="Lightbulb" /> {t.hint}</div>}</td><td className={styles.saNum}>{formatNumber(t.count)}</td></tr>
                  ))}
                </tbody>
              </table>
              {result.auditNote && <div className={styles.muted} data-sa-audit-note><Icon iconName="Info" /> {result.auditNote}</div>}
              {result.auditByTable.length > 0 && (
                <>
                  <div className={styles.saSub}>Überwachung je Tabelle</div>
                  <table className={styles.saTable}>
                    <tbody>
                      {result.auditByTable.map(a => (
                        <tr key={a.objectTypeCode} data-sa-audit-table={a.objectTypeCode}><td>{nameOf[a.objectTypeCode] || a.objectTypeCode}</td><td className={styles.saNum}>{formatNumber(a.count)}</td></tr>
                      ))}
                    </tbody>
                  </table>
                </>
              )}
            </section>
          </>
        )}
      </div>
    </Panel>
  );
};
