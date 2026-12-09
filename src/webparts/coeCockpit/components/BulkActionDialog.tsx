import * as React from 'react';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ProgressIndicator } from '@fluentui/react/lib/ProgressIndicator';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import { IPickedPerson, PersonPicker } from './PersonPicker';
import { IRecord } from '../models/ITableConfig';
import {
  ACTION_HINT, ACTION_LABEL, ActionCode, actionsFor, envSku, BULK_CONFIRM_CODES, BULK_PERSON_CODES, hasOpenRequest, IActionItem, isDeletedInCoe, recentEnvAction, IActionRequest, IEnvActionContext,
  resourceOf, withEnvActions
} from '../models/actions';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionService, runsDirect } from '../services/DirectActionService';
import { refreshActionTokens, runLoggedAction, runPool } from '../services/actionRunner';
import { AadTokenProviderFactory, MSGraphClientFactory } from '@microsoft/sp-http';
import { ActionParamFields, defaultParams, hasParams, ParamValues, paramsSummary, paramsValid } from './ActionParamFields';
import { dangerButtonStyles, dialogLook } from './ActionDialog';
import { formatNumber } from '../utils/format';

/**
 * Sammel-Aktion für mehrere Datensätze einer Tabelle (Apps, Flows, Environments, Solutions …): Für jeden Eintrag gelten dieselben
 * Regeln wie bei der Einzel-Aktion (actionsFor) – was nicht erlaubt ist, wird mit Grund übersprungen. Jede Ausführung steht einzeln
 * im Aktionsprotokoll (services/actionRunner.ts).
 */
export interface IBulkActionDialogProps {
  code: ActionCode;
  logicalName: string;
  /** Ausgewählte Datensätze inkl. der Aktionsfelder */
  records: IRecord[];
  /** Mehr ausgewählt als in einem Durchlauf bearbeitet werden */
  total: number;
  actionItems: IActionItem[] | undefined;
  deleteRequiresStop: boolean;
  /** Flow ab 1.5.0.0 installiert: „Solution samt ungenutzten Komponenten löschen“ anbieten */
  purgeFlow?: boolean;
  coeHost?: string;
  actions: ActionService;
  direct: DirectActionService | undefined;
  dataverse: DataverseService | undefined;
  graphFactory?: MSGraphClientFactory;
  tokenFactory?: AadTokenProviderFactory;
  requestedBy: string;
  themeVars: React.CSSProperties;
  /** nach jedem Eintrag (für Protokoll und Anzeige) */
  onItemDone: (item: IActionItem) => void;
  /** changed: etwas wurde ausgeführt; processed: übersprungene bzw. bis zum Ergebnis bearbeitete Einträge – nur diese abwählen */
  onClose: (changed: boolean, processed: IRecord[]) => void;
}

/** Gleichzeitige Ausführungen (Admin-Schnittstellen drosseln bei zu vielen parallelen Aufrufen) */
const PARALLEL = 4;

interface IPlan { record: IRecord; name: string; request?: IActionRequest; skip?: string }
interface IResult { name: string; ok: boolean; skipped: boolean; queued: boolean; text: string; logOpen?: boolean }

export const BulkActionDialog: React.FC<IBulkActionDialogProps> = props => {
  const { code } = props;
  const [plans, setPlans] = React.useState<IPlan[] | undefined>(undefined);
  const [reason, setReason] = React.useState<string>('');
  const [person, setPerson] = React.useState<IPickedPerson | undefined>(undefined);
  const [confirm, setConfirm] = React.useState<string>('');
  const [params, setParams] = React.useState<ParamValues>(defaultParams(props.code));
  const [phase, setPhase] = React.useState<'edit' | 'running' | 'done'>('edit');
  const [results, setResults] = React.useState<IResult[]>([]);
  const stopRef = React.useRef<boolean>(false);
  /** übersprungene und fertig bearbeitete Einträge (nach „Anhalten“ nicht die, die gar nicht mehr gestartet wurden) */
  const doneRef = React.useRef<IRecord[]>([]);

  // Plan je Datensatz: dieselbe Prüfung wie in der Detailansicht (inkl. Aktionsprotokoll für Environments)
  React.useEffect(() => {
    let cancelled = false;
    (async () => {
      const out: IPlan[] = [];
      for (const rec of props.records) {
        const res = resourceOf(props.logicalName, rec);
        const name = res ? res.name || res.id : '(unbekannt)';
        if (!res || !res.id) {
          out.push({ record: rec, name, skip: 'ID der Ressource ist im CoE nicht erfasst.' });
          continue;
        }
        if (hasOpenRequest(props.actionItems, res.id)) {
          out.push({ record: rec, name, skip: 'Für diese Ressource läuft bereits ein Auftrag.' });
          continue;
        }
        if (rec.__bulkUnchecked === true) {
          out.push({ record: rec, name, skip: 'Aktuelle Daten aus dem CoE konnten nicht geladen werden (Zeitüberschreitung/Drosselung) – bitte erneut versuchen.' });
          continue;
        }
        if (isDeletedInCoe(res.type, rec)) {
          out.push({ record: rec, name, skip: 'Laut CoE-Inventar gelöscht.' });
          continue;
        }
        const recent = res.type === 'environment' ? recentEnvAction(props.actionItems, res.id, code) : undefined;
        if (recent) {
          out.push({ record: rec, name, skip: `Bereits vor weniger als 60 Minuten ausgeführt (${recent.requestedBy}) – Microsoft setzt die Änderung im Hintergrund um.` });
          continue;
        }
        let eff = rec;
        let env: { id: string; ctx: IEnvActionContext } | undefined;
        if (res.type === 'environment') {
          const history = code === 'envdelete' && envSku(rec) !== 'developer' ? await props.actions.listFor(res.id, ['envdisable', 'envenable']).catch(() => null) : [];
          const merged = (history || []).concat((props.actionItems || []).filter(i => i.resourceType === 'environment' && i.resourceId.toLowerCase() === res.id.toLowerCase()));
          eff = withEnvActions(rec, merged, res.id).record;
          env = { id: res.id, ctx: { history: history === null ? null : merged, coeHost: props.coeHost } };
          if (eff.__envdeleted === true) {
            out.push({ record: rec, name, skip: 'Laut Aktionsprotokoll bereits gelöscht.' });
            continue;
          }
        }
        // „Mitbesitzer“ ist bei Apps eine Variante von „Freigabe hinzufügen“ (wie im Einzel-Dialog)
        const offerCode: ActionCode = res.type === 'app' && code === 'addeditor' ? 'addviewer' : code;
        const offer = actionsFor(res.type, eff, props.deleteRequiresStop, env, props.purgeFlow).filter(a => a.code === offerCode)[0];
        if (!offer) {
          out.push({ record: rec, name, skip: `„${ACTION_LABEL[code]}“ passt nicht zum aktuellen Zustand.` });
          continue;
        }
        if (offer.disabled) {
          out.push({ record: rec, name, skip: offer.disabled });
          continue;
        }
        out.push({
          record: rec, name,
          request: {
            action: code, resourceType: res.type, resourceId: res.id, coeRecordId: res.coeId, resourceName: res.name, environmentId: res.env,
            targetUser: '', targetName: '', targetIsGroup: false, reason: ''
          }
        });
      }
      if (!cancelled) {
        setPlans(out);
      }
    })().catch(() => { if (!cancelled) { setPlans([]); } });
    return () => { cancelled = true; };
  }, []);

  const todo = (plans || []).filter(p => !!p.request);
  const skipped = (plans || []).filter(p => !p.request);
  const needsPerson = BULK_PERSON_CODES.indexOf(code) >= 0;
  const needsConfirm = BULK_CONFIRM_CODES.indexOf(code) >= 0;
  const confirmOk = !needsConfirm || confirm.trim().toUpperCase() === 'LÖSCHEN';
  const paramOk = paramsValid(code, params);
  const canRun = phase === 'edit' && !!plans && todo.length > 0 && reason.trim().length >= 5 && (!needsPerson || !!person) && confirmOk && paramOk && (!!props.direct || !runsDirect(code));

  const run = async (): Promise<void> => {
    setPhase('running');
    stopRef.current = false;
    doneRef.current = skipped.map(p => p.record);
    const out: IResult[] = skipped.map(p => ({ name: p.name, ok: false, skipped: true, queued: false, text: p.skip || 'Übersprungen.' }));
    setResults(out.slice());
    await refreshActionTokens(props.tokenFactory);
    const deps = { actions: props.actions, direct: props.direct, requestedBy: props.requestedBy, tokenFactory: props.tokenFactory };
    await runPool(todo, PARALLEL, async p => {
      const req: IActionRequest = {
        ...p.request!, reason: reason.trim(),
        targetUser: needsPerson && person ? person.id : '', targetName: needsPerson && person ? person.name : ''
      };
      // Developer-Environments: sofort löschen (Typ prüft der Dienst live)
      if (code === 'envdelete' && envSku(p.record) === 'developer') {
        req.devDelete = true;
      }
      if (hasParams(code)) {
        req.param = params;
        req.targetName = paramsSummary(code, params);
        if (code === 'envsecgroup') {
          req.targetUser = params.none === '1' ? '' : params.groupId || '';
          req.targetIsGroup = true;
        }
      }
      let r: IResult;
      try {
        const o = await runLoggedAction(req, deps, { skipTokenRefresh: true });
        r = {
          name: p.name, ok: o.status === 'Erledigt' || o.queued, skipped: o.status === 'Abgelehnt', queued: o.queued, logOpen: !!o.logProblem,
          text: o.result + (o.logProblem ? ` (Protokoll nicht abgeschlossen – Eintrag #${o.id} steht noch auf „In Arbeit“: ${o.logProblem})` : '')
        };
        props.onItemDone({ ...req, id: o.id, status: o.status, result: o.result, created: new Date().toISOString(), completedAt: new Date().toISOString(), requestedBy: props.requestedBy });
      } catch (e) {
        r = { name: p.name, ok: false, skipped: false, queued: false, text: `Protokolleintrag nicht möglich – nicht ausgeführt: ${e instanceof Error ? e.message : String(e)}` };
      }
      out.push(r);
      doneRef.current.push(p.record);
      setResults(out.slice());
    }, () => stopRef.current);
    setPhase('done');
  };

  const okCount = results.filter(r => r.ok).length;
  const failed = results.filter(r => !r.ok && !r.skipped);
  /** erledigt, aber der Protokolleintrag ließ sich nicht abschließen – sperrt die Ressource bis zu 15 Minuten */
  const logOpen = results.filter(r => r.ok && r.logOpen);
  const skippedAll = results.filter(r => r.skipped);
  // übersprungene stehen von Anfang an in den Ergebnissen
  const processed = results.length;
  const total = (plans || []).length;
  const look = dialogLook(props.themeVars);

  return (
    <Dialog
      hidden={false}
      onDismiss={() => phase !== 'running' && props.onClose(okCount > 0 || failed.length > 0, phase === 'done' ? doneRef.current : [])}
      minWidth={600}
      maxWidth={720}
      styles={look.styles}
      dialogContentProps={{
        type: DialogType.normal,
        styles: look.content,
        title: `${ACTION_LABEL[code]} – Sammel-Aktion`,
        subText: plans ? `${formatNumber(props.records.length)} ausgewählt – ${formatNumber(todo.length)} werden bearbeitet${skipped.length ? `, ${formatNumber(skipped.length)} übersprungen` : ''}` : 'Auswahl wird geprüft …'
      }}
      modalProps={{ isBlocking: phase === 'running' }}
    >
      <div className={styles.notify} style={props.themeVars} data-bulk-action={code}>
        {props.total > props.records.length && (
          <MessageBar messageBarType={MessageBarType.info}>
            Pro Durchlauf höchstens {formatNumber(props.records.length)} – die übrigen {formatNumber(props.total - props.records.length)} bleiben ausgewählt.
          </MessageBar>
        )}
        <MessageBar messageBarType={needsConfirm ? MessageBarType.severeWarning : MessageBarType.warning} isMultiline={true}>
          {ACTION_HINT[code]} Für jeden Eintrag gelten dieselben Regeln wie bei der Einzel-Aktion; jede Ausführung steht im Aktionsprotokoll.
        </MessageBar>
        {!plans && <ProgressIndicator label="Auswahl wird geprüft …" />}
        {phase === 'edit' && plans && (
          <>
            {todo.length > 0 && (
              <div className={`${styles.bulkList} ${styles.dialogList}`} data-bulk-todo="1">
                <div className={styles.dialogListHead}><b>Werden bearbeitet ({formatNumber(todo.length)}):</b></div>
                <ul className={styles.dialogListItems}>
                  {todo.slice(0, 12).map((p, i) => <li key={i} className={styles.dialogListItem}><span className={styles.dialogListName}>{p.name}</span></li>)}
                </ul>
                {todo.length > 12 && <div className={styles.dialogListMore}>… und {formatNumber(todo.length - 12)} weitere</div>}
              </div>
            )}
            {skipped.length > 0 && (
              <div className={`${styles.bulkList} ${styles.dialogList}`} data-bulk-skipped="1">
                <div className={styles.dialogListHead}><b>Werden übersprungen ({formatNumber(skipped.length)}):</b></div>
                <ul className={styles.dialogListItems}>
                  {skipped.slice(0, 10).map((p, i) => (
                    <li key={i} className={`${styles.dialogListItem} ${styles.dialogListWrap}`}>
                      <span className={styles.dialogListName}>{p.name}:</span> <span className={styles.dialogListNote}>{p.skip}</span>
                    </li>
                  ))}
                </ul>
                {skipped.length > 10 && <div className={styles.dialogListMore}>… und {formatNumber(skipped.length - 10)} weitere</div>}
              </div>
            )}
            {hasParams(code) && <ActionParamFields code={code} value={params} onChange={setParams} graphFactory={props.graphFactory} />}
            {needsPerson && <PersonPicker label={code === 'setowner' ? 'Neuer Besitzer' : 'Person'} dataverse={props.dataverse} value={person} onChange={setPerson} />}
            <TextField label="Begründung" required={true} multiline={true} rows={2} value={reason} onChange={(_e, v) => setReason(v || '')}
              placeholder="Warum? (wird bei jedem Eintrag im Aktionsprotokoll gespeichert)" />
            {needsConfirm && (
              <TextField label="Zur Bestätigung LÖSCHEN eintippen" required={true} value={confirm} onChange={(_e, v) => setConfirm(v || '')} data-bulk-confirm="1" />
            )}
          </>
        )}
        {phase !== 'edit' && (
          <ProgressIndicator
            label={phase === 'running' ? `${ACTION_LABEL[code]} … ${formatNumber(processed)} von ${formatNumber(total)}`
              : `Fertig: ${formatNumber(okCount)} erledigt${logOpen.length ? ` (davon ${formatNumber(logOpen.length)} ohne Protokollabschluss)` : ''}, ${formatNumber(failed.length)} Fehler, ${formatNumber(skippedAll.length)} übersprungen bzw. abgelehnt`}
            percentComplete={total ? processed / total : 1}
          />
        )}
        {phase === 'done' && (failed.length > 0 || skippedAll.length > 0 || logOpen.length > 0) && (
          <div className={`${styles.bulkList} ${styles.dialogList}`}>
            {failed.concat(logOpen, skippedAll).slice(0, 25).map((r, i) => (
              <div key={i} className={`${styles.muted} ${styles.dialogListItem} ${styles.dialogListWrap} ${!(r.skipped || r.ok) ? styles.dialogListError : ''}`}>
                <Icon iconName={r.skipped || r.ok ? 'Info' : 'ErrorBadge'} /> <b>{r.name}:</b> {r.text}
              </div>
            ))}
          </div>
        )}
      </div>
      <DialogFooter>
        {phase === 'edit' && (
          <PrimaryButton text={`Für ${formatNumber(todo.length)} ausführen`} iconProps={{ iconName: 'LightningBolt' }} disabled={!canRun}
            styles={needsConfirm ? dangerButtonStyles(props.themeVars) : undefined}
            onClick={() => { run().catch(() => setPhase('done')); }}
            title={!plans ? 'Auswahl wird geprüft …' : !todo.length ? 'Nichts zu tun – alle ausgewählten Einträge werden übersprungen.'
              : needsPerson && !person ? 'Bitte eine Person wählen.' : !paramOk ? 'Bitte die Angaben vervollständigen.' : reason.trim().length < 5 ? 'Bitte eine Begründung angeben (mind. 5 Zeichen).'
                : !confirmOk ? 'Bitte zur Bestätigung LÖSCHEN eintippen.' : undefined} />
        )}
        {phase === 'running' && <DefaultButton text="Anhalten" iconProps={{ iconName: 'Stop' }} onClick={() => { stopRef.current = true; }} />}
        {phase !== 'running' && <DefaultButton text={phase === 'edit' ? 'Abbrechen' : 'Schließen'} onClick={() => props.onClose(okCount > 0 || failed.length > 0, phase === 'done' ? doneRef.current : [])} />}
      </DialogFooter>
    </Dialog>
  );
};
