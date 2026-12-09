import * as React from 'react';
import { AadTokenProviderFactory } from '@microsoft/sp-http';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { TextField } from '@fluentui/react/lib/TextField';
import { Toggle } from '@fluentui/react/lib/Toggle';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import styles from './CoeCockpit.module.scss';
import { ACTION_HINT, IActionRequest } from '../models/actions';
import { CREDITS_ALLOC_MAX, ICreditRow, IEnvAllocation, readAssignable, readEnvAllocation } from '../models/copilotCredits';
import { ActionService } from '../services/ActionService';
import { DirectActionService } from '../services/DirectActionService';
import { IRunOutcome, runLoggedAction } from '../services/actionRunner';
import { PowerPlatformApiService, PpApiError } from '../services/PowerPlatformApiService';
import { formatNumber } from '../utils/format';

/** Was die Ansicht zum Ändern der Zuweisung braucht (aus dem Cockpit). */
export interface ICreditEditContext {
  /** Darf ändern (Gruppe + aktive Rolle + Aktionsliste) */
  canAct: boolean;
  /** Warum nicht (Hinweis am Knopf) */
  actHint: string;
  actions: ActionService | undefined;
  direct: DirectActionService | undefined;
  requestedBy: string;
  tokenFactory?: AadTokenProviderFactory;
  onActionsChanged: () => void;
}

export interface ICreditAllocationDialogProps {
  api: PowerPlatformApiService;
  row: ICreditRow;
  ctx: ICreditEditContext;
  onClose: () => void;
  /** Nach erfolgreicher Änderung: neue Werte für die Tabelle */
  onSaved: (envId: string, allocated: number, autoAllocated: number, tenantPool: boolean | undefined, liveBefore?: number) => void;
}

/** Ganzzahl aus der Eingabe (Tausenderpunkte/Leerzeichen erlaubt); NaN = ungültig */
export function parseCredits(text: string): number {
  const t = String(text || '').replace(/[\s.  ']/g, '');
  return /^\d+$/.test(t) ? Number(t) : NaN;
}

/**
 * Dialog „Copilot-Credits zuweisen“: liest die Zuweisung des Environments und die freie Menge im Tenant live, prüft die
 * Eingabe und führt die Änderung als protokollierte Aktion („creditalloc“) mit den Rechten der angemeldeten Person aus.
 */
export const CreditAllocationDialog: React.FC<ICreditAllocationDialogProps> = props => {
  const { api, row, ctx } = props;
  const [live, setLive] = React.useState<IEnvAllocation | undefined>(undefined);
  const [free, setFree] = React.useState<number | undefined>(undefined);
  const [loadError, setLoadError] = React.useState('');
  const [value, setValue] = React.useState('');
  const [pool, setPool] = React.useState<boolean>(false);
  const [reason, setReason] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [outcome, setOutcome] = React.useState<IRunOutcome | undefined>(undefined);
  const [runError, setRunError] = React.useState('');

  const load = (): void => {
    setLoadError('');
    setLive(undefined);
    Promise.all([readEnvAllocation(api, row.environmentId), readAssignable(api)]).then(([a, f]) => {
      setLive(a);
      setFree(f);
      setValue(String(a.allocated));
      setPool(a.tenantPool === true);
    }, (e: PpApiError) => setLoadError(e && e.message ? e.message : String(e)));
  };
  React.useEffect(load, [row.environmentId]);

  const target = parseCredits(value);
  const valid = !isNaN(target) && target >= 0 && target <= CREDITS_ALLOC_MAX;
  const more = live && valid ? target - live.allocated : 0;
  const tooMuch = free !== undefined && more > 0 && more > free;
  const poolChanged = !!live && pool !== (live.tenantPool === true);
  const changed = !!live && valid && (target !== live.allocated || poolChanged);
  const used = row.consumed;
  const belowUsed = valid && used !== undefined && live !== undefined && target + live.autoAllocated < used;
  const done = !!outcome;
  const canSave = !!live && changed && !tooMuch && !busy && !done && ctx.canAct && !!ctx.actions;

  const save = async (): Promise<void> => {
    if (!live || !ctx.actions) {
      return;
    }
    setBusy(true);
    setRunError('');
    const req: IActionRequest = {
      action: 'creditalloc',
      resourceType: 'environment',
      resourceId: row.environmentId,
      coeRecordId: '',
      resourceName: row.name,
      environmentId: row.environmentId,
      targetName: `${formatNumber(live.allocated)} → ${formatNumber(target)} Copilot-Credits${poolChanged ? `, Tenant-Kapazität ${pool ? 'ein' : 'aus'}` : ''}`,
      reason: reason.trim() || 'Zuweisung im CoE Cockpit geändert',
      param: { allocated: String(target), tenantPool: poolChanged ? String(pool) : '', expected: String(live.allocated) }
    };
    try {
      const o = await runLoggedAction(req, { actions: ctx.actions, direct: ctx.direct, requestedBy: ctx.requestedBy, tokenFactory: ctx.tokenFactory });
      setOutcome(o);
      if (o.status === 'Erledigt') {
        props.onSaved(row.environmentId, target, live.autoAllocated, poolChanged ? pool : live.tenantPool, live.allocated + live.autoAllocated);
      }
      ctx.onActionsChanged();
    } catch (e) {
      setRunError(`Der Eintrag im Aktionsprotokoll konnte nicht angelegt werden – nichts geändert. ${e instanceof Error ? e.message : String(e)}`);
    } finally {
      setBusy(false);
    }
  };

  const info = (label: string, v: React.ReactNode, hint?: string): JSX.Element => (
    <div className={styles.creditFact} title={hint}>
      <span className={styles.creditFactLabel}>{label}</span>
      <span className={styles.creditFactValue}>{v}</span>
    </div>
  );

  return (
    <Dialog
      hidden={false}
      onDismiss={() => !busy && props.onClose()}
      minWidth={520}
      maxWidth={620}
      dialogContentProps={{ type: DialogType.normal, title: 'Copilot-Credits zuweisen', subText: row.name }}
      modalProps={{ isBlocking: busy }}
    >
      <div className={styles.notify} data-credit-dialog="1">
        {!live && !loadError && <Spinner size={SpinnerSize.small} label="Aktuelle Zuweisung wird live bei Microsoft gelesen …" />}
        {loadError && (
          <MessageBar messageBarType={MessageBarType.error} actions={<DefaultButton text="Erneut versuchen" onClick={load} />}>
            Zuweisung nicht lesbar: {loadError}
          </MessageBar>
        )}
        {live && (
          <>
            <div className={styles.creditFacts} data-credit-facts="1">
              {info('Manuell zugewiesen', formatNumber(live.allocated), 'Laut Microsoft, eben live gelesen')}
              {live.autoAllocated > 0 && info('Automatisch zugewiesen', formatNumber(live.autoAllocated), 'Von Microsoft automatisch zugewiesen (z. B. aus Lizenzen) – hier nicht änderbar')}
              {info('Prepaid verbraucht', used === undefined ? '–' : formatNumber(Math.round(used)))}
              {info('Noch zuweisbar im Tenant', free === undefined ? '–' : formatNumber(Math.max(0, free)), 'Gekauft minus bereits zugewiesen (alle Environments), live gelesen')}
            </div>
            <TextField
              label="Neue manuelle Zuweisung (Copilot-Credits)"
              value={value}
              onChange={(_e, v) => setValue(v || '')}
              disabled={busy || done}
              inputMode="numeric"
              data-credit-input="1"
              errorMessage={value.trim() && !valid ? `Bitte eine ganze Zahl von 0 bis ${formatNumber(CREDITS_ALLOC_MAX)}.`
                : tooMuch ? `Nicht genug frei: höchstens ${formatNumber(live.allocated + Math.max(0, free || 0))} (noch zuweisbar ${formatNumber(Math.max(0, free || 0))}).` : undefined}
              description={valid && changed && target !== live.allocated ? `${more > 0 ? '+' : ''}${formatNumber(more)} gegenüber jetzt` : undefined}
            />
            <Toggle
              label="Aus der verfügbaren Tenant-Kapazität ziehen"
              inlineLabel
              checked={pool}
              onChange={(_e, c) => setPool(!!c)}
              disabled={busy || done}
              data-credit-pool="1"
            />
            <div className={styles.muted}>
              Ist die Zuweisung aufgebraucht, nutzen Agents dieses Environments dann weiter freie Credits des Tenants{row.payGo ? ' – zusätzlich verrechnet der Abrechnungsplan (Pay-as-you-go)' : ''}.
            </div>
            {belowUsed && (
              <MessageBar messageBarType={MessageBarType.warning}>
                Weniger als bereits verbraucht ({formatNumber(Math.round(used || 0))}). Agents laufen dann nur weiter mit Tenant-Kapazität
                {row.payGo ? ' oder Pay-as-you-go' : ''} – sonst werden sie gestoppt.
              </MessageBar>
            )}
            <TextField label="Grund (für das Aktionsprotokoll)" value={reason} onChange={(_e, v) => setReason(v || '')} disabled={busy || done} />
            <div className={styles.muted}>{ACTION_HINT.creditalloc}</div>
            {!ctx.canAct && <MessageBar messageBarType={MessageBarType.warning}>{ctx.actHint || 'Ändern ist nicht möglich.'}</MessageBar>}
          </>
        )}
        {busy && <Spinner size={SpinnerSize.small} label="Wird bei Microsoft geändert und nachgelesen …" />}
        {runError && <MessageBar messageBarType={MessageBarType.error}>{runError}</MessageBar>}
        {outcome && (
          <MessageBar messageBarType={outcome.status === 'Erledigt' ? MessageBarType.success : outcome.status === 'Abgelehnt' ? MessageBarType.warning : MessageBarType.error} data-credit-result={outcome.status}>
            {outcome.result}
            {outcome.logProblem ? ` (Aktionsprotokoll nicht aktualisiert: ${outcome.logProblem})` : ''}
          </MessageBar>
        )}
      </div>
      <DialogFooter>
        {!done && <PrimaryButton text="Speichern" iconProps={{ iconName: 'Save' }} disabled={!canSave} onClick={() => { save().catch(() => setBusy(false)); }} data-credit-save="1" />}
        <DefaultButton text={done ? 'Schließen' : 'Abbrechen'} disabled={busy} onClick={props.onClose} />
      </DialogFooter>
    </Dialog>
  );
};
