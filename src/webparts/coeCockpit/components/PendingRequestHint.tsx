import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { DefaultButton } from '@fluentui/react/lib/Button';
import styles from './CoeCockpit.module.scss';
import { IActionItem } from '../models/actions';
import { ActionService } from '../services/ActionService';

/** Ab wann ein Auftrag „Angefordert“ als „vom Flow nicht übernommen“ gilt (der Auslöser fragt die Liste jede Minute ab) */
export const PENDING_HINT_MS = 3 * 60000;
/** Wie oft der Stand eines offenen Auftrags im Panel nachgeladen wird */
export const PENDING_POLL_MS = 15000;

export interface IPendingRequestHintProps {
  item: IActionItem;
  actions: ActionService | undefined;
  /** Name der angemeldeten Person (steht im Ergebnis beim Zurückziehen) */
  by: string;
  /** Aktionsprotokoll neu laden (Status hat sich geändert bzw. Auftrag zurückgezogen) */
  onChanged: () => void;
}

/**
 * Auftrag an den Flow im Panel: lädt offene Aufträge regelmäßig nach (sonst bliebe „Angefordert“ stehen, obwohl der Flow ihn
 * längst erledigt hat) und zeigt nach drei Minuten ohne Übernahme die Prüfschritte und „Auftrag zurückziehen“. Zurückziehen setzt
 * den Eintrag auf „Abgelehnt“ – nur solange er „Angefordert“ und seit dem Lesen unverändert ist (ETag, ActionService.withdraw); der Flow
 * (ab 1.3.0.0) liest den Auftrag vor dem Start erneut und führt ihn dann nicht aus. Die Rückmeldung bleibt stehen, auch wenn der
 * Eintrag danach endgültig ist (die Komponente steht deshalb an jedem Eintrag und zeigt sonst nichts).
 */
export const PendingRequestHint: React.FC<IPendingRequestHintProps> = props => {
  const { item, actions } = props;
  const [now, setNow] = React.useState<number>(() => Date.now());
  const [busy, setBusy] = React.useState<boolean>(false);
  const [message, setMessage] = React.useState<string>('');
  const onChangedRef = React.useRef(props.onChanged);
  onChangedRef.current = props.onChanged;

  const open = item.status === 'Angefordert' || item.status === 'In Arbeit';
  React.useEffect(() => {
    if (!actions || !open) {
      return undefined;
    }
    let alive = true;
    const timer = window.setInterval(() => {
      setNow(Date.now());
      actions.get(item.id).then(it => {
        if (alive && it && it.status !== item.status) {
          onChangedRef.current();
        }
      }, () => undefined);
    }, PENDING_POLL_MS);
    return () => { alive = false; window.clearInterval(timer); };
  }, [actions, item.id, item.status, open]);

  const created = Date.parse(item.created);
  const age = isNaN(created) ? 0 : now - created;
  const minutes = Math.floor(age / 60000);
  const note = message ? <div className={styles.muted} role="status" data-pending-message={item.id}>{message}</div> : null;
  if (item.status !== 'Angefordert' || age < PENDING_HINT_MS) {
    return note;
  }

  const withdraw = (): void => {
    if (!actions || busy) {
      return;
    }
    setBusy(true);
    setMessage('');
    actions.withdraw(item.id, `Zurückgezogen von ${props.by}: Der Flow „CoE Cockpit | Aktion ausführen“ hatte den Auftrag nach ${minutes} Minuten nicht übernommen.`)
      .then(r => {
        setBusy(false);
        if (r.done) {
          setMessage('Auftrag zurückgezogen (Status „Abgelehnt“) – der Flow führt ihn nicht mehr aus (ab Flow-Version 1.3.0.0).');
        } else if (!r.status) {
          setMessage('Der Auftrag ist nicht mehr in der Liste „CoE Cockpit Aktionen“.');
        } else if (r.status === 'Abgelehnt') {
          setMessage('Der Auftrag ist bereits „Abgelehnt“ (z. B. schon zurückgezogen) – nichts geändert.');
        } else if (r.status === 'Angefordert') {
          setMessage('Der Auftrag wurde inzwischen geändert, steht aber noch auf „Angefordert“ – nichts geändert, bitte erneut zurückziehen.');
        } else {
          setMessage(`Der Flow hat den Auftrag inzwischen übernommen (Status „${r.status}“) – zurückziehen geht nicht mehr.`);
        }
        onChangedRef.current();
      }, (e: unknown) => {
        setBusy(false);
        setMessage(`Zurückziehen nicht möglich: ${e instanceof Error ? e.message : String(e)}`);
      });
  };

  return (
    <div className={styles.pendingHint} data-pending-hint={item.id}>
      <div>
        <Icon iconName="Warning" /> <strong>Der Flow hat den Auftrag seit {minutes} Minuten nicht übernommen (Status nicht „In Arbeit“).</strong>
      </div>
      <div className={styles.muted}>
        Prüfen im CoE-Environment (make.powerapps.com → Lösung „CoE Cockpit Aktionen“ → Flow „CoE Cockpit | Aktion ausführen“): eingeschaltet bzw. nicht
        ausgesetzt? Ausführungsverlauf leer → Umgebungsvariablen „SharePoint-Website“ und „Name der Aktionsliste“ prüfen; Ausführung fehlgeschlagen →
        meist fehlt dem Dienstkonto „Bearbeiten“ auf der Liste „CoE Cockpit Aktionen“. Ab Flow-Version 1.3.0.0 gilt: Was noch auf „Angefordert“ steht,
        wurde nicht ausgeführt, und Aufträge, die älter als 30 Minuten sind, führt der Flow nicht mehr aus (das Cockpit gibt die Ressource dann wieder frei).
      </div>
      {note}
      <div>
        <DefaultButton text={busy ? 'Wird zurückgezogen …' : 'Auftrag zurückziehen'} iconProps={{ iconName: 'Undo' }} onClick={withdraw} disabled={busy || !actions}
          title="Setzt den Auftrag auf „Abgelehnt“ – nur, solange der Flow ihn nicht übernommen hat. Der Flow (ab 1.3.0.0) führt ihn dann nicht mehr aus." data-pending-withdraw={item.id} />
      </div>
    </div>
  );
};
