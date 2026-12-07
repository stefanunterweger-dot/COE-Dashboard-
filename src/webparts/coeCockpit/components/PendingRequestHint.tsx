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
 * Offener Auftrag an den Flow im Panel: lädt den Stand regelmäßig nach (sonst bliebe „Angefordert“ stehen, obwohl der Flow ihn
 * längst erledigt hat) und zeigt nach drei Minuten ohne Übernahme die Prüfschritte und „Auftrag zurückziehen“. Zurückziehen setzt
 * den Eintrag auf „Abgelehnt“ – nur solange er noch „Angefordert“ ist; die Auslösebedingung des Flows übergeht ihn dann.
 */
export const PendingRequestHint: React.FC<IPendingRequestHintProps> = props => {
  const { item, actions } = props;
  const [now, setNow] = React.useState<number>(() => Date.now());
  const [busy, setBusy] = React.useState<boolean>(false);
  const [message, setMessage] = React.useState<string>('');
  const onChangedRef = React.useRef(props.onChanged);
  onChangedRef.current = props.onChanged;

  React.useEffect(() => {
    if (!actions) {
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
  }, [actions, item.id, item.status]);

  const created = Date.parse(item.created);
  const age = isNaN(created) ? 0 : now - created;
  if (item.status !== 'Angefordert' || age < PENDING_HINT_MS) {
    return null;
  }
  const minutes = Math.floor(age / 60000);

  const withdraw = (): void => {
    if (!actions || busy) {
      return;
    }
    setBusy(true);
    setMessage('');
    actions.get(item.id).then(async it => {
      if (!it) {
        setMessage('Der Auftrag ist nicht mehr in der Liste „CoE Cockpit Aktionen“.');
      } else if (it.status !== 'Angefordert') {
        setMessage(`Der Flow hat den Auftrag inzwischen übernommen (Status „${it.status}“) – zurückziehen geht nicht mehr.`);
      } else {
        await actions.complete(item.id, 'Abgelehnt',
          `Zurückgezogen von ${props.by}: Der Flow „CoE Cockpit | Aktion ausführen“ hat den Auftrag nach ${minutes} Minuten nicht übernommen – nichts ausgeführt.`);
      }
      setBusy(false);
      onChangedRef.current();
    }).catch((e: unknown) => {
      setBusy(false);
      setMessage(`Zurückziehen nicht möglich: ${e instanceof Error ? e.message : String(e)}`);
    });
  };

  return (
    <div className={styles.pendingHint} data-pending-hint={item.id}>
      <div>
        <Icon iconName="Warning" /> <strong>Der Flow hat den Auftrag seit {minutes} Minuten nicht übernommen – es wurde noch nichts ausgeführt.</strong>
      </div>
      <div className={styles.muted}>
        Prüfen im CoE-Environment (make.powerapps.com → Lösung „CoE Cockpit Aktionen“ → Flow „CoE Cockpit | Aktion ausführen“): eingeschaltet bzw. nicht
        ausgesetzt? Ausführungsverlauf leer → Umgebungsvariablen „SharePoint-Website“ und „Name der Aktionsliste“ prüfen; Ausführung fehlgeschlagen →
        meist fehlt dem Dienstkonto „Bearbeiten“ auf der Liste „CoE Cockpit Aktionen“. Nach 30 Minuten gibt das Cockpit die Ressource ohnehin wieder frei.
      </div>
      {message && <div className={styles.muted} role="status">{message}</div>}
      <div>
        <DefaultButton text={busy ? 'Wird zurückgezogen …' : 'Auftrag zurückziehen'} iconProps={{ iconName: 'Undo' }} onClick={withdraw} disabled={busy || !actions}
          title="Setzt den Auftrag auf „Abgelehnt“ – der Flow übergeht ihn dann, auch wenn er später doch noch anläuft." data-pending-withdraw={item.id} />
      </div>
    </div>
  );
};
