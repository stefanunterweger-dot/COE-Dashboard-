import * as React from 'react';
import { Dialog, DialogFooter, DialogType, IDialogContentStyles, IDialogStyles } from '@fluentui/react/lib/Dialog';
import { DefaultButton, IButtonStyles, PrimaryButton } from '@fluentui/react/lib/Button';
import { IRawStyle } from '@fluentui/react/lib/Styling';
import { TextField } from '@fluentui/react/lib/TextField';
import { ChoiceGroup } from '@fluentui/react/lib/ChoiceGroup';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ProgressIndicator } from '@fluentui/react/lib/ProgressIndicator';
import { Icon } from '@fluentui/react/lib/Icon';
import { Link } from '@fluentui/react/lib/Link';
import { AadTokenProviderFactory, MSGraphClientFactory } from '@microsoft/sp-http';
import { ActionParamFields, defaultParams, hasParams, ParamValues, paramsSummary, paramsValid } from './ActionParamFields';
import styles from './CoeCockpit.module.scss';
import { IRecord } from '../models/ITableConfig';
import { ACTION_HINT, ACTION_LABEL, ActionCode, envSku, FINAL_STATUS, IActionItem, IActionRequest, resourceOf } from '../models/actions';
import { ActionService } from '../services/ActionService';
import { DataverseService } from '../services/DataverseService';
import { DirectActionService, runsDirect } from '../services/DirectActionService';
import { runLoggedAction } from '../services/actionRunner';
import { PIM_URL, PPAPI_RESOURCE } from '../services/PowerPlatformApiService';
import { checkAdminRole, RoleState } from '../services/RoleCheckService';
import { displayValue, isMailAddress, odataLikeLiteral } from '../utils/format';
import { BLACK, isHexColor, mix, readableOn, WHITE } from '../models/color';

/**
 * Gemeinsames Aussehen der Aktions-Dialoge (Einzel-, Sammel-Aktion, E-Mail): die Design-Variablen hängen am Dialog selbst
 * (auch Fußzeile und Schaltflächen), Titel 16/22, Ecken und Schaltflächen wie im übrigen Cockpit.
 */
export function dialogLook(themeVars: React.CSSProperties, main?: IRawStyle): { styles: Partial<IDialogStyles>; content: Partial<IDialogContentStyles> } {
  return {
    styles: {
      main: {
        ...(themeVars as unknown as IRawStyle),
        borderRadius: 'var(--coe-r-6, 6px)',
        selectors: {
          '.ms-Dialog-action .ms-Button': { borderRadius: 'var(--coe-r-6, 4px)' },
          '.ms-MessageBar .ms-Button': { borderRadius: 'var(--coe-r-6, 4px)' },
          '.ms-Dialog-action .ms-Button--default': { borderColor: 'var(--coe-input-border, #8a8886)' }
        },
        ...(main || {})
      }
    },
    content: {
      title: { fontSize: 16, lineHeight: 22, fontWeight: 600, padding: '20px 46px 4px 24px', color: 'var(--coe-text)' },
      subText: { margin: '0 0 16px', fontSize: 13, lineHeight: 18, fontWeight: 400, color: 'var(--coe-text-2)' },
      inner: { padding: '0 24px 20px' }
    }
  };
}

/**
 * Zerstörende Hauptschaltfläche (Löschen): Fläche in der Gefahrfarbe, Schrift automatisch lesbar (Nacht: dunkle Schrift).
 * Sonst ist Rot nie eine Schaltflächenfläche.
 */
export function dangerButtonStyles(themeVars: React.CSSProperties): IButtonStyles {
  const tv = themeVars as unknown as { [k: string]: string | undefined };
  const raw = tv['--coe-danger'];
  const danger = isHexColor(raw) ? raw : '#b3261e';
  const fg = readableOn(danger);
  const toward = fg === WHITE ? BLACK : WHITE;
  const hover = mix(danger, toward, 0.12);
  const pressed = mix(danger, toward, 0.24);
  return {
    root: { backgroundColor: danger, borderColor: danger, color: fg },
    rootHovered: { backgroundColor: hover, borderColor: hover, color: fg },
    rootPressed: { backgroundColor: pressed, borderColor: pressed, color: fg },
    icon: { color: fg },
    iconHovered: { color: fg },
    iconPressed: { color: fg }
  };
}

/** Löschen ist zerstörend (Hauptschaltfläche rot); Quarantäne, Ausschalten usw. sind umkehrbar und bleiben in der Bedienfarbe. */
export const DESTRUCTIVE: ActionCode[] = ['delete', 'envdelete', 'soldelete', 'solpurge', 'solpurgeflow', 'conndelete'];

/**
 * Dialog für eine Cockpit-Aktion: Zusammenfassung, Pflicht-Begründung, bei Besitzer/Freigaben die
 * Person bzw. Gruppe.
 *  - Die meisten Aktionen führt das Webpart direkt aus (Rechte der angemeldeten Person, Rolle
 *    „Power Platform Administrator“). Vorher wird der Eintrag im Aktionsprotokoll (SharePoint-Liste) mit
 *    „In Arbeit“ angelegt, danach mit dem Ergebnis abgeschlossen.
 *  - „Solution löschen“ braucht Rechte im Environment und geht als Auftrag („Angefordert“) an den Flow;
 *    der Dialog verfolgt den Status, bis der Flow ihn erledigt hat.
 */
export interface IActionTarget {
  logicalName: string;
  record: IRecord;
  code: ActionCode;
}

export interface IActionDialogProps {
  target: IActionTarget | undefined;
  actions: ActionService;
  /** Direkte Ausführung (ohne Flow) */
  direct: DirectActionService | undefined;
  /** Für die Prüfung der Admin-Rolle vor direkten Aktionen */
  tokenFactory?: AadTokenProviderFactory;
  dataverse: DataverseService | undefined;
  /** Für die Suche nach Sicherheitsgruppen */
  graphFactory?: MSGraphClientFactory;
  requestedBy: string;
  themeVars: React.CSSProperties;
  onFinished: (item: IActionItem) => void;
  onDismiss: () => void;
}

/** Abfrage-Takt für den Status (Vorschau setzt kürzere Werte). */
export const ACTION_TIMING = { pollMs: 5000, maxMs: 5 * 60000 };

interface IPrincipal { id: string; name: string; sub: string; isGroup: boolean }

const DANGER: ActionCode[] = ['delete', 'quarantine', 'flowoff', 'envdisable', 'envmanaged', 'envunmanaged', 'envdelete', 'envtoprod', 'envtosandbox', 'soldelete', 'solpurge', 'solpurgeflow', 'conndelete'];

export const ActionDialog: React.FC<IActionDialogProps> = props => {
  const { target } = props;
  const res = target ? resourceOf(target.logicalName, target.record) : undefined;
  const [code, setCode] = React.useState<ActionCode>('quarantine');
  const [reason, setReason] = React.useState<string>('');
  const [query, setQuery] = React.useState<string>('');
  const [suggestions, setSuggestions] = React.useState<IPrincipal[]>([]);
  const [picked, setPicked] = React.useState<IPrincipal | undefined>(undefined);
  const [shares, setShares] = React.useState<IPrincipal[] | undefined>(undefined);
  const [phase, setPhase] = React.useState<'edit' | 'sending' | 'waiting' | 'done'>('edit');
  const [item, setItem] = React.useState<IActionItem | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [logProblem, setLogProblem] = React.useState<string>('');
  const [role, setRole] = React.useState<RoleState | undefined>(undefined);
  /** „Environment löschen“: Name zur Bestätigung eintippen */
  const [confirmName, setConfirmName] = React.useState<string>('');
  /** Eingaben der Aktion (neuer Name, Sicherheitsgruppe, Freigabelimit, Lösungsprüfer …) */
  const [params, setParams] = React.useState<ParamValues>({});
  const pollRef = React.useRef<number>(0);

  React.useEffect(() => {
    if (!target) {
      return;
    }
    setCode(target.code);
    setReason('');
    setQuery('');
    setSuggestions([]);
    setPicked(undefined);
    setShares(undefined);
    setPhase('edit');
    setItem(undefined);
    setError('');
    setLogProblem('');
    setRole(undefined);
    setConfirmName('');
    setParams(defaultParams(target.code, target ? String(target.record.admin_displayname || '') : ''));
    pollRef.current++;
    // Direkte Aktionen laufen mit den eigenen Rechten – ist die Admin-Rolle (PIM) gerade aktiv?
    if (props.tokenFactory && runsDirect(target.code)) {
      checkAdminRole(props.tokenFactory, ['https://graph.microsoft.com', PPAPI_RESOURCE], false)
        .then(st => setRole(st.state), () => setRole('unknown'));
    }
  }, [target]);

  const needsPerson = code === 'setowner' || code === 'addviewer' || code === 'addeditor';

  // Vorschläge für Personen/Gruppen aus dem CoE (Power Platform User)
  React.useEffect(() => {
    const q = query.trim();
    if (!needsPerson || !props.dataverse || q.length < 2 || (picked && picked.name === q)) {
      setSuggestions([]);
      return;
    }
    const lit = odataLikeLiteral(q);
    const timer = window.setTimeout(() => {
      props.dataverse!.getRecords({
        key: '_principals', title: 'Power Platform User', logicalName: 'admin_powerplatformuser', icon: 'People', strictFilter: true,
        filter: `(contains(admin_displayname,'${lit}') or contains(admin_userprincipalname,'${lit}')) and (admin_type eq 'User' or admin_type eq 'Group')`,
        defaultSort: { field: 'admin_displayname', desc: false },
        columns: [
          { field: 'admin_displayname', label: 'Name', type: 'text' },
          { field: 'admin_userprincipalname', label: 'UPN', type: 'text' },
          { field: 'admin_type', label: 'Typ', type: 'text' }
        ]
      }, 8).then(r => setSuggestions(r.records.map(x => ({
        id: String(x[r.meta.primaryId] || ''),
        name: displayValue(x, 'admin_displayname'),
        sub: displayValue(x, 'admin_userprincipalname') || (String(x.admin_type) === 'Group' ? 'Gruppe' : ''),
        isGroup: String(x.admin_type) === 'Group'
      }))), () => setSuggestions([]));
    }, 300);
    return () => window.clearTimeout(timer);
  }, [query, needsPerson]);

  // Bestehende Freigaben (für „Freigabe entfernen“) aus dem CoE
  React.useEffect(() => {
    if (!target || !res || code !== 'removeuser' || !props.dataverse || shares) {
      return;
    }
    const lookup = res.type === 'app' ? '_admin_app_value' : '_admin_flow_value';
    props.dataverse.getRecords({
      key: '_shares', title: 'Freigaben', logicalName: 'admin_powerplatformuserrole', icon: 'People', strictFilter: true,
      filter: `${lookup} eq ${res.coeId} and statecode eq 0`,
      columns: [
        { field: '_admin_powerplatformuser_value', label: 'Person', type: 'text' },
        { field: 'admin_rolename', label: 'Rolle', type: 'text' }
      ]
    }, 500).then(async r => {
      const list = r.records
        .filter(x => !/^owner$/i.test(String(x.admin_rolename || '')) && !!x._admin_powerplatformuser_value)
        .map(x => ({
          id: String(x._admin_powerplatformuser_value).toLowerCase(),
          name: displayValue(x, '_admin_powerplatformuser_value'),
          sub: displayValue(x, 'admin_rolename'),
          isGroup: false
        }));
      // Gruppe oder Person? (Typ steht beim Power Platform User)
      const ids = list.map(x => x.id).filter((v, i, a) => a.indexOf(v) === i).slice(0, 100);
      for (let i = 0; i < ids.length; i += 25) {
        const part = ids.slice(i, i + 25);
        const t = await props.dataverse!.getRecords({
          key: '_principaltypes', title: 'Typ', logicalName: 'admin_powerplatformuser', icon: 'People', strictFilter: true,
          filter: part.map(id => `admin_powerplatformuserid eq ${id}`).join(' or '),
          columns: [{ field: 'admin_type', label: 'Typ', type: 'text' }]
        }, part.length).catch(() => undefined);
        (t ? t.records : []).forEach(x => {
          const pid = String(x.admin_powerplatformuserid || '').toLowerCase();
          list.forEach(s => { if (s.id === pid) { s.isGroup = String(x.admin_type) === 'Group'; } });
        });
      }
      setShares(list);
    }, () => setShares([]));
  }, [target, code]);

  if (!target || !res) {
    return null;
  }

  const typedMail = !picked && isMailAddress(query.trim()) ? query.trim() : '';
  const targetOk = !needsPerson ? (code !== 'removeuser' || !!picked) : (!!picked || !!typedMail);
  const reasonOk = reason.trim().length >= 5;
  const needsConfirm = code === 'envdelete';
  const confirmOk = !needsConfirm || (!!res.name.trim() && confirmName.trim().toLowerCase() === res.name.trim().toLowerCase());
  const paramOk = paramsValid(code, params);
  const canSend = phase === 'edit' && targetOk && reasonOk && confirmOk && paramOk;
  const final = !!item && FINAL_STATUS.indexOf(item.status) >= 0;
  const direct = runsDirect(code);

  const poll = (id: number, run: number, started: number): void => {
    window.setTimeout(() => {
      if (pollRef.current !== run) {
        return;
      }
      props.actions.get(id).then(it => {
        if (pollRef.current !== run || !it) {
          return;
        }
        setItem(it);
        if (FINAL_STATUS.indexOf(it.status) >= 0) {
          setPhase('done');
          props.onFinished(it);
        } else if (Date.now() - started < ACTION_TIMING.maxMs) {
          poll(id, run, started);
        } else {
          setPhase('done');
        }
      }, () => {
        if (pollRef.current === run && Date.now() - started < ACTION_TIMING.maxMs) {
          poll(id, run, started);
        }
      });
    }, ACTION_TIMING.pollMs);
  };

  /** Direkt ausführen: Protokolleintrag „In Arbeit“ → Aufruf → Ergebnis zurückschreiben (gemeinsamer Ablauf, services/actionRunner.ts). */
  const runDirect = async (request: IActionRequest): Promise<void> => {
    const run = ++pollRef.current;
    let base: IActionItem | undefined;
    let outcome;
    try {
      outcome = await runLoggedAction(request, { actions: props.actions, direct: props.direct, requestedBy: props.requestedBy, tokenFactory: props.tokenFactory }, {
        onLogged: id => {
          base = { ...request, id, status: 'In Arbeit', result: '', created: new Date().toISOString(), completedAt: '', requestedBy: props.requestedBy };
          setItem(base);
          setPhase('waiting');
        }
      });
    } catch (e) {
      setPhase('edit');
      setError(`Der Eintrag im Aktionsprotokoll konnte nicht angelegt werden – die Aktion wurde deshalb nicht ausgeführt. ${e instanceof Error ? e.message : String(e)}`);
      return;
    }
    const done: IActionItem = { ...(base as IActionItem), status: outcome.status, result: outcome.result, completedAt: new Date().toISOString() };
    props.onFinished(done);
    if (pollRef.current !== run) {
      return;
    }
    setItem(done);
    setLogProblem(outcome.logProblem);
    setPhase('done');
  };

  const send = (): void => {
    setPhase('sending');
    setError('');
    const person = picked || (typedMail ? { id: typedMail, name: typedMail, sub: '', isGroup: false } : undefined);
    const request: IActionRequest = {
      action: code, resourceType: res.type, resourceId: res.id, coeRecordId: res.coeId, resourceName: res.name,
      environmentId: res.env, targetUser: person ? person.id : '', targetName: person ? person.name : '', targetIsGroup: person ? person.isGroup : false,
      reason: reason.trim()
    };
    if (code === 'envdelete' && target && envSku(target.record) === 'developer') {
      request.devDelete = true;
    }
    if (hasParams(code)) {
      request.param = params;
      request.targetName = paramsSummary(code, params);
      if (code === 'envsecgroup') {
        request.targetUser = params.none === '1' ? '' : params.groupId || '';
        request.targetIsGroup = true;
      }
    }
    if (direct) {
      runDirect(request).catch((e: unknown) => { setPhase('edit'); setError(e instanceof Error ? e.message : String(e)); });
      return;
    }
    props.actions.add(request, props.requestedBy).then(
      id => {
        const run = ++pollRef.current;
        setItem({ id, action: code, resourceType: res.type, resourceId: res.id, coeRecordId: res.coeId, resourceName: res.name, environmentId: res.env, reason, status: 'Angefordert', result: '', created: new Date().toISOString(), completedAt: '', requestedBy: props.requestedBy });
        setPhase('waiting');
        poll(id, run, Date.now());
      },
      (e: unknown) => { setPhase('edit'); setError(e instanceof Error ? e.message : String(e)); }
    );
  };

  const statusText = item ? ({
    'Angefordert': phase === 'done'
      ? 'Der Flow hat den Auftrag bisher nicht übernommen (Status noch nicht „In Arbeit“). Im Panel der Ressource stehen die Prüfschritte; dort lässt sich der Auftrag auch zurückziehen.'
      : 'Auftrag angelegt – wartet auf den Flow (meist unter einer Minute) …',
    'In Arbeit': direct ? 'Wird ausgeführt und im Aktionsprotokoll vermerkt …' : 'Der Flow führt den Auftrag gerade aus …',
    'Erledigt': 'Erledigt.',
    'Fehler': 'Fehler beim Ausführen.',
    'Abgelehnt': 'Abgelehnt.'
  } as { [s: string]: string })[item.status] : '';

  const shareOptions: IDropdownOption[] = (shares || []).map(s => ({ key: s.id, text: `${s.name} – ${s.sub}` }));
  const look = dialogLook(props.themeVars);

  return (
    <Dialog
      hidden={false}
      onDismiss={props.onDismiss}
      minWidth={560}
      maxWidth={640}
      styles={look.styles}
      dialogContentProps={{ type: DialogType.normal, title: `${ACTION_LABEL[code]}`, subText: `${res.type === 'app' ? 'App' : res.type === 'flow' ? 'Flow' : res.type === 'solution' ? 'Solution' : res.type === 'connection' ? 'Verbindung' : 'Environment'} „${res.name}“`, styles: look.content }}
      modalProps={{ isBlocking: phase === 'sending' || phase === 'waiting' }}
    >
      <div className={styles.notify} style={props.themeVars}>
        <MessageBar messageBarType={DANGER.indexOf(code) >= 0 ? MessageBarType.severeWarning : MessageBarType.info} isMultiline={true}>
          {ACTION_HINT[code]}
        </MessageBar>

        {phase === 'edit' && (
          <div className={styles.actionHow}>
            <Icon iconName={direct ? 'LightningBolt' : 'Flow'} />
            <span>
              {direct
                ? 'Wird sofort mit deinen eigenen Rechten ausgeführt (aktive Rolle „Power Platform Administrator“) und im Aktionsprotokoll vermerkt.'
                : 'Braucht Rechte im Environment (System Administrator) – geht deshalb als Auftrag an den Flow „CoE Cockpit | Aktion ausführen“ (Dienstkonto) und wird im Aktionsprotokoll vermerkt.'}
            </span>
          </div>
        )}

        {phase === 'edit' && direct && role === 'inactive' && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
            Deine Rolle „Power Platform Administrator“ ist gerade nicht aktiv – Microsoft würde die Aktion ablehnen.{' '}
            <Link href={PIM_URL} target="_blank" rel="noopener noreferrer">In PIM aktivieren</Link>, danach einige Minuten warten bzw. neu anmelden.
          </MessageBar>
        )}

        {phase === 'edit' && direct && !props.direct && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>
            Direkte Aktionen sind in diesem Webpart nicht verfügbar (keine Anmeldung an den Microsoft-Schnittstellen möglich).
          </MessageBar>
        )}

        {phase === 'edit' && (code === 'addviewer' || code === 'addeditor') && res.type === 'app' && (
          <ChoiceGroup
            label="Rolle"
            selectedKey={code}
            options={[{ key: 'addviewer', text: 'Benutzer (darf die App verwenden)' }, { key: 'addeditor', text: 'Mitbesitzer (darf bearbeiten und freigeben)' }]}
            onChange={(_e, o) => o && setCode(o.key as ActionCode)}
          />
        )}

        {phase === 'edit' && needsPerson && (
          <div>
            <TextField
              label={code === 'setowner' ? 'Neuer Besitzer' : 'Person oder Gruppe'}
              placeholder="Name oder E-Mail-Adresse"
              value={picked ? picked.name : query}
              onChange={(_e, v) => { setPicked(undefined); setQuery(v || ''); }}
              description={typedMail ? 'Nicht im CoE – die Person wird über die E-Mail-Adresse gesucht (Microsoft Graph).' : 'Vorschläge aus dem CoE (Power Platform User). Personen außerhalb des CoE per E-Mail-Adresse.'}
            />
            {suggestions.length > 0 && !picked && (
              <div className={styles.actionSuggest} role="listbox" aria-label="Vorschläge">
                {suggestions.filter(s => code !== 'setowner' || !s.isGroup).map(s => (
                  <button key={s.id} type="button" role="option" aria-selected={false} className={styles.searchItem} onClick={() => { setPicked(s); setSuggestions([]); }}>
                    <span className={styles.searchItemTitle}><Icon iconName={s.isGroup ? 'Group' : 'Contact'} /> {s.name}</span>
                    {s.sub && <span className={styles.searchItemSub}>{s.sub}</span>}
                  </button>
                ))}
              </div>
            )}
          </div>
        )}

        {phase === 'edit' && code === 'removeuser' && (
          <Dropdown
            label="Freigabe"
            placeholder={shares === undefined ? 'Freigaben werden geladen …' : shareOptions.length ? 'Person oder Gruppe wählen' : 'Keine entfernbaren Freigaben im CoE'}
            options={shareOptions}
            selectedKey={picked ? picked.id : undefined}
            disabled={!shareOptions.length}
            onChange={(_e, o) => setPicked((shares || []).filter(s => s.id === (o && o.key))[0])}
          />
        )}

        {phase === 'edit' && hasParams(code) && (
          <ActionParamFields code={code} value={params} onChange={setParams} graphFactory={props.graphFactory} />
        )}

        {phase === 'edit' && needsConfirm && (
          <TextField
            label="Zur Bestätigung den Namen des Environments eintippen"
            required={true}
            value={confirmName}
            onChange={(_e, v) => setConfirmName(v || '')}
            placeholder={res.name}
            data-env-confirm="1"
            description={`Genau „${res.name}“ – erst dann lässt sich das Löschen ausführen.`}
          />
        )}

        {phase === 'edit' && (
          <TextField
            label="Begründung"
            required={true}
            multiline={true}
            rows={3}
            value={reason}
            onChange={(_e, v) => setReason(v || '')}
            placeholder="Warum? (wird im Aktionsprotokoll gespeichert)"
          />
        )}

        {error && <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>{direct ? error : `Auftrag konnte nicht angelegt werden: ${error}`}</MessageBar>}

        {item && (
          <div className={styles.actionStatus}>
            {!final && <ProgressIndicator label={`${direct ? 'Protokoll' : 'Auftrag'} #${item.id}`} description={statusText} />}
            {final && (
              <MessageBar messageBarType={item.status === 'Erledigt' ? MessageBarType.success : MessageBarType.error} isMultiline={true}>
                <b>{direct ? 'Protokoll' : 'Auftrag'} #{item.id}: {item.status}</b>{item.result ? ` – ${item.result}` : ''}
              </MessageBar>
            )}
            {logProblem && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
                Das Ergebnis konnte nicht ins Aktionsprotokoll geschrieben werden ({logProblem}). Der Eintrag #{item.id} steht dort noch auf „In Arbeit“.
              </MessageBar>
            )}
            {phase === 'done' && !final && !direct && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
                Der Flow hat den Auftrag noch nicht übernommen – ist er ausgeschaltet, noch nicht eingerichtet oder läuft das Cockpit auf einer
                anderen Website als der im Flow hinterlegten (Umgebungsvariable „coeck_CockpitSiteUrl“)? Den Stand siehst du im Aktionsprotokoll.
                Nach 30 Minuten ohne Übernahme gibt das Cockpit die Solution wieder frei (der Flow ab Version 1.3.0.0 führt so alte Aufträge nicht mehr
                aus); den Auftrag dann im Panel der Ressource mit „Auftrag zurückziehen“ auf „Abgelehnt“ setzen.
              </MessageBar>
            )}
          </div>
        )}
      </div>
      <DialogFooter>
        {phase === 'edit' && (
          <PrimaryButton text={direct ? 'Ausführen' : 'Auftrag senden'} iconProps={{ iconName: direct ? 'LightningBolt' : 'Send' }} disabled={!canSend || (direct && !props.direct)} onClick={send}
            styles={DESTRUCTIVE.indexOf(code) >= 0 ? dangerButtonStyles(props.themeVars) : undefined}
            title={!reasonOk ? 'Bitte eine Begründung angeben (mind. 5 Zeichen).' : !targetOk ? 'Bitte Person bzw. Freigabe wählen.'
              : !confirmOk ? 'Bitte zur Bestätigung den Namen des Environments eintippen.' : !paramOk ? 'Bitte die Angaben vervollständigen.' : undefined} />
        )}
        <DefaultButton text={phase === 'edit' ? 'Abbrechen' : 'Schließen'} disabled={phase === 'sending' || (direct && phase === 'waiting')} onClick={() => { pollRef.current++; props.onDismiss(); }} />
      </DialogFooter>
    </Dialog>
  );
};
