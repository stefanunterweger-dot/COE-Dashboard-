import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { TextField } from '@fluentui/react/lib/TextField';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { AadTokenProviderFactory } from '@microsoft/sp-http';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { ActionService } from '../services/ActionService';
import { DirectActionService } from '../services/DirectActionService';
import { runLoggedAction } from '../services/actionRunner';

/**
 * Tenant-Einstellungen (Governance): die wichtigsten tenantweiten Schalter der Power Platform lesen und ändern – wie im Admin
 * Center bzw. mit Set-TenantSettings. Jede Änderung braucht eine Begründung und steht im Aktionsprotokoll. Dazu (nur lesend)
 * die Mandantenisolation.
 */
export const TENANT_KEY = 'tenant-settings';

interface ISetting {
  path: string;
  label: string;
  hint: string;
  /** Anzeige je Wert */
  on: string;
  off: string;
  /** empfohlener Wert (Governance) – undefined = Geschmackssache */
  recommended?: boolean;
  group: string;
}

const G_CREATE = 'Wer darf anlegen?';
const G_SHARE = 'Teilen';
const G_AI = 'Copilot & KI';
const G_LIC = 'Lizenzen, Kapazität & Berichte';

const SETTINGS: ISetting[] = [
  { group: G_CREATE, path: 'disableEnvironmentCreationByNonAdminUsers', label: 'Produktions- und Sandbox-Environments anlegen', hint: 'Bei „Nur Admins“ können Maker keine Produktions- oder Sandbox-Environments anlegen.', on: 'Nur Admins', off: 'Alle', recommended: true },
  { group: G_CREATE, path: 'disableTrialEnvironmentCreationByNonAdminUsers', label: 'Testversionen anlegen', hint: 'Test-Environments (30 Tage) nur durch Admins.', on: 'Nur Admins', off: 'Alle', recommended: true },
  { group: G_CREATE, path: 'powerPlatform.governance.disableDeveloperEnvironmentCreationByNonAdminUsers', label: 'Developer-Environments anlegen', hint: 'Achtung: Das Environment-Routing (unten) legt trotzdem persönliche Developer-Environments an.', on: 'Nur Admins', off: 'Alle' },
  { group: G_CREATE, path: 'powerPlatform.governance.enableDefaultEnvironmentRouting', label: 'Environment-Routing', hint: 'Neue Maker landen automatisch in einem eigenen (Managed) Developer-Environment statt im Default Environment.', on: 'Ein', off: 'Aus' },
  { group: G_CREATE, path: 'disablePortalsCreationByNonAdminUsers', label: 'Power-Pages-Websites anlegen', hint: 'Websites nur durch Admins.', on: 'Nur Admins', off: 'Alle', recommended: true },
  { group: G_CREATE, path: 'powerPlatform.licensing.disableBillingPolicyCreationByNonAdminUsers', label: 'Abrechnungspläne (Pay-as-you-go) anlegen', hint: 'Abrechnungspläne nur durch Admins.', on: 'Nur Admins', off: 'Alle', recommended: true },
  { group: G_CREATE, path: 'disableCapacityAllocationByEnvironmentAdmins', label: 'Add-on-Kapazität zuweisen', hint: 'Nur Power-Platform-Admins weisen Add-on-Kapazität (z. B. Copilot Credits) zu, nicht Environment-Admins.', on: 'Nur Admins', off: 'Auch Environment-Admins' },
  { group: G_SHARE, path: 'powerPlatform.powerApps.disableShareWithEveryone', label: 'Apps mit „Jeder“ teilen', hint: 'Bei „Gesperrt“ können nur Admins Apps für die ganze Organisation freigeben.', on: 'Gesperrt', off: 'Erlaubt', recommended: true },
  { group: G_SHARE, path: 'powerPlatform.powerApps.disableConnectionSharingWithEveryone', label: 'Verbindungen mit „Jeder“ teilen', hint: 'Verbindungen nicht für die ganze Organisation freigeben.', on: 'Gesperrt', off: 'Erlaubt', recommended: true },
  { group: G_SHARE, path: 'powerPlatform.powerApps.enableGuestsToMake', label: 'Gäste dürfen Apps erstellen', hint: 'Gastbenutzer (B2B) dürfen Apps erstellen und bearbeiten.', on: 'Erlaubt', off: 'Gesperrt', recommended: false },
  { group: G_AI, path: 'powerPlatform.intelligence.disableCopilot', label: 'Copilot in Power Apps', hint: 'Copilot-Funktionen in Power Apps.', on: 'Aus', off: 'Ein' },
  { group: G_AI, path: 'powerPlatform.powerAutomate.disableCopilot', label: 'Copilot in Power Automate', hint: 'Copilot-Funktionen in Power Automate.', on: 'Aus', off: 'Ein' },
  { group: G_AI, path: 'powerPlatform.licensing.disableUseOfUnassignedAIBuilderCredits', label: 'Nicht zugewiesene AI-Builder-Credits', hint: 'Environments ohne Zuweisung dürfen keine AI-Builder-Credits aus dem Tenant-Pool verbrauchen.', on: 'Gesperrt', off: 'Erlaubt' },
  { group: G_LIC, path: 'powerPlatform.licensing.enableTenantCapacityReportForEnvironmentAdmins', label: 'Kapazitätsbericht für Environment-Admins', hint: 'Environment-Admins sehen die Kapazität des Tenants.', on: 'Sichtbar', off: 'Nur Admins' },
  { group: G_LIC, path: 'powerPlatform.licensing.enableTenantLicensingReportForEnvironmentAdmins', label: 'Lizenzbericht für Environment-Admins', hint: 'Environment-Admins sehen den Lizenzbericht.', on: 'Sichtbar', off: 'Nur Admins' },
  { group: G_LIC, path: 'powerPlatform.licensing.applyAutoClaimToOnlyManagedEnvironments', label: 'Auto-Claim nur in Managed Environments', hint: 'Automatische Lizenzzuweisung (Auto-Claim) gilt nur für Managed Environments.', on: 'Ja', off: 'Nein' },
  { group: G_LIC, path: 'powerPlatform.governance.disableAdminDigest', label: 'Wöchentlicher Admin-Digest', hint: 'E-Mail mit der Wochenübersicht an die Admins.', on: 'Aus', off: 'Ein' }
];

function valueAt(obj: { [k: string]: unknown } | undefined, path: string): boolean | undefined {
  let node: unknown = obj;
  for (const part of path.split('.')) {
    if (!node || typeof node !== 'object') {
      return undefined;
    }
    node = (node as { [k: string]: unknown })[part];
  }
  return node === true ? true : node === false ? false : undefined;
}

export interface ITenantSettingsViewProps {
  direct: DirectActionService;
  actions: ActionService | undefined;
  canAct: boolean;
  actHint: string;
  requestedBy: string;
  tokenFactory?: AadTokenProviderFactory;
  themeVars: React.CSSProperties;
  onChanged: () => void;
}

export const TenantSettingsView: React.FC<ITenantSettingsViewProps> = props => {
  const [settings, setSettings] = React.useState<{ [k: string]: unknown } | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [isolation, setIsolation] = React.useState<{ state: 'loading' | 'none' | 'ok' | 'error'; data?: { isDisabled?: boolean; allowedTenants?: { tenantId?: string; direction?: { inbound?: boolean; outbound?: boolean } }[] }; error?: string }>({ state: 'loading' });
  const [edit, setEdit] = React.useState<{ s: ISetting; next: boolean } | undefined>(undefined);
  const [reason, setReason] = React.useState<string>('');
  const [busy, setBusy] = React.useState<boolean>(false);
  const [result, setResult] = React.useState<{ ok: boolean; text: string } | undefined>(undefined);

  const load = (): void => {
    setError('');
    setSettings(undefined);
    props.direct.tenantSettings().then(setSettings, (e: unknown) => setError(e instanceof Error ? e.message : String(e)));
    setIsolation({ state: 'loading' });
    props.direct.tenantIsolation().then(
      d => setIsolation(d ? { state: 'ok', data: d } : { state: 'none' }),
      (e: unknown) => setIsolation({ state: 'error', error: e instanceof Error ? e.message : String(e) })
    );
  };
  React.useEffect(load, []);

  const apply = async (): Promise<void> => {
    if (!edit || !props.actions) {
      return;
    }
    setBusy(true);
    setResult(undefined);
    const cur = valueAt(settings, edit.s.path);
    const label = `${edit.s.label}: ${cur === undefined ? '?' : cur ? edit.s.on : edit.s.off} → ${edit.next ? edit.s.on : edit.s.off}`;
    try {
      const o = await runLoggedAction({
        action: 'tenantsetting', resourceType: 'tenant', resourceId: 'tenant', coeRecordId: '', resourceName: 'Tenant-Einstellungen', environmentId: '',
        targetUser: edit.s.path, targetName: label, targetIsGroup: false, reason: reason.trim(), param: { path: edit.s.path, value: String(edit.next) }
      }, { actions: props.actions, direct: props.direct, requestedBy: props.requestedBy, tokenFactory: props.tokenFactory });
      setResult({ ok: o.status === 'Erledigt', text: o.result });
      if (o.status === 'Erledigt') {
        setEdit(undefined);
        setReason('');
        load();
        props.onChanged();
      }
    } catch (e) {
      setResult({ ok: false, text: `Protokolleintrag nicht möglich – nicht geändert: ${e instanceof Error ? e.message : String(e)}` });
    }
    setBusy(false);
  };

  const groups = SETTINGS.map(s => s.group).filter((g, i, a) => a.indexOf(g) === i);

  return (
    <div className={styles.ov} style={props.themeVars} data-tenant-settings="1">
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="Settings" /> Live aus der Verwaltungsschnittstelle</div>
          <div className={styles.secHeroTitle}>Tenant-Einstellungen</div>
          <div className={styles.ovHeroLabel}>
            Die wichtigsten tenantweiten Schalter der Power Platform – wer Environments und Websites anlegen darf, Teilen mit „Jeder“, Copilot,
            Lizenzen. Jede Änderung gilt sofort für den ganzen Tenant und steht mit Begründung im Aktionsprotokoll.
          </div>
          <div className={styles.ovHeroChips}>
            <button type="button" className={styles.ovHeroChip} onClick={load}><Icon iconName="Refresh" /> Aktualisieren</button>
          </div>
        </div>
      </section>
      {!props.canAct && props.actHint && <div className={styles.ccWarnings}><div className={styles.muted}><Icon iconName="Info" /> {props.actHint}</div></div>}
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>Tenant-Einstellungen nicht lesbar: {error}</MessageBar>}
      {result && !edit && <MessageBar messageBarType={result.ok ? MessageBarType.success : MessageBarType.error} isMultiline={true} onDismiss={() => setResult(undefined)}>{result.text}</MessageBar>}
      {!settings && !error && <div className={styles.ovCard}><span className={styles.muted}>Wird gelesen …</span></div>}
      {settings && groups.map(g => (
        <section key={g} className={styles.ovCard} data-tenant-group={g}>
          <div className={styles.ulHead}><b>{g}</b></div>
          {/* tenantTable: passt sich der Kartenbreite an (Text bricht um, schmal stehen Wert und Knopf unter der Bezeichnung) */}
          <table className={`${styles.table} ${styles.tenantTable}`}>
            <tbody>
              {SETTINGS.filter(s => s.group === g).map(s => {
                const v = valueAt(settings, s.path);
                const good = s.recommended === undefined || v === undefined ? undefined : v === s.recommended;
                return (
                  <tr key={s.path} data-tenant-setting={s.path}>
                    <td className={styles.td}><b>{s.label}</b><div className={styles.muted}>{s.hint}</div></td>
                    <td className={`${styles.td} ${styles.tenantValue}`}>
                      {v === undefined ? <span className={styles.muted}>unbekannt</span>
                        : <Pill tone={good === undefined ? 'neutral' : good ? 'success' : 'warning'} title={good === false ? 'Empfohlen ist die andere Einstellung.' : undefined}>{v ? s.on : s.off}</Pill>}
                    </td>
                    <td className={`${styles.td} ${styles.tenantAction}`}>
                      {props.canAct && v !== undefined && (
                        <DefaultButton text={`→ ${v ? s.off : s.on}`} onClick={() => { setResult(undefined); setReason(''); setEdit({ s, next: !v }); }} />
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </section>
      ))}
      <section className={styles.ovCard} data-tenant-isolation="1">
        <div className={styles.ulHead}><b>Mandantenisolation</b><span className={styles.muted}>Verbindungen zu anderen Tenants (nur Anzeige – ändern im Admin Center)</span></div>
        {isolation.state === 'loading' && <span className={styles.muted}>Wird gelesen …</span>}
        {isolation.state === 'error' && <span className={styles.muted}>Nicht lesbar: {isolation.error}</span>}
        {isolation.state === 'none' && <span>Keine Richtlinie angelegt – Verbindungen zu anderen Tenants sind nicht eingeschränkt.</span>}
        {isolation.state === 'ok' && isolation.data && (
          <div>
            <Pill tone={isolation.data.isDisabled ? 'warning' : 'success'}>{isolation.data.isDisabled ? 'Aus' : 'Ein'}</Pill>{' '}
            {(isolation.data.allowedTenants || []).length
              ? <span>Erlaubte Tenants: {(isolation.data.allowedTenants || []).map(t => `${t.tenantId === '*' ? 'alle' : t.tenantId} (${t.direction && t.direction.inbound ? 'eingehend' : ''}${t.direction && t.direction.inbound && t.direction.outbound ? ' + ' : ''}${t.direction && t.direction.outbound ? 'ausgehend' : ''})`).join(', ')}</span>
              : <span className={styles.muted}>Keine Ausnahmen.</span>}
          </div>
        )}
      </section>
      {edit && (
        <Dialog hidden={false} onDismiss={() => !busy && setEdit(undefined)} minWidth={520}
          dialogContentProps={{ type: DialogType.normal, title: 'Tenant-Einstellung ändern', subText: edit.s.label }} modalProps={{ isBlocking: busy }}>
          <div className={styles.notify}>
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline={true}>
              {edit.s.hint} Neu: <b>{edit.next ? edit.s.on : edit.s.off}</b>. Gilt sofort für den ganzen Tenant.
            </MessageBar>
            <TextField label="Begründung" required={true} multiline={true} rows={2} value={reason} onChange={(_e, v) => setReason(v || '')} />
            {result && !result.ok && <MessageBar messageBarType={MessageBarType.error} isMultiline={true} data-tenant-error="1">{result.text}</MessageBar>}
          </div>
          <DialogFooter>
            <PrimaryButton text="Ändern" iconProps={{ iconName: 'LightningBolt' }} disabled={busy || reason.trim().length < 5 || !props.actions} onClick={() => { apply().catch(() => setBusy(false)); }} />
            <DefaultButton text="Abbrechen" disabled={busy} onClick={() => setEdit(undefined)} />
          </DialogFooter>
        </Dialog>
      )}
    </div>
  );
};
