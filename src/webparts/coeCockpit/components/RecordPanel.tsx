import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { Pivot, PivotItem } from '@fluentui/react/lib/Pivot';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { Toggle } from '@fluentui/react/lib/Toggle';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Icon } from '@fluentui/react/lib/Icon';
import { DefaultButton, IButtonStyles, IconButton } from '@fluentui/react/lib/Button';
import { TooltipHost } from '@fluentui/react/lib/Tooltip';
import { IContextualMenuItem } from '@fluentui/react/lib/ContextualMenu';
import { IPivotStyles } from '@fluentui/react/lib/Pivot';
import { IRawStyle } from '@fluentui/react/lib/Styling';
import styles from './CoeCockpit.module.scss';
import { IColumnConfig, IRecord, IRelatedConfig, ITableConfig } from '../models/ITableConfig';
import { DataverseService, IAttributeMeta, IEntityMeta } from '../services/DataverseService';
import { displayValue, fillTemplate, FORMATTED, formatDate, formatNumber, hashColor, hostOf, isSafeLink, rawValue, relativeTime, toDate } from '../utils/format';
import { copyCurrentLink } from '../utils/deepLink';
import { isHexColor } from '../models/color';
import { CellValue, Pill, resolveTone } from './Cells';
import { StatusKind, StatusShape, shapeForTone } from './StatusShape';
import { useDesign } from './DesignContext';
import { ACTION_GROUP_ICON, ACTION_GROUP_ORDER, isEnvDisabled, isQuarantined } from '../models/actions';
import { SYSADMIN_TEMPLATE } from '../models/solutionPurge';
import { SUSPENSION_FIELD, suspensionHint, suspensionLabel } from '../models/flowSuspension';

export interface IRecordPanelProps {
  record: IRecord | undefined;
  table: ITableConfig | undefined;
  meta: IEntityMeta | undefined;
  service: DataverseService | undefined;
  themeVars: React.CSSProperties;
  /** ev.preventDefault() hält das Panel offen (z. B. während ein Dialog darüber geöffnet ist). */
  onDismiss: (ev?: React.SyntheticEvent<HTMLElement> | KeyboardEvent) => void;
  /** Gibt es für diese Tabelle eine Konfiguration (dann sind Zeilen in den Reitern anklickbar)? */
  canOpen?: (logicalName: string) => boolean;
  /** Verknüpften Datensatz öffnen (Durchklicken). */
  onOpenRelated?: (logicalName: string, id: string) => void;
  /** Zurück zum vorherigen Datensatz. */
  onBack?: () => void;
  backLabel?: string;
  /** Zusätzliche Aktionen im Kopf der Detailansicht (z. B. „Maker per E-Mail verständigen“, Quarantäne …). */
  actions?: { key: string; text: string; icon: string; disabled?: boolean; title?: string; primary?: boolean; group?: string; onClick: () => void }[];
  /** Zusätzlicher Inhalt unter den Aktionen (z. B. letzte Aufträge). */
  headerExtra?: React.ReactNode;
  /** Hinweis im Bereich „Aktionen“, wenn keine Aktionen angeboten werden (z. B. fehlende Gruppe). */
  actionsNote?: string;
  /** Zusätzlicher Hinweis unter vorhandenen Schaltflächen (z. B. Admin-Aktionen wegen fehlender Rolle ausgeblendet) */
  actionsInfo?: string;
  /** Abschnitt „Aktionen“ ganz ausblenden (z. B. für Personen außerhalb der berechtigten SharePoint-Gruppe). */
  hideActions?: boolean;
  /** Zusätzlicher Abschnitt in der Übersicht unter „Eigenschaften“ (z. B. „Inhalt der Solution“). */
  extraSection?: { title: string; content: React.ReactNode };
  /**
   * Optional: letzter Eintrag im Aktionsprotokoll zu diesem Datensatz (schon geladen, keine eigene Abfrage).
   * Liefert die Ursache in der Ursachen-Box („In Quarantäne seit …“) und die Fußzeile „Letzte Aktion“.
   */
  lastAction?: { code: string; label: string; date: string; by: string; reason?: string; status?: string };
  /**
   * Optional: der Eintrag im Aktionsprotokoll, der den aktuellen Zustand gesetzt hat (Quarantäne bzw. Environment deaktiviert) –
   * auch wenn danach schon andere Aktionen liefen. Liefert „seit …“, wer und warum in der Ursachen-Box.
   */
  stateAction?: { code: string; label: string; date: string; by: string; reason?: string; status?: string };
}

// ---------- Kennzahlband, Ursachen-Box, empfohlene Aktion ----------

interface IFactDef {
  label: string;
  kind: 'date' | 'number' | 'text' | 'status' | 'shared' | 'related';
  /** erstes vorhandene Feld gewinnt */
  fields?: string[];
  /** Reiter (nur gezählt, wenn er schon geladen ist) */
  related?: string;
}

/** Bis zu vier Kennzahlen je Tabelle – nur aus Feldern, die der Datensatz schon hat (keine Abfragen).
 *  Environments bekommen zusätzlich „Systemadministratoren“ (eigene kleine Abfrage, siehe sysAdmins). */
const PANEL_FACTS: { [logicalName: string]: IFactDef[] } = {
  admin_app: [
    { label: 'Zuletzt gestartet', kind: 'date', fields: ['admin_applastlaunchedon'] },
    { label: 'Freigegeben für', kind: 'shared', fields: ['admin_appsharedusers'] },
    { label: 'Verbindungen', kind: 'related', related: 'connections' },
    { label: 'Erstellt', kind: 'date', fields: ['admin_appcreatedon'] }
  ],
  admin_flow: [
    { label: 'Status', kind: 'status', fields: ['admin_flowstate'] },
    { label: 'Zuletzt gelaufen', kind: 'date', fields: ['admin_flowlastrunon'] },
    { label: 'Geändert', kind: 'date', fields: ['admin_flowmodifiedon'] },
    { label: 'Trigger', kind: 'text', fields: ['cr5d5_flowtrigger'] }
  ],
  admin_environment: [
    { label: 'Typ', kind: 'status', fields: ['admin_environmentsku'] },
    { label: 'Verwaltung', kind: 'status', fields: ['admin_governanceprotectionlevel', 'coe_managed'] },
    { label: 'Apps', kind: 'number', fields: ['admin_numberofapps', 'coe_apps'] },
    { label: 'Flows', kind: 'number', fields: ['admin_numberofflows', 'coe_flows'] }
  ]
};

interface IFact { label: string; value: string; sub?: string; shape?: StatusKind; title?: string }

/** Systemadministratoren eines Environments laut CoE-Tabelle „Security Role Permission“ (Stand des letzten CoE-Laufs). */
interface ISysAdminState {
  forId: string;
  status: 'loading' | 'ready' | 'error';
  /** je Person ein Eintrag (nach Benutzer-ID bzw. Name zusammengefasst) */
  people: { name: string; via: string[] }[];
  truncated?: boolean;
}
/** Höchstens so viele Zuweisungen werden für die Kennzahl gelesen. */
const SYSADMIN_LIMIT = 500;
const SYSADMIN_ROLE = `(admin_securityroletemplateid eq '${SYSADMIN_TEMPLATE}' or admin_securityrolename eq 'System Administrator')`;
/** Ohne SYSTEM, interne „#…“-Konten und Anwendungsbenutzer – mit Rückfall, falls eine Spalte fehlt. */
const SYSADMIN_FILTERS = [
  `${SYSADMIN_ROLE} and admin_name ne 'SYSTEM' and not startswith(admin_name,'#') and (admin_usertype ne 597910002 or admin_usertype eq null)`,
  `${SYSADMIN_ROLE} and admin_name ne 'SYSTEM' and not startswith(admin_name,'#')`
];

function sysAdminPeople(rows: IRecord[]): { name: string; via: string[] }[] {
  const byKey: { [key: string]: { name: string; via: string[] } } = {};
  const order: string[] = [];
  rows.forEach(r => {
    const name = String(r.admin_name || '').trim();
    if (!name) {
      return;
    }
    const key = String(r.admin_userid || name).toLowerCase();
    if (!byKey[key]) {
      byKey[key] = { name, via: [] };
      order.push(key);
    }
    const group = String(r.admin_groupname || '').trim();
    if (group && byKey[key].via.indexOf(group) < 0) {
      byKey[key].via.push(group);
    }
  });
  return order.map(k => byKey[k]).sort((a, b) => a.name.localeCompare(b.name, 'de'));
}

/** CoE-Felder „App Is Quarantined“ und „Quarantine App“ */
const QUARANTINE_FIELDS = ['admin_appisquarantined', 'admin_quarantineapp'];

/** Empfohlene Aktion je kritischem Zustand (die passende Schaltfläche wird hervorgehoben). */
const RECOMMEND = { quarantined: 'unquarantine', orphaned: 'setowner', envDisabled: 'envenable' };

/** Avatar-Farbpaar 1…8 aus dem Namen (gleiche Rechnung wie die Tabellen-Avatare). */
function avatarTone(name: string): number {
  let h = 0;
  for (let i = 0; i < name.length; i++) {
    h = (h * 31 + name.charCodeAt(i)) | 0;
  }
  return (Math.abs(h) % 8) + 1;
}

function isYes(v: unknown): boolean {
  return v === true || /^(yes|ja|true)$/i.test(String(v === undefined || v === null ? '' : v));
}

function hasValue(r: IRecord, field: string): boolean {
  const v = r[field];
  return v !== undefined && v !== null && v !== '';
}

/** Ausnahme-Ton (wird farbig), alles andere bleibt ruhig */
function isException(tone: string): boolean {
  return tone === 'danger' || tone === 'warning' || tone === 'serious';
}

function toneChipClass(tone: string): string {
  switch (tone) {
    case 'danger': return styles.panelToneCrit;
    case 'serious': return styles.panelToneSerious;
    case 'warning': return styles.panelToneWarn;
    case 'info': return styles.panelToneInfo;
    case 'accent': return styles.panelToneAccent;
    case 'success': return styles.panelToneOk;
    default: return styles.panelToneNeutral;
  }
}

interface IRelatedState {
  status: 'loading' | 'ready' | 'error';
  records: IRecord[];
  primaryId?: string;
  warnings: string[];
  truncated?: boolean;
  error?: string;
}

const RELATED_LIMIT = 5000;
/** IDs in Festbreitenschrift */
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
/** So viele Zeilen werden in einem Reiter der Detailansicht angezeigt (Rest: Hinweis). */
const RELATED_RENDER = 200;

interface IFullState {
  status: 'idle' | 'loading' | 'ready' | 'error';
  record?: IRecord;
  attributes?: IAttributeMeta[];
  error?: string;
}

export const RecordPanel: React.FC<IRecordPanelProps> = props => {
  const { record, table, meta, service, themeVars, onDismiss } = props;
  const [tab, setTab] = React.useState<string>('overview');
  const [full, setFull] = React.useState<IFullState>({ status: 'idle' });
  const [query, setQuery] = React.useState<string>('');
  const [hideEmpty, setHideEmpty] = React.useState<boolean>(true);
  const [related, setRelated] = React.useState<{ [key: string]: IRelatedState }>({});
  const [linkCopied, setLinkCopied] = React.useState<boolean>(false);
  const design = useDesign();

  const id = record && meta ? String(record[meta.primaryId] || '') : '';
  /** Datensatz, dessen Felder geladen sind bzw. gerade geladen werden. */
  const fullFor = React.useRef<string>('');

  React.useEffect(() => {
    setTab('overview');
    setFull({ status: 'idle' });
    setQuery('');
    setRelated({});
    fullFor.current = '';
  }, [id]);

  // Verknüpfte Datensätze des gewählten Reiters laden
  const activeRelated: IRelatedConfig | undefined = table && tab.indexOf('rel:') === 0
    ? (table.related || []).filter(r => `rel:${r.key}` === tab)[0]
    : undefined;
  React.useEffect(() => {
    if (!activeRelated || !service || !table || !id || related[activeRelated.key]) {
      return;
    }
    const relKey = activeRelated.key;
    const forId = id;
    setRelated(prev => ({ ...prev, [relKey]: { status: 'loading', records: [], warnings: [] } }));
    service.getRelated(table.logicalName, id, activeRelated, RELATED_LIMIT, record).then(
      res => setRelated(prev => (forId !== idRef.current ? prev : { ...prev, [relKey]: { status: 'ready', records: res.records, primaryId: res.meta.primaryId, warnings: res.warnings, truncated: res.truncated } })),
      (e: Error) => setRelated(prev => (forId !== idRef.current ? prev : { ...prev, [relKey]: { status: 'error', records: [], warnings: [], error: e.message } }))
    );
  }, [tab, id, service, table]);
  const idRef = React.useRef<string>(id);
  idRef.current = id;

  // Kennzahl „Systemadministratoren“ (nur Environments): eine kleine Abfrage je geöffnetem Environment
  const [sysAdmins, setSysAdmins] = React.useState<ISysAdminState | undefined>(undefined);
  const isEnvPanel = !!table && table.logicalName === 'admin_environment';
  React.useEffect(() => {
    if (!isEnvPanel || !service || !id || !GUID.test(id)) {
      setSysAdmins(undefined);
      return;
    }
    let cancelled = false;
    const forId = id;
    setSysAdmins({ forId, status: 'loading', people: [] });
    const run = (i: number): Promise<{ records: IRecord[]; truncated: boolean }> =>
      service.queryAll('admin_environmentsecurityrolepermissions', ['admin_name', 'admin_userid', 'admin_groupname'],
        `_admin_environment_value eq ${forId} and ${SYSADMIN_FILTERS[i]}`, SYSADMIN_LIMIT)
        .catch(e => (i + 1 < SYSADMIN_FILTERS.length ? run(i + 1) : Promise.reject(e)));
    run(0).then(
      res => { if (!cancelled) { setSysAdmins({ forId, status: 'ready', people: sysAdminPeople(res.records), truncated: res.truncated }); } },
      () => { if (!cancelled) { setSysAdmins({ forId, status: 'error', people: [] }); } }
    );
    return () => { cancelled = true; };
  }, [isEnvPanel, service, id]);

  // „Alle Felder“ laden. Der Ladestatus darf hier keine Abhängigkeit sein:
  // sonst bricht das Setzen auf „loading“ die eigene Anfrage sofort wieder ab.
  React.useEffect(() => {
    if (tab !== 'all' || !service || !table || !id) {
      return;
    }
    const key = `${table.logicalName}|${id}`;
    if (fullFor.current === key) {
      return;
    }
    fullFor.current = key;
    let cancelled = false;
    let done = false;
    setFull({ status: 'loading' });
    Promise.all([
      service.getRecord(table.logicalName, id),
      service.getAttributes(table.logicalName).catch(() => [] as IAttributeMeta[])
    ]).then(
      ([rec, attrs]) => {
        done = true;
        if (!cancelled) { setFull({ status: 'ready', record: rec, attributes: attrs }); }
      },
      (e: Error) => {
        done = true;
        if (!cancelled) {
          fullFor.current = ''; // beim nächsten Öffnen von „Alle Felder“ erneut versuchen
          setFull({ status: 'error', error: e.message });
        }
      }
    );
    return () => {
      cancelled = true;
      if (!done) {
        fullFor.current = '';
      }
    };
  }, [tab, service, table, id]);

  if (!record || !table) {
    return null;
  }

  const title = (meta && displayValue(record, meta.primaryName)) ||
    (table.columns.length > 0 ? displayValue(record, table.columns[0].field) : '') || 'Ohne Namen';
  const statusColumns = table.columns.filter(c => c.type === 'status' || c.type === 'boolean');

  const links: { label: string; href: string }[] = [];
  (table.links || []).forEach(l => {
    const href = fillTemplate(l.url, record);
    if (href && isSafeLink(href)) {
      links.push({ label: l.label, href });
    }
  });
  if (service && meta && id) {
    links.push({ label: 'Datensatz in Dataverse öffnen', href: service.recordUrl(meta.logicalName, id) });
  }

  const logical = table.logicalName;
  const columnLabel = (field: string, fallback: string): string => {
    const c = table.columns.filter(x => x.field === field)[0];
    return c && c.label ? c.label : fallback;
  };

  // ---- Kritischer Zustand (Ursachen-Box) und empfohlene Aktion ----
  const quarantined = logical === 'admin_app' && isQuarantined(record);
  const suspended = logical === 'admin_flow' && /^suspended$/i.test(rawValue(record, 'admin_flowstate'));
  const envDisabled = logical === 'admin_environment' && isEnvDisabled(record);
  const orphaned = (logical === 'admin_app' && isYes(record.cr5d5_appisorphaned)) || (logical === 'admin_flow' && isYes(record.cr5d5_flowisorphaned));
  const recommended = quarantined ? RECOMMEND.quarantined : envDisabled ? RECOMMEND.envDisabled : orphaned ? RECOMMEND.orphaned : '';
  const last = props.lastAction;
  const lastDate = last ? toDate(last.date) : undefined;
  const alert = ((): { title: string; text: string; cause: string } | undefined => {
    if (!quarantined && !suspended && !envDisabled) {
      return undefined;
    }
    // „Gesperrt“ setzt Microsoft (nicht das Cockpit) – dafür gibt es keinen passenden Auftrag im Aktionsprotokoll
    const code = quarantined ? 'quarantine' : envDisabled ? 'envdisable' : '';
    const state = props.stateAction;
    const fromLog = !code ? undefined : state && state.code === code ? state : last && last.code === code ? last : undefined;
    const fromLogDate = fromLog ? toDate(fromLog.date) : undefined;
    const since = fromLogDate ? ` seit ${formatDate(fromLogDate)}` : '';
    const dlp = displayValue(record, 'admin_dlppoliciesviolated');
    const reason = suspended ? suspensionLabel(record[SUSPENSION_FIELD]) : '';
    const reasonHint = suspended ? suspensionHint(record[SUSPENSION_FIELD]) : '';
    const cause = fromLog
      ? `Laut Aktionsprotokoll: ${fromLog.label}${fromLog.by ? ` durch ${fromLog.by}` : ''}${fromLog.reason ? ` – „${fromLog.reason}“` : ''}.`
      : reason ? `Sperrgrund laut Microsoft: ${reason}.${reasonHint ? ` ${reasonHint}` : ''}${dlp ? ` DLP-Verstöße: ${dlp}.` : ''}`
      : dlp ? `DLP-Verstöße: ${dlp}.` : 'Laut CoE-Inventar.';
    if (quarantined) {
      return { title: `In Quarantäne${since}.`, text: 'Benutzer können die App nicht starten; Maker können sie weiter bearbeiten.', cause };
    }
    if (envDisabled) {
      return { title: `Environment deaktiviert${since}.`, text: 'Apps und Flows in diesem Environment sind nicht nutzbar.', cause };
    }
    return { title: `Flow gesperrt${since}.`, text: 'Der Flow läuft nicht, bis er wieder eingeschaltet werden kann.', cause };
  })();

  // ---- Kennzahlband ----
  const facts: IFact[] = [];
  const factFrom = (def: IFactDef): IFact | undefined => {
    if (def.kind === 'related') {
      const st = def.related ? related[def.related] : undefined;
      return st && st.status === 'ready' ? { label: def.label, value: `${formatNumber(st.records.length)}${st.truncated ? '+' : ''}` } : undefined;
    }
    const field = (def.fields || []).filter(f => hasValue(record, f))[0];
    if (!field) {
      return undefined;
    }
    const label = columnLabel(field, def.label);
    if (def.kind === 'date') {
      const d = toDate(record[field]);
      return d ? { label, value: formatDate(d), sub: relativeTime(d) } : undefined;
    }
    if (def.kind === 'number') {
      const n = Number(record[field]);
      return isNaN(n) ? undefined : { label: def.label, value: formatNumber(n) };
    }
    if (def.kind === 'shared') {
      const users = Number(record[field]);
      const groups = Number(record.admin_appsharedgroups);
      const tenant = record.admin_appsharedwithtenant === true;
      return {
        label: def.label,
        value: tenant ? 'Ganze Organisation' : `${formatNumber(isNaN(users) ? 0 : users)} Benutzer`,
        sub: [!isNaN(groups) && hasValue(record, 'admin_appsharedgroups') ? `${formatNumber(groups)} ${groups === 1 ? 'Gruppe' : 'Gruppen'}` : '',
          tenant && !isNaN(users) ? `${formatNumber(users)} Benutzer` : ''].filter(x => !!x).join(' · ') || undefined
      };
    }
    const value = displayValue(record, field);
    if (!value) {
      return undefined;
    }
    if (def.kind === 'status') {
      const col = table.columns.filter(c => c.field === field)[0];
      const tone = col && col.statusMap ? String(resolveTone(col, record)) : '';
      return { label: def.label, value, shape: tone && tone !== 'neutral' ? shapeForTone(tone) : undefined };
    }
    return { label, value, title: value };
  };
  const defs = PANEL_FACTS[logical];
  if (defs) {
    defs.forEach(d => { const f = factFrom(d); if (f) { facts.push(f); } });
    if (logical === 'admin_environment' && sysAdmins && sysAdmins.forId === id) {
      const people = sysAdmins.people;
      const label = 'Systemadmins';
      if (sysAdmins.status === 'loading') {
        facts.push({ label, value: '…', title: 'Wird aus dem CoE geladen …' });
      } else if (sysAdmins.status === 'error') {
        facts.push({ label, value: '–', title: 'Konnte nicht aus dem CoE geladen werden (Tabelle „Security Role Permission“).' });
      } else {
        const shown = people.slice(0, 2).map(p => p.name);
        const more = people.length - shown.length;
        const viaGroup = people.filter(p => p.via.length > 0).length;
        facts.push({
          label,
          value: `${formatNumber(people.length)}${sysAdmins.truncated ? '+' : ''}`,
          sub: people.length ? `${shown.join(', ')}${more > 0 ? ` +${formatNumber(more)}` : ''}` : 'keine laut CoE',
          title: people.length
            ? `${people.map(p => (p.via.length ? `${p.name} (über ${p.via.join(', ')})` : p.name)).join('\n')}` +
              `${viaGroup ? `\n\n${formatNumber(viaGroup)} davon über eine Gruppe/ein Team zugewiesen.` : ''}` +
              '\n\nStand: letzter CoE-Lauf. Details unter „…“ → Sicherheitsrollen.'
            : 'Laut letztem CoE-Lauf hat hier niemand die Rolle „System Administrator“ (ohne SYSTEM und Anwendungsbenutzer).'
        });
      }
    }
  } else {
    table.columns
      .filter(c => (c.type === 'number' || c.type === 'date' || c.type === 'datetime') && hasValue(record, c.field))
      .slice(0, 4)
      .forEach(c => { const f = factFrom({ label: c.label, kind: c.type === 'number' ? 'number' : 'date', fields: [c.field] }); if (f) { facts.push(f); } });
  }

  // ---- Zeile unter dem Titel: Zustand (ruhig oder als Ausnahme-Chip), Typ, Environment ----
  interface IMetaItem { key: string; kind: 'chip' | 'quiet' | 'tag' | 'text'; tone: string; text: string; title?: string; icon?: string }
  const metaItems: IMetaItem[] = [];
  const pushMeta = (m: IMetaItem): void => {
    if (m.text && !metaItems.some(x => x.text === m.text)) {
      metaItems.push(m);
    }
  };
  if (quarantined) {
    pushMeta({ key: '_quarantine', kind: 'chip', tone: 'danger', text: 'In Quarantäne' });
  }
  statusColumns.forEach((c: IColumnConfig) => {
    const v = displayValue(record, c.field);
    if (!v) {
      return;
    }
    const tone = c.statusMap ? String(resolveTone(c, record)) : (c.type === 'boolean' ? '' : 'neutral');
    const yesNo = v === 'Ja' || v === 'Nein';
    if (isException(tone)) {
      // Ja/Nein-Spalten („Verwaist: Ja“) zeigen den Spaltennamen, sonst den Wert („Gesperrt“)
      pushMeta({ key: c.field, kind: 'chip', tone, text: yesNo ? c.label : v, title: `${c.label}: ${v}` });
    } else if (c.type === 'status' && !yesNo) {
      pushMeta({ key: c.field, kind: tone === 'accent' || tone === 'info' ? 'tag' : 'quiet', tone, text: v, title: c.label });
    }
  });
  const typeCol = table.columns.filter(c => c.type === 'choice' && /^typ$/i.test(c.label))[0];
  if (typeCol && displayValue(record, typeCol.field)) {
    pushMeta({ key: typeCol.field, kind: 'tag', tone: 'neutral', text: displayValue(record, typeCol.field), title: typeCol.label });
  }
  const envCol = table.columns.filter(c => /environment_value$/i.test(c.field))[0];
  if (envCol && displayValue(record, envCol.field)) {
    pushMeta({ key: envCol.field, kind: 'text', tone: '', text: displayValue(record, envCol.field), title: envCol.label, icon: 'Globe' });
  }

  const avatarN = avatarTone(title);
  const canCopy = !!id && !table.virtual;
  /** Schaltfläche der empfohlenen Aktion (nur wenn sie angeboten wird und nicht gesperrt ist) */
  const recAction = recommended ? (props.actions || []).filter(a => a.key === recommended && !a.disabled)[0] : undefined;

  const header = (): JSX.Element => (
    <div className={styles.panelTop}>
      <div className={styles.panelCrumbRow}>
        {props.onBack && (
          <button type="button" className={styles.panelBack} onClick={props.onBack}>
            <Icon iconName="Back" /> Zurück{props.backLabel ? ` zu ${props.backLabel}` : ''}
          </button>
        )}
        <nav className={styles.panelCrumb} aria-label="Pfad">
          <Icon iconName={table.icon || 'Table'} />
          <span className={styles.panelCrumbTable}>{table.title}</span>
          <Icon iconName="ChevronRightSmall" className={styles.panelCrumbSep} />
          <span className={styles.panelCrumbTitle} title={title}>{title}</span>
        </nav>
        {canCopy && (
          <TooltipHost content={linkCopied ? 'Link kopiert' : 'Link zu diesem Datensatz kopieren'}>
            <IconButton
              className={styles.panelIconButton}
              iconProps={{ iconName: linkCopied ? 'CheckMark' : 'Link' }}
              ariaLabel="Link kopieren"
              onClick={() => copyCurrentLink().then(ok => { if (ok) { setLinkCopied(true); window.setTimeout(() => setLinkCopied(false), 2000); } })}
            />
          </TooltipHost>
        )}
      </div>

      <div className={styles.panelHead}>
        <span className={styles.panelAvatar} aria-hidden="true"
          style={{ color: `var(--coe-av-${avatarN}-fg, #ffffff)`, background: `var(--coe-av-${avatarN}-bg, ${hashColor(title)})` }}>
          {title.charAt(0).toUpperCase()}
        </span>
        <div className={styles.panelHeadText}>
          <h2 className={styles.panelTitle}>{title}</h2>
          {design.statusStyle === 'all'
            ? statusColumns.length > 0 && (
              // „Alle Werte farbig“ (ältere Vorlagen): wie bisher alle Zustände als Abzeichen
              <div className={styles.panelBadges}>
                {statusColumns.map(c => {
                  const v = displayValue(record, c.field);
                  if (!v) {
                    return null;
                  }
                  // Quarantäne „Ja“ ist nie grün (sonst widerspricht das Abzeichen der Ursachen-Box)
                  const tone = c.type === 'status' || c.statusMap ? resolveTone(c, record)
                    : record[c.field] === true ? (QUARANTINE_FIELDS.indexOf(c.field) >= 0 ? 'danger' : 'success') : 'neutral';
                  return <Pill key={c.field} tone={tone} title={c.label}>{c.type === 'boolean' ? `${c.label}: ${v}` : v}</Pill>;
                })}
              </div>
            )
            : metaItems.length > 0 && (
              <div className={styles.panelMeta}>
                {metaItems.map(m => m.kind === 'chip'
                  ? <span key={m.key} className={`${styles.panelChip} ${toneChipClass(m.tone)}`} title={m.title}><StatusShape kind={shapeForTone(m.tone)} size={10} />{m.text}</span>
                  : m.kind === 'tag'
                    ? <span key={m.key} className={`${styles.panelTag} ${m.tone === 'accent' || m.tone === 'info' ? styles.panelTagAccent : ''}`} title={m.title}>{m.text}</span>
                    : m.kind === 'quiet'
                      ? <span key={m.key} className={styles.panelQuiet} title={m.title}><StatusShape kind={m.tone === 'success' ? 'ok' : 'neutral'} size={7} />{m.text}</span>
                      : <span key={m.key} className={styles.panelMetaText} title={m.title}>{m.icon && <Icon iconName={m.icon} />}{m.text}</span>)}
              </div>
            )}
        </div>
        {links.length > 0 && (
          <DefaultButton
            className={styles.panelOpenIn}
            text="Öffnen in"
            iconProps={{ iconName: 'OpenInNewWindow' }}
            menuProps={{
              items: links.map((l): IContextualMenuItem => ({
                key: l.href, text: l.label, secondaryText: hostOf(l.href), href: l.href, target: '_blank', rel: 'noopener noreferrer', iconProps: { iconName: 'OpenInNewWindow' }
              }))
            }}
          />
        )}
      </div>

      {facts.length > 1 && (
        <dl className={styles.panelFacts} style={{ ['--n' as string]: String(facts.length) } as React.CSSProperties}>
          {facts.map(f => (
            <div key={f.label} className={styles.panelFact}>
              <dt className={styles.panelFactLabel}>{f.label}</dt>
              <dd className={styles.panelFactValue} title={f.title}>{f.shape && <StatusShape kind={f.shape} size={9} />}<span>{f.value}</span></dd>
              {f.sub && <dd className={styles.panelFactSub} title={f.title}>{f.sub}</dd>}
            </div>
          ))}
        </dl>
      )}

      {alert && (
        <div className={styles.panelAlert} role="note">
          <StatusShape kind="crit" size={14} />
          <div>
            <b>{alert.title}</b> {alert.text}
            <div className={styles.panelAlertCause}>{alert.cause}</div>
            {recAction && (
              <button type="button" className={styles.panelAlertAction} onClick={recAction.onClick}>
                Empfohlen: {recAction.text}<Icon iconName="ChevronRightSmall" />
              </button>
            )}
          </div>
        </div>
      )}
    </div>
  );

  const renderOverview = (): JSX.Element => (
    <>
      <div className={styles.section}>
        <h3 className={styles.sectionTitle}>Eigenschaften</h3>
        <div className={styles.fieldGrid}>
          {table.columns.map((c, i) => {
            const last = i === table.columns.length - 1;
            return (
              <React.Fragment key={c.field}>
                <div className={`${styles.fieldLabel} ${last ? styles.lastRow : ''}`}>{c.label}</div>
                <div className={`${styles.fieldValue} ${last ? styles.lastRow : ''}`}>
                  <CellValue record={record} column={c} expanded={true} />
                </div>
              </React.Fragment>
            );
          })}
        </div>
      </div>

      {props.extraSection && (
        <div className={styles.section}>
          <h3 className={styles.sectionTitle}>{props.extraSection.title}</h3>
          <div className={styles.sectionBody}>{props.extraSection.content}</div>
        </div>
      )}

      {links.length > 0 && (
        <div className={styles.section}>
          <h3 className={styles.sectionTitle}>Öffnen in</h3>
          <div className={styles.linkList}>
            {links.map(l => (
              <a key={l.href} className={styles.linkCard} href={l.href} target="_blank" rel="noopener noreferrer">
                <span className={styles.linkIcon}><Icon iconName="OpenInNewWindow" /></span>
                <span className={styles.linkText}>
                  {l.label}
                  <span className={styles.linkSub}>{hostOf(l.href)}</span>
                </span>
                <Icon iconName="ChevronRight" />
              </a>
            ))}
          </div>
        </div>
      )}

      {!(props.hideActions && !(props.actions && props.actions.length)) && <div className={styles.section}>
        <h3 className={styles.sectionTitle}>Aktionen</h3>
        <div className={styles.sectionBody}>
          {props.actions && props.actions.length > 0 ? (
            <>
              {renderActionGroups(props.actions)}
              {props.actionsInfo && (
                <div className={styles.infoCard}>
                  <Icon iconName="ShieldAlert" className={styles.infoCardIcon} />
                  <div>{props.actionsInfo}</div>
                </div>
              )}
              {props.headerExtra}
            </>
          ) : (
            <div className={styles.infoCard}>
              <Icon iconName="Info" className={styles.infoCardIcon} />
              <div>{props.actionsNote || 'Für diesen Bereich gibt es keine Aktionen.'}</div>
            </div>
          )}
        </div>
      </div>}
    </>
  );

  /** Schaltflächen + Gründe für gesperrte Aktionen; ab zwei Themen nach Themen gruppiert. */
  const renderActionGroups = (actions: NonNullable<IRecordPanelProps['actions']>): JSX.Element => {
    const buttons = (list: typeof actions): JSX.Element => (
      <>
        <div className={styles.panelAction}>
          {list.map(a => (
            <DefaultButton
              key={a.key}
              text={a.text}
              iconProps={{ iconName: a.icon }}
              disabled={a.disabled}
              title={a.title}
              primary={a.primary}
              onClick={a.onClick}
              className={recAction && a.key === recAction.key ? styles.actionRecommended : /delete/i.test(a.key) ? styles.actionDanger : undefined}
            />
          ))}
        </div>
        {list.some(a => a.disabled && !!a.title) && (
          <ul className={styles.actionReasons}>
            {list.filter(a => a.disabled && !!a.title).map(a => <li key={a.key}><b>{a.text}:</b> {a.title}</li>)}
          </ul>
        )}
      </>
    );
    const names: string[] = [];
    actions.forEach(a => { const g = a.group || 'Weitere'; if (names.indexOf(g) < 0) { names.push(g); } });
    if (names.length < 2) {
      return buttons(actions);
    }
    const rank = (g: string): number => { const i = ACTION_GROUP_ORDER.indexOf(g); return i < 0 ? 99 : i; };
    names.sort((a, b) => rank(a) - rank(b));
    return (
      <div className={styles.actionGroups}>
        {names.map(g => (
          <div key={g} className={`${styles.actionGroup} ${/löschen/i.test(g) ? styles.actionGroupDanger : ''}`} data-action-group={g}>
            <div className={styles.actionGroupTitle}>
              <Icon iconName={ACTION_GROUP_ICON[g] || 'More'} />{g}
              {recAction && (recAction.group || 'Weitere') === g && <span className={styles.actionGroupRecommended}>· empfohlen</span>}
            </div>
            {buttons(actions.filter(a => (a.group || 'Weitere') === g))}
          </div>
        ))}
      </div>
    );
  };

  const renderRelated = (rel: IRelatedConfig): JSX.Element => {
    const st = related[rel.key];
    if (!st || st.status === 'loading') {
      return <div className={styles.state}><Spinner size={SpinnerSize.medium} label={`Lade ${rel.title} …`} /></div>;
    }
    if (st.status === 'error') {
      return <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>{st.error}</MessageBar>;
    }
    const cols = rel.columns.filter(c => !c.hidden);
    return (
      <div className={styles.section}>
        <p className={`${styles.hint} ${styles.sectionHead}`}>
          {formatNumber(st.records.length)}{st.truncated ? '+' : ''} {st.records.length === 1 ? 'Eintrag' : 'Einträge'}
          {st.records.length > RELATED_RENDER ? ` – angezeigt werden die ersten ${formatNumber(RELATED_RENDER)}` : ''}
        </p>
        {st.warnings.length > 0 && (
          <div className={styles.sectionBody}>
            <MessageBar messageBarType={MessageBarType.warning} isMultiline={true}>
              {st.warnings.map(w => <div key={w}>{w}</div>)}
            </MessageBar>
          </div>
        )}
        {st.records.length === 0
          ? (
            <div className={styles.state}>
              <div className={styles.stateIcon}><Icon iconName="Inbox" /></div>
              <p className={styles.stateTitle}>Keine Einträge</p>
            </div>
          )
          : (
            <div className={styles.tableWrap}>
              <table className={`${styles.table} ${styles.compact}`}>
                <thead>
                  <tr>{cols.map(c => <th key={c.field} className={styles.th} scope="col"><span className={styles.relatedTh}>{c.label}</span></th>)}</tr>
                </thead>
                <tbody>
                  {st.records.slice(0, RELATED_RENDER).map((r, i) => {
                    // verwiesener Datensatz (z. B. App oder Flow einer Verbindungsreferenz) statt des Verknüpfungsdatensatzes
                    const target = (rel.openLookup || []).filter(o => !!r[o.field])[0];
                    const relLogical = target ? target.logicalName : rel.openLookup && rel.openLookup.length ? '' : rel.logicalName;
                    const relId = target ? String(r[target.field] || '') : st.primaryId ? String(r[st.primaryId] || '') : '';
                    const clickable = !!relId && !!relLogical && !!props.onOpenRelated && !!props.canOpen && props.canOpen(relLogical);
                    const openIt = (): void => { if (clickable) { props.onOpenRelated!(relLogical, relId); } };
                    return (
                      <tr
                        key={i}
                        className={clickable ? styles.relatedRow : undefined}
                        onClick={openIt}
                        onKeyDown={e => { if (clickable && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); openIt(); } }}
                        tabIndex={clickable ? 0 : undefined}
                        title={clickable ? 'Datensatz öffnen' : undefined}
                      >
                        {cols.map(c => <td key={c.field}><CellValue record={r} column={c} /></td>)}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
      </div>
    );
  };

  const renderAllFields = (): JSX.Element => {
    if (full.status === 'loading' || full.status === 'idle') {
      return <div className={styles.state}><Spinner size={SpinnerSize.medium} label="Lade alle Felder …" /></div>;
    }
    if (full.status === 'error' || !full.record) {
      return <MessageBar messageBarType={MessageBarType.error}>{full.error || 'Datensatz konnte nicht geladen werden.'}</MessageBar>;
    }
    const rec = full.record;
    const labels: { [key: string]: string } = {};
    (full.attributes || []).forEach(a => { labels[a.selectName] = a.displayName; });
    const q = query.trim().toLowerCase();
    const rows = Object.keys(rec)
      .filter(k => k.indexOf('@') < 0 && k.indexOf('odata') !== 0)
      .map(k => ({ key: k, label: labels[k] || k, value: displayValue(rec, k) }))
      .filter(r => !hideEmpty || r.value !== '')
      .filter(r => !q || r.label.toLowerCase().indexOf(q) >= 0 || r.key.toLowerCase().indexOf(q) >= 0 || r.value.toLowerCase().indexOf(q) >= 0)
      .sort((a, b) => a.label.localeCompare(b.label, 'de'));

    return (
      <div className={styles.section}>
        <div className={styles.panelToolbar}>
          <SearchBox placeholder="Felder durchsuchen" value={query} onChange={(_e, v) => setQuery(v || '')} styles={{ root: { flex: '1 1 auto' } }} />
          <Toggle inlineLabel label="Leere ausblenden" checked={hideEmpty} onChange={(_e, v) => setHideEmpty(!!v)} styles={{ root: { margin: 0 } }} />
        </div>
        <div className={styles.fieldGrid}>
          {rows.map((r, i) => {
            const last = i === rows.length - 1;
            const isFormatted = rec[r.key + FORMATTED] !== undefined;
            return (
              <React.Fragment key={r.key}>
                <div className={`${styles.fieldLabel} ${last ? styles.lastRow : ''}`}>
                  {r.label}
                  <span className={styles.fieldKey}>{r.key}</span>
                </div>
                <div className={`${styles.fieldValue} ${last ? styles.lastRow : ''} ${!isFormatted && (r.value.length > 60 || GUID.test(r.value)) ? styles.mono : ''}`}>
                  {r.value || <span className={styles.empty}>—</span>}
                </div>
              </React.Fragment>
            );
          })}
        </div>
      </div>
    );
  };

  // Variablen auch am Panel selbst (Fußzeile, Schließen-Schaltfläche, Hintergrund); Körper auf der Seitenfarbe
  const tv = themeVars as unknown as { [k: string]: string | undefined };
  // Farbe der Arbeitsfläche (nicht ein Seitenhintergrund mit Farbe, Muster oder Bild)
  const pageBg = tv['--coe-ws-bg'] || tv['--coe-page-bg'];
  const mainStyle: IRawStyle = {
    ...(themeVars as unknown as IRawStyle),
    // Seitenhintergrund mit Bild oder Verlauf (ältere Vorlagen) nicht ins Panel übernehmen
    ['--coe-panel-bg' as string]: isHexColor(pageBg) && design.workspace !== 'theme' ? pageBg : 'var(--coe-surface)',
    backgroundColor: 'var(--coe-panel-bg)'
  };
  const closeStyles: IButtonStyles = {
    // eigener Hintergrund: Schließen bleibt beim Blättern oben stehen und liegt dann über dem Inhalt
    root: { width: 32, height: 32, color: 'var(--coe-text-2)', backgroundColor: 'var(--coe-bg)', borderRadius: 'var(--coe-r-6, 4px)' },
    rootHovered: { color: 'var(--coe-text)', backgroundColor: 'var(--coe-hover)' },
    rootPressed: { color: 'var(--coe-text)', backgroundColor: 'var(--coe-selected)' },
    icon: { fontSize: 14 }
  };
  const pivotStyles: Partial<IPivotStyles> = {
    root: { display: 'flex', minWidth: 0 },
    link: {
      height: 40, marginRight: 4, padding: '0 10px', fontSize: 13, color: 'var(--coe-text-2)', backgroundColor: 'transparent',
      selectors: {
        ':hover': { color: 'var(--coe-text)', backgroundColor: 'var(--coe-hover)' },
        ':active': { backgroundColor: 'var(--coe-selected)' },
        ':before': { left: 10, right: 10, height: 2, bottom: 0 }
      }
    },
    linkIsSelected: {
      height: 40, marginRight: 4, padding: '0 10px', fontSize: 13, fontWeight: 600, color: 'var(--coe-text)',
      selectors: {
        ':before': { left: 10, right: 10, height: 2, bottom: 0, backgroundColor: 'var(--coe-signal-ws, var(--coe-accent))' },
        ':hover': { color: 'var(--coe-text)', backgroundColor: 'transparent' }
      }
    },
    linkContent: { fontSize: 13 },
    text: { fontSize: 13, margin: 0 },
    count: { fontSize: 11, color: 'var(--coe-text-3)', fontWeight: 400, marginLeft: 6 }
  };

  return (
    <Panel
      isOpen={!!record}
      onDismiss={onDismiss}
      isLightDismiss={true}
      type={PanelType.custom}
      customWidth={(table.related || []).length > 0 ? '760px' : '600px'}
      closeButtonAriaLabel="Schließen"
      styles={{
        main: mainStyle,
        // Abdunkelung hinter dem Panel (Leitstand-Arbeitsflächen; „Wie SharePoint“ wie bisher)
        overlay: design.workspace !== 'theme' ? { backgroundColor: 'rgba(10, 15, 39, 0.32)' } : undefined,
        commands: { marginTop: 0, padding: 0, backgroundColor: 'transparent' },
        // Kopfbereich steht im Inhalt (über den Reitern) – sonst überdeckt er bei vielen Reitern deren Beschriftung
        content: { padding: 0 },
        navigation: { position: 'absolute', right: 12, top: 10, zIndex: 2, height: 'auto', padding: 0 },
        subComponentStyles: { closeButton: closeStyles }
      }}
    >
      <div style={themeVars} className={`${styles.scope} ${styles.panelBody} ${design.workspace === 'dark' ? styles.panelNight : ''}`}>
        {header()}
        <div className={styles.panelTabs}>
          <Pivot selectedKey={tab} onLinkClick={item => setTab((item && item.props.itemKey) || 'overview')} headersOnly={true} overflowBehavior="menu" styles={pivotStyles}>
            <PivotItem itemKey="overview" headerText="Übersicht" />
            {(table.related || []).map(r => {
              const st = related[r.key];
              return (
                <PivotItem
                  key={r.key}
                  itemKey={`rel:${r.key}`}
                  headerText={r.title}
                  itemCount={st && st.status === 'ready' ? `${st.records.length}${st.truncated ? '+' : ''}` : undefined}
                />
              );
            })}
            <PivotItem itemKey="all" headerText="Alle Felder" />
          </Pivot>
        </div>
        <div className={styles.panelMain}>
          {tab === 'overview' ? renderOverview() : activeRelated ? renderRelated(activeRelated) : renderAllFields()}
        </div>
        {last && lastDate && (
          <div className={styles.panelFoot}>
            <Icon iconName="History" />
            <span className={styles.panelFootText}>
              Letzte Aktion: <b>{last.label}</b> · {formatDate(lastDate, true)}{last.by ? ` · ${last.by}` : ''}{last.status ? ` · ${last.status}` : ''}
            </span>
          </div>
        )}
      </div>
    </Panel>
  );
};
