import { IRecord } from './ITableConfig';
import { displayValue, rawValue } from '../utils/format';

/**
 * Cockpit-Aktionen: Das Cockpit führt sie direkt mit den Rechten der angemeldeten Person aus (Rolle
 * „Power Platform Administrator“, siehe services/DirectActionService.ts) und protokolliert jede in der SharePoint-Liste
 * „CoE Cockpit Aktionen“. Nur „Solution löschen“ braucht Rechte im Environment und geht als Auftrag an den Flow im
 * CoE-Environment (Dienstkonto). Sichtbar sind die Aktionen nur für Mitglieder der SharePoint-Gruppe (Standard
 * „CoE Cockpit Admins“) mit aktiver Admin-Rolle.
 */
export const DEFAULT_ACTION_GROUP = 'CoE Cockpit Admins';
export const ACTION_LIST_TITLE = 'CoE Cockpit Aktionen';
export const ACTION_LOG_KEY = 'actions:log';

/** Technische Codes (stehen im Aktionsprotokoll und werden vom Flow ausgewertet – nicht übersetzen). */
export type ActionCode = 'quarantine' | 'unquarantine' | 'delete' | 'setowner' | 'addviewer' | 'addeditor' | 'removeuser' | 'flowoff' | 'flowon'
  | 'envmanaged' | 'envunmanaged' | 'envdisable' | 'envenable' | 'envdelete' | 'envtoprod' | 'envtosandbox'
  | 'envadminon' | 'envadminoff' | 'envselfadmin' | 'envsecgroup' | 'envrename' | 'envsharing' | 'envchecker'
  | 'appunshare' | 'appbypasson' | 'appbypassoff' | 'flowrestore' | 'tenantsetting'
  | 'soldelete' | 'solpurge' | 'solpurgeflow' | 'conndelete' | 'dlpupdate' | 'dlpcreate' | 'dlpdelete'
  /** Copilot-Credits: manuelle Zuweisung eines Environments ändern (Power Platform API, nur aus der Ansicht „Copilot-Credits“) */
  | 'creditalloc'
  /** E-Mail an die Person, die den Eintrag anlegt (der Flow ab 1.4.0.0 sendet sie) – keine Aktion an einer Ressource */
  | 'mailnotice';
export type ResourceType = 'app' | 'flow' | 'environment' | 'solution' | 'connection' | 'dlppolicy' | 'tenant';

export const ACTION_LABEL: { [c in ActionCode]: string } = {
  quarantine: 'In Quarantäne stellen',
  unquarantine: 'Aus Quarantäne holen',
  delete: 'Löschen',
  setowner: 'Besitzer ändern',
  addviewer: 'Freigabe hinzufügen (Benutzer)',
  addeditor: 'Freigabe hinzufügen (Mitbesitzer)',
  removeuser: 'Freigabe entfernen',
  flowoff: 'Flow ausschalten',
  flowon: 'Flow einschalten',
  envmanaged: 'Auf Managed umstellen',
  envunmanaged: 'Auf Unmanaged umstellen',
  envdisable: 'Environment deaktivieren',
  envenable: 'Environment aktivieren',
  envdelete: 'Environment löschen',
  envtoprod: 'In Produktion umwandeln',
  envtosandbox: 'In Sandbox umwandeln',
  envadminon: 'Administrationsmodus einschalten',
  envadminoff: 'Administrationsmodus ausschalten',
  envselfadmin: 'Mich als Systemadministrator hinzufügen',
  envsecgroup: 'Sicherheitsgruppe festlegen',
  envrename: 'Umbenennen',
  envsharing: 'Freigabe begrenzen (Managed)',
  envchecker: 'Lösungsprüfer (Managed)',
  appunshare: 'Freigabe für alle entfernen',
  appbypasson: 'Zustimmungsdialog überspringen: ein',
  appbypassoff: 'Zustimmungsdialog überspringen: aus',
  flowrestore: 'Gelöschten Flow wiederherstellen',
  tenantsetting: 'Tenant-Einstellung ändern',
  soldelete: 'Solution löschen',
  solpurge: 'Solution gesamt löschen (inkl. Inhalt)',
  solpurgeflow: 'Solution samt ungenutzten Komponenten löschen',
  conndelete: 'Verbindung löschen',
  dlpupdate: 'DLP-Richtlinie ändern',
  dlpcreate: 'DLP-Richtlinie anlegen',
  dlpdelete: 'DLP-Richtlinie löschen',
  mailnotice: 'E-Mail-Benachrichtigung',
  creditalloc: 'Copilot-Credits zuweisen'
};

export const ACTION_ICON: { [c in ActionCode]: string } = {
  quarantine: 'Blocked2', unquarantine: 'Unlock', delete: 'Delete', setowner: 'Contact',
  addviewer: 'AddFriend', addeditor: 'AddFriend', removeuser: 'UserRemove', flowoff: 'Pause', flowon: 'Play',
  envmanaged: 'Shield', envunmanaged: 'ShieldAlert', envdisable: 'Blocked2', envenable: 'Play', envdelete: 'Delete',
  envtoprod: 'Rocket', envtosandbox: 'TestBeaker', soldelete: 'Delete', solpurge: 'DeleteRows', solpurgeflow: 'RecycleBin', conndelete: 'PlugDisconnected',
  envadminon: 'Lock', envadminoff: 'Unlock', envselfadmin: 'AddFriend', envsecgroup: 'Group', envrename: 'Rename',
  envsharing: 'Share', envchecker: 'CheckList', appunshare: 'UserRemove', appbypasson: 'SkypeCheck', appbypassoff: 'Cancel',
  flowrestore: 'Undo', tenantsetting: 'Settings',
  dlpupdate: 'Shield', dlpcreate: 'Copy', dlpdelete: 'Delete', mailnotice: 'Mail', creditalloc: 'AllCurrency'
};

/** Themenbereiche der Aktionen in der Detailansicht (Reihenfolge = Anzeige). */
export const GROUP_COMMUNICATION = 'Kommunikation';
export const GROUP_STATE = 'Zustand';
export const GROUP_ACCESS = 'Besitz & Freigaben';
export const GROUP_GOVERNANCE = 'Governance';
export const GROUP_DELETE = 'Löschen & Wiederherstellen';
export const ACTION_GROUP_ICON: { [group: string]: string } = {
  [GROUP_COMMUNICATION]: 'Mail', [GROUP_STATE]: 'PowerButton', [GROUP_ACCESS]: 'People', [GROUP_GOVERNANCE]: 'Shield', [GROUP_DELETE]: 'Delete'
};
/** Reihenfolge der Themen in der Detailansicht */
export const ACTION_GROUP_ORDER = [GROUP_COMMUNICATION, GROUP_STATE, GROUP_ACCESS, GROUP_GOVERNANCE, GROUP_DELETE];
/** Thema je Aktion */
export const ACTION_GROUP: { [c in ActionCode]: string } = {
  quarantine: GROUP_STATE, unquarantine: GROUP_STATE, flowoff: GROUP_STATE, flowon: GROUP_STATE, envdisable: GROUP_STATE, envenable: GROUP_STATE,
  envadminon: GROUP_STATE, envadminoff: GROUP_STATE,
  setowner: GROUP_ACCESS, addviewer: GROUP_ACCESS, addeditor: GROUP_ACCESS, removeuser: GROUP_ACCESS,
  appunshare: GROUP_ACCESS, envselfadmin: GROUP_ACCESS, envsecgroup: GROUP_ACCESS,
  envmanaged: GROUP_GOVERNANCE, envunmanaged: GROUP_GOVERNANCE, envtoprod: GROUP_GOVERNANCE, envtosandbox: GROUP_GOVERNANCE,
  envrename: GROUP_GOVERNANCE, envsharing: GROUP_GOVERNANCE, envchecker: GROUP_GOVERNANCE, appbypasson: GROUP_GOVERNANCE, appbypassoff: GROUP_GOVERNANCE,
  dlpupdate: GROUP_GOVERNANCE, dlpcreate: GROUP_GOVERNANCE, tenantsetting: GROUP_GOVERNANCE,
  delete: GROUP_DELETE, envdelete: GROUP_DELETE, soldelete: GROUP_DELETE, solpurge: GROUP_DELETE, solpurgeflow: GROUP_DELETE, conndelete: GROUP_DELETE,
  dlpdelete: GROUP_DELETE, flowrestore: GROUP_DELETE, mailnotice: GROUP_COMMUNICATION, creditalloc: GROUP_GOVERNANCE
};

/** Aktionen, die sich für mehrere Einträge gesammelt ausführen lassen (je Ressourcentyp, Reihenfolge = Menü). */
export const BULK_CODES: { [t in ResourceType]?: ActionCode[] } = {
  app: ['quarantine', 'unquarantine', 'setowner', 'addviewer', 'addeditor', 'appunshare', 'appbypasson', 'appbypassoff', 'delete'],
  flow: ['flowoff', 'flowon', 'setowner', 'addeditor', 'delete', 'flowrestore'],
  environment: ['envdisable', 'envenable', 'envadminon', 'envadminoff', 'envselfadmin', 'envsecgroup', 'envmanaged', 'envunmanaged',
    'envsharing', 'envchecker', 'envtoprod', 'envtosandbox', 'envdelete'],
  solution: ['soldelete', 'solpurgeflow'],
  connection: ['conndelete']
};
/** Sammel-Aktionen mit Zielperson (für alle Einträge dieselbe) */
export const BULK_PERSON_CODES: ActionCode[] = ['setowner', 'addviewer', 'addeditor'];
/** Sammel-Aktionen, die mit „LÖSCHEN“ bestätigt werden müssen */
export const BULK_CONFIRM_CODES: ActionCode[] = ['delete', 'envdelete', 'soldelete', 'solpurge', 'solpurgeflow', 'conndelete'];

/** Eingaben, die eine Aktion braucht (Einzel- und Sammel-Dialog). */
export type ActionParamKind = 'text' | 'group' | 'sharing' | 'checker';
export const ACTION_PARAM: { [c in ActionCode]?: ActionParamKind } = {
  envrename: 'text', envsecgroup: 'group', envsharing: 'sharing', envchecker: 'checker'
};

/** Hinweis im Dialog – was die Aktion bewirkt. */
export const ACTION_HINT: { [c in ActionCode]: string } = {
  quarantine: 'Benutzer, für die die App freigegeben ist, können sie nicht mehr starten. Maker können sie weiter bearbeiten. Jederzeit umkehrbar.',
  unquarantine: 'Benutzer können die App wieder starten.',
  delete: 'Die Ressource wird im Tenant gelöscht – nicht nur aus dem Inventar. Flows lassen sich bis 21 Tage danach im Cockpit wiederherstellen, '
    + 'Canvas-Apps bis 28 Tage danach nur per PowerShell (Microsoft).',
  setowner: 'Die gewählte Person wird Besitzer. Der bisherige Besitzer wird Mitbesitzer.',
  addviewer: 'Die gewählte Person oder Gruppe darf die Ressource verwenden.',
  addeditor: 'Die gewählte Person oder Gruppe darf die Ressource bearbeiten und freigeben.',
  removeuser: 'Die gewählte Freigabe wird entfernt. Den Besitzer kann man nicht entfernen.',
  flowoff: 'Der Flow wird angehalten und startet nicht mehr, bis er wieder eingeschaltet wird.',
  flowon: 'Der Flow startet wieder bei seinem Auslöser bzw. nach Zeitplan.',
  envmanaged: 'Das Environment wird zum Managed Environment und bleibt nach dem 15.12.2026 erhalten. Wer dort Apps oder Flows nutzt, braucht dann eine Premium-Lizenz (ab Februar 2027 werden Apps für Benutzer ohne Lizenz blockiert); für Agents (Copilot Studio) gilt auch eine Copilot-Studio-Lizenz bzw. Microsoft 365 Copilot.',
  envdisable: 'Das Environment wird deaktiviert: Apps, Flows und Bots darin laufen nicht mehr, niemand kann es verwenden. Die Daten bleiben erhalten – ein Admin kann es wieder aktivieren. '
    + 'Nicht möglich für Developer-Environments (lehnt Microsoft ab).',
  envenable: 'Das Environment wird wieder aktiviert; Apps, Flows und Bots laufen wieder.',
  envadminon: 'Im Administrationsmodus können sich nur Systemadministratoren und System Customizer anmelden – alle anderen Benutzer sind ausgesperrt '
    + '(z. B. für Wartung oder einen Notfall). Optional werden auch Hintergrundvorgänge (Flows mit Dataverse-Trigger, E-Mails) angehalten.',
  envadminoff: 'Der Administrationsmodus wird beendet; alle Benutzer können das Environment wieder verwenden, Hintergrundvorgänge laufen wieder.',
  envselfadmin: 'Du bekommst in diesem Environment die Sicherheitsrolle „Systemadministrator“ (Microsofts „Rechte erhöhen“, wie „Add me“ im Admin Center). '
    + 'Microsoft protokolliert das und entfernt die Rolle wieder, wenn deine PIM-Aktivierung abläuft. Danach kannst du z. B. Solutions im Environment selbst bearbeiten.',
  envsecgroup: 'Nur Mitglieder der Sicherheitsgruppe können das Environment verwenden. Achtung: Microsoft deaktiviert dabei alle Benutzer im Environment, '
    + 'die nicht in der Gruppe sind. „Keine Gruppe“ öffnet das Environment wieder für alle lizenzierten Benutzer.',
  envrename: 'Der Anzeigename des Environments wird geändert (auch im Admin Center und in den Dynamics-365-Apps, dort mit bis zu 5 Minuten Verzögerung).',
  envsharing: 'Begrenzt, wie Maker in diesem Managed Environment Canvas-Apps freigeben dürfen (Freigabe an Sicherheitsgruppen verbieten und/oder höchstens '
    + 'N Personen). Bestehende Freigaben bleiben erhalten.',
  envchecker: 'Legt fest, ob der Lösungsprüfer beim Import von Solutions nur warnt oder Solutions mit kritischen Befunden blockiert. Pipelines bzw. ALM '
    + 'vorher informieren – „Blockieren“ stoppt solche Importe.',
  appunshare: 'Die Freigabe „Alle im Unternehmen“ wird entfernt. Wer die App nur darüber nutzen durfte, verliert sofort den Zugriff – vorher Nutzung prüfen '
    + 'und bei Bedarf einer Sicherheitsgruppe freigeben. Damit Maker die App nicht gleich wieder für alle freigeben: Tenant-Einstellung „Teilen mit Jeder sperren“.',
  appbypasson: 'Benutzer sehen beim Start der App keinen Zustimmungsdialog für die Verbindungen mehr (nur für Microsoft-Connectors mit Entra-Anmeldung).',
  appbypassoff: 'Benutzer müssen den Verbindungen beim ersten Start der App wieder selbst zustimmen.',
  flowrestore: 'Der gelöschte Flow wird wiederhergestellt (nur bis 21 Tage nach dem Löschen möglich). Er ist danach ausgeschaltet – bei Bedarf „Flow einschalten“.',
  tenantsetting: 'Die Einstellung gilt sofort für den ganzen Tenant.',
  envunmanaged: 'Das Environment wird wieder ein normales, nicht verwaltetes Environment. Managed-Funktionen wie Freigabelimits, Nutzungseinblicke, '
    + 'Lösungsprüfer-Pflicht, IP-Firewall, verlängerte Sicherungen und Datenrichtlinien für Desktop Flows entfallen. Ist es Ziel einer Pipeline, werden '
    + 'Bereitstellungen dorthin blockiert (oder die Pipeline stellt es wieder auf Managed um). Liegt es in einer Umgebungsgruppe, muss es zuerst dort '
    + 'entfernt werden. Die Premium-Lizenzpflicht für Managed Environments (ab Februar 2027) entfällt damit.',
  envdelete: 'Das Environment wird mit allen Apps, Flows, Agents und Daten gelöscht. Ein Admin kann es danach 7 Tage lang im Admin Center wiederherstellen '
    + '(Produktion mit Dynamics-365-Apps: 28 Tage) – danach ist es endgültig weg. Gelöscht wird nur, was laut Aktionsprotokoll seit mindestens '
    + '30 Tagen deaktiviert ist und laut Microsoft gerade deaktiviert ist. Ausnahme Developer-Environments (lassen sich nicht deaktivieren): '
    + 'sofort, sofern Microsoft es live als Developer-Environment führt.',
  envtoprod: 'Das Environment wird von Sandbox zu Produktion umgewandelt. Liegt der Tenant über seinem Dataverse-Speicherkontingent, kann Microsoft die '
    + 'Umstellung ablehnen. Ein aktiver Administrationsmodus bleibt bestehen (danach prüfen). Microsoft setzt die Umstellung im Hintergrund um.',
  envtosandbox: 'Das Environment wird von Produktion zu Sandbox umgewandelt. Achtung: Sandboxen behalten Sicherungen nur 7 Tage (Produktion als Managed '
    + 'Environment bis 28 Tage – ältere Sicherungen gehen verloren), sie lassen sich zurücksetzen (alle Inhalte gelöscht) und bei einer Wiederherstellung '
    + 'überschreiben. Mit Microsofts neuer Speicherprüfung gilt bei Speicherüberschreitung im Tenant: Sandboxen kommen nach 30 Tagen in den '
    + 'Administrationsmodus und werden nach 90 Tagen deaktiviert (nicht bei Pay-as-you-go).',
  soldelete: 'Gelöscht wird nur die Solution selbst (der „Container“). Apps, Flows, Tabellen und alle anderen Komponenten bleiben im Environment erhalten '
    + 'und gehören danach nur noch zur Default Solution. Das lässt sich nicht rückgängig machen. Kann der Flow die Solution nicht löschen, bekommst du '
    + 'eine E-Mail mit dem Grund (Flow ab Version 1.4.0.0).',
  solpurge: 'Die Solution wird mit ihrem Inhalt gelöscht. Verwaltete Solutions werden deinstalliert – Microsoft entfernt dabei alle ihre Komponenten '
    + 'samt Daten. Bei nicht verwalteten löscht das Cockpit nur Komponenten, die ausschließlich zu dieser Solution gehören und von nichts anderem '
    + 'verwendet werden (Flows, Apps, Tabellen mit ihren Daten …), danach die Solution selbst. Komponenten anderer Solutions bleiben erhalten. '
    + 'Verbindungen der Solution werden anschließend nur gelöscht, wenn sie nirgends sonst verwendet werden (Flows, Apps, Solutions). '
    + 'Unmittelbar vorher prüft das Cockpit alles noch einmal live. Das lässt sich nicht rückgängig machen. Wurde eine Solution nicht gelöscht oder '
    + 'blieben Komponenten erhalten (z. B. auch in anderen Solutions), bekommst du danach eine E-Mail mit allen Gründen (Flow ab Version 1.4.0.0).',
  solpurgeflow: 'Der Flow „CoE Cockpit | Aktion ausführen“ (Dienstkonto, ab Version 1.5.0.0) löscht die Solution mit allem, was nur sie verwendet: '
    + 'ausgeschaltete Cloud-Flows, Umgebungsvariablen (Werte werden vorher im Aktionsprotokoll gesichert) und Verbindungsreferenzen – jeweils nur, wenn '
    + 'sie in keiner anderen Solution stecken, von nichts abhängen und seit der eingestellten Frist (mind. 3 Monate) nicht geändert wurden. Danach die '
    + 'Solution selbst. Nur für nicht verwaltete Solutions, deren Ersteller im Environment deaktiviert ist, höchstens 300 Komponenten. Enthält die '
    + 'Solution andere Komponenten (Apps, Tabellen …), bleibt sie bestehen und du erfährst, was übrig ist. Bei jedem Ergebnis bekommst du eine E-Mail. '
    + 'Das lässt sich nicht rückgängig machen.',
  conndelete: 'Die Verbindung wird im Environment gelöscht. Unmittelbar vorher prüft das Cockpit live, dass sie in keinem Flow, keiner App und '
    + 'keiner Solution (Verbindungsreferenz) mehr verwendet wird. Die Besitzerin bzw. der Besitzer müsste sie bei Bedarf neu anlegen. '
    + 'Das lässt sich nicht rückgängig machen.',
  dlpupdate: 'Die DLP-Richtlinie wird im Tenant geändert. Apps und Flows, die danach gegen sie verstoßen, werden blockiert bzw. ausgesetzt.',
  dlpcreate: 'Eine neue DLP-Richtlinie wird im Tenant angelegt und gilt sofort für die gewählten Environments.',
  dlpdelete: 'Die DLP-Richtlinie wird im Tenant gelöscht. Ihre Regeln gelten danach nicht mehr. Das lässt sich nicht rückgängig machen.',
  mailnotice: 'Nach „Solution gesamt löschen (inkl. Inhalt)“ bekommst du automatisch eine E-Mail, wenn eine Solution nicht gelöscht wurde oder Komponenten '
    + 'erhalten blieben – mit allen Gründen. Der Flow „CoE Cockpit | Aktion ausführen“ (ab Version 1.4.0.0) verschickt sie über Office 365 Outlook, '
    + 'immer nur an die Person, die das Löschen gestartet hat.',
  creditalloc: 'Die manuelle Zuweisung von Copilot-Credits an dieses Environment wird geändert (wie im Power Platform Admin Center unter Lizenzierung → '
    + 'Copilot Studio). Mehr zuweisen geht nur bis zur Menge „Noch zuweisbar“ im Tenant; weniger zuweisen gibt Credits für andere Environments frei. '
    + 'Ist die Zuweisung aufgebraucht, laufen Agents nur weiter, wenn „Aus der verfügbaren Tenant-Kapazität ziehen“ eingeschaltet ist oder ein '
    + 'Abrechnungsplan (Pay-as-you-go) verknüpft ist. Jederzeit wieder änderbar.'
};

export type ActionStatus = 'Angefordert' | 'In Arbeit' | 'Erledigt' | 'Fehler' | 'Abgelehnt';
export const FINAL_STATUS: ActionStatus[] = ['Erledigt', 'Fehler', 'Abgelehnt'];

export interface IActionRequest {
  action: ActionCode;
  resourceType: ResourceType;
  /** Power-Platform-ID der App bzw. des Flows. */
  resourceId: string;
  /** Primärschlüssel im CoE (für das Aktualisieren des Inventars). */
  coeRecordId: string;
  resourceName: string;
  /** Power-Platform-ID des Environments. */
  environmentId: string;
  /** Zielperson/-gruppe: Entra-Objekt-ID oder E-Mail-Adresse (nur Besitzer/Freigaben). */
  targetUser?: string;
  targetName?: string;
  targetIsGroup?: boolean;
  reason: string;
  /** Nur „Environment löschen“ (nicht gespeichert): laut Aktionsprotokoll deaktiviert seit (ms) – für den Abgleich mit Microsoft */
  disabledSince?: number;
  /**
   * Nur „Environment löschen“ (nicht gespeichert): laut CoE ein Developer-Environment – sofort löschen ohne 30-Tage-Frist
   * (Developer-Environments lassen sich nicht deaktivieren). Der Dienst prüft live, dass Microsoft es als Developer führt.
   */
  devDelete?: boolean;
  /** Eingaben der Aktion (nicht gespeichert; lesbar steht der Wert in targetName), z. B. neuer Name, Freigabelimit */
  param?: { [key: string]: string };
}

/**
 * ResourceId, wie es im Aktionsprotokoll steht (Spalte max. 80 Zeichen). Längere IDs (z. B. Namen von Verbindungen
 * eigener Connectoren) werden auf ihre letzten 80 Zeichen gekürzt – dort steht der eindeutige Teil (GUID).
 */
export function logResourceId(id: string): string {
  const v = String(id || '');
  return v.length <= 80 ? v : v.slice(-80);
}

export interface IActionItem extends IActionRequest {
  id: number;
  status: ActionStatus;
  result: string;
  created: string;
  completedAt: string;
  requestedBy: string;
}

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/**
 * ID einer Solution im Environment (Tabelle solutions). Das CoE vergibt für admin_solution eine eigene,
 * zufällige ID; die echte Solution-ID steht in admin_solutionenvtguid bzw. hinten in
 * admin_solutionenvtobjectguidstring („<Environment-ID>_<Solution-ID>“). Leer, wenn nicht erfasst.
 */
export function envSolutionId(r: IRecord): string {
  const direct = String(r.admin_solutionenvtguid || '').trim();
  if (GUID_RE.test(direct)) {
    return direct;
  }
  const obj = String(r.admin_solutionenvtobjectguidstring || '').trim();
  const tail = obj.slice(obj.lastIndexOf('_') + 1);
  return GUID_RE.test(tail) ? tail : '';
}

/** Ressource einer Tabellenzeile (Apps/Flows aus dem CoE). */
export function resourceOf(logicalName: string, r: IRecord): { type: ResourceType; id: string; coeId: string; name: string; env: string } | undefined {
  if (logicalName === 'admin_app') {
    const id = String(r.admin_appid || '');
    return { type: 'app', id, coeId: id, name: displayValue(r, 'admin_displayname'), env: rawValue(r, 'admin_appenvironmentid') };
  }
  if (logicalName === 'admin_environment') {
    const coeId = String(r.admin_environmentid || '');
    const pid = rawValue(r, 'admin_environmentname');
    const id = /^(default-)?[0-9a-f]{8}-/i.test(pid) ? pid : coeId;
    return { type: 'environment', id, coeId, name: displayValue(r, 'admin_displayname'), env: id };
  }
  if (logicalName === 'admin_solution') {
    const coeId = String(r.admin_solutionid || '');
    // ID der Solution im Environment (nicht die CoE-ID – die vergibt das CoE zufällig)
    const id = envSolutionId(r);
    // Environment = Dataverse-URL des Environments (wird beim Öffnen nachgeladen: __envurl)
    return { type: 'solution', id, coeId, name: displayValue(r, 'admin_solutiondisplayname') || displayValue(r, 'admin_name'), env: String(r.__envurl || '') };
  }
  if (logicalName === 'admin_flow') {
    const coeId = String(r.admin_flowid || '');
    return { type: 'flow', id: rawValue(r, 'admin_flowidstring') || coeId, coeId, name: displayValue(r, 'admin_displayname'), env: rawValue(r, 'admin_flowenvironmentid') };
  }
  return undefined;
}

/** Environment bereits Managed? (Reiter „Betroffen ab 15.12.“ bzw. CoE „Governance Protection Level“) */
export function isManagedEnv(r: IRecord): boolean {
  const dev = String(r.coe_managed || '');
  if (dev) {
    return dev === 'Ja';
  }
  const level = rawValue(r, 'admin_governanceprotectionlevel');
  return !!level && !/^basic$/i.test(level);
}

/** Environment deaktiviert? */
export function isEnvDisabled(r: IRecord): boolean {
  return String(r.coe_state || '') === 'Deaktiviert' || /^disabled$/i.test(rawValue(r, 'admin_environmentruntimestate'));
}

/** Ist die App in Quarantäne? (CoE kennt zwei Felder: „App Is Quarantined“ und „Quarantine App“.) */
export function isQuarantined(r: IRecord): boolean {
  return r.admin_appisquarantined === true || r.admin_quarantineapp === true;
}

/** Ist der Flow eingeschaltet? */
export function isFlowOn(r: IRecord): boolean {
  return /^started$/i.test(rawValue(r, 'admin_flowstate'));
}

/**
 * Teil einer Solution? CoE: „Is Solution App“ (admin_issolutionapp) bzw. „Is Solution Flow“ (admin_issolutionflow).
 * true = in einer Solution, false = nicht, undefined = unbekannt (Spalte fehlt) – dann wird nicht gelöscht.
 */
export function inSolution(type: ResourceType, r: IRecord): boolean | undefined {
  const v = type === 'app' ? r.admin_issolutionapp : r.admin_issolutionflow;
  return v === true ? true : v === false ? false : undefined;
}

/** Grund, warum nicht gelöscht werden darf (leer = darf). Regel: nie, wenn Teil einer Solution. */
export function deleteBlocked(type: ResourceType, r: IRecord, deleteRequiresStop: boolean): string {
  const sol = inSolution(type, r);
  if (sol === true) {
    return `${type === 'app' ? 'Die App' : 'Der Flow'} ist Teil einer Solution – Löschen nur über die Solution (ALM), nicht hier.`;
  }
  if (sol === undefined) {
    return 'Ob die Ressource Teil einer Solution ist, ist im CoE nicht erfasst – Löschen deshalb gesperrt.';
  }
  if (deleteRequiresStop && type === 'app' && !isQuarantined(r)) {
    return 'Löschen ist erst möglich, wenn die App in Quarantäne ist (Einstellung „Löschen erst nach Quarantäne“).';
  }
  if (deleteRequiresStop && type === 'flow' && isFlowOn(r)) {
    return 'Löschen ist erst möglich, wenn der Flow ausgeschaltet ist (Einstellung „Löschen erst nach Quarantäne/Ausschalten“).';
  }
  return '';
}

/** System- und Microsoft-Solutions (nie löschen). */
const SYSTEM_SOLUTIONS = ['default', 'active', 'basic', 'system', 'crmservicesolution'];

/** Grund, warum eine Solution nicht gelöscht werden darf (leer = darf). Nur nicht verwaltete Solutions. */
export function solutionDeleteBlocked(r: IRecord): string {
  const managed = r.admin_solutionismanaged;
  const name = String(r.admin_name || '').toLowerCase();
  const publisher = String(r.admin_solutionpublisher || '');
  if (SYSTEM_SOLUTIONS.indexOf(name) >= 0 || /^microsoft/i.test(publisher) || /^msdyn|^msft/i.test(name)) {
    return 'System- bzw. Microsoft-Solution – wird nicht gelöscht.';
  }
  if (managed === true) {
    return 'Verwaltete Solution: Löschen wäre eine Deinstallation mit allen Komponenten und Daten – bitte über das Admin Center bzw. die ALM-Pipeline.';
  }
  if (managed !== false) {
    return 'Ob die Solution verwaltet ist, ist im CoE nicht erfasst – Löschen deshalb gesperrt.';
  }
  if (!r.__envurl) {
    return 'Für das Environment der Solution ist im CoE keine Dataverse-URL erfasst.';
  }
  if (!envSolutionId(r)) {
    return 'Die ID der Solution im Environment ist im CoE nicht erfasst (Spalte „Solution Envt Guid“) – Löschen deshalb gesperrt.';
  }
  return '';
}

/** Developer-Environments müssen ab 15.12.2026 Managed sein (sonst sperrt Microsoft sie und löscht sie ab 15.01.2027). */
export const UNMANAGED_DEVELOPER = 'Developer-Environments müssen Managed bleiben: Nicht verwaltete Developer-Environments sperrt Microsoft ab 15.12.2026 '
  + 'und löscht sie ab 15.01.2027.';

/** Frühestens so viele Tage nach dem Deaktivieren darf ein Environment gelöscht werden. */
export const ENV_DELETE_AFTER_DAYS = 30;
/**
 * Developer-Environments: Microsoft lehnt das Deaktivieren durch Admins ab („The environment runtime state cannot be updated to
 * 'Disabled'“) – deaktiviert werden sie nur automatisch (Inaktivität; nicht verwaltete ab 15.12.2026 gesperrt). Auch
 * Administrationsmodus und Sicherheitsgruppe gibt es dort nicht.
 */
export const DEVELOPER_NO_DISABLE = 'Developer-Environments lassen sich von Admins nicht deaktivieren – Microsoft lehnt das ab. Deaktiviert werden sie nur '
  + 'automatisch (nach Inaktivität; nicht verwaltete ab 15.12.2026). Zum Behalten: auf Managed umstellen; Löschen geht sofort (ohne 30-Tage-Frist).';
const DAY_MS = 24 * 3600000;

/** Typ (SKU) eines Environments als CoE-Rohwert in Kleinbuchstaben: production, sandbox, trial, developer, default, teams … */
export function envSku(r: IRecord): string {
  // admin_environmenttype (ältere CoE-Versionen) ist eine Auswahlspalte: Rohwert = Zahl, deshalb deren formatierter Wert
  const legacy = String(r['admin_environmenttype@OData.Community.Display.V1.FormattedValue'] || '');
  return (rawValue(r, 'admin_environmentsku') || legacy).trim().toLowerCase();
}

/** Satzanfang im Ergebnis, wenn Microsoft den neuen Zustand (deaktiviert/aktiviert) bestätigt hat – Nachweis für die 30-Tage-Frist. */
export const ENV_CONFIRMED = 'Microsoft bestätigt:';
/** Hinweis im Ergebnis, wenn das Cockpit die Änderung selbst ins CoE-Inventar geschrieben hat. */
export const COE_WRITTEN = 'Im CoE-Inventar sofort nachgezogen.';

/** Aktionen, die der Flow „CoE Cockpit | Aktion ausführen“ ausführt (Auftrag „Angefordert“ → Flow setzt „In Arbeit“) */
const FLOW_CODES: ActionCode[] = ['soldelete', 'solpurgeflow', 'mailnotice'];
/**
 * Offener Auftrag zu dieser Ressource? „Angefordert“ bis 30 Minuten (so alte führt der Flow nicht mehr aus); „In Arbeit“ bis 15 Minuten bzw.
 * bei Aufträgen an den Flow bis 90 Minuten ab Anlage (er übernimmt sie bis zur 30. Minute, Ausführung samt Wiederholungen dauert) – danach gilt
 * der Eintrag als hängengeblieben und sperrt nicht mehr.
 */
export function hasOpenRequest(items: IActionItem[] | undefined, resourceId: string, now: number = Date.now()): boolean {
  return !!resourceId && (items || []).some(i => sameId(i.resourceId, resourceId)
    && ((i.status === 'Angefordert' && !(now - Date.parse(i.created) > 30 * 60000))
      || (i.status === 'In Arbeit' && !(now - Date.parse(i.created) > (FLOW_CODES.indexOf(i.action) >= 0 ? 90 : 15) * 60000))));
}

function sameId(a: string, b: string): boolean {
  return !!a && !!b && a.toLowerCase() === b.toLowerCase();
}

/**
 * Protokolleinträge zu einer Ressource (gleiche, nicht leere ID; Reihenfolge der Liste). Ohne ID (z. B. Solution-ID noch nicht geladen bzw.
 * im CoE nicht erfasst) keine – Einträge ohne Ressource (E-Mail-Benachrichtigungen, neue DLP-Richtlinien) gehören zu keinem Datensatz.
 */
export function itemsFor(items: IActionItem[] | undefined, resourceId: string | undefined): IActionItem[] {
  return resourceId ? (items || []).filter(i => i.action !== 'mailnotice' && sameId(i.resourceId, resourceId)) : [];
}

function itemTime(i: IActionItem): number {
  return Date.parse(i.completedAt || i.created);
}

/** Gegenteil einer Environment-Aktion (hebt die 60-Minuten-Sperre auf) */
const ENV_OPPOSITE: { [code: string]: string } = {
  envdisable: 'envenable', envenable: 'envdisable', envmanaged: 'envunmanaged', envunmanaged: 'envmanaged',
  envtoprod: 'envtosandbox', envtosandbox: 'envtoprod', envadminon: 'envadminoff', envadminoff: 'envadminon'
};

/**
 * Environment-Aktion in den letzten 60 Minuten schon erledigt? Microsoft setzt sie im Hintergrund um, das CoE zeigt sie
 * evtl. erst nach dem nächsten Sync – dieselbe Aktion deshalb nicht gleich noch einmal anbieten. Ausnahmen: danach wurde
 * das Gegenteil erledigt, oder die Aktion hat Eingaben (Name, Gruppe …) – eine Wiederholung ist dann eine Korrektur.
 */
export function recentEnvAction(items: IActionItem[] | undefined, envId: string, code: ActionCode, now: number = Date.now()): IActionItem | undefined {
  // „Mich als Systemadministrator hinzufügen“ wirkt nur für die angemeldete Person und ist wiederholbar – keine Sperre
  if (ACTION_PARAM[code] || code === 'envselfadmin' || code.indexOf('env') !== 0) {
    return undefined;
  }
  const all = items || [];
  const hit = all.filter(i => sameId(i.resourceId, envId) && i.action === code && i.status === 'Erledigt' && now - itemTime(i) < 3600000)[0];
  const opposite = ENV_OPPOSITE[code];
  // Reihenfolge nach der Listen-ID (steigt immer) – nicht nach Uhrzeiten verschiedener PCs
  return hit && opposite && all.some(j => sameId(j.resourceId, envId) && j.action === opposite && j.status === 'Erledigt' && j.id > hit.id) ? undefined : hit;
}

/** Im CoE als gelöscht markiert (gelöschte Flows ausgenommen – für sie gibt es „Wiederherstellen“)? */
export function isDeletedInCoe(type: ResourceType, r: IRecord): boolean {
  return r.admin_appdeleted === true || (r.admin_flowdeleted === true && type !== 'flow') || r.admin_solutiondeleted === true
    || r.admin_environmentdeleted === true || r.__envdeleted === true;
}

/** Wirkung einer erledigten Environment-Aktion auf die CoE-Felder (coe_* nur im Reiter „Betroffen ab 15.12.“). */
const ENV_EFFECT: { [code: string]: IRecord } = {
  envdisable: { admin_environmentruntimestate: 'Disabled', coe_state: 'Deaktiviert' },
  envenable: { admin_environmentruntimestate: 'Enabled', coe_state: 'Aktiv' },
  envmanaged: { admin_governanceprotectionlevel: 'Standard', coe_managed: 'Ja' },
  envunmanaged: { admin_governanceprotectionlevel: 'Basic', coe_managed: 'Nein' },
  envadminon: { admin_environmentruntimestate: 'AdminMode' },
  envadminoff: { admin_environmentruntimestate: 'Enabled' },
  // Typ-Umwandlung: nicht vorwegnehmen – Microsoft kann den angestoßenen Vorgang noch ablehnen (Kapazität)
  envdelete: { __envdeleted: true }
};

/**
 * Environment-Datensatz mit den erledigten Cockpit-Aktionen, die das CoE-Inventar noch nicht zeigt: Microsoft setzt sie
 * sofort um, das CoE zieht sie erst beim nächsten Sync nach. Berücksichtigt werden Aktionen, die nach dem letzten Sync des
 * Datensatzes (modifiedon, mit 30 Minuten Puffer) erledigt wurden – ohne modifiedon die der letzten 24 Stunden.
 */
export function withEnvActions(r: IRecord, items: IActionItem[], envId: string, now: number = Date.now()): { record: IRecord; applied: IActionItem[] } {
  const modified = Date.parse(String(r.modifiedon || ''));
  const written = (i: IActionItem): boolean => (i.result || '').indexOf(COE_WRITTEN) >= 0;
  // „Geändert am“ durch das eigene Nachziehen ins CoE ist kein Sync – sonst fielen frühere, nicht nachgezogene Aktionen weg
  const ownWrite = !isNaN(modified) && items.some(i => i.resourceType === 'environment' && sameId(i.resourceId, envId)
    && i.status === 'Erledigt' && written(i) && Math.abs(modified - itemTime(i)) < 5 * 60000);
  const synced = ownWrite ? NaN : modified;
  const done = items.filter(i => i.resourceType === 'environment' && sameId(i.resourceId, envId) && i.status === 'Erledigt'
    && !!ENV_EFFECT[i.action] && !isNaN(itemTime(i)));
  // früher selbst ins CoE geschrieben: steht im Datensatz – oder ein späterer Sync hat es mit dem echten Zustand überschrieben
  const inRecord = (i: IActionItem): boolean => ownWrite && written(i) && itemTime(i) + 30 * 60000 <= modified;
  const touches = (a: string, b: string): boolean => Object.keys(ENV_EFFECT[a]).some(f => f in ENV_EFFECT[b]);
  const applied = done
    .filter(i => {
      const t = itemTime(i);
      if (!isNaN(synced)) {
        return synced < t + 30 * 60000;
      }
      return now - t < DAY_MS && !inRecord(i)
        && !done.some(j => inRecord(j) && itemTime(j) > t && touches(i.action, j.action));
    })
    .sort((a, b) => itemTime(a) - itemTime(b));
  if (!applied.length) {
    return { record: r, applied };
  }
  const record: IRecord = { ...r };
  applied.forEach(i => {
    const effect = ENV_EFFECT[i.action];
    Object.keys(effect).forEach(f => {
      if (f.indexOf('coe_') === 0 && !(f in r)) {
        return;
      }
      record[f] = effect[f];
      delete record[`${f}@OData.Community.Display.V1.FormattedValue`];
    });
  });
  return { record, applied };
}

/**
 * Seit wann ist das Environment laut Aktionsprotokoll deaktiviert? Das letzte „Environment deaktivieren“, das Microsoft bestätigt hat
 * (bzw. „bereits deaktiviert“), sofern danach kein „Environment aktivieren“ versucht wurde. undefined = kein Nachweis.
 */
export function envDisabledSince(items: IActionItem[], envId: string): Date | undefined {
  // Zeitpunkt = „Created“ des Protokolleintrags: setzt SharePoint selbst (Serverzeit) – nicht die PC-Uhr und nicht nachträglich änderbar.
  // Ein „Aktivieren“ zählt immer, wenn es an Microsoft ging (alles außer „Abgelehnt“) – im Zweifel gegen das Löschen.
  const created = (i: IActionItem): number => Date.parse(i.created);
  const confirmed = (i: IActionItem): boolean => i.status === 'Erledigt' && (i.result.indexOf(ENV_CONFIRMED) >= 0 || i.result.indexOf('Keine Änderung nötig') === 0);
  const events = items
    .filter(i => sameId(i.resourceId, envId) && !isNaN(created(i))
      && ((i.action === 'envdisable' && confirmed(i)) || (i.action === 'envenable' && i.status !== 'Abgelehnt')))
    .sort((a, b) => created(b) - created(a));
  return events.length && events[0].action === 'envdisable' ? new Date(created(events[0])) : undefined;
}

/** Zusatzwissen für die Environment-Aktionen (nicht im CoE-Datensatz). */
export interface IEnvActionContext {
  /** Protokolleinträge „deaktivieren/aktivieren“ dieses Environments; undefined = werden geladen, null = nicht lesbar */
  history?: IActionItem[] | null;
  /** Dataverse-Host des CoE (Datenquelle des Cockpits) – dieses Environment wird nie deaktiviert oder gelöscht */
  coeHost?: string;
  now?: number;
}

const dateFmt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' });

/** Liegt in diesem Environment das CoE (die Datenquelle des Cockpits)? */
export function isCoeEnvironment(r: IRecord, coeHost?: string): boolean {
  const url = rawValue(r, 'admin_environmentcdsinstanceurl').trim().toLowerCase();
  const host = url.replace(/^https?:\/\//, '').replace(/[/:?#].*$/, '');
  return !!coeHost && !!host && host === coeHost.trim().toLowerCase();
}

/** Grund, warum das Environment (noch) nicht gelöscht werden darf (leer = darf). */
export function envDeleteBlocked(r: IRecord, envId: string, ctx: IEnvActionContext): string {
  const sku = envSku(r);
  if (sku === 'default') {
    return 'Das Default Environment kann nicht gelöscht werden.';
  }
  if (isCoeEnvironment(r, ctx.coeHost)) {
    return 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Löschen gesperrt.';
  }
  // Developer-Environments lassen sich nicht deaktivieren – sie werden sofort gelöscht (Name eintippen; Typ wird live geprüft)
  if (sku === 'developer') {
    return '';
  }
  if (!isEnvDisabled(r)) {
    return `Erst deaktivieren: Gelöscht werden darf ein Environment frühestens ${ENV_DELETE_AFTER_DAYS} Tage nach dem Deaktivieren.`;
  }
  if (ctx.history === undefined) {
    return 'Seit wann das Environment deaktiviert ist, wird im Aktionsprotokoll nachgesehen …';
  }
  if (ctx.history === null) {
    return 'Das Aktionsprotokoll ist nicht lesbar – ohne Nachweis, seit wann das Environment deaktiviert ist, bleibt Löschen gesperrt.';
  }
  const since = envDisabledSince(ctx.history, envId);
  if (!since) {
    return `Seit wann das Environment deaktiviert ist, ist nicht nachweisbar: Im Aktionsprotokoll steht keine von Microsoft bestätigte Deaktivierung über `
      + `das Cockpit (oder es wurde danach wieder aktiviert bzw. außerhalb des Cockpits deaktiviert). Für die ${ENV_DELETE_AFTER_DAYS}-Tage-Frist bitte im Cockpit `
      + 'einmal aktivieren und wieder deaktivieren (die Frist beginnt dann neu) oder im Admin Center löschen.';
  }
  const allowed = new Date(since.getTime() + ENV_DELETE_AFTER_DAYS * DAY_MS);
  if ((ctx.now || Date.now()) < allowed.getTime()) {
    return `Deaktiviert am ${dateFmt.format(since)} – löschen frühestens ab ${dateFmt.format(allowed)} (${ENV_DELETE_AFTER_DAYS} Tage nach dem Deaktivieren).`;
  }
  return '';
}

/**
 * Typ umstellen: Microsoft erlaubt nur Sandbox → Produktion und Produktion → Sandbox (Admin Center „Convert to production/sandbox“).
 * Testversionen: nur über das Admin Center (eigener Ablauf mit Kapazitätsprüfung, kann Stunden dauern). Default, Developer und
 * Teams lassen sich nicht umwandeln – dafür gibt es keine Schaltfläche.
 */
function typeActions(sku: string, coe: boolean): { code: ActionCode; disabled?: string }[] {
  if (sku === 'sandbox') {
    return [{ code: 'envtoprod' }];
  }
  if (sku === 'production') {
    return [{ code: 'envtosandbox', disabled: coe ? 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – keine Umwandlung in eine Sandbox.' : undefined }];
  }
  if (sku === 'trial' || sku === 'subscriptionbasedtrial') {
    return [{
      code: 'envtoprod',
      disabled: 'Testversionen bitte im Power Platform Admin Center über „Convert to production“ umwandeln (braucht mindestens 1 GB freie '
        + 'Datenbankkapazität und kann mehrere Stunden dauern).'
    }];
  }
  return [];
}

/** Verfügbare Aktionen je Ressource und Zustand. */
export function actionsFor(type: ResourceType, r: IRecord, deleteRequiresStop: boolean, env?: { id: string; ctx: IEnvActionContext }, purgeFlow?: boolean): { code: ActionCode; disabled?: string }[] {
  if (type === 'solution') {
    const blocked = solutionDeleteBlocked(r) || undefined;
    // „samt ungenutzten Komponenten“ nur, wenn der Flow ab 1.5.0.0 installiert ist (Einstellung) – ältere Flows lehnen die Aktion ab
    return purgeFlow ? [{ code: 'soldelete', disabled: blocked }, { code: 'solpurgeflow', disabled: blocked }] : [{ code: 'soldelete', disabled: blocked }];
  }
  if (type === 'environment') {
    const ctx: IEnvActionContext = env ? env.ctx : {};
    const sku = envSku(r);
    const coe = isCoeEnvironment(r, ctx.coeHost);
    const out: { code: ActionCode; disabled?: string }[] = [];
    if (isEnvDisabled(r)) {
      out.push({ code: 'envenable' });
    } else {
      out.push({
        code: 'envdisable',
        disabled: sku === 'default' ? 'Das Default Environment kann nicht deaktiviert werden.'
          : coe ? 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Deaktivieren gesperrt.'
            : sku === 'developer' ? DEVELOPER_NO_DISABLE : undefined
      });
    }
    out.push({ code: 'envdelete', disabled: envDeleteBlocked(r, env ? env.id : '', ctx) || undefined });
    // Ein deaktiviertes Environment lässt sich bei Microsoft nicht ändern (und jede Änderung würde den Löschnachweis zurücksetzen)
    const frozen = isEnvDisabled(r) ? 'Das Environment ist deaktiviert – Änderungen erst nach dem Aktivieren.' : undefined;
    const dataverse = !!rawValue(r, 'admin_environmentcdsinstanceurl').trim();
    const noDataverse = 'Das Environment hat kein Dataverse.';
    // Administrationsmodus (nur Produktion/Sandbox/Testversion mit Dataverse; nie Default oder CoE)
    if (/^adminmode$/i.test(rawValue(r, 'admin_environmentruntimestate'))) {
      out.push({ code: 'envadminoff' });
    } else if (/^(production|sandbox|trial|subscriptionbasedtrial)$/.test(sku)) {
      out.push({ code: 'envadminon', disabled: frozen || (coe ? 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits).' : !dataverse ? noDataverse : undefined) });
    }
    out.push({ code: 'envselfadmin', disabled: frozen || (!dataverse ? noDataverse : undefined) });
    if (sku !== 'default' && sku !== 'developer' && sku !== 'teams') {
      out.push({ code: 'envsecgroup', disabled: frozen || (coe ? 'In diesem Environment liegt das CoE (die Datenquelle des Cockpits) – Sicherheitsgruppe bitte im Admin Center festlegen.' : !dataverse ? noDataverse : undefined) });
    }
    out.push({ code: 'envrename', disabled: frozen });
    if (isManagedEnv(r)) {
      out.push({ code: 'envunmanaged', disabled: sku === 'developer' ? UNMANAGED_DEVELOPER : frozen });
      out.push({ code: 'envsharing', disabled: frozen || (!dataverse ? noDataverse : undefined) });
      out.push({ code: 'envchecker', disabled: frozen || (!dataverse ? noDataverse : undefined) });
    } else {
      out.push({ code: 'envmanaged', disabled: frozen });
    }
    typeActions(sku, coe).forEach(a => out.push(a.disabled || !frozen ? a : { code: a.code, disabled: frozen }));
    return out;
  }
  if (type === 'flow' && r.admin_flowdeleted === true) {
    // gelöschter Flow: nur Wiederherstellen (bis 21 Tage nach dem Löschen)
    const deletedOn = Date.parse(String(r.admin_flowdeletedon || ''));
    const tooOld = !isNaN(deletedOn) && Date.now() - deletedOn > 21 * DAY_MS;
    const sol = inSolution('flow', r) === true;
    return [{ code: 'flowrestore', disabled: sol
      ? 'Der Flow war Teil einer Solution – wiederherstellen nur über die Solution bzw. den Dataverse-Papierkorb im Environment.'
      : tooOld ? 'Gelöscht vor mehr als 21 Tagen – Microsoft kann den Flow nicht mehr wiederherstellen.' : undefined }];
  }
  const del = deleteBlocked(type, r, deleteRequiresStop) || undefined;
  if (type === 'app' && rawValue(r, 'admin_powerappstype') === '597910001') {
    // Modellgesteuerte App: im CoE ohne Power-Apps-App-ID – Quarantäne, Besitzer und Freigaben gibt es dafür nicht
    const why = 'Modellgesteuerte App – Zugriff über Sicherheitsrollen im Environment, Änderungen über die Solution.';
    return (['quarantine', 'setowner', 'addviewer', 'removeuser', 'delete'] as ActionCode[]).map(code => ({ code, disabled: why }));
  }
  if (type === 'app') {
    return [
      { code: isQuarantined(r) ? 'unquarantine' : 'quarantine' },
      { code: 'setowner' },
      { code: 'addviewer' },
      { code: 'removeuser' },
      { code: 'appunshare', disabled: r.admin_appsharedwithtenant === true ? undefined : 'Die App ist laut CoE nicht für alle im Unternehmen freigegeben.' },
      { code: 'appbypasson' },
      { code: 'appbypassoff' },
      { code: 'delete', disabled: del }
    ];
  }
  return [
    { code: isFlowOn(r) ? 'flowoff' : 'flowon' },
    { code: 'setowner' },
    { code: 'addeditor' },
    { code: 'removeuser' },
    { code: 'delete', disabled: del }
  ];
}
