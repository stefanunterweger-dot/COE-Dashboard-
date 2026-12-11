import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { DefaultButton } from '@fluentui/react/lib/Button';
import styles from './CoeCockpit.module.scss';
import { Pill } from './Cells';
import { ACTION_GROUP, ACTION_GROUP_ICON, ACTION_GROUP_ORDER, ACTION_HINT, ACTION_ICON, ACTION_LABEL, ActionCode, BULK_CODES, GROUP_COMMUNICATION } from '../models/actions';

/**
 * „Hilfe & Anleitung“: alles, was man zum Arbeiten mit dem Cockpit wissen muss – in einfachen Worten, auch für Personen,
 * die noch wenig mit der Power-Platform-Administration zu tun hatten. Mit persönlichem Zugangs-Check, Beschreibung jedes
 * Bereichs (aus der tatsächlichen Navigation, mit Sprung dorthin), allen Aktionen, Begriffen und häufigen Fragen.
 */
export const HELP_KEY = 'help';

export interface IHelpNavItem {
  key: string;
  title: string;
  group: string;
  icon: string;
  open: () => void;
}

export interface IHelpAccess {
  /** Lesezugriff auf das CoE-Dataverse (ohne ihn wäre die Hilfe gar nicht sichtbar) */
  coeHost: string;
  groupName: string;
  /** undefined = noch nicht geprüft */
  isGroupMember?: boolean;
  /** active | inactive | eligible | unknown … (Rollenprüfung) */
  roleState?: string;
  roleChecking: boolean;
  actionsEnabled: boolean;
  /** undefined = noch nicht geprüft */
  listExists?: boolean;
  canAct: boolean;
}

export interface IHelpViewProps {
  themeVars: React.CSSProperties;
  nav: IHelpNavItem[];
  access: IHelpAccess;
  /** Bereich, aus dem die Hilfe geöffnet wurde (Navigationsschlüssel) – wird hervorgehoben */
  focusKey?: string;
  onOpenRoles?: () => void;
}

interface IEntry {
  title: string;
  text: string;
  icon?: string;
  /** zusätzliche Zeile (klein), z. B. „Apps, Flows · auch als Sammel-Aktion“ */
  meta?: string;
}

/** Beschreibung je Bereich (Titel wie in der Navigation). Unbekannte Titel (eigene Tabellen) bekommen einen allgemeinen Text. */
const AREA_TEXT: { [title: string]: string } = {
  'Übersicht': 'Startseite mit Kennzahlen und Diagrammen über das ganze Inventar: wie viele Environments, Apps, Flows und Maker es gibt, was pro Monat neu dazukommt und wie sich alles verteilt. Ein Klick auf eine Zahl oder einen Balken öffnet die passende, bereits gefilterte Liste. Die Karte „Verlauf der Kennzahlen“ zeigt den Verlauf über Wochen und Monate (Bestand, Handlungsbedarf, Speicher) – so siehst du, ob die Aufräumarbeit wirkt. Gespeichert wird einmal täglich in der SharePoint-Liste „CoE Cockpit Kennzahlen“.',
  'Was ändert Microsoft?': 'Meldungen aus dem Microsoft 365 Message Center zur Power Platform (Power Apps, Power Automate, Copilot Studio, Dataverse) – live aus Microsoft. So siehst du früh, welche Änderungen, Fristen oder Abkündigungen kommen.',
  'Apps': 'Alle Power Apps im Unternehmen (Canvas-Apps und modellgesteuerte Apps): wem sie gehören, in welchem Environment sie liegen, für wen sie freigegeben sind und wann sie zuletzt verwendet wurden. Von Microsoft mitgelieferte Standard-Apps (Besitzer „SYSTEM“, z. B. „Dynamics 365 App for Outlook“) sind ausgeblendet – „Microsoft-Apps einblenden“ zeigt sie. Die Reiter „Typ“ neben der Trefferzahl filtern mit einem Klick, z. B. nur SharePoint-Formulare. Die Reiter „Typ“ und „Verwaist“ neben der Trefferzahl filtern mit einem Klick.',
  'Flows': 'Alle Cloud-Flows (automatische Abläufe in Power Automate): Besitzer, ob sie ein- oder ausgeschaltet sind, wodurch sie starten und welche Connectors sie verwenden. Die Reiter „Status“ und „Verwaist“ neben der Trefferzahl filtern mit einem Klick. Gesperrte Flows zeigen den Sperrgrund laut Microsoft (z. B. DLP-Verstoß, dauerhaft fehlerhaft, nie ausgelöst). „Gesperrte: Besitzer benachrichtigen“ schickt jeder Person eine Sammel-Mail mit allen ihren gesperrten Flows.',
  'Environments': 'Alle Environments (Umgebungen) – die „Container“, in denen Apps, Flows, Agents und Daten liegen. Mit Typ (Produktion, Sandbox, Developer …), Region, Managed-Status, Sicherheitsgruppe und Anzahl der Apps und Flows. Die Reiter „Typ“ und „Managed“ neben der Trefferzahl filtern mit einem Klick. Der Knopf „Leere Environments“ zeigt Environments ohne Apps, Flows, Agents, Desktop Flows und Power Pages – Kandidaten zum Aufräumen (mit Dataverse-Speicher als Warnung, dass dort trotzdem Daten liegen können).',
  'Connectors': 'Schnittstellen zu anderen Diensten (z. B. SharePoint, SQL Server, Salesforce, HTTP) – Standard, Premium oder selbst gebaut (Custom). In der Detailansicht siehst du, welche Apps und Flows einen Connector verwenden. Der Knopf „Nicht mehr genutzte Verbindungen“ öffnet die Ansicht „Verbindungen“ mit diesem Filter. Der Reiter „Stufe“ (Standard, Premium, Benutzerdefiniert) filtert mit einem Klick.',
  'Verbindungen': 'Alle Verbindungen (Anmeldungen bei Diensten wie SharePoint oder Outlook) eines Environments – auf Wunsch aller Environments – live mit Prüfung, ob sie noch in Flows, Apps oder Solutions verwendet werden. Nicht mehr genutzte (nirgends verwendet und älter als die eingestellte Frist, Standard 8 Monate) lassen sich einzeln oder gesammelt löschen – vorher prüft das Cockpit jedes Environment noch einmal frisch. Was sich nicht sicher prüfen lässt, bleibt „nicht prüfbar“ und kann nicht gelöscht werden. Im Filter „Fehlerhaft“ schickt „Besitzer benachrichtigen“ jeder Person eine Sammel-Mail mit ihren fehlerhaften Verbindungen (neu anmelden oder löschen).',
  'Bots': 'Agents bzw. Chatbots aus Copilot Studio (früher Power Virtual Agents). Der Reiter „Status“ filtert mit einem Klick. Der Knopf „Ohne Nutzung“ zeigt Agents ohne Unterhaltungen im gewählten Zeitraum – mit dem Copilot-Credits-Verbrauch je Agent im laufenden Monat.',
  'Desktop Flows': 'Automatisierungen am PC (RPA mit Power Automate Desktop), die Programme wie ein Mensch bedienen.',
  'Power Pages Sites': 'Websites aus Power Pages – oft auch für Besucher außerhalb des Unternehmens erreichbar.',
  'Business Process Flows': 'Geführte Prozessschritte in modellgesteuerten Apps (z. B. „Antrag → Prüfung → Freigabe“).',
  'Solutions': 'Pakete, in denen Apps, Flows, Tabellen und mehr gemeinsam von einem Environment in ein anderes transportiert werden. Die Detailansicht zeigt den Inhalt einer Solution. Der Knopf „Ohne gültigen Besitzer“ öffnet die Bereinigung: Solutions ohne gültigen Besitzer bzw. Maker, die seit der eingestellten Frist (Standard 8 Monate) nicht mehr genutzt wurden – mit Live-Vorschau und „Gesamt löschen“ (inklusive Inhalt). Der Reiter „Managed“ filtert mit einem Klick.',
  'AI-Modelle': 'Modelle aus AI Builder (z. B. Dokumente auslesen, Texte einordnen).',
  'DLP-Richtlinien': 'Data-Loss-Prevention-Richtlinien laut CoE-Inventar: welche Connectors miteinander verwendet werden dürfen (Business bzw. Non-Business), welche blockiert sind und für welche Environments die Richtlinie gilt.',
  'DLP-Auswirkungsanalyse': 'DLP-Richtlinien live ansehen, als Entwurf durchspielen und vorab prüfen, welche Apps und Flows eine Änderung treffen würde – erst danach ändern oder neu anlegen (mit Begründung, im Aktionsprotokoll).',
  'Aktionsprotokoll': 'Jede Aktion aus dem Cockpit mit Zeitpunkt, Person, Begründung und Ergebnis – nachvollziehbar für das ganze Admin-Team.',
  'Tenant-Einstellungen': 'Die wichtigsten tenantweiten Schalter der Power Platform (z. B. wer Environments anlegen darf, Teilen mit „Jeder“, Copilot) mit Empfehlung – ändern mit Begründung.',
  'Maker': 'Personen, die Apps, Flows, Agents oder Environments erstellt haben – mit Abteilung, Anzahl ihrer Ressourcen und ob sie noch im Unternehmen sind. Die Reiter „Gast“ und „Aktiviert“ filtern mit einem Klick (z. B. deaktivierte Konten, denen noch etwas gehört).',
  'Power Platform User': 'Personen, die Zugriff auf Ressourcen haben (z. B. weil eine App für sie freigegeben ist).',
  'Benutzerrollen': 'Wer welche Rolle auf welcher Ressource hat (Besitzer, Mitbesitzer, Benutzer).',
  'Sicherheitsrollen': 'Sicherheitsrollen in den Dataverse-Environments (z. B. System-Administrator) und wem sie zugewiesen sind.',
  'Verbindungsidentitäten': 'Mit welchen Konten die Verbindungen (Connections) von Apps und Flows angemeldet sind.',
  'Environment-Kapazität': 'Speicherverbrauch je Environment (Datenbank, Datei, Log).',
  'Audit-Log': 'Wer hat welche App wann geöffnet (aus dem Microsoft-365-Audit-Log).',
  'Default Environment': 'Eigene Auswertung des Standard-Environments: Dort kann jede Person im Unternehmen automatisch Apps und Flows bauen – deshalb entsteht dort oft Wildwuchs.',
  'Betroffen ab 15.12.': 'Nicht verwaltete (unmanaged) Developer-Environments: Microsoft sperrt sie ab 15.12.2026 und löscht sie ab 15.01.2027. Du siehst Maker, System-Administratoren und letzte Aktivität, kannst die Maker verständigen oder das Environment auf Managed umstellen (dann bleibt es erhalten).',
  'Gelöschte Flows': 'Papierkorb: Flows, die gelöscht wurden. Bis 21 Tage nach dem Löschen kann ein Flow wiederhergestellt werden.',
  'Betroffen ab Februar 2027': 'Apps in Managed Environments öffnen ab Februar 2027 nur noch für Personen mit Premium-Lizenz. Die Auswertung zeigt je App alle Berechtigten, ihre Lizenzen (live aus Microsoft) und wer die App in den letzten 30 Tagen tatsächlich verwendet hat.',
  'Verwaiste Ressourcen': 'Apps, Flows und Solutions, deren Besitzer das Unternehmen verlassen hat. Hier lassen sie sich gesammelt einer neuen Person zuweisen, deaktivieren oder löschen.',
  'Sicherheit & Freigaben': 'Risiken auf einen Blick: Apps, die für alle freigegeben sind (Oversharing), Gäste, unverschlüsselte Custom Connectors, Environments ohne Sicherheitsgruppe oder DLP-Richtlinie, deaktivierte Konten, denen noch Ressourcen gehören.',
  'Copilot-Credits': 'Verbrauch der Copilot-Credits (früher „Messages“) für Agents – live aus der Power Platform API. Mit „Ändern“ weist du einem Environment direkt mehr oder weniger Credits zu (Admin-Gruppe und aktive Rolle „Power Platform Administrator“ nötig, steht im Aktionsprotokoll). Die Karte „Verbrauch je Agent“ zeigt, welcher Agent im laufenden Monat wie viele Credits verbraucht hat.',
  'Abrechnungspläne': 'Pay-as-you-go-Abrechnungspläne (Verrechnung über ein Azure-Abonnement) und welche Environments daran hängen.',
  'Lizenzen je Benutzer': 'Lizenzen aller Benutzer live aus Microsoft: filtern nach Lizenz, Personen ohne Lizenz, deaktivierte Konten mit Lizenz, Gäste – mit Export.',
  'Lizenz-Optimierung': 'Premium-Lizenzen ohne erkennbare Nutzung (keine App geöffnet, kein Flow aktiv) – Kandidaten zum Einsparen.',
  'Dataverse-Speicher': 'Speicherkontingent des Tenants (Datenbank, Datei, Log) und Verbrauch je Environment, mit Ampel ab 80 % und 100 %. „Analysieren“ zeigt live im Environment, welche Tabellen (nach Datensätzen), Dateianhänge und Protokolle den Platz belegen – mit Aufräum-Hinweisen. Braucht dort die Rolle „Systemadministrator“; fehlt sie, kannst du dich direkt hinzufügen.',
  'Pipelines-Hosts': 'Findet die Environments, in denen Power Platform Pipelines eingerichtet sind (Hosts). Darunter Pipelines, Stufen und Bereitstellungen.',
  'Pipelines': 'Bereitstellungs-Pipelines (ALM): über welche Stufen eine Solution von Entwicklung über Test nach Produktion gebracht wird.',
  'Bereitstellungen': 'Einzelne Bereitstellungen einer Pipeline: wann, von wem, mit welchem Ergebnis.',
  'Pipeline-Environments': 'Environments, die in Pipelines als Quelle oder Ziel eingetragen sind.',
  'Hilfe & Anleitung': 'Diese Seite.'
};

/** Wo es die Aktion gibt (Detailansicht dieser Bereiche). */
const ACTION_WHERE: { [c in ActionCode]?: string } = {
  quarantine: 'Apps', unquarantine: 'Apps', appunshare: 'Apps', appbypasson: 'Apps', appbypassoff: 'Apps', addviewer: 'Apps',
  delete: 'Apps, Flows', setowner: 'Apps, Flows', addeditor: 'Apps, Flows', removeuser: 'Apps, Flows',
  flowoff: 'Flows', flowon: 'Flows', flowrestore: 'Gelöschte Flows',
  soldelete: 'Solutions', solpurgeflow: 'Solutions (wenn Flow 1.5.0.0 installiert)', solpurge: 'Solutions → „Ohne gültigen Besitzer“', conndelete: 'Verbindungen', tenantsetting: 'Tenant-Einstellungen',
  dlpupdate: 'DLP-Auswirkungsanalyse', dlpcreate: 'DLP-Auswirkungsanalyse', dlpdelete: 'DLP-Auswirkungsanalyse',
  mailnotice: 'automatisch nach „Solution gesamt löschen“', creditalloc: 'Copilot-Credits',
  envselfadmin: 'Environments, Dataverse-Speicher → „Analysieren“, Solutions → „Ohne gültigen Besitzer“'
};

/** Rückgängig machen? (nur für die wichtigsten, zur schnellen Einschätzung) */
const ACTION_UNDO: { [c in ActionCode]?: string } = {
  quarantine: 'umkehrbar', unquarantine: 'umkehrbar', flowoff: 'umkehrbar', flowon: 'umkehrbar', envdisable: 'umkehrbar', envenable: 'umkehrbar',
  envadminon: 'umkehrbar', envadminoff: 'umkehrbar', envmanaged: 'umkehrbar', envunmanaged: 'umkehrbar', appbypasson: 'umkehrbar', appbypassoff: 'umkehrbar',
  delete: 'endgültig (Flows 21 Tage wiederherstellbar)', envdelete: 'endgültig (Microsoft: bis 7 Tage im Admin Center wiederherstellbar)',
  soldelete: 'endgültig', solpurge: 'endgültig', solpurgeflow: 'endgültig', conndelete: 'endgültig', dlpdelete: 'endgültig', envtosandbox: 'umkehrbar', envtoprod: 'umkehrbar',
  creditalloc: 'umkehrbar'
};

const isBulk = (c: ActionCode): boolean => Object.keys(BULK_CODES).some(t => ((BULK_CODES as { [t: string]: ActionCode[] })[t] || []).indexOf(c) >= 0);

const GLOSSARY: IEntry[] = [
  { title: 'Power Platform', text: 'Microsofts Werkzeuge, mit denen Fachabteilungen selbst Apps (Power Apps), Automatisierungen (Power Automate), Agents (Copilot Studio) und Websites (Power Pages) bauen – meist ohne klassische Programmierung.' },
  { title: 'Tenant', text: 'Der gesamte Microsoft-Cloud-Bereich des Unternehmens. Tenant-Einstellungen gelten für alle Environments.' },
  { title: 'Environment (Umgebung)', text: 'Ein abgegrenzter Bereich mit eigenen Apps, Flows, Daten, Berechtigungen und Regeln – vergleichbar mit einem eigenen Projektordner samt Zugangskontrolle.' },
  { title: 'Default Environment', text: 'Das Standard-Environment, das jeder Tenant automatisch hat. Jede Person im Unternehmen kann dort bauen – deshalb besonders im Blick behalten.' },
  { title: 'Environment-Typen', text: 'Produktion (für den echten Betrieb), Sandbox (Test und Entwicklung, kann zurückgesetzt werden), Developer (persönlich für eine Person), Testversion/Trial (läuft nach 30 Tagen ab), Teams (gehört zu einem Microsoft Team).' },
  { title: 'Managed Environment', text: 'Environment mit zusätzlichen Governance-Funktionen (z. B. Freigaben begrenzen, Lösungsprüfer, Wochenberichte). Wer dort Apps verwendet, braucht eine Premium-Lizenz (ab Februar 2027 erzwungen).' },
  { title: 'Dataverse', text: 'Die Datenbank der Power Platform. Ein Environment kann eine Dataverse-Datenbank haben; viele Funktionen (Sicherheitsrollen, Solutions, Administrationsmodus) gibt es nur dann.' },
  { title: 'CoE Starter Kit / CoE-Inventar', text: 'Eine Sammlung von Microsoft (Center of Excellence), die regelmäßig alle Environments, Apps, Flows usw. des Tenants einsammelt und in einem eigenen Dataverse speichert. Das Cockpit liest dieses Inventar.' },
  { title: 'Maker', text: 'Eine Person, die Apps, Flows oder Agents baut.' },
  { title: 'Canvas-App / modellgesteuerte App', text: 'Canvas-Apps werden frei gestaltet (wie eine Folie), modellgesteuerte Apps entstehen aus Dataverse-Tabellen und Formularen.' },
  { title: 'Cloud-Flow / Desktop-Flow', text: 'Ein Cloud-Flow läuft automatisch in der Cloud (z. B. „bei neuer E-Mail …“). Ein Desktop-Flow bedient Programme auf einem PC (RPA).' },
  { title: 'Solution', text: 'Ein Paket aus Apps, Flows, Tabellen usw. Unmanaged = in Bearbeitung, Managed = fertig installiert (nur über die Solution änderbar).' },
  { title: 'Connector', text: 'Schnittstelle zu einem Dienst (SharePoint, Outlook, SQL Server …). Standard-Connectors sind in Microsoft 365 enthalten, Premium-Connectors brauchen eine Premium-Lizenz, Custom Connectors sind selbst gebaut.' },
  { title: 'DLP-Richtlinie', text: 'Data Loss Prevention: legt fest, welche Connectors gemeinsam in einer App oder einem Flow verwendet werden dürfen (Gruppe „Business“ bzw. „Non-Business“) und welche ganz blockiert sind. Verhindert z. B., dass Firmendaten per HTTP nach außen geschickt werden.' },
  { title: 'Quarantäne (App)', text: 'Die App bleibt erhalten, aber Benutzer können sie nicht mehr starten. Maker können sie weiter bearbeiten. Jederzeit aufhebbar.' },
  { title: 'Administrationsmodus', text: 'Nur System-Administratoren und System Customizer können sich am Environment anmelden – alle anderen sind ausgesperrt (z. B. für Wartung). Hintergrundvorgänge (Flows) können zusätzlich angehalten werden.' },
  { title: 'Deaktiviertes Environment', text: 'Niemand kann das Environment verwenden, Apps und Flows laufen nicht – die Daten bleiben aber erhalten. Erst nach 30 Tagen im deaktivierten Zustand lässt es sich im Cockpit löschen. Developer-Environments kann kein Admin deaktivieren – das macht nur Microsoft (nach Inaktivität bzw. bei nicht verwalteten ab 15.12.2026).' },
  { title: 'Sicherheitsgruppe', text: 'Eine Entra-ID-Gruppe, die festlegt, wer ein Environment überhaupt betreten darf.' },
  { title: 'System-Administrator', text: 'Die höchste Sicherheitsrolle innerhalb eines Dataverse-Environments.' },
  { title: 'Rolle „Power Platform Administrator“', text: 'Entra-ID-Rolle für die Verwaltung der ganzen Power Platform im Tenant. Sie wird meist über PIM nur bei Bedarf und zeitlich begrenzt aktiviert.' },
  { title: 'PIM (Privileged Identity Management)', text: 'Admin-Rollen sind nicht dauerhaft aktiv, sondern werden bei Bedarf mit Begründung für einige Stunden eingeschaltet. Im Cockpit über „Meine Rollen“ rechts oben.' },
  { title: 'Copilot-Credits', text: 'Verrechnungseinheit für Agents (Copilot Studio); jeder Agent-Aufruf verbraucht Credits.' },
  { title: 'Pay-as-you-go / Abrechnungsplan', text: 'Abrechnung nach Verbrauch über ein Azure-Abonnement statt über vorab gekaufte Lizenzen.' },
  { title: 'Kapazität', text: 'Gekaufter Speicher für Dataverse, aufgeteilt in Datenbank, Datei und Log.' },
  { title: 'Pipelines (ALM)', text: 'Application Lifecycle Management: Solutions werden kontrolliert von Entwicklung über Test nach Produktion bereitgestellt.' },
  { title: 'Verbindung (Connection)', text: 'Die gespeicherte Anmeldung einer Person bei einem Connector (z. B. „SharePoint – anna@…“). Flows verwenden eine bestimmte Verbindung; Canvas-Apps nutzen zur Laufzeit die Verbindung der jeweiligen Benutzer. Verbindungsreferenzen in Solutions zeigen ebenfalls auf eine Verbindung.' },
  { title: 'Verbindungsreferenz', text: 'Ein Platzhalter in einer Solution, der auf eine konkrete Verbindung zeigt. So kann eine Solution in ein anderes Environment wandern und dort mit einer anderen Verbindung laufen.' },
  { title: 'Verwaltete / nicht verwaltete Solution', text: 'Verwaltete (managed) Solutions werden installiert und als Ganzes deinstalliert. Nicht verwaltete (unmanaged) Solutions sind nur eine Klammer um Komponenten – löscht man nur die Solution, bleibt der Inhalt im Environment.' },
  { title: 'Verwaist', text: 'Eine Ressource, deren Besitzer nicht mehr im Unternehmen ist – niemand kümmert sich mehr darum.' },
  { title: 'Oversharing', text: 'Eine App oder Verbindung ist für zu viele Personen freigegeben, z. B. für „Jeder im Unternehmen“.' }
];

const FAQ: IEntry[] = [
  { title: 'Woher kommt der „Verlauf der Kennzahlen“ und warum ist er anfangs leer?', text: 'Beim ersten Öffnen der Übersicht an einem Tag speichert das Cockpit die wichtigsten Zahlen in der SharePoint-Liste „CoE Cockpit Kennzahlen“ auf dieser Website. Der Verlauf beginnt also mit dem ersten Tag nach der Installation von 1.27.0 – ab dem zweiten Tag entsteht eine Linie. Unvollständige Zahlen werden nicht gespeichert (lieber eine Lücke als eine falsche 0). Fehlerhafte Verbindungen kommen dazu, sobald jemand in „Verbindungen“ alle Environments geprüft hat.' },
  { title: 'Ist ein „leeres Environment“ wirklich leer?', text: 'Gezählt werden Apps (auch Microsoft-Standard-Apps), Flows, Agents, Desktop Flows und Power Pages laut CoE. Kennt das CoE keine letzte Aktivität, steht das Environment unter „Aktivität unbekannt“ statt „inaktiv“. Eigene Dataverse-Tabellen und Daten erkennt das CoE nicht – deshalb steht der Dataverse-Speicher daneben. Vor dem Löschen das Environment öffnen und mit dem Ersteller sprechen; Default- und Teams-Environments sind ausgenommen.' },
  { title: 'Warum steht ein Agent auf „Ohne Nutzung“, obwohl er gebraucht wird?', text: 'Gezählt werden Unterhaltungen laut CoE-Tabelle „PVA Bot Usage“ im gewählten Zeitraum und Copilot-Credits im laufenden Monat. Agents, die nur selten (z. B. einmal im Quartal) verwendet werden, längeren Zeitraum wählen; vor dem Löschen beim Besitzer nachfragen.' },
  { title: 'Ich sehe keine Aktions-Schaltflächen.', text: 'Aktionen gibt es nur, wenn alle Voraussetzungen erfüllt sind – siehe oben „Dein Zugang“. Meist fehlt die aktive Rolle „Power Platform Administrator“: rechts oben auf das Rollen-Abzeichen klicken, unter „Meine Rollen“ aktivieren und 1–2 Minuten warten. Ausgegraute Schaltflächen nennen beim Darüberfahren den Grund.' },
  { title: 'Ich habe etwas geändert, sehe es aber nicht sofort.', text: 'Das CoE-Inventar wird von den CoE-Flows meist einmal täglich aktualisiert. Das Cockpit trägt Änderungen aus eigenen Aktionen sofort im CoE-Inventar nach, wenn du dort Schreibrechte hast (Rolle „Power Platform Admin SR“). Sonst ist die Änderung trotzdem im Tenant passiert und erscheint nach dem nächsten Lauf der CoE-Flows – im Aktionsprotokoll steht sie sofort.' },
  { title: 'Kann ich eine Aktion rückgängig machen?', text: 'Quarantäne, Flow aus/ein, Environment deaktivieren/aktivieren, Administrationsmodus und Managed/Unmanaged lassen sich jederzeit umkehren. Gelöschte Flows sind 21 Tage wiederherstellbar (Bereich „Gelöschte Flows“), Canvas-Apps 28 Tage per PowerShell, gelöschte Environments laut Microsoft bis 7 Tage im Power Platform Admin Center. Gelöschte Solutions, Verbindungen und DLP-Richtlinien sind endgültig weg; Tabellendaten aus „Solution gesamt löschen“ nur über eine Wiederherstellung des Environments.' },
  { title: 'Warum steht bei vielen Verbindungen „Nicht prüfbar“?', text: 'Das Cockpit löscht nur, was nachweislich nirgends verwendet wird. Häufige Gründe: keine organisationsweite Dataverse-Leseberechtigung im Environment (Abhilfe: „Mich als Systemadministrator hinzufügen“, dann „Aktualisieren“), ein Flow ließ sich nicht lesen, die Liste war unvollständig, sehr viele Flows ohne CoE-Angaben, ein seit dem CoE-Lauf geänderter Flow ließ sich nicht lesen, der Dataverse-Status des Environments war nicht abrufbar, die Verknüpfung App → Flow („Power Automate“-Connector), ein Flow oder eine App meldete beim Einzelabruf „nicht gefunden“ (bitte später „Aktualisieren“) oder Copilot-Agenten im Environment, die Verbindungen der jeweiligen Benutzer nutzen können – auch wenn du Copilot-Agenten nicht organisationsweit lesen darfst („Copilot-Agenten nicht vollständig lesbar“; Abhilfe: „Mich als Systemadministrator hinzufügen“, dann „Aktualisieren“).' },
  { title: 'Eine Verbindung wird von keinem Flow verwendet, steht aber auf „In Verwendung“.', text: 'Eine App im Environment verwendet denselben Connector. Canvas-Apps nutzen zur Laufzeit die Verbindung der jeweiligen Benutzer – deshalb gelten dann alle Verbindungen dieses Connectors als verwendet. Dasselbe gilt für Flows, die die Verbindungen der Ausführenden nutzen.' },
  { title: 'Was passiert, wenn eine Verbindung zwischen Prüfung und Löschen verwendet wird?', text: 'Unmittelbar vor dem Löschen prüft das Cockpit jedes betroffene Environment frisch. Eine inzwischen verwendete Verbindung wird übersprungen („Inzwischen verwendet: …“) und die Zeile aktualisiert.' },
  { title: 'Warum ist eine Solution beim Gesamt-Löschen „gesperrt“?', text: 'Etwas spricht gegen das Löschen oder ließ sich nicht prüfen – z. B. der Ersteller ist im Environment noch aktiv oder ein Anwendungsbenutzer, ein eingeschalteter Flow lief im Zeitraum oder seine Läufe sind nicht prüfbar, Daten wurden kürzlich geändert, eine Komponente wird von außen verwendet, eine Sicherheitsrolle ist Benutzern oder Teams zugewiesen, eine Model-driven App arbeitet auf einer Tabelle, die bleibt, Patch/Upgrade, über 300 Komponenten, Komponenten, deren Nutzung sich nicht prüfen lässt (Plug-ins, Copilot, Power Pages … – auch bei verwalteten Solutions), Webressourcen mit Skript oder HTML (Nutzung über Menüband, Skripte oder Links nicht prüfbar) oder eine Anzahl von Datensätzen, die sich nicht ermitteln lässt. Bei verwalteten Solutions zusätzlich: Beziehungen bzw. Alternativschlüssel an Tabellen, die bleiben (die Deinstallation würde Zuordnungen bzw. Schlüssel entfernen). Im Zweifel löscht das Cockpit nicht.' },
  { title: 'Warum „bleibt“ eine Komponente beim Gesamt-Löschen?', text: 'Sie gehört auch zu einer anderen Solution (auch der „Common Data Services Default Solution“), ist nur angepasst (verwaltet), ein reiner Verweis (z. B. die Tabelle Konto) oder gehört zu einer Tabelle, die bleibt (Spalten, Formulare, Ansichten). Solche Komponenten löscht das Cockpit nicht.' },
  { title: 'Was bedeutet das Häkchen „Ich bestätige: Daten von … werden endgültig gelöscht“?', text: 'Gehen beim Gesamt-Löschen Daten verloren (Tabellen oder Spalten mit Datensätzen), musst du das für jede Solution einzeln bestätigen. Das Cockpit sieht nur, wann Daten zuletzt geändert wurden – ob jemand sie noch liest (Power BI, Integrationen, Apps außerhalb von Solutions), kann es nicht prüfen. Ohne Häkchen wird die Solution übersprungen.' },
  { title: 'Warum ist eine Solution gesperrt, obwohl ihr Besitzer ungültig ist?', text: 'Ist laut CoE nur der eingetragene Besitzer ungültig, der Ersteller im Environment aber noch aktiv, gibt es eine erreichbare verantwortliche Person – das Cockpit löscht dann nicht („Ersteller ist im Environment noch aktiv“). Trage den Ersteller im CoE als Besitzer ein; danach ist die Solution kein Kandidat mehr.' },
  { title: 'Die Kennzahlen sind weg – wie bekomme ich sie zurück?', text: '„Einklappen“ in der Kennzahlenleiste blendet sie nur für dich aus (der Browser merkt es sich). An derselben Stelle bleibt eine schmale Leiste „Kennzahlen eingeklappt“ – „Kennzahlen ausklappen“ holt sie zurück.' },
  { title: 'Fragt „Verbindungen“ bei jedem Öffnen alles neu ab?', text: 'Nein. Fertig geprüfte Environments kommen aus dem Zwischenspeicher (15 Minuten, im Browser bis 6 Stunden) und werden nicht erneut abgefragt. Verlässt du die Ansicht während einer Prüfung, läuft sie im Hintergrund weiter; beim Zurückkommen siehst du den Fortschritt. „Abbrechen“ hält sie an – dann prüft das Cockpit beim nächsten Öffnen nicht von selbst weiter, sondern erst über „Offene prüfen“ (nur noch nicht geprüfte Environments). Environments mit Fehler (z. B. keine Leserechte) wiederholt es erst nach 15 Minuten oder über „Offene prüfen“. „Aktualisieren“ prüft alle Environments neu. Die Abfragen gehen an die Admin-Schnittstellen von Power Apps und Power Automate sowie an das Dataverse der Environments, nicht an Microsoft Graph. Ein Neuladen der Seite beendet eine laufende Prüfung; fertige Environments bleiben im Browser gespeichert.' },
  { title: 'Warum steht in „Verbindungen“ überall „–“?', text: 'Es wurde noch nichts geprüft. Die Verbindungen werden live bei Microsoft geprüft – oben ein Environment wählen oder „Alle Environments prüfen“. „Zurück zu Connectors“ führt zur Tabelle „Connectors“.' },
  { title: 'Warum sind so viele Solutions „Nutzung unklar“?', text: 'Unter den Kacheln steht die Aufschlüsselung nach Grund. Häufig: ein Flow der Solution ist eingeschaltet und seine Läufe sind nicht prüfbar (Spalte „Flow Last Run On“ fehlt, ist veraltet oder im Environment nicht befüllt) oder App-Starts werden im CoE nicht lückenlos erfasst. „Nutzung unklar“ wird nie gelöscht – im Zweifel bleibt die Solution.' },
  { title: 'Wie zählen Flow-Läufe („Flow Last Run On“)?', text: 'Befüllt euer Team in der CoE-Tabelle „Flow“ die Spalte „Flow Last Run On“, gilt ein Lauf innerhalb der Frist als Nutzung. Ein eingeschalteter Flow, dessen letzter erfasster Lauf vor der Frist liegt, macht die Solution nicht mehr automatisch „Nutzung unklar“ – vorausgesetzt, die Spalte ist im Tenant und im Environment des Flows aktuell (jüngster Wert höchstens 14 Tage alt), lückenlos befüllt und für den Flow selbst nicht leer (leer gilt nie als „nicht gelaufen“). Die Live-Vorschau liest vor dem Löschen den Wert erneut und prüft zusätzlich den Ausführungsverlauf in Power Automate (auch gerade laufende Läufe, z. B. wartende Genehmigungen) und den Laufverlauf im Environment (Tabelle „Flow Run“, meist 28 Tage – er muss bis vor den jüngsten „Flow Last Run On“ des Environments zurückreichen, die Einstellungen des Environments dürfen seither nicht geändert worden sein, und „Flow Event“ darf keine ausgelassenen Läufe melden); lief oder läuft der Flow oder ist das nicht prüfbar, wird die Solution gesperrt. Sonst wird der Flow bei nicht verwalteten Solutions vor dem Löschen ausgeschaltet; bei verwalteten entfernt ihn die Deinstallation (ohne vorheriges Ausschalten).' },
  { title: 'Mein Auftrag „Solution löschen“ bleibt auf „Angefordert“.', text: 'Dann hat der Flow „CoE Cockpit | Aktion ausführen“ ihn nicht übernommen (ab Flow-Version 1.3.0.0 heißt das: nichts gelöscht). Nach drei Minuten zeigt das Panel der Solution die Prüfschritte für den Flow und „Auftrag zurückziehen“ – das klappt nur, solange der Flow den Auftrag nicht übernommen hat; der Flow 1.3.0.0 führt einen zurückgezogenen oder über 30 Minuten alten Auftrag nicht mehr aus. Gelöscht würde ohnehin nur diese eine Solution (der Container) – Flows, Apps und Verbindungen bleiben.' },
  { title: 'Wann bekomme ich eine E-Mail vom CoE Cockpit?', text: 'Ab Flow-Version 1.4.0.0: Konnte „Solution gesamt löschen (inkl. Inhalt)“ eine Solution nicht löschen (gesperrt, abgelehnt, Fehler, übersprungen, nicht gestartet) oder blieben beim Löschen Komponenten erhalten (z. B. weil sie auch zu anderen Solutions gehören, System- bzw. verwaltete Komponenten sind oder zu einer Tabelle gehören, die bleibt – verwendete Komponenten sperren dagegen die ganze Solution), bekommst du nach dem Lauf eine Zusammenfassung per E-Mail; im Aktionsprotokoll steht dafür ein Eintrag „E-Mail-Benachrichtigung“ mit dem Ergebnis, ob die E-Mail gesendet wurde. Außerdem bekommst du eine E-Mail, wenn ein Auftrag „Solution löschen“ nicht erledigt wurde (abgelehnt oder Fehler – auch wenn der Flow ihn zu spät oder gar nicht übernehmen konnte); dafür gibt es keinen eigenen Eintrag – nur wenn diese E-Mail nicht gesendet werden konnte, steht das im Ergebnis des Auftrags. Die E-Mail geht immer an die Person, die den Auftrag angelegt hat, und kommt aus dem Postfach der Outlook-Verbindung des Flows.' },
  { title: 'Was bedeutet „Audit-Log-Lücke“?', text: 'Das CoE hat eine Zeit lang keine App-Starts erfasst (z. B. war der Audit-Log-Flow ausgefallen). Apps, die in dieser Zeit genutzt wurden, sähen sonst ungenutzt aus – deshalb gelten Solutions mit Apps, deren Frist in diese Zeit reicht, als „Nutzung unklar“ und werden nicht gelöscht. Geprüft wird bis vorgestern, für die letzten 24 Monate wochenweise (davor monatsweise); Ausfälle unter etwa zwei Wochen erkennt die Prüfung nicht sicher. In sehr kleinen Tenants kann auch eine ruhige Woche als Lücke erscheinen; gelöscht wird dadurch nie etwas.' },
  { title: 'Wo finde ich die Werte gelöschter Umgebungsvariablen?', text: 'Vollständig (je Wert bis 200 Zeichen) in der Ergebnisliste des Lösch-Dialogs – mit „Ergebnisse als CSV“ vor dem Schließen speichern, denn danach verschwinden gelöschte Solutions aus der Tabelle. Außerdem schreibt das Cockpit Schemaname, Standardwert und aktuellen Wert schon vor dem ersten Löschschritt ins Aktionsprotokoll (Eintrag „solpurge“, noch „In Arbeit“) – sie sind also auch gesichert, wenn der Lauf abbricht. Das Protokoll fasst höchstens 4.000 Zeichen: Bei vielen Variablen werden die Werte dort kürzer, notfalls stehen die übrigen Variablen nur mit Namen unter „weitere ohne Wert (Text zu lang)“. Werte vom Typ „Geheimnis“ werden nie protokolliert.' },
  { title: 'Was passiert mit Verbindungen, wenn das Löschen einer Solution abbricht?', text: 'Verbindungen, deren Verbindungsreferenzen schon gelöscht sind, prüft das Cockpit sofort live und löscht sie nur, wenn sie nirgends mehr verwendet werden – sonst bleiben sie. Ein erneuter Start mit neuer Live-Vorschau setzt den Rest fort. Scheitert die Deinstallation einer verwalteten Solution, fasst das Cockpit keine Verbindungen an.' },
  { title: 'Was heißt „Ersteller im CoE nicht erfasst“?', text: 'Das CoE konnte den Ersteller der Solution nicht zuordnen. Gelöscht wird so eine Solution nur, wenn die Live-Vorschau im Environment einen echten, deaktivierten Benutzer als Ersteller findet – sonst ist sie gesperrt.' },
  { title: 'Was passiert beim Gesamt-Löschen mit den Verbindungen?', text: 'Nach dem Löschen der Solution prüft das Cockpit die Verbindungen ihrer Verbindungsreferenzen frisch und löscht sie nur, wenn sie nirgends sonst verwendet werden. Sonst bleiben sie und stehen mit Grund im Ergebnis.' },
  { title: 'Die gelöschte Solution steht wieder in der Liste.', text: 'Ohne Schreibrechte im CoE-Dataverse kann das Cockpit die Solution dort nicht als gelöscht markieren; der nächste CoE-Lauf holt das nach.' },
  { title: 'Warum kann ich ein Environment nicht löschen?', text: 'Zum Schutz vor Versehen: Ein Environment muss zuerst über das Cockpit deaktiviert werden und mindestens 30 Tage deaktiviert bleiben. Das Default Environment und das Environment des CoE-Inventars können gar nicht gelöscht werden. Ausnahme Developer-Environments: Sie lassen sich nicht deaktivieren (Microsoft lehnt das ab), deshalb werden sie sofort gelöscht – sofern Microsoft sie live als Developer-Environment führt. Zur Bestätigung tippst du den Namen des Environments ein.' },
  { title: 'Wie ändere ich viele Einträge auf einmal?', text: 'In der Tabelle links die Häkchen setzen (oder das Häkchen im Tabellenkopf für alle sichtbaren Zeilen). Darüber erscheint die Leiste mit „Aktion für Auswahl“. Es werden nur die gerade sichtbaren (gefilterten) Zeilen verwendet, höchstens 250 je Durchgang. Einträge, bei denen die Aktion nicht möglich ist, werden mit Grund übersprungen.' },
  { title: 'Wer hat was geändert?', text: 'Im Aktionsprotokoll (Governance) steht jede Aktion mit Person, Zeitpunkt, Begründung und Ergebnis. In der Detailansicht einer Ressource siehst du oben die letzten Aktionen dazu.' },
  { title: 'Wie teile ich eine Ansicht mit Kolleginnen und Kollegen?', text: 'Rechts oben auf das Ketten-Symbol („Link kopieren“) klicken. Der Link öffnet denselben Bereich mit denselben Filtern und derselben Suche.' },
  { title: 'Ein Bereich meldet „kein Zugriff“.', text: 'Manche Bereiche lesen live aus Admin-Schnittstellen von Microsoft (Lizenzen, Credits, DLP, Pipelines, Tenant-Einstellungen). Dafür braucht es die aktive Rolle „Power Platform Administrator“. Nach dem Aktivieren auf „Erneut prüfen“ klicken.' },
  { title: 'Wie ändere ich das Aussehen (Vorlage, Farben, Logo)?', text: 'Seite bearbeiten → „Webpart-Einstellungen“ → „Design“. Eine Vorlage wählen – „ÖBB Leitstand“ (Standard), „ÖBB Leitstand Nacht“, „ÖBB Corporate“, „ÖBB Analytics“ oder „SharePoint-Standard“ – und danach beliebig anpassen: Marken- und Bedienfarbe, Rahmenfarbe, Arbeitsfläche hell oder Nacht, ÖBB-Wortmarke oder eigenes Logo, Motiv im Kopf, Zeilenhöhe, Statusfarben, Ecken und Schrift. Der Kontrast wird automatisch geprüft. Änderungen sind sofort sichtbar; zum Speichern die Seite erneut veröffentlichen.' },
  { title: 'Was bedeuten Rot, Blau und die Formen bei Status?', text: 'Rot ist nur Signal (aktive Stelle, Signallinie), Blau zum Bedienen (Links, Auswahl, Hauptschaltfläche). Status hat eigene Farben und eine Form: ● in Ordnung, ▲ Warnung, ◆ ernst, ⬢ kritisch, ⓘ Hinweis. Mit „Nur Abweichungen farbig“ bleiben normale Werte ruhig – nur was Aufmerksamkeit braucht, wird farbig.' },
  { title: 'Wie stelle ich die Zeilenhöhe nur für mich um?', text: 'In jeder Tabelle oben rechts das Symbol „Zeilenhöhe“: Kompakt (32 px), Standard (40 px) oder Komfortabel (44 px). Die Wahl gilt nur für Sie in diesem Browser; „Standard der Seite verwenden“ setzt sie zurück. Auch die Seitenleiste lässt sich unten einklappen.' },
  { title: 'Meldung „Microsoft Graph bremst gerade“.', text: 'Alle SharePoint-Webparts im Tenant teilen sich bei Microsoft Graph ein gemeinsames Kontingent. Wird es knapp – etwa wenn mehrere Admins gleichzeitig große Auswertungen laufen lassen –, bremst Microsoft kurz. Das Cockpit pausiert dann von selbst und versucht es danach erneut; bleibt es bei der Meldung, einfach in ein paar Minuten „Aktualisieren“.' },
  { title: 'Das Laden dauert lange.', text: 'Bei großen Tenants (hunderte Environments, zehntausende Benutzer) holen einige Auswertungen sehr viele Daten. Das Cockpit lädt deshalb in Paketen und parallel und merkt sich Ergebnisse für einige Minuten. Mit dem Pfeil-Symbol rechts oben („Daten neu laden“) wird alles frisch gelesen.' },
  { title: 'Wie exportiere ich eine Liste nach Excel?', text: 'In jeder Tabelle rechts oben auf das Excel-Symbol klicken. Exportiert wird genau das, was gerade gefiltert sichtbar ist (als CSV-Datei, die Excel öffnet).' }
];

const norm = (s: string): string => s.toLowerCase();

function matches(q: string, ...texts: (string | undefined)[]): boolean {
  if (!q) {
    return true;
  }
  const hay = norm(texts.filter(t => !!t).join(' '));
  return q.split(/\s+/).filter(w => !!w).every(w => hay.indexOf(w) >= 0);
}

const HelpView: React.FC<IHelpViewProps> = props => {
  const { access } = props;
  const [query, setQuery] = React.useState<string>('');
  const q = norm(query.trim());
  const rootRef = React.useRef<HTMLDivElement>(null);

  // Aus einem Bereich geöffnet: dorthin springen
  React.useEffect(() => {
    const root = rootRef.current;
    if (!root || !props.focusKey) {
      return;
    }
    const el = root.querySelector(`[data-help-area="${props.focusKey.replace(/"/g, '')}"]`) as HTMLElement | null;
    if (el && el.scrollIntoView) {
      el.scrollIntoView({ block: 'center' });
    }
  }, [props.focusKey]);

  const jump = (id: string): void => {
    const el = rootRef.current ? rootRef.current.querySelector(`[data-help-section="${id}"]`) as HTMLElement | null : null;
    if (el && el.scrollIntoView) {
      el.scrollIntoView({ block: 'start', behavior: 'smooth' });
    }
  };

  // ---------- Dein Zugang ----------
  const roleActive = access.roleState === 'active';
  const checks: { label: string; ok: boolean | undefined; text: string }[] = [
    { label: 'CoE-Inventar lesen', ok: true, text: `Du darfst das CoE-Dataverse (${access.coeHost}) lesen – Voraussetzung, damit das Cockpit überhaupt angezeigt wird.` },
    {
      label: `Mitglied der Gruppe „${access.groupName}“`, ok: access.isGroupMember,
      text: access.isGroupMember === undefined ? 'Wird noch geprüft …'
        : access.isGroupMember ? 'Du gehörst zum Admin-Team dieser Seite: Aktionen und Aktionsprotokoll sind für dich vorgesehen.'
          : 'Ohne Mitgliedschaft in dieser SharePoint-Gruppe gibt es keine Aktionen – du kannst alles ansehen, aber nichts ändern. Die Besitzer der SharePoint-Seite nehmen dich in die Gruppe auf.'
    },
    {
      label: 'Rolle „Power Platform Administrator“ aktiv', ok: access.roleChecking ? undefined : roleActive,
      text: access.roleChecking ? 'Wird gerade geprüft …'
        : roleActive ? 'Die Admin-Rolle ist aktiv – Aktionen und die Live-Bereiche (Lizenzen, Credits, DLP, Tenant-Einstellungen) funktionieren.'
          : 'Die Admin-Rolle ist gerade nicht aktiv. Aktiviere sie über „Meine Rollen“ (PIM); danach dauert es 1–2 Minuten, bis Microsoft sie überall kennt.'
    },
    {
      label: 'Aktionen eingerichtet', ok: access.actionsEnabled ? access.listExists : false,
      text: !access.actionsEnabled ? 'Aktionen sind in den Webpart-Einstellungen ausgeschaltet.'
        : access.listExists === undefined ? 'Wird noch geprüft …'
          : access.listExists ? 'Die Liste für das Aktionsprotokoll ist vorhanden.'
            : 'Die Liste „CoE Cockpit Aktionen“ fehlt – ein Seitenbesitzer richtet sie in den Webpart-Einstellungen ein.'
    }
  ];

  // ---------- Bereiche (aus der tatsächlichen Navigation) ----------
  const areaGroups: { name: string; items: IHelpNavItem[] }[] = [];
  props.nav.forEach(n => {
    if (!matches(q, n.title, n.group, AREA_TEXT[n.title])) {
      return;
    }
    let g = areaGroups.filter(x => x.name === n.group)[0];
    if (!g) {
      g = { name: n.group, items: [] };
      areaGroups.push(g);
    }
    g.items.push(n);
  });

  // ---------- Aktionen ----------
  const codes = Object.keys(ACTION_LABEL) as ActionCode[];
  const communication: IEntry[] = [
    { title: 'Nachfrage Verwendung', icon: 'Mail', text: 'Fragt die Besitzer per E-Mail, ob eine App, ein Flow oder ein Environment noch gebraucht wird. Die Vorlage ist in den Webpart-Einstellungen anpassbar.', meta: 'Apps, Flows, Environments und weitere Inventar-Bereiche' },
    { title: 'Maker per E-Mail verständigen', icon: 'Mail', text: 'Schreibt den Makern eines Environments (z. B. vor der Sperre der Developer-Environments); im Bereich „Betroffen ab 15.12.“ auch als Serienversand. Wer wann verständigt wurde, steht in der Liste.', meta: 'Environments, Betroffen ab 15.12.' }
  ];
  const actionGroups = ACTION_GROUP_ORDER.map(g => {
    const entries: IEntry[] = (g === GROUP_COMMUNICATION ? communication : []).concat(codes.filter(c => ACTION_GROUP[c] === g).map(c => ({
      title: ACTION_LABEL[c],
      icon: ACTION_ICON[c],
      text: ACTION_HINT[c],
      meta: [ACTION_WHERE[c] || (c.indexOf('env') === 0 ? 'Environments' : ''), isBulk(c) ? 'auch als Sammel-Aktion' : '', ACTION_UNDO[c] || ''].filter(t => !!t).join(' · ')
    })));
    return { name: g, entries: entries.filter(e => matches(q, g, e.title, e.text, e.meta)) };
  }).filter(g => g.entries.length > 0);

  const glossary = GLOSSARY.filter(e => matches(q, e.title, e.text));
  const faq = FAQ.filter(e => matches(q, e.title, e.text));

  const start: IEntry[] = [
    { title: 'Was ist das CoE Cockpit?', icon: 'Org', text: 'Eine Übersicht über alles, was im Unternehmen mit der Power Platform gebaut wurde – Environments, Apps, Flows, Agents, Connectors und Personen. Admins sehen Risiken, Lizenzthemen und Fristen auf einen Blick und können vieles direkt hier erledigen, ohne in mehrere Admin-Portale zu wechseln.' },
    { title: 'Woher kommen die Daten?', icon: 'Database', text: 'Grundlage ist das CoE-Inventar (CoE Starter Kit) in Dataverse. Es wird von den CoE-Flows regelmäßig – meist täglich – aktualisiert. Einige Bereiche lesen zusätzlich live direkt bei Microsoft (z. B. Lizenzen, Copilot-Credits, DLP, Tenant-Einstellungen, Message Center); das steht jeweils im Kopf des Bereichs.' },
    { title: 'Aufbau des Bildschirms', icon: 'ViewDashboard', text: 'Oben: Suche über alle Bereiche, das Rollen-Abzeichen (zeigt, ob deine Admin-Rolle aktiv ist), „Link kopieren“ und „Daten neu laden“. Links: die Navigation, nach Themen gruppiert (Gruppen lassen sich auf- und zuklappen). Darüber Kennzahlen; in der Mitte die Liste des gewählten Bereichs.' },
    { title: 'Detailansicht', icon: 'OpenPane', text: 'Ein Klick auf eine Zeile öffnet rechts die Detailansicht mit allen Angaben und verknüpften Daten (z. B. die Apps eines Environments). Verknüpfte Einträge lassen sich wieder anklicken; mit „Zurück“ geht es eine Ebene zurück. Oben stehen die wichtigsten Kennzahlen – bei Flows z. B. „Zuletzt gelaufen“, bei Environments auch „Systemadmins“ (Systemadministratoren: Anzahl, darunter die ersten Namen, alle im Tooltip; Stand des letzten CoE-Laufs). Unten stehen die Aktionen, nach Themen gruppiert.' }
  ].filter(e => matches(q, e.title, e.text));

  const tables: IEntry[] = [
    { title: 'Suchen', icon: 'Search', text: 'Das Suchfeld über der Tabelle durchsucht alle sichtbaren Spalten des Bereichs. Die Suche ganz oben findet Einträge in allen Bereichen gleichzeitig.' },
    { title: 'Sortieren', icon: 'Sort', text: 'Auf eine Spaltenüberschrift klicken – nochmal klicken dreht die Reihenfolge um.' },
    { title: 'Filtern', icon: 'Filter', text: 'Das Trichter-Symbol in einer Spaltenüberschrift öffnet eine Auswahl der vorhandenen Werte (mit Anzahl). Bei Datumsspalten gibt es Zeiträume wie „Letzte 30 Tage“ oder „Älter als 1 Jahr“. Aktive Filter stehen als Chips über der Tabelle und lassen sich dort einzeln oder alle entfernen.' },
    { title: 'Spalten', icon: 'ColumnOptions', text: 'Das Spalten-Symbol über der Tabelle blendet weitere Spalten ein oder aus.' },
    { title: 'Export', icon: 'ExcelDocument', text: 'Das Excel-Symbol exportiert die aktuell gefilterte Liste als CSV-Datei.' },
    { title: 'Mehrfachauswahl', icon: 'CheckboxComposite', text: 'Mit den Häkchen links wählst du mehrere Zeilen aus und führst eine Aktion für alle gemeinsam aus (nur mit Aktionsrechten sichtbar).' }
  ].filter(e => matches(q, e.title, e.text));

  const actionRules: IEntry[] = [
    { title: 'Voraussetzungen', icon: 'Permissions', text: 'Mitglied der Admin-Gruppe dieser Seite, aktive Rolle „Power Platform Administrator“ und eingeschaltete Aktionen – siehe „Dein Zugang“.' },
    { title: 'Ablauf', icon: 'Flow', text: 'Aktion wählen → kurz begründen → bestätigen. Das Cockpit führt die Aktion mit deinem eigenen Konto direkt bei Microsoft aus, zeigt das Ergebnis und schreibt alles ins Aktionsprotokoll. „Solution löschen“ wird als Auftrag an den CoE-Flow übergeben.' },
    { title: 'Schutzregeln', icon: 'Shield', text: 'Löschen muss bei Sammel-Aktionen mit dem Wort LÖSCHEN bestätigt werden, ein Environment mit seinem Namen. Environments lassen sich erst 30 Tage nach dem Deaktivieren löschen (Developer-Environments sofort, weil sie sich nicht deaktivieren lassen); das Default Environment und das CoE-Environment sind geschützt. Developer-Environments müssen Managed bleiben. Was nicht möglich ist, ist ausgegraut – der Grund steht beim Darüberfahren dabei.' },
    { title: 'Sammel-Aktionen', icon: 'CheckboxComposite', text: 'Für Apps, Flows, Environments und Solutions: Zeilen ankreuzen, dann „Aktion für Auswahl“. Es gelten dieselben Regeln wie bei der einzelnen Aktion; jeder Eintrag wird einzeln protokolliert. Höchstens 250 je Durchgang, 4 gleichzeitig.' },
    { title: 'CoE-Inventar sofort aktuell', icon: 'Sync', text: 'Hast du im CoE-Dataverse Schreibrechte (Rolle „Power Platform Admin SR“), trägt das Cockpit die Änderung sofort im Inventar nach – du musst nicht auf die CoE-Flows warten. Ohne diese Rechte wird nur im Tenant geändert und ein Hinweis angezeigt.' }
  ].filter(e => matches(q, e.title, e.text));

  const roles: IEntry[] = [
    { title: 'Lesezugriff auf das CoE-Dataverse', icon: 'Database', text: `Ohne ihn zeigt das Cockpit nichts an – auch nicht für Personen, die nur Rechte auf diese SharePoint-Seite haben. Vergeben wird er im CoE-Environment (${access.coeHost}) über die Sicherheitsrolle „Power Platform Admin SR“ aus dem CoE Starter Kit.` },
    { title: `SharePoint-Gruppe „${access.groupName}“`, icon: 'Group', text: 'Legt fest, wer im Cockpit Aktionen ausführen und das Aktionsprotokoll sehen darf. Die Gruppe wird von den Besitzern dieser SharePoint-Seite gepflegt.' },
    { title: 'Rolle „Power Platform Administrator“ (oder „Globaler Administrator“)', icon: 'Permissions', text: 'Wird für alle Aktionen und die Live-Bereiche gebraucht. Ist sie per PIM nur „berechtigt“, aktivierst du sie rechts oben über das Rollen-Abzeichen → „Meine Rollen“ mit kurzer Begründung. Läuft sie ab, verschwinden die Aktions-Schaltflächen wieder.' },
    { title: 'Schreibrechte im CoE-Dataverse', icon: 'Edit', text: 'Optional: Damit trägt das Cockpit Änderungen sofort im CoE-Inventar nach (Rolle „Power Platform Admin SR“ mit Schreibrecht auf alle Datensätze).' },
    { title: 'Mit welchem Konto das Cockpit arbeitet', icon: 'Lock', text: 'Alle Aktionen außer „Solution löschen“ laufen mit deinem eigenen, angemeldeten Konto – ohne gespeicherte Passwörter oder geheime Schlüssel; was du in den Admin-Portalen nicht darfst, darfst du auch hier nicht. „Solution löschen“ braucht Rechte im jeweiligen Environment und wird deshalb vom Flow „CoE Cockpit | Aktion ausführen“ mit dessen Dienstkonto ausgeführt. Der Flow prüft die Mitgliedschaft in der Admin-Gruppe – deshalb nur vertrauenswürdige Admins in die Gruppe aufnehmen.' }
  ].filter(e => matches(q, 'rollen berechtigungen', e.title, e.text));

  const sections: { id: string; title: string; icon: string; empty: boolean }[] = [
    { id: 'access', title: 'Dein Zugang', icon: 'Permissions', empty: !matches(q, 'zugang rechte rolle gruppe berechtigung', ...checks.map(c => `${c.label} ${c.text}`)) },
    { id: 'start', title: 'Erste Schritte', icon: 'Rocket', empty: start.length === 0 },
    { id: 'tables', title: 'Listen bedienen', icon: 'Table', empty: tables.length === 0 },
    { id: 'areas', title: 'Bereiche', icon: 'GlobalNavButton', empty: areaGroups.length === 0 },
    { id: 'actions', title: 'Aktionen', icon: 'LightningBolt', empty: actionRules.length === 0 && actionGroups.length === 0 },
    { id: 'roles', title: 'Rollen & Berechtigungen', icon: 'Contact', empty: roles.length === 0 },
    { id: 'glossary', title: 'Begriffe', icon: 'Dictionary', empty: glossary.length === 0 },
    { id: 'faq', title: 'Häufige Fragen', icon: 'Unknown', empty: faq.length === 0 }
  ];
  const visible = sections.filter(s => !s.empty);

  const renderEntries = (entries: IEntry[]): JSX.Element => (
    <div className={styles.helpEntries}>
      {entries.map(e => (
        <div key={e.title} className={styles.helpEntry}>
          {e.icon && <Icon iconName={e.icon} className={styles.helpEntryIcon} />}
          <div>
            <div className={styles.helpEntryTitle}>{e.title}</div>
            <div className={styles.helpEntryText}>{e.text}</div>
            {e.meta && <div className={styles.helpEntryMeta}>{e.meta}</div>}
          </div>
        </div>
      ))}
    </div>
  );

  const section = (id: string, body: JSX.Element): JSX.Element | null => {
    const s = sections.filter(x => x.id === id)[0];
    if (!s || s.empty) {
      return null;
    }
    return (
      <section key={id} className={`${styles.ovCard} ${styles.helpSection}`} data-help-section={id}>
        <h3 className={styles.helpSectionTitle}><Icon iconName={s.icon} /> {s.title}</h3>
        {body}
      </section>
    );
  };

  return (
    <div className={styles.ov} style={props.themeVars} data-help="1" ref={rootRef}>
      <section className={`${styles.ovHero} ${styles.secHero}`}>
        <div className={styles.ovHeroGlow} aria-hidden="true" />
        <div className={styles.ovHeroMain}>
          <div className={styles.ovHeroEyebrow}><Icon iconName="Help" /> Hilfe & Anleitung</div>
          <div className={styles.secHeroTitle}>So findest du dich im CoE Cockpit zurecht</div>
          <div className={styles.ovHeroLabel}>
            Alles Wichtige in einfachen Worten: was die einzelnen Bereiche zeigen, wie du Listen filterst und exportierst, welche Aktionen es gibt,
            was sie bewirken und was du dafür brauchst. Auch ohne viel Erfahrung in der Power-Platform-Administration.
          </div>
        </div>
      </section>

      <div className={styles.helpSearch}>
        <SearchBox placeholder="In der Hilfe suchen (z. B. „Quarantäne“, „PIM“, „löschen“)" value={query} onChange={(_e, v) => setQuery(v || '')} />
      </div>

      <div className={styles.helpLayout}>
        <nav className={styles.helpToc} aria-label="Inhalt der Hilfe">
          {visible.map(s => (
            <button key={s.id} type="button" className={styles.helpTocItem} onClick={() => jump(s.id)} data-help-toc={s.id}>
              <Icon iconName={s.icon} /> <span>{s.title}</span>
            </button>
          ))}
        </nav>

        <div className={styles.helpBody}>
          {visible.length === 0 && <div className={styles.ovCard}><span className={styles.muted}>Nichts gefunden zu „{query}“.</span></div>}

          {section('access', (
            <div>
              <p className={styles.helpEntryText}>
                Was du im Cockpit tun kannst, hängt von drei Dingen ab. Hier siehst du deinen aktuellen Stand:
              </p>
              <div className={styles.helpEntries}>
                {checks.map(c => (
                  <div key={c.label} className={styles.helpEntry} data-help-check={c.ok === undefined ? 'pending' : c.ok ? 'ok' : 'missing'}>
                    <Icon iconName={c.ok === undefined ? 'Clock' : c.ok ? 'CompletedSolid' : 'StatusErrorFull'} className={`${styles.helpEntryIcon} ${c.ok === false ? styles.toneDanger : ''}`} />
                    <div>
                      <div className={styles.helpEntryTitle}>{c.label}</div>
                      <div className={styles.helpEntryText}>{c.text}</div>
                    </div>
                  </div>
                ))}
              </div>
              <div className={styles.helpVerdict}>
                {access.canAct
                  ? <Pill tone="success">Du kannst ansehen und Aktionen ausführen.</Pill>
                  : <Pill tone="warning">Du kannst alles ansehen – Aktionen sind für dich gerade nicht freigeschaltet.</Pill>}
                {!roleActive && props.onOpenRoles && <DefaultButton text="Meine Rollen öffnen" iconProps={{ iconName: 'Permissions' }} onClick={props.onOpenRoles} />}
              </div>
            </div>
          ))}

          {section('start', renderEntries(start))}
          {section('tables', renderEntries(tables))}

          {section('areas', (
            <div>
              <p className={styles.helpEntryText}>Alle Bereiche, die in diesem Cockpit eingerichtet sind – ein Klick auf „Öffnen“ springt direkt hin.</p>
              {areaGroups.map(g => (
                <div key={g.name} className={styles.helpGroup}>
                  <div className={styles.helpGroupTitle}>{g.name}</div>
                  <div className={styles.helpEntries}>
                    {g.items.map(n => (
                      <div key={n.key} className={`${styles.helpEntry} ${props.focusKey === n.key ? styles.helpEntryFocus : ''}`} data-help-area={n.key}>
                        <Icon iconName={n.icon} className={styles.helpEntryIcon} />
                        <div style={{ flex: '1 1 auto', minWidth: 0 }}>
                          <div className={styles.helpEntryTitle}>{n.title}</div>
                          <div className={styles.helpEntryText}>{AREA_TEXT[n.title] || 'Eigene Tabelle aus Dataverse, die in den Webpart-Einstellungen hinzugefügt wurde. Bedienung wie bei allen Listen.'}</div>
                        </div>
                        <button type="button" className={styles.helpOpen} onClick={n.open}>Öffnen <Icon iconName="ChevronRight" /></button>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          ))}

          {section('actions', (
            <div>
              {renderEntries(actionRules)}
              {actionGroups.map(g => (
                <div key={g.name} className={styles.helpGroup} data-help-action-group={g.name}>
                  <div className={styles.helpGroupTitle}><Icon iconName={ACTION_GROUP_ICON[g.name] || 'Settings'} /> {g.name}</div>
                  {renderEntries(g.entries)}
                </div>
              ))}
            </div>
          ))}

          {section('roles', renderEntries(roles))}

          {section('glossary', renderEntries(glossary))}
          {section('faq', renderEntries(faq))}
        </div>
      </div>
    </div>
  );
};

export default HelpView;
