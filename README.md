# CoE Cockpit – SharePoint-Webpart

Zeigt die Dataverse-Tabellen des **Power Platform CoE Starter Kits** direkt in SharePoint an:
Apps, Flows, Environments und Maker sind vorkonfiguriert, weitere Tabellen lassen sich im Webpart über einen Editor hinzufügen.

- SPFx 1.21.1, React 17, Fluent UI 8
- Zugriff über `AadHttpClient` auf die Dataverse Web API (v9.2) mit den Rechten des angemeldeten Benutzers
- Passt sich automatisch an SharePoint-Theme und Abschnittsfarben an (auch dunkle Abschnitte)

## Funktionen

Nachbau der CoE-App **„Power Platform Admin View“** (CoE Starter Kit, Core Components) als SharePoint-Webpart. Die Daten kommen
direkt aus den Dataverse-Tabellen des CoE; nur **Copilot-Credits / Abrechnungspläne** werden live über die Power Platform API gelesen.
Ändernde Aktionen führt das Cockpit direkt mit den Rechten der angemeldeten Person aus (aktive Rolle „Power Platform Administrator“) und
protokolliert jede in einer SharePoint-Liste; nur „Solution löschen“ und die E-Mail-Benachrichtigungen nach „Solution gesamt löschen“ laufen über einen Flow mit Dienstkonto (siehe „Aktionen“).
„Solution gesamt löschen (inkl. Inhalt)“ läuft direkt im Webpart – mit der Rolle **Systemadministrator** der angemeldeten Person im Ziel-Environment.

| Bereich | Beschreibung |
|---|---|
| Übersicht (Startseite) | Dashboard mit Gesamtzahl der Ressourcen, Countdown zur Sperre nicht verwalteter Developer-Environments (15.12.2026), Kennzahl-Kacheln mit 12-Monats-Verlauf, Verlauf „Neu erstellt pro Monat“ (Reihen per Klick umschaltbar: Apps, Flows, Bots, Desktop Flows, Power Pages, Environments, neue Maker – Auswahl bleibt im Browser gespeichert), **Handlungsbedarf** (betroffene Developer-Environments, gesperrte Flows, verwaiste Apps/Flows, seit 90 Tagen ungenutzte Apps, Gast-Maker), Verteilungen (Apps nach Typ, Flows nach Status, Environments nach Typ) und Ranglisten (meistgenutzte Apps, größte Environments, Top-Connectors, aktivste Maker). Jedes Element führt per Klick in die gefilterte Liste oder öffnet den Datensatz. Nur Zählungen/Gruppierungen – auch bei sehr großen Tabellen schnell. |
| Navigation | Seitenleiste wie in der Admin View: **Inventar** (Apps, Flows, Environments, Connectors, Bots, Desktop Flows, Power Pages Sites, Business Process Flows, Solutions, AI-Modelle), **Governance** (DLP-Richtlinien), **Benutzer** (Maker, Power Platform User, Benutzerrollen, Sicherheitsrollen, Verbindungsidentitäten), **Nutzung** (Environment-Kapazität, Audit-Log), **Auswertungen** (Default Environment, Betroffen ab 15.12., Sicherheit & Freigaben), **Lizenzen & Kapazität** (Copilot-Credits, Abrechnungspläne – live), **ALM-Pipelines** (Pipelines-Hosts; Bereitstellungen, Pipelines, Pipeline-Environments des eingestellten Hosts). Auf schmalen Seiten waagrecht. |
| Microsoft-Standard-Apps ausblenden | In „Apps“ sind von Microsoft mitgelieferte Apps standardmäßig ausgeblendet: Besitzer **„SYSTEM“** (von Microsoft installiert, z. B. „Dynamics 365 App for Outlook“) und bekannte Microsoft-Apps auch mit echtem Besitzer (z. B. „Kanalintegrationsframework“/Channel Integration Framework, Solution Health Hub, Customer Service Hub). Sie zählen auch nicht in Kennzahlen und Trefferzahl. Der Knopf **„Microsoft-Apps einblenden“** über der Liste zeigt sie für diese Sitzung; dauerhaft abschalten: Webpart-Einstellungen → Tabellen → „Microsoft-Standard-Apps ausblenden“. Apps ohne Besitzer bleiben immer sichtbar. Der Filter läuft direkt in Dataverse (keine Nachbearbeitung im Browser), eigene App-Tabellen mit anderer Umgebungs-URL sind nicht betroffen. |
| Suche über alle Bereiche | Suchfeld im Kopf: sucht gleichzeitig in Apps, Flows, Environments, Makern, Connectors, Bots, Solutions, DLP-Richtlinien, Pipelines … (direkt in Dataverse, nicht nur in geladenen Daten). Treffer öffnen die Detailansicht, „Alle anzeigen“ springt in die Liste mit dem Suchbegriff. |
| Sicherheit & Freigaben | Risiken auf einen Blick: Apps für die gesamte Organisation, Apps/Flows an Gäste freigegeben, Custom Connectors über unverschlüsseltes HTTP, Environments ohne Sicherheitsgruppe bzw. ohne DLP-Richtlinie, deaktivierte Konten, Gast-Maker, Apps mit DLP-Verstößen, Environments mit den meisten System-Administratoren, DLP-Richtlinien. Jede Kachel führt in die gefilterte Liste. |
| DLP-Richtlinien | Alle Richtlinien aus dem CoE-Inventar mit Geltungsbereich; in der Detailansicht die zugeordneten **Environments**, **blockierten** und **Business-Connectors** |
| Maker 360° | Detailansicht eines Makers mit Apps, Flows, Bots, Desktop Flows, **Zugriff auf** (alle Freigaben/Rollen der Person), **Sicherheitsrollen** in allen Environments und eigenen Environments |
| Pipelines-Hosts (live, nur lesen) | ALM-Pipelines → „Pipelines-Hosts“: **alle Pipelines-Hosts** des Tenants – das Cockpit findet sie selbst (fragt jedes Dataverse-Environment aus dem CoE nach Pipeline-Environments; Ergebnis 24 h im Browser, „Hosts neu suchen“). Je Host die **Pipelines** mit Entwicklungs-Environment(s), Phasen → Ziel (in Reihenfolge), Besitzer und letzter Bereitstellung (Zeile anklicken = Details, Name öffnet die App „Deployment Pipeline Configuration“ im Host) und alle **Environments** mit Rolle (Entwicklung/Ziel), Pipelines, Prüfstatus und **Managed-Status aus dem CoE** – nicht verwaltete Ziele werden markiert (Microsoft blockiert Bereitstellungen dorthin seit Oktober 2026 nach Übergangsfrist). Filter „Nur mit Hinweis“, Suche, CSV. Der von Microsoft verwaltete „Platform host“ (persönliche Pipelines) wird eingebunden, wenn seine Dataverse-Adresse in den Webpart-Einstellungen steht. Details unter [Pipelines-Hosts](#pipelines-hosts). |
| ALM-Pipelines (eingestellter Host) | Bereitstellungen (Solution, Version, Pipeline, Stufe, Status, ausgelöst von), Pipelines mit Stufen und Pipeline-Environments als Tabellen – live aus dem Dataverse des **Pipelines-Host-Environments** (Auswahl in den Eigenschaften) |
| Admin-Rolle (PIM) rechts oben | Beim Laden liest das Cockpit die **aktiven Entra-Rollen** der angemeldeten Person aus dem Anmelde-Token (Claim `wids`, keine zusätzliche Berechtigung): **grün** „Power Platform Admin aktiv“ (bzw. „Globaler Admin aktiv“), **gelb** „PIM-Rolle nicht aktiv“, grau, wenn nicht prüfbar. Ein Klick zeigt Details, den Link „In PIM aktivieren“ und „Erneut prüfen“ (holt ein frisches Token – nach dem Aktivieren dauert es oft 1–2 Minuten). Ohne aktive Rolle sind die **Aktions-Schaltflächen ausgeblendet** (siehe „Aktionen“). |
| Meine Rollen (PIM, live) | Am Rollen-Abzeichen „Rolle aktivieren“ bzw. „Meine Rollen“: nur die Entra-Rollen, für die die angemeldete Person in Privileged Identity Management **berechtigt** ist (also aktivieren kann) – aktiv (bis wann), nicht aktiv, Genehmigung ausstehend; keine anderen Rollen, keine dauerhaften Zuweisungen – mit den Regeln der Rolle (maximale Dauer, Begründung, Ticket, MFA, Genehmigung, Authentifizierungskontext). **Aktivieren** (Dauer bis zum Maximum, Begründung, ggf. Ticket) und **vorzeitig beenden** direkt im Cockpit über Microsoft Graph; danach prüft das Cockpit die Rolle automatisch nach (20 s, 1 Min., 2 Min.). Nur Selbst-Aktionen der angemeldeten Person; Rollen über Gruppen oder mit Authentifizierungskontext → Link ins PIM-Portal. Details unter [Meine Rollen (PIM)](#meine-rollen-pim). |
| Hinweis Adminrolle | Bereiche außerhalb des CoE-Environments (Solutions im Default Environment, ALM-Pipelines) werden beim Start geprüft. Fehlt der Zugriff, erscheint **vorab** ein Hinweis, welche Bereiche nicht sichtbar sind und dass die Rolle „Power Platform-Administrator“ (PIM) aktiviert werden muss; die Einträge sind in der Navigation mit einem Schloss markiert. |
| Tabellenansicht | Volltextsuche, Sortierung, Seitenumbruch, kompakte/normale Zeilenhöhe, Spaltenauswahl, CSV-Export für Excel. **Trefferzahl direkt neben dem Suchfeld**: „571 Einträge“, nach Suche/Filter hervorgehoben „9 von 571 Einträgen“. |
| Betroffen ab Februar 2027 | Ab **Februar 2027** öffnen Apps in **Managed Environments** nur noch für Personen mit Premium-Lizenz (Power Apps Premium, Power Automate Premium oder Dynamics 365 Enterprise mit Power-Apps-Rechten) – auch Standard-Apps ([Microsoft](https://learn.microsoft.com/en-us/power-platform/admin/managed-environment-licensing)). Die Auswertung zeigt **alle Berechtigten** der Apps in Managed Environments – Besitzer, Mitbesitzer, Benutzer und Mitglieder freigegebener Gruppen (auch verschachtelt, über Microsoft Graph `transitiveMembers`) –, ihre **Lizenzen live über Microsoft Graph** und wer die Apps in den letzten 30 Tagen geöffnet hat (CoE-Audit-Log). Reiter Personen / Environments / Apps, Filter „Ohne Premium“, CSV-Export, Countdown. Environments mit Pay-as-you-go für Power Apps werden erkannt, wenn die Power Platform API freigegeben ist. Benötigt die Graph-Berechtigungen `User.Read.All` und `GroupMember.Read.All` (Skript `-Licenses`). **Pipelines:** Kachel „Ziel einer Pipeline“ und Spalte „Pipelines“ bei den Environments – Managed Environments, die **Ziel einer Pipeline** sind, können nicht auf „nicht verwaltet“ zurück (Microsoft verlangt Managed für Pipeline-Ziele); Entwicklungs-Environments und Pipelines-Hosts sind gekennzeichnet (Daten aus „Pipelines-Hosts“). |
| Was ändert Microsoft? (live) | Start → „Was ändert Microsoft?“: Meldungen des **Microsoft 365 Message Centers** zur Power Platform (Power Apps, Power Automate, Copilot Studio, Dataverse, Power Pages, Power BI) live aus Microsoft Graph. Kacheln **Handlung nötig** (mit nächster Frist), **wichtige Änderungen**, **neu** (7 Tage); Filter nach Dienst, Sortierung nach Frist, Suche. Der Meldungstext wird in einem abgeschotteten Rahmen ohne Skripte angezeigt; Links ins Message Center und zur Roadmap. Berechtigung `ServiceMessage.Read.All` (Skript `-MessageCenter`); lesen dürfen u. a. Power Platform Administrator, Globaler Leser und „Leseberechtigter für Nachrichtencenter“. |
| Verwaiste Ressourcen | Auswertungen → „Verwaiste Ressourcen“: Apps und Flows, deren Besitzer laut CoE nicht mehr im Unternehmen ist, und **nicht verwaltete Solutions**, deren Ersteller laut CoE ausgeschieden ist (Maker „Account Enabled“ = Nein) – nach ehemaligem Besitzer gruppiert, **Filter nach Environment**, Kacheln für aktive Flows, Einträge in Solutions und verwaiste Solutions. Spalte „Zuletzt gestartet / gelaufen / geändert“: bei Flows der jüngere Wert aus **„Flow Last Run On“** (falls im CoE befüllt) und dem Änderungsdatum – der Tooltip sagt, welcher. **Sammel-Aktionen** auf die Auswahl: **Neuen Besitzer zuweisen** (Apps: neuer Besitzer; Flows: neuer Mitbesitzer; setzt im CoE „verwaist“ zurück), **Deaktivieren** (Apps in Quarantäne, Flows ausschalten – Solutions lassen sich nicht deaktivieren) und **Löschen** (Apps und Flows direkt, nach denselben Regeln wie die Einzel-Aktion: nie Teil einer Solution, ggf. erst nach Quarantäne/Ausschalten; Solutions nur nicht verwaltete, als Auftrag an den Flow; Bestätigung mit „LÖSCHEN“). Einträge, für die eine Aktion nicht erlaubt ist, werden mit Grund übersprungen. Jede Aktion steht im Aktionsprotokoll. Nur für Mitglieder der Admin-Gruppe mit aktiver Rolle; max. 100 pro Durchlauf, Anhalten möglich; CSV-Export. |
| Verbindungen (live) | Inventar → **„Verbindungen“** (direkt hinter Connectors; in „Connectors“ der Knopf **„Nicht mehr genutzte Verbindungen“**): alle Verbindungen (Connections) eines Environments – oder aller Environments – **live** aus den Admin-Schnittstellen mit **Nutzungsprüfung**: Flows (jeder Flow einzeln), Apps (Connector-Ebene) und die Dataverse-Tabelle „Verbindungsreferenz“ (Solutions: Solution-Flows, Copilot Studio, AI Builder, Desktop-Flows). Kacheln: Nicht mehr genutzt, In Verwendung, Ungenutzt aber jung, Nicht prüfbar, Fehlerhaft. **Löschen** einzeln oder gesammelt (max. 100 je Durchlauf) – nur „nicht mehr genutzt“ (nirgends verwendet **und** älter als „Monate ohne Nutzung“, Standard 8), mit Grund und „LÖSCHEN“; unmittelbar vorher wird jedes Environment **frisch** geprüft. Was sich nicht sicher prüfen lässt, ist nie löschbar. Siehe [Verbindungen](#verbindungen-live--nicht-mehr-genutzte-finden-und-löschen). |
| Solutions ohne gültigen Besitzer | Inventar → Solutions → **„Ohne gültigen Besitzer“**: Solutions ohne Ersteller, mit gelöschtem/deaktiviertem Ersteller oder ungültigem Besitzer, die seit **„Monate ohne Nutzung“** (Standard 8) nicht mehr genutzt wurden (Kacheln: ungenutzt, kürzlich genutzt, Nutzung unklar). **„Gesamt löschen“** (max. 25 je Lauf): Live-Vorschau im Ziel-Environment („wird gelöscht“, „bleibt“, „gesperrt“ mit Gründen; Ersteller live geprüft; Datenverlust je Solution eigens bestätigen), dann Löschen **inklusive Inhalt** – verwaltete per Deinstallation, nicht verwaltete Komponente für Komponente und zuletzt die Solution; danach frei gewordene Verbindungen nur, wenn sie nirgends sonst verwendet werden. Siehe [Solutions ohne gültigen Besitzer](#solutions-ohne-gültigen-besitzer-bereinigen). |
| Lizenz-Optimierung | Lizenzen & Kapazität → „Lizenz-Optimierung“: Wer hat eine Power-Platform-Premium-Lizenz (Power Apps Premium, Power Automate Premium, Plan 2 …; live aus Microsoft Graph), nutzt sie aber nicht? Power Apps gilt als genutzt bei einem Start einer **Premium-App** im Zeitraum (CoE-Audit-Log, Lizenzklasse laut CoE), Power Automate bei einem **eingeschalteten eigenen Flow** (CoE). Zeitraum 30/60/90/180 Tage, Status ungenutzt/teilweise/genutzt, **mögliche Einsparung** pro Monat und Jahr mit anpassbaren Listenpreisen (im Browser gespeichert), CSV-Export. Näherung – vor dem Entziehen nachfragen. |
| Dataverse-Speicher | Lizenzen & Kapazität → „Dataverse-Speicher“: **Kontingent des Tenants** für Datenbank, Datei und Log live aus der Power Platform API (`licensing/tenantCapacity`) mit Ampel (ab 80 % gelb, ab 100 % rot) und Statusmeldung von Microsoft; **Verbrauch je Environment** aus dem CoE (Environment-Kapazität) mit Anteil am Kontingent, Filter nach Typ, Suche, CSV, Klick öffnet das Environment. Ohne Power Platform API bleibt der Verbrauch laut CoE sichtbar. **„Analysieren“** (ab 1.26.0) zeigt live im Environment, was den Platz belegt: Tabellen nach Datensätzen, Dateianhänge, Überwachung – siehe „Speicheranalyse je Environment“. |
| DLP-Auswirkungsanalyse | Governance → „DLP-Auswirkungsanalyse“ – wie die CoE-App **„Data Policy Impact Analysis“**: **angewendete Richtlinien live** (Name, Gilt für, Standardgruppe, Business/Non-Business/Blockiert, erstellt/geändert von) mit Filter „Richtlinien für Environment“, **Entwürfe** und **Aufgabenliste** aus dem CoE. Befehle **Bearbeiten/Analysieren, Kopieren, Im Admin Center öffnen, Löschen, Neue Richtlinie**. Assistent: Name → Connectors (Gruppen wechseln, Standardgruppe, nicht blockierbare gesperrt) → Geltungsbereich → Environments → **Auswirkung** (betroffene Apps und Flows laut CoE, „neu betroffen“ vs. „bereits betroffen“, CSV, „Zur Aufgabenliste“) → Überprüfen (alle Änderungen) → **Als Entwurf speichern** (CoE) oder **Änderungen übernehmen / Als neue Richtlinie anlegen** (direkt im Tenant, mit Protokoll). Bearbeiten, Kopieren, Neue Richtlinie und Löschen nur für Gruppenmitglieder mit **aktiver** Admin-Rolle – ohne aktive Rolle nur die Liste (Stand aus dem CoE). Details unter [DLP-Auswirkungsanalyse](#dlp-auswirkungsanalyse). |
| Lizenzen je Benutzer (live) | Navigation → Lizenzen & Kapazität: alle Benutzer mit ihren zugewiesenen Lizenzen **live aus Microsoft Graph**. Filter nach einer oder mehreren Lizenzen („mind. eine“ / „alle“, auch „ohne Lizenz“), Suche nach Name, Benutzername, Abteilung; Kacheln als Schnellfilter (mit/ohne Lizenz, **deaktiviert mit Lizenz**, **Gäste mit Lizenz**); Lizenzübersicht mit zugewiesen, gekauft und frei (Klick = Filter); CSV-Export. Berechtigung `User.Read.All`, für gekauft/frei zusätzlich `Organization.Read.All` (Skript `-Licenses`) – ohne sie bleiben Namen und Zuweisungen sichtbar. |
| Copilot-Credits (live) | Copilot-Studio-Kapazität je Environment wie im Admin Center (Lizenzierung → Copilot Studio): gekauft, zugewiesen, noch zuweisbar, Prepaid- und Pay-as-you-go-Verbrauch, Status (im Rahmen / überschritten / überschritten – gedeckt), „Aus der Tenant-Kapazität ziehen“, verknüpfter Abrechnungsplan, Typ, Managed. Filter (Mit Zuweisung, Über Kapazität, Pay-as-you-go, Ohne Zuweisung), Suche, Sortierung; „Alle Environments prüfen“ fragt jedes Environment einzeln ab. **Ohne CoE/Dataverse** – direkt aus der Power Platform API. |
| Abrechnungspläne (live) | Alle Pay-as-you-go-Abrechnungspläne mit Status, Produkten, Azure-Abonnement, Ressourcengruppe (Link ins Azure-Portal), Region, Erstelldatum; aufklappbar mit den verknüpften Environments und deren Copilot-Verbrauch. |
| Inhalt der Solution | In der Detailansicht einer Solution: Reiter **Apps, Flows, Bots, Desktop Flows, Power Pages** mit Anzahl. Apps und Flows aus dem CoE-Inventar (Beziehungen „admin_PPSolution_Apps“ / „admin_PPSolution_Flow“, anklickbar), Bots, Desktop Flows und Power Pages live aus dem Environment der Solution (Tabelle `solutioncomponents`), außerdem Link „Solution in Power Apps öffnen“. |
| Spaltenfilter | Filter-Symbol in **jedem** Spaltenkopf: Werteliste mit Suche und Anzahl (wie in Excel), bei Datumsspalten Zeiträume. Aktive Filter als Chips, einzeln entfernbar. |
| Schnellfilter Environments, Apps (ab 1.26.2) und Flows (ab 1.26.3) | In **„Flows“** Reiter **Status** („Alle · Aktiv · Angehalten · Gesperrt“) und **Verwaist** („Alle · Ja · Nein“). In **„Apps“** Reiter **Typ** („Alle · Canvas · Modellgesteuert · SharePoint-Formular · Benutzerdefinierte Seite …“) – ein Klick auf „SharePoint-Formular“ zeigt nur die SharePoint-Formular-Apps. In „Environments“ neben der Trefferzahl Reiter **Typ** („Alle (579) · Produktion (…) · Sandbox (…) · Developer …“) und **Managed** („Alle · Managed · Nicht verwaltet · Ohne Angabe“) – ein Klick filtert die Liste sofort, erneuter Klick hebt den Filter auf; beide lassen sich kombinieren. Die Zahlen berücksichtigen Suche und alle anderen Filter. Technisch sind es die normalen Spaltenfilter „Typ“ und „Managed“ („Alle zurücksetzen“, Excel-Export und Auswahl wirken wie gewohnt); fehlt eine der Spalten in der Tabellenkonfiguration, entfällt ihr Reiter. Wie alle Filter wirken sie auf die geladenen Einträge (Hinweis bei Begrenzung). |
| Weitere Schnellfilter (ab 1.27.0) | **Apps** zusätzlich **Verwaist** (Ja/Nein), **Maker** **Gast** und **Aktiviert** (z. B. deaktivierte Konten), **Connectors** **Stufe** (Standard, Premium, Benutzerdefiniert), **Solutions** **Managed**, **Bots** **Status** (Veröffentlicht, Bereitgestellt) – gleiche Bedienung wie oben. |
| Sammel-Mails an Besitzer (ab 1.27.0) | **Verbindungen** → Filter „Fehlerhaft“ → **„Besitzer benachrichtigen (n)“**: je Person **eine** Mail mit allen ihren fehlerhaften Verbindungen (Environment, Connector, Link zum Neu-Anmelden). **Flows** → **„Gesperrte: Besitzer benachrichtigen“**: alle gesperrten Flows des Tenants (nicht nur die geladene Seite) nach Besitzer gruppiert, je Person eine Mail mit Flow, Environment, **Sperrgrund** und Link. Versand über Microsoft Graph oder Outlook wie bei „Betroffen ab 15.12.“; wer schon verständigt wurde, steht im Versandprotokoll und ist nicht vorausgewählt. Vorlagen „Fehlerhafte Verbindungen“ und „Gesperrte Flows“ in Webpart-Einstellungen → E-Mail & Vorlagen. Nur für Mitglieder der Admin-Gruppe. |
| Sperrgrund gesperrter Flows (ab 1.27.0) | Neue Spalte **„Sperrgrund“** in „Flows“ (CoE-Spalte `admin_flowsuspensionreason`, deutsch: DLP-Verstoß, dauerhaft fehlerhaft, alle Aktionen fehlerhaft, nie ausgelöst, API-Limit überschritten, Abrechnung …); in der Detailansicht mit Erklärung, was zu tun ist. Gespeicherte Tabellen bekommen die Spalte einmalig nachgerüstet (`tablesSchema` 4). Ältere CoE-Versionen ohne die Spalte: Spalte bleibt leer, kein Hinweis. |
| Leere Environments (ab 1.27.0) | **Environments** → **„Leere Environments“**: Environments ohne Apps, Flows, Agents, Desktop Flows und Power Pages laut CoE (auch Microsoft-Standard-Apps zählen – ein Environment mit Dynamics-Apps ist nicht leer) – eingestuft in **„Leer und inaktiv“** (älter als „Monate ohne Nutzung“ und seither keine Aktivität = Kandidat), **„Leer, Aktivität unbekannt“** (CoE kennt keine letzte Aktivität – selbst prüfen), **„Leer, aber aktiv“** und **„Leer, aber jung“**. Default- und Teams-Environments sind ausgenommen. Spalte **Dataverse-Speicher** warnt, wenn trotzdem Daten liegen („unbekannt“, wenn das CoE keinen Kapazitäts-Eintrag hat). Klick öffnet das Environment (dort ggf. löschen – nichts wird automatisch gelöscht), CSV-Export. Geprüft wird stufenweise und gebündelt (25 Environments je Abfrage) – auch bei 600 Environments schnell. |
| Agents ohne Nutzung (ab 1.27.0) | **Bots** → **„Ohne Nutzung“**: Agents ohne Unterhaltung im gewählten Zeitraum (30/60/90/180 Tage) laut CoE-Tabelle **„PVA Bot Usage“** (`admin_pvabotusage`) und ohne Copilot-Credits-Verbrauch im laufenden Monat; neue Agents (im Zeitraum erstellt) als „Neu“. Spalten letzte Unterhaltung, Unterhaltungen im Zeitraum, **Credits (Monat)**. Fehlt die Tabelle (ältere CoE-Version), steht ein Hinweis da. Credits nur, wenn „Copilot-Credits“ eingeschaltet ist. |
| Copilot-Credits je Agent (ab 1.27.0) | **Copilot-Credits** → Karte **„Verbrauch je Agent (laufender Monat)“**: Credits je Agent und Environment (Power Platform API `licensing/entitlements/MCSMessages/resources`, über Kanäle summiert). |
| Verlauf der Kennzahlen (ab 1.27.0) | **Übersicht** → Karte **„Verlauf der Kennzahlen“**: Kurven über 30/90/365 Tage für **Bestand** (Apps, Flows, Environments, Maker, Bots, Desktop Flows), **Handlungsbedarf** (verwaiste Apps/Flows, gesperrte Flows, Apps ohne Nutzung, Gast-Maker, fehlerhafte Verbindungen) und **Speicher** (Datenbank/Datei/Log in GB) – mit Veränderung seit Beginn des Zeitraums (grün = in die richtige Richtung). Siehe [Verlauf der Kennzahlen](#verlauf-der-kennzahlen-sharepoint-liste). |
| Navigation als Akkordeon (ab 1.27.0) | Links ist nur die Gruppe des geöffneten Bereichs aufgeklappt; ein Klick auf eine andere Gruppe öffnet sie zusätzlich (bis zum nächsten Bereichswechsel). Abschaltbar: Webpart-Einstellungen → Design → „Nur aktive Gruppe offen (Akkordeon)“. |
| Detailansicht | Seitenpanel mit Eigenschaften, Direktlinks (Power Apps, Power Automate, Admin Center, Dataverse), „Alle Felder“ und Reitern wie in den Admin-View-Formularen: **Freigegeben für**, **Verbindungen**, **Nutzung**, **Aktionen**, Ressourcen eines Environments (Apps, Flows, Bots, Desktop Flows, Power Pages, Solutions, Kapazität, Sicherheitsrollen), **Verwendet in Apps/Flows** … Zeilen sind anklickbar (Durchklicken), „Zurück“ führt zum vorherigen Datensatz. **Kennzahlen oben:** bei Flows u. a. **Zuletzt gelaufen** (CoE-Spalte „Flow Last Run On“, auch als Spalte in der Flows-Tabelle; fehlt die Spalte im CoE, bleibt sie einfach leer), bei Environments zusätzlich **Systemadmins** (Systemadministratoren) – Anzahl und darunter die ersten Namen, alle Namen im Tooltip (aus der CoE-Tabelle „Security Role Permission“, Stand des letzten CoE-Laufs; ohne SYSTEM, „# …“-Konten und Anwendungsbenutzer; über eine Gruppe/ein Team Zugewiesene sind im Tooltip markiert, Gruppen selbst werden nicht aufgelöst). Zeilen aus Verknüpfungstabellen öffnen das eigentliche Ziel: „Verwendet in Apps/Flows“ die App bzw. den Flow, „Verbindungen“ den Connector, „Freigegeben für“ den Benutzer, „Zugriff auf“/„Rollen“ die App bzw. den Flow. |
| Betroffen ab 15.12. | Alle **nicht verwalteten Developer-Environments** (Sperre 15.12.2026, Löschung ab 15.01.2027) mit Ersteller, Zustand, Anzahl Apps/Flows. **Maker** = wer das Environment erstellt hat und alle Besitzer von Apps, Flows, Bots und Desktop Flows darin; „Letzte Aktivität“ = jüngster App-/Bot-Start bzw. jüngste Änderung an Apps, Flows, Bots oder Desktop Flows (Flow-Läufe erfasst das CoE nicht); „Leer“ = keine Apps, Flows, Bots oder Desktop Flows. Managed-Status aus „Governance Protection Level“ („Basic“ = nicht managed), per Auswahl in den Eigenschaften änderbar. |
| E-Mail an Maker | Im Reiter „Betroffen ab 15.12.“ öffnet das **Brief-Symbol** am Zeilenanfang (oder die Schaltfläche in der Detailansicht) eine **Vorschau der formatierten E-Mail** an alle Maker des Environments: Kopfbalken in der Theme-Farbe, Fristen-Kacheln (Rückmeldung, Sperre 15.12.2026, Löschung 15.01.2027), Steckbrief mit **Link zum Environment in make.powerapps.com**, Schaltfläche „Environment in Power Apps öffnen“, nummerierte **Rückmelde-Optionen** (1 = weiter benötigt → Managed + Premium-Lizenz, 2 = löschen, 3 = umziehen; optional Formular), Tipp zum Sichern (Solutions exportieren) und die **offizielle Microsoft-Ankündigung** (Abschnitt „Deprecation of unmanaged developer environments …“ auf Microsoft Learn). „In Outlook öffnen“ lädt die fertige Mail als Outlook-Entwurf (.eml) herunter – Datei öffnen, Outlook zeigt sie mit Empfängern, Betreff und formatiertem Text. Alternativ „Über Zwischenablage“ (Empfänger/Betreff per Link, Text mit Strg+V). Die Mail ist „Outlook-fest“ aufgebaut (Tabellen, Farben direkt am Text, keine runden Elemente), damit sie auch im klassischen Outlook sauber aussieht. Mit **„Direkt senden“** geht die Mail ohne Outlook über Microsoft Graph aus dem eigenen Postfach. **„Alle gefilterten verständigen“** schickt jedem gefilterten Environment eine **eigene E-Mail** – automatisch (mit Sicherheitsabfrage, Fortschritt, Anhalten, Fehlerliste, ca. 24 Mails pro Minute wegen des Exchange-Limits) oder **nacheinander in Outlook** (Schritt für Schritt). **Gemeinsames Versandprotokoll:** Jede Benachrichtigung (automatisch gesendet oder in Outlook gesendet und „Als versendet markiert“) wird in der SharePoint-Liste **„CoE Cockpit Benachrichtigungen“** auf der Website des Cockpits vermerkt – mit Environment, Zeitpunkt, Person, Art, Empfängern und Betreff. Alle Admins sehen in der Tabelle die Spalten „Maker verständigt / Verständigt am / Verständigt von“ und die Kachel „Noch nicht verständigt“; wer ein bereits verständigtes Environment erneut anschreiben will, bekommt eine deutliche Warnung. Beim Serienversand wird das Protokoll unmittelbar vor dem Senden neu gelesen – was ein anderer Admin inzwischen verständigt hat, wird übersprungen. „E-Mail-Adressen kopieren“ liefert die Adressen aller gefilterten Environments. Anwendungsbenutzer („# …“) und SYSTEM werden nicht angeschrieben. |
| Default Environment | Apps und Flows aus dem CoE-Inventar, Solutions live aus dem Dataverse des Default Environments |
| Nachfrage Verwendung | In der Detailansicht von **Apps, Flows, Environments, Connectors, Bots, Desktop Flows, Power Pages, Business Process Flows, Solutions und AI-Modellen**: E-Mail an den Besitzer laut CoE (Maker-Tabelle), ob die Komponente noch benötigt wird – mit Steckbrief (Typ, Name, Environment, Besitzer, letzte Verwendung), nummerierten Antwortmöglichkeiten, Frist und Link zum Öffnen. Versand wie bei „Betroffen ab 15.12.“: als Outlook-Entwurf, über die Zwischenablage oder direkt (Microsoft Graph). Jede Nachfrage wird im gemeinsamen Versandprotokoll vermerkt; wer erneut nachfragen will, sieht „Bereits nachgefragt – am … von …“. |
| E-Mail-Vorlagen | Webpart-Einstellungen → **„E-Mail & Vorlagen“**: Texte der Vorlagen „Nachfrage Verwendung“ und „Betroffen ab 15.12.“ (Betreff, Überschrift, Anrede, Einleitung, Bitte um Rückmeldung, Antwortmöglichkeiten, Hinweis, Grußformel) mit Platzhaltern wie `{Name}`, `{Typ}`, `{Environment}`, `{Besitzer}`, `{Frist}` und Live-Vorschau. Für „Nachfrage Verwendung“ optional eigene Fassungen je Komponententyp (z. B. nur für Flows) – nicht geänderte Felder kommen aus der gemeinsamen Vorlage. Gespeichert werden nur Abweichungen vom Standard; „Auf Standard zurücksetzen“ stellt den Originaltext wieder her. |
| Webpart-Einstellungen | Schaltfläche **„Webpart-Einstellungen“** oben neben „Tabellen verwalten“ (Bearbeitungsmodus): alle Einstellungen nach Bereichen (Verbindung, **Design** – Logo, Farben, Hintergrundbilder, Vorlagen –, Ansichten, Default Environment, Betroffen ab 15.12., E-Mail an Maker, Aktionen, ALM-Pipelines, Darstellung, Tabellen) mit Status-Punkten, Einrichtung der Aktionen mit Checkliste. Der klassische Eigenschaftenbereich bleibt erreichbar (Abschnitte zugeklappt). |
| Tabellen-Editor | Tabellen **aus einer Liste wählen** (alle Admin-View-Tabellen als Vorlagen oder jede andere Tabelle der Umgebung), Spalten aus Dataverse auswählen, JSON-Import/-Export |
| SharePoint-App-Leiste | Die Leiste am linken Rand (z. B. „Discover, Publish, Build, OneDrive“) wird auf der Seite mit dem Cockpit ausgeblendet (Webpart-Einstellungen → Darstellung, Standard: an). Microsoft bietet dafür keinen offiziellen Schalter mehr; das Cockpit setzt einen Stil auf `#sp-appBar` – ändert Microsoft die Seite, bleibt die Leiste einfach sichtbar. |
| Robustheit | Spalten, die es in der eigenen CoE-Version nicht gibt, werden übersprungen und als Hinweis angezeigt |
| Connectors – Maker | Bei Custom Connectors die Spalte **Maker** (wer ihn erstellt hat, CoE-Spalte „Maker“), ausblendbar dazu Environment, „Erstellt von“ (Name laut CoE) und Erstelldatum; beim Maker der Reiter **„Custom Connectors“**. |
| Nachrüstung gespeicherter Tabellen | Ein Webpart speichert seine Tabellen beim Einrichten. Neue Standardspalten und -reiter (z. B. Maker bei Connectors) ergänzt das Cockpit beim Laden **einmalig** in der gespeicherten Konfiguration (Stufe `tablesSchema`) – eigene Tabellen und Anpassungen bleiben, bewusst entfernte Spalten kommen nach dem Speichern der Seite nicht wieder. |
| Hilfe & Anleitung | Eigener Navigationspunkt und „?“ im Kopf: Zugangs-Check, Bedienung, alle Bereiche mit „Öffnen“, alle Aktionen mit Wirkung, Rollen, Begriffe, häufige Fragen – mit Suche. Siehe [Hilfe & Anleitung](#hilfe--anleitung). |
| Zugangssperre | Ohne Lesezugriff auf das CoE-Dataverse zeigt das Cockpit nichts an (auch nicht mit SharePoint-Rechten), sondern erklärt, was fehlt. Siehe [Berechtigungen](#berechtigungen). |

## Fertiges Paket & Vorschau

- **`sppkg/coe-cockpit.sppkg`** – fertig gebautes Paket für den App Catalog (siehe „Bereitstellung“).
- **`preview/coe-cockpit-vorschau.html`** – Vorschau im Browser mit Beispieldaten (über 5.000 Apps/Flows).
  Verwendet den echten Webpart-Code und **das vom SPFx-Build kompilierte CSS** (wie in SharePoint); nur die Dataverse-API ist simuliert.
  Neu bauen: im Projekt `npx gulp bundle`, danach `cd preview && npm install && npm run build`.

## Große Tabellen (mehr als 5.000 Einträge)

- Kennzahlen werden per OData-Aggregation **exakt bis 50.000** gezählt (Dataverse-Grenze für Aggregate);
  darüber wird „50.000+“ angezeigt. Unterstützt eine Umgebung keine Aggregation, wird auf `$count` (max. 5.000) zurückgefallen.
- Datensätze werden seitenweise (je 5.000) geladen und schon während des Ladens angezeigt.
- Ladelimit pro Tabelle: Standard 20.000, einstellbar bis 50.000. Ist eine Tabelle größer, zeigt das Webpart einen Hinweis;
  Suche und Spaltenfilter wirken dann nur auf die geladenen Einträge (nach Standardsortierung, z. B. zuletzt geändert).

### Große Tenants (hunderte Environments, zehntausende Benutzer)

Ausgelegt und getestet für etwa 600 Environments und 60.000 Benutzer:

- Abfragen je Environment (z. B. „Betroffen ab 15.12.“: letzte Aktivität, Maker, System-Administratoren, Anzahl Apps/Flows)
  laufen in 25er-Paketen, **4 Pakete gleichzeitig** statt nacheinander; ein Begrenzer je Host verhindert Drosselung durch Dataverse.
- „Verwaiste Ressourcen“ lädt Apps, Flows und Solutions gleichzeitig; Filter und Suche werden nur bei Änderungen neu gerechnet.
- Die DLP-Auswirkungsanalyse prüft Environment-Listen über Nachschlagetabellen statt Listenvergleich (sonst Millionen Vergleiche).
- Spaltenfilter vergleichen gewählte Werte über Nachschlagetabellen; Werte werden mit einem gemeinsamen Sortierer sortiert.
- **Betroffen ab Februar 2027:** ab 1.000 Personen einmal `/subscribedSkus` und alle Benutzer mit `assignedLicenses` (statt je Person);
  Verzeichnis, Audit-Log und Pay-as-you-go laufen sofort parallel; Gruppenmitglieder per Graph-`$batch`; Apps und Berechtigungen je
  Environment-Paket parallel; Zusammenfassen in einem Durchlauf. Das letzte Ergebnis liegt im Browser (IndexedDB, **je angemeldeter
  Person getrennt**) und erscheint beim Öffnen sofort mit „Stand: …“; „Aktualisieren“ lädt im Hintergrund, ab 12 Stunden automatisch.
  Personen und Apps in Seiten zu 300 („Weitere anzeigen“). Bricht ein Lauf ab, werden keine weiteren Teilabfragen mehr gestartet.
- **Audit-Log-Aggregate:** Teilzeiträume laufen parallel (höchstens 4 je Host); eine funktionierende Fensterbreite wird gemerkt
  (höchstens 16 Fenster vorab, dichte Zeiträume werden weiter geteilt); volle Seiten ohne Folgelink werden geteilt statt still abgeschnitten.
- **Lizenz-Optimierung:** Graph und Dataverse parallel; die Tabelle erscheint, bevor „Zuletzt gestartet“ (730 Tage) im Hintergrund
  feststeht (höchstens 2 Abfragen gleichzeitig, CSV zeigt „wird ermittelt“); 15 Minuten Zwischenspeicher, gescheiterte Teile werden beim
  nächsten Öffnen neu versucht.
- **Microsoft-Graph-Kontingent:** Alle SPFx-Lösungen eines Tenants laufen unter derselben App („SharePoint Online Web Client
  Extensibility“) und teilen sich deren Graph-Kontingent – für Benutzer, Gruppen und Lizenzen 8.000 Resource Units je 10 Sekunden
  (Tenant ab 500 Benutzern), für das Message Center 800 Abfragen je Stunde. Damit das Cockpit weder sich noch andere Webparts
  ausbremst:
  - nach einer Drosselung (429) pausieren **alle** Graph-Teile des Cockpits, die dasselbe Kontingent nutzen (Verzeichnis bzw. Message Center),
    bis zum „Retry-After“ – liefert Microsoft Graph keine Wartezeit mit (nach den eingebauten Wiederholungen von SPFx), mindestens 30 s;
    höchstens 180 s, nicht nur der eine Strang;
  - Gruppen werden mit 2 statt 4 parallelen `$batch`-Anfragen aufgelöst; die Einzelabfragen in `$batch` (Gruppen, Lizenzdetails) tragen
    `x-ms-throttle-priority: Low`, damit bei Engpässen zuerst sie warten und nicht interaktive Abfragen anderer Webparts;
  - Anmelde- bzw. Zustimmungsfehler (z. B. AADSTS65001) gelten nicht als Drosselung – sie werden sofort als Berechtigungsproblem gemeldet;
  - abgebrochene Verzeichnisseiten werden wiederholt; bleibt das Verzeichnis unvollständig, weicht die Februar-Auswertung **nicht**
    auf Einzelprüfungen aus (das wären bis zu 60.000 Abfragen), sondern weist die Personen als „nicht geprüft“ aus;
  - die Lizenz-Optimierung weicht bei Drosselung nicht mehr auf das Laden aller Benutzer aus, höchstens 2 Lizenzarten gleichzeitig;
  - Februar-Auswertung, Lizenzen, Lizenz-Optimierung und Message Center laden nur bei „Aktualisieren“ (bzw. Februar-Auswertung ab 12 h,
    Lizenzen je Benutzer ab 60 Minuten Alter) neu – nicht nach jeder Aktion oder PIM-Aktivierung (das Message Center nach einer
    PIM-Aktivierung nur, wenn es vorher keinen Zugriff hatte);
  - Mails gehen über `AadHttpClient` im Abstand von 2,5 s, mit höchstens 3 Wiederholungen und nur bei echter Drosselung (429 bzw. 503 mit
    „Retry-After“) – bei 504 bzw. 503 ohne „Retry-After“ kein Neuversuch, also kein Doppelversand bei Zeitüberschreitung.
  Prüfen im Tenant: Microsoft Graph Activity Logs (Log Analytics, Statuscode 429, App „SharePoint Online Web Client Extensibility“) bzw.
  in den Browser-Entwicklertools die Antwort-Header `x-ms-resource-unit` und `x-ms-throttle-limit-percentage`.
- **Verbindungen:** Standard ist **ein** Environment; „Alle Environments (dauert länger)“ ist eine eigene Wahl – 4 Environments gleichzeitig,
  Fortschritt, Abbrechen, Teilergebnisse sofort. Flows werden je Environment einzeln gelesen (4 gleichzeitig); ab 300 Flows wählt das
  CoE-Inventar vor, welche Flows einzeln gelesen werden müssen (höchstens 2.000 je Environment, sonst „nicht prüfbar“). Ergebnisse 15 Minuten
  im Webpart und 6 Stunden im Browser der jeweiligen Person – beim erneuten Öffnen wird nichts Fertiges noch einmal abgefragt. Ab 1.25.1
  läuft eine Prüfung beim Verlassen der Ansicht **im Hintergrund weiter** (die Ansicht hängt sich beim Zurückkommen an, statt neu zu starten);
  „Abbrechen“ bleibt gemerkt (danach nur über **„Offene prüfen“**), fehlgeschlagene Environments werden erst nach 15 Minuten oder über
  „Offene prüfen“ wiederholt. Die Abfragen gehen an die Admin-Schnittstellen von Power Apps/Power Automate und das Dataverse der
  Environments, nicht an Microsoft Graph. **Löschen prüft immer frisch**.
- **Solutions ohne gültigen Besitzer:** Kandidaten kommen aus dem CoE-Dataverse (seitenweise, keine Abfrage je Environment); live geprüft
  werden nur die ausgewählten Solutions (max. 25 je Lauf, über 300 Komponenten → gesperrt).
- **Lizenzen je Benutzer, Copilot-Credits, Dataverse-Speicher:** gespeicherter Stand bzw. Lizenzübersicht sofort, Rest im Hintergrund;
  Copilot-Credits zeigen die Zeilen sofort und füllen die Details nach (bei Drosselung gemeinsame Pause, betroffenes Environment wird wiederholt).

## Build

### Azure DevOps Pipeline (empfohlen)

1. Projektordner in ein Azure-DevOps-Repo legen und pushen.
2. Neue Pipeline anlegen → „Existing Azure Pipelines YAML file“ → `azure-pipelines.yml`.
3. Pipeline ausführen. Die fertige `coe-cockpit.sppkg` liegt danach unter **Artifacts → sppkg**.

### Lokal

Voraussetzung: Node.js 22 (LTS).

```powershell
npm install
npx gulp bundle --ship
npx gulp package-solution --ship
```

Ergebnis: `sharepoint/solution/coe-cockpit.sppkg`

## Bereitstellung

1. `coe-cockpit.sppkg` in den **App Catalog** hochladen und „Bereitstellen“ wählen
   (Option „Für alle Websites verfügbar machen“ ist möglich, da `skipFeatureDeployment` aktiv ist).
2. **API-Zugriff genehmigen:** SharePoint Admin Center → *Erweitert* → *API-Zugriff* →
   Anforderung **Dynamics CRM – user_impersonation** genehmigen. Ohne diese Genehmigung kann das Webpart keine Daten laden.
   Für „Betroffen ab Februar 2027“ und „Lizenzen je Benutzer“ **Microsoft Graph – User.Read.All**, **GroupMember.Read.All** und
   **Organization.Read.All** genehmigen (optional; Lizenzprüfung, gekaufte/freie Lizenzen). Für „Was ändert Microsoft?“
   **Microsoft Graph – ServiceMessage.Read.All** genehmigen (optional; Skript `-MessageCenter`). Für **„Meine Rollen (PIM)“**
   **Microsoft Graph – RoleEligibilitySchedule.Read.Directory, RoleAssignmentSchedule.ReadWrite.Directory, RoleManagementPolicy.Read.Directory**
   (optional; Skript `-Pim`, Hinweise unter [Meine Rollen (PIM)](#meine-rollen-pim)).
   Für den automatischen E-Mail-Versand zusätzlich **Microsoft Graph – Mail.Send** genehmigen (optional; ohne diese
   Genehmigung funktioniert „In Outlook öffnen“ bzw. „Nacheinander in Outlook“ weiterhin). Für **Copilot-Credits und
   Abrechnungspläne** die drei Lese-Anforderungen der **Power Platform API** genehmigen (optional). Für die **Aktionen** (Quarantäne,
   Löschen, Besitzer, Freigaben, Flows ein/aus, Environments) **PowerApps Service – User**, **Microsoft Flow Service – User,
   Flows.Read.All, Flows.Manage.All** und **Power Platform API – EnvironmentManagement.Write, EnvironmentManagement.Settings.ReadWrite,
   Licensing.Allocations.ReadWrite** (Copilot-Credits zuweisen, ab 1.26.0) genehmigen (optional; Skript `-Actions`). Für die **DLP-Auswirkungsanalyse** reicht **PowerApps Service – User** (Skript `-Dlp`,
   ist auch in `-Actions` enthalten). Achtung: API-Genehmigungen für
   SharePoint-Webparts gelten für alle SPFx-Lösungen im Tenant. **Erscheinen unter „API-Zugriff“ keine Anforderungen**, setzt das
   Skript [`scripts/Grant-CoeCockpitPermissions.ps1`](scripts/Grant-CoeCockpitPermissions.ps1) dieselben Berechtigungen
   (Microsoft Graph PowerShell, als Globaler Administrator bzw. Administrator für privilegierte Rollen).
3. Webpart **CoE Cockpit** auf einer Seite einfügen und in den Eigenschaften die **URL der CoE-Umgebung** eintragen,
   z. B. `https://contoso-coe.crm4.dynamics.com`.

**Nur eine Cockpit-Website:** Aktionsliste, Versandprotokoll, Kennzahlen-Verlauf und Admin-Gruppe liegen auf der Website, auf der das Webpart eingebunden ist,
und der Flow überwacht genau diese Website (Umgebungsvariable der SharePoint-Website). Das Cockpit deshalb nur auf **dieser einen Website**
einbinden – auf einer zweiten Website gäbe es ein eigenes Versandprotokoll (Schutz vor doppelten Mails greift nicht übergreifend) und
„Solution löschen“ würde vom Flow nicht übernommen. **Teams-Registerkarten werden nicht unterstützt** (nicht „Zu Teams hinzufügen“ /
„Mit Teams synchronisieren“ wählen).

## SharePoint-Listen prüfen (Skript)

[`scripts/Ensure-CoeCockpitLists.ps1`](scripts/Ensure-CoeCockpitLists.ps1) prüft auf der Website des Cockpits die Listen
**„CoE Cockpit Aktionen“**, **„CoE Cockpit Benachrichtigungen“** und (ab 1.27.0) **„CoE Cockpit Kennzahlen“** und legt Fehlendes an bzw. korrigiert es:

- **Listen** vorhanden (sonst anlegen, ohne Schnellstart-Eintrag),
- **Spalten**: vorhanden, Typ, Anzeigename, Länge, Format, Zeilen (fehlende anlegen, Abweichungen korrigieren; falscher Typ = Fehler, wird nicht
  automatisch umgebaut). Die Titelspalte heißt „Eintrag“, „Environment“ bzw. „Tag“.
- **Ansichten**: vorhanden, Spalten, Filter/Sortierung/Gruppierung, Zeilenzahl, Standardansicht –
  Aktionen: „Alle Aktionen“ (Standard), „Offen“, „Fehler und Abgelehnt“, „Letzte 30 Tage“, „Meine Aktionen“, „Nach Aktion“;
  Benachrichtigungen: „Alle Benachrichtigungen“ (Standard), „Letzte 30 Tage“, „Nach Environment“, „Meine Benachrichtigungen“;
  Kennzahlen: „Alle Tage“ (Standard, neueste zuerst).
- **Berechtigungen** der Aktionsliste: eigene Berechtigungen, Gruppe (Standard „CoE Cockpit Admins“) = Mitwirken, Websitebesitzer = Vollzugriff,
  optional das Flow-Dienstkonto (`-FlowServiceAccount`) = Mitwirken; weitere Berechtigte werden nur gemeldet.
- **Gruppe**: Mitgliedschaft für alle sichtbar (sonst kann der Flow „Solution löschen“ die Mitglieder nicht prüfen) – wird korrigiert.
- **Indizes** auf den Spalten, nach denen die Ansichten filtern, sortieren und gruppieren (Aktionen: Created, Status, Action, ResourceId, Author – ResourceId für den 30-Tage-Nachweis beim Löschen von Environments;
  Benachrichtigungen: SentAt, Title, Author) – ohne Index brechen die Ansichten ab 5.000 Einträgen am Schwellenwert ab. Am besten anlegen,
  solange die Listen noch klein sind.
- **Versionsverlauf** der Aktionsliste eingeschaltet (Änderungen an Protokolleinträgen bleiben nachvollziehbar).
- Bericht mit OK / ANGELEGT / KORRIGIERT / FEHLT / WARNUNG / FEHLER; `-CheckOnly` prüft nur (Exit-Code 1 bei offenen Punkten, 2 bei Fehlern).
  `-FlowServiceAccount` bei jedem Lauf mit angeben – sonst meldet das Skript die Berechtigung des Dienstkontos als „nicht vorgesehen“.

Anmeldung interaktiv mit **PnP.PowerShell** über die eigene App-Registrierung – die **Client-ID** wird beim Start abgefragt (oder `-ClientId`).
Die App braucht die Plattform „Mobile and desktop applications“ mit Umleitungs-URI `http://localhost` und die delegierte SharePoint-Berechtigung
`AllSites.FullControl`. Ausgeführt wird mit den Rechten der angemeldeten Person (Websitebesitzer). Voraussetzung: PowerShell 7.4+,
`Install-Module PnP.PowerShell -Scope CurrentUser`.

```powershell
.\scripts\Ensure-CoeCockpitLists.ps1 -SiteUrl https://contoso.sharepoint.com/sites/powerplatform -CheckOnly   # nur prüfen
.\scripts\Ensure-CoeCockpitLists.ps1 -SiteUrl https://contoso.sharepoint.com/sites/powerplatform              # prüfen und ergänzen
```

Das Berechtigungsskript `Grant-CoeCockpitPermissions.ps1` läuft dagegen im Kontext der angemeldeten Person über Microsoft Graph PowerShell
(`Connect-MgGraph`, ohne eigene App). Ändern sich Listen, Spalten, Ansichten oder Berechtigungen, werden beide Skripte mit angepasst.

## Berechtigungen

Das Webpart liest mit den Rechten des angemeldeten Benutzers. Benutzer brauchen in der CoE-Umgebung eine Sicherheitsrolle
mit Lesezugriff auf die CoE-Tabellen (z. B. **Power Platform Admin SR** aus dem CoE Starter Kit oder System Administrator).

**Zugangssperre:** Beim Start prüft das Cockpit mit einer kleinen Probe-Abfrage (ein Datensatz der Tabelle „Environments“),
ob die angemeldete Person das CoE-Dataverse lesen darf. **Ohne diesen Lesezugriff wird das Cockpit nicht angezeigt** – auch
nicht die Teile aus SharePoint (Aktionsprotokoll, Versandprotokoll) oder Microsoft Graph; Rechte auf die SharePoint-Seite allein
reichen nicht. Stattdessen erscheint die Seite „Kein Zugriff auf das CoE-Inventar“ mit den nötigen Schritten (Sicherheitsrolle,
Sicherheitsgruppe, PIM), „Erneut prüfen“ und „Meine Rollen“ (wird die Admin-Rolle per PIM aktiviert, prüft das Cockpit den
Zugang automatisch neu). Ist die Prüfung nicht möglich (Netzwerk, API-Zugriff „Dynamics CRM“ nicht genehmigt), bleibt das
Cockpit ebenfalls gesperrt und zeigt den Grund. Bis zur Bestätigung lädt das Cockpit keine Daten.

**Abgestufte Rechte im Cockpit:**

| Voraussetzung | Ergebnis |
|---|---|
| Lesezugriff auf das CoE-Dataverse | Cockpit sichtbar (nur ansehen) |
| + Mitglied der SharePoint-Gruppe „CoE Cockpit Admins“ | Aktionsprotokoll sichtbar, Aktions-Schaltflächen vorgesehen |
| + aktive Rolle „Power Platform Administrator“ bzw. „Globaler Administrator“ (PIM) | Aktionen ausführbar (auch Copilot-Credits zuweisen), Live-Bereiche (Lizenzen, Credits, DLP, Tenant-Einstellungen) |
| + Schreibrecht im CoE-Dataverse (Power Platform Admin SR, Organisation) | Änderungen werden sofort im CoE-Inventar nachgezogen |

**Zusätzlich für „Verbindungen“ und „Solution gesamt löschen“ (keine neuen API-Berechtigungen):**
- **Verbindungen vollständig prüfen:** im jeweiligen Environment **organisationsweite** Leseberechtigung auf die Tabelle „Verbindungsreferenz“
  (z. B. Systemadministrator – im Admin Center bzw. im Cockpit „Mich als Systemadministrator hinzufügen“). Fehlt sie, gelten die Verbindungen
  dieses Environments als „nicht prüfbar“ und lassen sich nicht löschen.
- **Solution gesamt löschen:** Rolle **Systemadministrator** im Ziel-Environment (die Vorschau prüft das und bietet „Mich als Systemadministrator
  hinzufügen“ an).

## Hilfe & Anleitung

Eigener Navigationspunkt **„Hilfe & Anleitung“** (Gruppe „Hilfe“) und das **„?“** im Kopf (öffnet die Hilfe direkt beim Bereich,
in dem man gerade ist). Für Anwender ohne viel Erfahrung in der Power-Platform-Administration geschrieben:

- **Dein Zugang** – persönlicher Check: CoE-Lesezugriff, Gruppe, aktive Admin-Rolle, Aktionsliste; Ergebnis „nur ansehen“ bzw.
  „ansehen und Aktionen ausführen“, bei fehlender Rolle „Meine Rollen öffnen“.
- **Erste Schritte** und **Listen bedienen** (Suchen, Sortieren, Filtern, Spalten, Export, Mehrfachauswahl).
- **Bereiche** – jeder Navigationspunkt dieses Cockpits mit Erklärung und „Öffnen“ (eigene Tabellen bekommen einen allgemeinen Text).
- **Aktionen** – Voraussetzungen, Ablauf, Schutzregeln, Sammel-Aktionen, CoE-Rückschreiben und **jede Aktion** nach Themen mit
  Wirkung, Bereich, „auch als Sammel-Aktion“ und ob sie umkehrbar ist (die Texte kommen aus denselben Quellen wie die Dialoge).
- **Rollen & Berechtigungen**, **Begriffe** (Glossar: Environment, Managed Environment, DLP, Quarantäne, PIM …) und **häufige Fragen**.
- Suche über die ganze Hilfe.

## Aktionen für Apps, Flows und Environments

Im Bereich **„Aktionen“** der Detailansicht (unten):

| Ressource | Aktionen | Ausführung |
|---|---|---|
| App | In Quarantäne stellen / Aus Quarantäne holen, Besitzer ändern, Freigabe hinzufügen (Benutzer/Mitbesitzer), Freigabe entfernen, **Freigabe für alle entfernen**, **Zustimmungsdialog überspringen ein/aus**, Löschen | direkt im Webpart |
| Flow | Ausschalten / Einschalten, Besitzer ändern, Mitbesitzer hinzufügen, Freigabe entfernen, Löschen; gelöschte Flows (Ansicht **„Gelöschte Flows“**): **Wiederherstellen** bis 21 Tage nach dem Löschen | direkt im Webpart |
| Environment („Environments“ und „Betroffen ab 15.12.“) | Environment deaktivieren / aktivieren, **Administrationsmodus ein/aus** (optional mit angehaltenen Hintergrundvorgängen), **Mich als Systemadministrator hinzufügen** („Rechte erhöhen“), **Sicherheitsgruppe festlegen** (Suche über Microsoft Graph), **Umbenennen**, **Environment löschen** (frühestens 30 Tage nach dem Deaktivieren, siehe unten), Auf Managed / **Unmanaged** umstellen, **Freigabe begrenzen** und **Lösungsprüfer** (Managed Environments), **In Produktion / In Sandbox umwandeln** (in „Betroffen ab 15.12.“ dazu „Maker per E-Mail verständigen“) | direkt im Webpart |
| Tenant (Governance → **„Tenant-Einstellungen“**) | Wichtige tenantweite Schalter ändern: wer Produktions-/Sandbox-, Test- und Developer-Environments, Websites und Abrechnungspläne anlegen darf, Environment-Routing, Add-on-Kapazität, Teilen von Apps/Verbindungen mit „Jeder“, Gäste als Maker, Copilot in Power Apps/Automate, AI-Builder-Credits, Berichte für Environment-Admins, Auto-Claim, Admin-Digest (mit Empfehlung); Mandantenisolation (nur Anzeige) | direkt im Webpart |
| DLP-Richtlinie (nur „DLP-Auswirkungsanalyse“) | Änderungen übernehmen, Als neue Richtlinie anlegen (z. B. nach „Kopieren“), Löschen | direkt im Webpart |
| Solution | Solution löschen – nur **nicht verwaltete** Solutions (nur der Container; Apps, Flows und andere Komponenten bleiben im Environment). Verwaltete und System-/Microsoft-Solutions sind gesperrt. | Flow (Dienstkonto) |
| Solution (Solutions → „Ohne gültigen Besitzer“) | **Solution gesamt löschen (inkl. Inhalt)** – nach Live-Vorschau; verwaltete per Deinstallation, nicht verwaltete mit ihrem exklusiven Inhalt; danach frei gewordene Verbindungen (nur wenn nirgends sonst verwendet). Siehe [Solutions ohne gültigen Besitzer](#solutions-ohne-gültigen-besitzer-bereinigen). | direkt im Webpart (Systemadministrator im Environment) |
| Verbindung (Inventar → „Verbindungen“) | **Verbindung löschen** – nur nachweislich nicht mehr genutzte (vorher frische Prüfung). Siehe [Verbindungen](#verbindungen-live--nicht-mehr-genutzte-finden-und-löschen). | direkt im Webpart |

**Themenbereiche:** In der Detailansicht stehen die Aktionen nach Themen gruppiert: Kommunikation, Zustand, Besitz & Freigaben, Governance,
Löschen & Wiederherstellen.

**Sammel-Aktionen:** In allen Inventar-Tabellen (Apps, Flows, Environments, Solutions, „Betroffen ab 15.12.“, „Gelöschte Flows“) lassen sich Zeilen
auswählen (Kontrollkästchen, „Alle gefilterten auswählen“) und über **„Aktionen für Auswahl“** gesammelt bearbeiten – das Menü ist nach denselben
Themen gruppiert. Für jeden Eintrag gelten dieselben Regeln wie bei der Einzel-Aktion (was nicht erlaubt ist, wird mit Grund übersprungen), jede
Ausführung steht einzeln im Aktionsprotokoll; Eingaben (Person, Sicherheitsgruppe, Freigabelimit, Lösungsprüfer …) gelten für alle. Bearbeitet werden
nur Einträge, die der aktuelle Filter zeigt, höchstens 250 pro Durchlauf (4 gleichzeitig), Löschen mit Bestätigung „LÖSCHEN“.

**CoE-Inventar sofort aktualisiert:** Was das Cockpit live bei Microsoft ändert, schreibt es sofort in die passende CoE-Tabelle (Apps, Flows,
Environments – z. B. Managed-Status, Zustand, Name, Sicherheitsgruppe, Quarantäne, Freigabe für alle, gelöscht/wiederhergestellt); die CoE-Sync-Flows
laufen ja nicht laufend. Vorher prüft es, ob die angemeldete Person in der CoE-Tabelle schreiben darf (Privileg `prvWrite<Tabelle>` mit
Organisations- bzw. Geschäftsbereichs-Reichweite). Fehlt das Recht, steht im Ergebnis ein Hinweis (Abhilfe: im CoE-Environment die Rolle
„Power Platform Admin SR“) – im Cockpit ist die Änderung trotzdem über das Aktionsprotokoll sichtbar, bis der nächste Sync sie nachzieht.

**Grundsatz:** Was die Rolle **Power Platform Administrator** kann, führt das Cockpit **direkt** aus – im Namen der angemeldeten Person,
ohne Flow und ohne Dienstkonto. Microsoft prüft dabei bei jedem Aufruf selbst, ob die Rolle **aktiv** ist (PIM wird also erzwungen), und im
Audit-Log steht die echte Person. Nur was zusätzlich Rechte **im jeweiligen Environment** braucht (System Administrator bzw. System Customizer),
läuft als Auftrag über den Flow – derzeit nur „Solution löschen“; außerdem verschickt der Flow (ab 1.4.0.0) die E-Mail-Benachrichtigungen (`mailnotice`). Ausnahme: **„Solution gesamt löschen (inkl. Inhalt)“** läuft direkt im Webpart
mit der Rolle Systemadministrator der angemeldeten Person im Ziel-Environment (Microsoft prüft die Rolle bei jedem Aufruf).

**Protokoll:** Jede Aktion steht in der SharePoint-Liste **„CoE Cockpit Aktionen“** (Aktion, Ressource, IDs, Zielperson, Pflicht-Begründung,
Person, Ergebnis, Zeitpunkt) und im **Aktionsprotokoll** (Governance):
- Direkte Aktionen: Das Cockpit legt den Eintrag **vor** dem Aufruf mit Status „In Arbeit“ an (scheitert das, wird die Aktion nicht ausgeführt)
  und schreibt danach „Erledigt“, „Fehler“ oder „Abgelehnt“ mit Ergebnistext zurück.
- Flow-Aufträge: Eintrag mit Status „Angefordert“; der Flow übernimmt nur diese (Auslösebedingung) und schreibt das Ergebnis zurück.

**Sichtbarkeit:** Die Aktions-Schaltflächen (Quarantäne, Löschen, Besitzer, Freigaben, Flows ein/aus, Environments, Solution löschen) sehen nur
Personen, die **Mitglied der SharePoint-Gruppe** (Standard „CoE Cockpit Admins“) sind **und** die Rolle **„Power Platform Administrator“**
(oder „Globaler Administrator“) **gerade aktiv** haben – geprüft beim Laden über den Claim `wids` im Anmelde-Token, dasselbe Ergebnis wie das
Rollen-Abzeichen rechts oben. Ist die Rolle nicht aktiv, sind die Schaltflächen ausgeblendet; Gruppenmitglieder sehen stattdessen einen Hinweis
(„In PIM aktivieren, danach ‚Erneut prüfen‘“). Die E-Mail-Funktionen („Nachfrage Verwendung“, „Maker per E-Mail verständigen“) und das
Aktionsprotokoll brauchen nur die Gruppenmitgliedschaft. Für alle anderen ist der Abschnitt „Aktionen“ ausgeblendet.
**Wichtig:** Personen **direkt** in die SharePoint-Gruppe aufnehmen – eine Mitgliedschaft über eine darin enthaltene Entra-/Microsoft-365-Gruppe
erkennen weder das Cockpit noch der Flow.

**Regeln:**
- Löschen nie, wenn die App bzw. der Flow **Teil einer Solution** ist (CoE-Felder „Is Solution App“ / „Is Solution Flow“, vor dem Löschen frisch
  gelesen; unbekannt = gesperrt). Bots werden nicht gelöscht.
- Optional (Standard: an): Löschen erst, wenn die App **in Quarantäne** bzw. der Flow **ausgeschaltet** ist.
- **Environment löschen** nur, wenn es laut Aktionsprotokoll **seit mindestens 30 Tagen deaktiviert** ist: maßgeblich ist das letzte
  „Environment deaktivieren“, das **Microsoft bestätigt** hat (Ergebnis „Microsoft bestätigt: deaktiviert“ – das Cockpit liest den Zustand nach dem
  Deaktivieren bis zu 45 Sekunden nach), ohne späteres „Environment aktivieren“. Zeitpunkt = „Erstellt“ des Protokolleintrags (Serverzeit von
  SharePoint, nicht die PC-Uhr). Ein Environment, das außerhalb des Cockpits deaktiviert wurde (oder dessen Deaktivierung nicht bestätigt ist),
  hat keinen Nachweis – dann im Cockpit einmal aktivieren und wieder deaktivieren (die Frist beginnt neu) oder im Admin Center löschen.
  Unmittelbar vor dem Löschen prüft das Cockpit die Frist noch einmal am Protokoll (mit der Serverzeit) und live bei Microsoft: deaktiviert, nicht
  Default, nicht das CoE-Environment, Löschen nicht von Microsoft gesperrt und **seit der Deaktivierung keine Änderung** (laut
  `lastModifiedTime`, 2 Stunden Puffer – wurde es zwischendurch außerhalb des Cockpits aktiviert/geändert, wird nicht gelöscht). Dazu muss der
  Name des Environments eingetippt werden. Gelöschte Environments kann ein Admin 7 Tage lang wiederherstellen (Produktion mit
  Dynamics-365-Apps: 28 Tage).
- Nie deaktivieren oder löschen: das **Default Environment** und das **CoE-Environment** (Datenquelle des Cockpits); das CoE-Environment wird auch nicht
  in eine Sandbox umgewandelt.
- **Auf Unmanaged umstellen** nicht für Developer-Environments (nicht verwaltete Developer-Environments sperrt Microsoft ab 15.12.2026 und löscht sie
  ab 15.01.2027) und nicht für Environments in einer **Umgebungsgruppe** (dort zuerst aus der Gruppe entfernen).
- **Developer-Environments** lassen sich von Admins nicht deaktivieren: Microsoft antwortet mit 400 „The environment runtime state cannot be updated to
  'Disabled'“ (wie im Tenant beobachtet; Microsoft deaktiviert sie nur selbst – nach Inaktivität, nicht verwaltete ab 15.12.2026). „Environment deaktivieren“
  ist dort ausgegraut. Weil die 30-Tage-Regel damit nie erfüllbar wäre, werden Developer-Environments **sofort gelöscht** (Name eintippen bzw. bei
  Sammel-Aktionen „LÖSCHEN“) – aber nur, wenn Microsoft das Environment beim Löschen **live** als Developer führt (sonst gilt die 30-Tage-Regel). Lehnt Microsoft das
  Deaktivieren bei einem anderen Typ ab (Meldung oben oder `lifecycleOperationsEnforcement` „Disable“), steht der Auftrag als „Abgelehnt“ mit Grund im Protokoll.
- **Typ umwandeln** nur Sandbox ↔ Produktion (wie „Convert to production/sandbox“ im Admin Center); Testversionen nur im Admin Center.
- Erledigte Environment-Aktionen, die das CoE-Inventar noch nicht zeigt, berücksichtigt die Detailansicht schon (Hinweis „Laut Aktionsprotokoll
  erledigt …“) – bis zum nächsten CoE-Sync des Environments. Eine Typ-Umwandlung wird nicht vorweggenommen (Microsoft kann sie noch ablehnen).
- Pro Ressource immer nur ein offener Auftrag; eine erledigte Environment-Aktion wird 60 Minuten lang nicht noch einmal angeboten (außer danach wurde das
  Gegenteil erledigt, z. B. Administrationsmodus ein → aus; Aktionen mit Eingaben wie Umbenennen oder Sicherheitsgruppe sind als Korrektur jederzeit möglich; „Mich als Systemadministrator hinzufügen“
  gilt je Person und ist nie gesperrt).
  Dieselbe Regel gilt für Sammel-Aktionen; im CoE als gelöscht markierte Einträge werden dort übersprungen. Nach einem Durchgang (auch nach
  „Anhalten“) werden nur die bearbeiteten bzw. übersprungenen Einträge abgewählt – der Rest bleibt für den nächsten Durchgang ausgewählt.
  Ein Eintrag, der länger als 15 Minuten (Aufträge an den Flow wie „Solution löschen“: 90 Minuten ab Anlage) auf „In Arbeit“ steht (z. B. Protokoll
  nicht abgeschlossen), sperrt die Ressource nicht mehr; das Cockpit
  meldet es, wenn ein Protokolleintrag nicht abgeschlossen werden konnte.
- **Quarantäne:** Das Cockpit setzt im CoE „App Is Quarantined“. Ist im CoE der Flow „Admin | Set app quarantine status“ eingeschaltet, reagiert er darauf
  und schickt dem Maker die CoE-Benachrichtigung (Quarantäne bzw. Freigabe) – wie bei Quarantäne über die CoE-Apps.
- **Personen per E-Mail:** Zielpersonen, die nicht im CoE stehen, sucht das Cockpit zuerst über den UPN und dann über die E-Mail-Adresse (`mail`) –
  auch wenn E-Mail-Adresse und UPN verschieden sind.

**Direkte Aufrufe**

| Aktion | Schnittstelle (im Namen der angemeldeten Person) | CoE-Inventar danach |
|---|---|---|
| In Quarantäne / Aus Quarantäne | `POST api.powerapps.com/…/scopes/admin/environments/{env}/apps/{app}/setPowerAppQuarantineState` | „Quarantine App“ + Datum, „App Is Quarantined“ |
| Löschen (App) | `DELETE …/apps/{app}` | „App Deleted“ + Datum |
| Besitzer ändern (App) | `POST …/apps/{app}/modifyAppOwner` (bisheriger Besitzer wird Mitbesitzer) | „App Owner“ |
| Freigabe hinzufügen / entfernen (App) | `POST …/apps/{app}/modifyPermissions`, danach `GET …/apps/{app}/permissions` (Freigaben neu gelesen) | „App Shared Users“ / „App Shared Groups“ (Anzahl ohne Besitzer, sofort) |
| Flow aus / ein | `POST api.flow.microsoft.com/…/scopes/admin/environments/{env}/flows/{flow}/stop` bzw. `/start` | „Flow State“ |
| Löschen (Flow) | `DELETE …/flows/{flow}` | „Flow Deleted“ + Datum |
| Besitzer / Mitbesitzer / Freigabe entfernen (Flow) | `POST …/flows/{flow}/modifyOwners` (als Mitbesitzer – den Ersteller kann Power Automate nicht ändern) | „Derived Owner“ (Besitzer ändern) |
| Auf Managed umstellen | Power Platform API `POST /environmentmanagement/environments/{id}/governanceSetting/enableManaged`; lehnt sie ab (eigenes Rollenmodell/RBAC – eine gerade per PIM aktivierte Rolle kommt dort ggf. später an), zweiter Weg über die Verwaltungsschnittstelle `POST api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/environments/{id}/governanceConfiguration?api-version=2021-04-01` (genau wie `Set-AdminPowerAppEnvironmentGovernanceConfiguration`, `protectionLevel` „Standard“). Liegt das Environment in einer **Umgebungsgruppe**, antwortet Microsoft mit 409 („… is in an environment group“) – Umgebungsgruppen enthalten nur Managed Environments, das Cockpit meldet daher „Keine Änderung nötig: bereits Managed“ (Einstellungen kommen von der Gruppe) | Managed-Spalte (sofort) |
| Environment deaktivieren / aktivieren | Verwaltungsschnittstelle `PATCH api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{id}?api-version=2021-04-01` mit `properties.states.runtime.id` „Disabled“/„Enabled“ (wie `Set-AdminPowerAppEnvironmentRuntimeState` und Microsofts Terraform-Provider); bei „Zugriff verweigert“ zweiter Weg über die Power Platform API (`…/Disable` bzw. `/Enable`, von Microsoft als veraltet markiert). Danach liest das Cockpit bis zu 45 Sekunden den Zustand nach („Microsoft bestätigt: deaktiviert“) | „Environment Runtime State“ (sofort, wenn Microsoft bestätigt) |
| Auf Unmanaged umstellen | `POST api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/environments/{id}/governanceConfiguration?api-version=2021-04-01` mit `{"protectionLevel":"Basic"}` (wie die Microsoft-Doku per PowerShell und der Terraform-Provider); vorher live geprüft (Typ, Umgebungsgruppe, von Microsoft gesperrt) – ohne Live-Prüfung keine Umstellung | Managed-Spalte (sofort) |
| Environment löschen | `DELETE api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{id}?api-version=2023-06-01` mit `{"code":"7","message":"Deleted via CoE Cockpit"}` (wie Microsofts Terraform-Provider); vorher `GET` desselben Environments (Zustand, Typ, Dataverse-Adresse, `lifecycleOperationsEnforcement`) | „Environment Deleted“ (sofort) |
| In Produktion / In Sandbox umwandeln | `POST api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{id}/modifySku?api-version=2021-04-01` mit `{"environmentSku":"Production"}` bzw. `"Sandbox"` (wie der Terraform-Provider); vorher live geprüft (Typ, laufender Vorgang, „Convert“ gesperrt); danach bis zu 45 Sekunden nachgelesen | „Environment SKU“ (sofort, wenn Microsoft den neuen Typ bestätigt) |
| Administrationsmodus ein/aus | `PATCH …/scopes/admin/environments/{id}?api-version=2021-04-01` mit `states.runtime.id` „AdminMode“ bzw. „Enabled“ (optional `linkedEnvironmentMetadata.backgroundOperationsState`), danach Zustand nachgelesen; Einschalten nie für Default/CoE (Ausschalten immer), nur Produktion/Sandbox/Testversion mit Dataverse | „Environment Runtime State“ |
| Mich als Systemadministrator hinzufügen | Power Platform API `POST /usermanagement/environments/{id}/user/applyAdminRole?api-version=2022-03-01-preview` (Microsofts „Rechte erhöhen“; die Rolle läuft mit der PIM-Aktivierung ab) | – |
| Sicherheitsgruppe festlegen / entfernen | `PATCH …/scopes/admin/environments/{id}?api-version=2021-04-01` mit `linkedEnvironmentMetadata.securityGroupId` (Entfernen: Null-GUID); Gruppe per Microsoft-Graph-Suche (Sicherheitsgruppen); für das CoE-Environment nicht über das Cockpit | „Security Group Name“ |
| Umbenennen | `PATCH …/scopes/admin/environments/{id}?api-version=2021-04-01` mit `displayName` (nachgelesen, bei Bedarf wiederholt – wie Microsofts Terraform-Provider) | „Display Name“ |
| Freigabe begrenzen / Lösungsprüfer (Managed) | `POST …/environments/{id}/governanceConfiguration?api-version=2021-04-01` mit `protectionLevel` „Standard“ und **allen** bisherigen `extendedSettings` plus `limitSharingMode`/`maxLimitUserSharing`/`isGroupSharingDisabled` bzw. `solutionCheckerMode` | – |
| Freigabe für alle entfernen (App) | `POST api.powerapps.com/…/apps/{app}/modifyPermissions?api-version=2022-11-01` mit `{"delete":[{"id":"tenant-{Tenant-ID}"}]}` | „App Shared With Tenant“ |
| Zustimmungsdialog überspringen (App) | `POST …/apps/{app}/setPowerAppConnectionDirectConsentBypass?api-version=2021-02-01` mit `{"bypassconsent":true/false}` | – |
| Gelöschten Flow wiederherstellen | `POST api.flow.microsoft.com/…/flows/{flow}/restore?api-version=2016-11-01` (bis 21 Tage nach dem Löschen; der Flow ist danach aus) | „Flow Deleted“ = Nein, „Flow State“ = Stopped |
| Tenant-Einstellung ändern | Lesen `POST …/BusinessAppPlatform/listtenantsettings?api-version=2020-10-01`, ändern `POST …/scopes/admin/updateTenantSettings?api-version=2020-10-01` (nur die geänderte Einstellung, Vorher/Nachher im Protokoll); Mandantenisolation `GET …/PowerPlatform.Governance/v1/tenants/{id}/tenantIsolationPolicy` | – |
| Verbindung löschen | Prüfung: `GET api.powerapps.com/…/scopes/admin/environments/{env}/connections`, `…/apps`, `api.flow.microsoft.com/…/scopes/admin/environments/{env}/v2/flows` (+ jeder Flow einzeln), Dataverse `connectionreferences`; dann `DELETE api.powerapps.com/…/scopes/admin/environments/{env}/apis/{connector}/connections/{name}?api-version=2016-11-01` (404 = bereits gelöscht) | – |
| Solution gesamt löschen | Im Ziel-Environment (Dataverse Web API, delegiert): verwaltet `RetrieveDependenciesForUninstall` → `POST UninstallSolutionAsync` → `asyncoperations` abfragen; nicht verwaltet `RetrieveDependenciesForDelete` je Komponente → `DELETE` der exklusiven Komponenten in fester Reihenfolge → zuletzt `DELETE solutions({id})`; danach ggf. „Verbindung löschen“. Die Live-Vorschau liest für eingeschaltete Flows zusätzlich den Ausführungsverlauf in Power Automate (`GET api.flow.microsoft.com/…/scopes/admin/environments/{env}/flows/{flow}/runs`, delegiert, Microsoft Flow Service) | „Solution Deleted“ + Datum |
| DLP-Richtlinie ändern / anlegen / löschen | `PATCH` / `POST` / `DELETE api.bap.microsoft.com/providers/PowerPlatform.Governance/v2/policies[/{id}]` (immer die vollständige Richtlinie) | – (nächster CoE-Sync) |

Die Power-Apps- und Power-Automate-Aufrufe sind dieselben Admin-Schnittstellen, die die Connectors „Power Apps for Admins“ / „Power Automate
for Admins“ und Microsofts PowerShell-Modul `Microsoft.PowerApps.Administration.PowerShell` verwenden; sie erlauben Aufrufe aus dem Browser
(CORS). Die Environment-Aufrufe laufen über die Verwaltungsschnittstelle (BAP) – genau die Aufrufe, die Microsofts PowerShell-Modul und Microsofts Terraform-Provider für Power Platform verwenden; „Auf Managed umstellen“ versucht zuerst die Power Platform API. Zielpersonen, die nicht im CoE
stehen, werden über ihre E-Mail-Adresse in Microsoft Graph gesucht (`User.Read.All`). Das CoE-Inventar zieht das Cockpit mit den Rechten der
Person nach; klappt das nicht, steht ein Hinweis im Ergebnis – der nächste CoE-Sync korrigiert es ohnehin.

**Einrichtung (Webpart-Einstellungen → „Aktionen“):**
1. **SharePoint-Gruppe** wählen oder mit „Gruppe anlegen“ erstellen (Standard: **„CoE Cockpit Admins“**).
2. **„Aktionsliste einrichten“**: legt die Liste an und gibt ihr eigene Berechtigungen – nur die Gruppe (Bearbeiten) und die Websitebesitzer (Vollzugriff).
3. Berechtigungen für die direkten Aufrufe freigeben: `.\scripts\Grant-CoeCockpitPermissions.ps1 -Actions` (oder unter „API-Zugriff“ genehmigen).
4. Für „Solution löschen“ **und für die E-Mail-Benachrichtigungen nach „Solution gesamt löschen (inkl. Inhalt)“**: Flow „CoE Cockpit | Aktion ausführen“ **ab Version 1.4.0.0** im CoE-Environment importieren (siehe nächster Abschnitt); dort denselben Gruppennamen eintragen. Ohne den Flow kommt keine E-Mail, und die Einträge „E-Mail-Benachrichtigung“ bleiben auf „Angefordert“.

### Flow „CoE Cockpit | Aktion ausführen“ („Solution löschen“ und E-Mail-Benachrichtigungen)

Fertige, nicht verwaltete Lösung: [`flow/CoECockpitAktionen_1_4_0_0.zip`](flow/CoECockpitAktionen_1_4_0_0.zip)
(erzeugt mit [`flow/build-flow-solution.py`](flow/build-flow-solution.py); lesbare Definition: `flow/CoECockpit-Aktionausfuehren.definition.json`).

Die Lösung enthält nur, was ein Dienstkonto braucht – **3 Verbindungsreferenzen** (SharePoint, Dataverse, **Office 365 Outlook** – die dritte
neu in 1.4.0.0). **Neu in 1.4.0.0 – E-Mail an die Person, die den Auftrag angelegt hat** („Erstellt von“; nie an eine andere Adresse), aus dem
Postfach des Dienstkontos:
- **„Solution löschen“ nicht erledigt** (Abgelehnt oder Fehler – auch „zu alt“, „zu spät übernommen“ und „nicht übernommen“): Betreff „CoE Cockpit:
  Solution „…“ nicht gelöscht“ mit Status, Grund, Environment, Zeitpunkt und Begründung. Bei „Erledigt“ keine E-Mail. Scheitert die E-Mail, steht das
  im Ergebnis des Auftrags (ein eigener Eintrag „E-Mail-Benachrichtigung“ entsteht dafür nicht). Ließ sich das Ergebnis bzw. dieser Vermerk nicht
  zurückschreiben, endet der Lauf als „Fehlgeschlagen“ (Benachrichtigung von Power Automate an die Besitzer des Flows) – auch bei „zu alt“ und „zu spät
  übernommen“, die sonst als „Abgebrochen“ enden.
- **Benachrichtigungen des Webparts** (Auftrag `mailnotice`, im Aktionsprotokoll „E-Mail-Benachrichtigung“): nach „Solution gesamt löschen (inkl.
  Inhalt)“ die Liste der nicht gelöschten Solutions und der gelöschten mit erhaltenen Komponenten, jeweils mit Grund (siehe
  [Solutions ohne gültigen Besitzer](#solutions-ohne-gültigen-besitzer-bereinigen)). Für sie gilt die 30-Minuten-Frist nicht (sie sperren keine Ressource).
  Ergebnis „E-Mail an … gesendet.“ bzw. „Fehler – E-Mail nicht gesendet: …“.

**Seit 1.3.0.0:** Der Flow liest den Auftrag vor dem Start **erneut** und führt ihn nur aus, wenn er noch „Angefordert“ ist
(ein im Cockpit zurückgezogener Auftrag läuft also nicht mehr los) und **höchstens 30 Minuten alt** ist; „In Arbeit“ setzt er nur, wenn der Eintrag
seit dem Lesen unverändert ist (ETag), und gelöscht wird nur, wenn das geklappt hat.

**Ablauf:** Neuer Eintrag mit Status „Angefordert“ in „CoE Cockpit Aktionen“ (Auslösebedingung – direkt ausgeführte Aktionen stehen schon auf
„In Arbeit“ und werden ignoriert) → Eintrag neu lesen: nicht mehr „Angefordert“ (z. B. zurückgezogen) → Abbruch ohne Änderung; älter als
30 Minuten (Flow war aus bzw. ausgesetzt) → „Abgelehnt“ mit Vermerk „Nicht ausgeführt …“ und Abbruch → Status „In Arbeit“ mit Vermerk „Übernommen von Flow-Lauf …“
(nur wenn seit dem Lesen unverändert; vorübergehende Fehler wiederholt der Flow – gelingt es endgültig nicht, wird nichts ausgeführt: steht der Auftrag
dann noch auf „Angefordert“ oder trägt er den Vermerk dieses Laufs, vermerkt der Flow „Fehler – Nicht ausgeführt …“, zurückgezogene bzw. anderweitig
übernommene bleiben unverändert; gelingt die Übernahme erst nach Ablauf der 30 Minuten, „Abgelehnt“ und Abbruch – das Cockpit hat die Ressource dann
schon wieder freigegeben) → prüfen, ob „Erstellt von“ Mitglied der SharePoint-Gruppe ist (sonst „Abgelehnt“) →
Solution im Environment lesen (nur nicht verwaltet, keine System-Solution) → löschen (`DeleteRecordWithOrganization`) → CoE-Inventar
„Solution Deleted“ + Datum → Status „Erledigt“, „Fehler“ oder „Abgelehnt“ zurückschreiben → bei „Solution löschen“ ohne Erfolg E-Mail an die
anfragende Person (ab 1.4.0.0). `mailnotice`: E-Mail mit Betreff aus „ResourceName“ und Text aus „Reason“ (maskiert) an die anfragende Person →
„Erledigt“ bzw. „Fehler“. Andere Aktionen lehnt der Flow mit dem Hinweis ab, das Webpart zu aktualisieren.

**Import (im CoE-Environment):**
1. make.powerapps.com → CoE-Environment → *Lösungen* → *Importieren* → ZIP auswählen.
2. **Verbindungen** mit einem **Dienstkonto** anlegen bzw. auswählen: **SharePoint**, **Microsoft Dataverse** und **Office 365 Outlook**. Das
   Dienstkonto braucht **System Administrator** (oder System Customizer) in den Environments, in denen Solutions gelöscht werden sollen,
   Schreibrechte im CoE und für Outlook ein **Exchange-Postfach** (Absender der E-Mails; Office 365 Outlook erlaubt 300 Aufrufe je Minute und Verbindung).
3. **Umgebungsvariablen:** SharePoint-Website des Cockpits (z. B. `https://contoso.sharepoint.com/sites/powerplatform`),
   Name der Aktionsliste (Standard „CoE Cockpit Aktionen“ – alternativ die Listen-ID), SharePoint-Gruppe (Standard „CoE Cockpit Admins“).
4. Dem Dienstkonto auf der Liste **„CoE Cockpit Aktionen“** die Berechtigung **Bearbeiten** geben (die Liste hat eigene Berechtigungen).
   Die SharePoint-Gruppe muss ihre Mitglieder **für alle sichtbar** machen (Gruppeneinstellungen → *Wer kann die Mitgliedschaft der Gruppe
   anzeigen?* → *Jeder*), sonst kann der Flow die Gruppe nicht lesen und lehnt jeden Auftrag ab. Legt das Cockpit oder das Skript
   `Ensure-CoeCockpitLists.ps1` die Gruppe an, ist das schon so eingestellt; das Skript prüft und korrigiert es auch bei einer bestehenden Gruppe.
5. Flow einschalten (falls er nach dem Import aus ist) und mit einer Test-Solution prüfen.

**Neu in 1.5.0.0 – „Solution samt ungenutzten Komponenten löschen“** (Auftrag `solpurgeflow`, ZIP
[`flow/CoECockpitAktionen_1_5_0_0.zip`](flow/CoECockpitAktionen_1_5_0_0.zip)). Das Webpart bietet die Aktion erst an, wenn in den
Webpart-Einstellungen (Aktionen) **„Flow ab 1.5.0.0 installiert“** eingeschaltet ist (Standard: aus – ältere Flows lehnen `solpurgeflow` ab, es wird
nichts gelöscht). Dann erscheint sie im Panel einer Solution neben „Solution löschen“, als Sammel-Aktion in der Solutions-Tabelle und ersetzt in
„Verwaiste Ressourcen“ das reine „Solution löschen“. Der Flow löscht mit dem Dienstkonto:
- **Voraussetzungen** (sonst „Abgelehnt“ mit allen Gründen): nicht verwaltet, kein Patch, keine System-/Microsoft-Solution, **Ersteller im Environment
  deaktiviert**, Solution seit der Frist unverändert (neue Umgebungsvariable **„CoE Cockpit – Mindestalter für Bereinigung (Monate)“**
  `coeck_PurgeMonths`, Standard 8, mindestens 3), höchstens 300 Komponenten.
- **Gelöscht wird nur, was ausschließlich diese Solution nutzt:** ausgeschaltete Cloud-Flows, Umgebungsvariablen (Standard- und aktueller Wert werden
  vorher im Ergebnis des Auftrags gesichert) und Verbindungsreferenzen – jeweils nur, wenn sie in keiner anderen Solution stecken, nichts von ihnen
  abhängt und sie seit der Frist unverändert sind. Bei Umgebungsvariablen zählt auch der **aktuelle Wert**: wurde er innerhalb der Frist gesetzt
  oder geändert, bleibt die Variable. Variablen vom Typ **„Geheimnis“ (Azure Key Vault) bleiben immer** – bitte von Hand prüfen. Danach die Solution selbst, sofern sie keine anderen
  Komponenten (Apps, Tabellen …) mehr enthält – sonst bleibt sie stehen und das Ergebnis nennt, was übrig ist.
- **Anhalten statt raten:** Scheitert eine Prüfung oder ein Löschen, hält der Flow an („Fehler – Teilweise bereinigt – angehalten: …“ bzw.
  „Nicht bereinigt – es wurde nichts gelöscht …“) und löscht nichts weiter. Meldet das Löschen der Solution einen Fehler, liest der Flow sie neu:
  ist sie nicht mehr da, gilt sie als gelöscht.
- **E-Mail bei jedem Ergebnis** an die anfragende Person (gelöscht, nicht gelöscht, nicht bereinigt, teilweise bereinigt).

**Update auf 1.5.0.0:** ZIP importieren, beim Import den Wert für `coeck_PurgeMonths` prüfen (Standard 8), danach im Webpart „Flow ab 1.5.0.0
installiert“ einschalten. Zurück auf 1.4.0.0: Einstellung wieder ausschalten.
*Import-Knopf bleibt grau („4 updates needed“)?* Der neue Import-Dialog zählt angezeigte Standardwerte nicht als eingetragen: in jedes
Feld klicken, das letzte Zeichen löschen und neu eingeben – sobald der Zähler auf 0 steht, wird „Import“ aktiv.

**Update von Version 1.3.0.0 bzw. 1.2.0.0:** Die neue ZIP erneut importieren – der Import fragt nach der **neuen Verbindung Office 365 Outlook**
(Dienstkonto mit Postfach); SharePoint, Dataverse und die Umgebungsvariablen bleiben. Danach prüfen, dass der Flow eingeschaltet ist. Erst ab
1.3.0.0 ist sicher, dass ein zurückgezogener oder über 30 Minuten alter Auftrag nicht mehr ausgeführt wird; erst ab 1.4.0.0 gibt es die E-Mails
(ältere Versionen lehnen `mailnotice` mit dem Hinweis „… führt das CoE Cockpit direkt aus“ ab – dann kommt keine E-Mail).
**Update von Version 1.1.0.0:** Ebenso; bei nicht verwalteten Lösungen entfernt der Import keine Bestandteile – die nicht mehr benötigten
Verbindungsreferenzen (Power Apps for Admins, Power Automate for Admins, Power Automate Management, Power Platform for Admins V2, Office 365
Users) danach in der Lösung bzw. unter *Verbindungsreferenzen* löschen.

**Hinweise:**
- Mitgliedschaft wird direkt in der SharePoint-Gruppe geprüft; Personen, die nur über eine darin enthaltene Entra-Gruppe Mitglied sind, werden abgelehnt.
- Der Flow prüft **nur die Gruppenmitgliedschaft** und dass die Solution nicht verwaltet und keine System-Solution ist. Die zusätzlichen Sperren
  des Webparts (aktive Rolle „Power Platform Administrator“, Solutions von Microsoft-Herausgebern) gelten nur im Cockpit – ein Gruppenmitglied
  könnte einen Auftrag auch direkt in der Liste anlegen. Deshalb nur Admins in die Gruppe aufnehmen; der Versionsverlauf der Liste zeigt Änderungen.
- Flow **vor der ersten Nutzung** von „Solution löschen“ importieren und einschalten. „Solution löschen“ löscht **nur genau diese eine Solution
  (den Container)** – Flows, Apps und Verbindungen bleiben im Environment (Default Solution).
- **Auftrag bleibt auf „Angefordert“:** Der Flow hat ihn nicht übernommen. Ab Flow-Version 1.3.0.0 heißt das: Es wurde nichts ausgeführt
  (gelöscht wird erst nach „In Arbeit“). Das Panel der Ressource lädt den Stand alle 15 Sekunden nach; nach **3 Minuten** zeigt es die
  Prüfschritte (Flow eingeschaltet bzw. nicht ausgesetzt? Ausführungsverlauf leer → Umgebungsvariablen „SharePoint-Website“/„Name der
  Aktionsliste“; fehlgeschlagen → meist fehlt dem Dienstkonto „Bearbeiten“ auf der Liste) und **„Auftrag zurückziehen“**: setzt den Eintrag auf
  „Abgelehnt“ (Vermerk „Zurückgezogen von …“) – nur, wenn er noch „Angefordert“ und seit dem Lesen unverändert ist (ETag). Hat der Flow ihn
  inzwischen übernommen, bleibt er unverändert und das Panel sagt das. Der Flow 1.3.0.0 liest den Auftrag vor dem Start erneut und führt einen
  zurückgezogenen nicht aus (ältere Flow-Versionen prüften das nicht – deshalb auf 1.3.0.0 aktualisieren). Nach 30 Minuten ohne Übernahme gibt
  das Cockpit die Solution wieder frei; holt der Flow einen so alten Auftrag doch noch ab, setzt er ihn auf „Abgelehnt“ statt ihn auszuführen.
- Die Flow-Definition konnte hier nicht gegen einen echten Tenant getestet werden – bitte zuerst mit einer Test-Solution prüfen.

## Verbindungen (live) – nicht mehr genutzte finden und löschen

**Wo:** Inventar → „Verbindungen“ (Webpart-Einstellungen → „Verbindungen“, Standard: an). In „Connectors“ öffnet der Knopf **„Nicht mehr genutzte
Verbindungen“** die Ansicht gleich mit diesem Filter.

**Umfang:** Oben ein Environment wählen – oder **„Alle Environments prüfen“** (Knopf, solange noch nichts gewählt ist). Vor der ersten Prüfung zeigen
die Kacheln **„–“** (nicht „0“) und der Zähler „Noch nicht geprüft“. **„Zurück zu Connectors“** im Kopfbereich führt zur Tabelle „Connectors“.
**„Alle Environments (dauert länger)“** prüft vier Environments gleichzeitig, zeigt den Fortschritt
(„x von y Environments geprüft“), lässt sich abbrechen und zeigt Teilergebnisse sofort. Die letzte Wahl merkt sich der Browser. Ergebnisse
liegen 15 Minuten im Webpart und 6 Stunden im Browser der jeweiligen Person („Stand: … (zwischengespeichert)“; „Aktualisieren“ prüft neu).
**Löschen prüft immer frisch.**

**Ab 1.26.2:** Liefert Microsoft dieselbe Verbindung beim Blättern doppelt oder steht ein Environment im CoE doppelt, zählt und zeigt das
Cockpit sie nur einmal. Vorher blieben dadurch alte Zeilen in der Tabelle stehen – Kacheln, Suche und Environment-Wechsel änderten die
Zahlen („0 von 15 981“), aber nicht die Liste. Auch ältere, zwischengespeicherte Ergebnisse werden beim Anzeigen bereinigt.

**Was je Environment geprüft wird:**
1. **Verbindungen** – Power-Apps-Admin-Schnittstelle, alle Seiten.
2. **Apps** – Canvas-Apps verweisen nur auf Connectors (zur Laufzeit nutzt jede Person ihre eigene Verbindung). Verwendet eine App den
   Connector, gelten **alle** Verbindungen dieses Connectors im Environment als verwendet.
3. **Flows** – jeder Flow einzeln (auch ausgeschaltete und ausgesetzte zählen). Ab 300 Flows wählt das CoE-Inventar vor, welche Flows einzeln
   gelesen werden müssen; höchstens 2.000 je Environment. Nutzt ein Flow die Verbindungen der Ausführenden („Invoker“), gelten alle
   Verbindungen dieses Connectors als verwendet.
4. **Dataverse-Tabelle „Verbindungsreferenz“** – Solution-Flows, Copilot Studio, AI Builder, virtuelle Tabellen, Desktop-Flows. Vollständig nur mit
   organisationsweiter Leseberechtigung. Ob und unter welcher Adresse das Environment ein Dataverse hat, fragt das Cockpit **live** bei Microsoft
   (Verwaltungsschnittstelle) nach – eine fehlende oder veraltete Adresse im CoE führt nicht dazu, dass Verbindungsreferenzen übersprungen werden
   (abweichende CoE-Adresse → Hinweis; Status nicht abrufbar → „nicht prüfbar“).
5. **Copilot-Agenten:** Verbindungsreferenzen ohne feste Verbindung machen alle Verbindungen ihres Connectors „nicht prüfbar“ (die Verbindung wird
   erst zur Laufzeit je Person gewählt). Gibt es im Environment Copilot-Agenten, gilt das für alle Connectoren aus Verbindungsreferenzen – ist die
   Zuordnung Agent ↔ Referenz organisationsweit lesbar und liefert sie mindestens einen Eintrag, nur für deren Connectoren. Ist die Agenten-Tabelle
   nicht lesbar, ist das ganze Environment „nicht prüfbar“. Darf die angemeldete Person Copilot-Agenten **nicht organisationsweit lesen** (oder lässt
   sich das nicht ermitteln), sind alle Connectoren aus Verbindungsreferenzen „nicht prüfbar“ („Copilot-Agenten nicht vollständig lesbar (Reichweite …)“) –
   die übrigen Verbindungen des Environments bleiben prüfbar.

Die Hinweisbox zeigt, wie viele Flows gelesen bzw. einzeln geprüft wurden (bis 50.000 Flows je Environment, auch über regionale
Microsoft-Server). Ein seit dem letzten CoE-Lauf geänderter Flow, der sich nicht lesen lässt, macht das Environment „nicht prüfbar“. Meldet der
Einzelabruf eines gerade gelisteten Flows bzw. einer App „nicht gefunden“ (404), gilt das als „nicht lesbar“, nicht als „gelöscht“ (bitte später
„Aktualisieren“). Nach dem Update auf 1.24.0 verwirft das Cockpit einmalig ältere zwischengespeicherte Prüfergebnisse. Drosselt
Microsoft, wartet das Cockpit (bis 60 s je Versuch, gemeinsame Pause für alle Abrufe derselben Schnittstelle) – eine Prüfung dauert dann
länger, statt „nicht prüfbar“ zu melden.

**Einstufung:**
- **In Verwendung** – von einem Flow, einer Verbindungsreferenz oder (über den Connector) von einer App genutzt; Gründe in der Spalte „Nutzung“.
- **Ungenutzt, jünger als N Monate** – nirgends verwendet, aber innerhalb der Frist erstellt oder geändert (Einstellung „Monate ohne Nutzung“, Standard 8;
  eine geänderte Frist stuft die angezeigten Ergebnisse sofort neu ein, ohne neue Prüfung).
- **Nicht prüfbar** – eine Teilprüfung war unvollständig oder nicht lesbar (Liste abgeschnitten, Flow nicht lesbar, keine Dataverse-Berechtigung,
  Verknüpfung App → Flow über „Power Automate“ (`shared_logicflows`), kein Datum). **Nie löschbar.**
- **Nicht mehr genutzt** – nachweislich nirgends verwendet **und** älter als die Frist. Nur diese sind auswählbar.
- **Fehlerhaft** (eigene Kachel) – Zustand laut Microsoft „Fehler“ (z. B. abgelaufene Anmeldung); ändert die Einstufung nicht.

**Löschen:** einzeln (Zeilen-Knopf) oder gesammelt (Auswahl, max. 100 je Durchlauf) → Grund (mind. 5 Zeichen) und „LÖSCHEN“ → das Cockpit prüft
die aktive Admin-Rolle und danach **jedes betroffene Environment frisch**. Gelöscht wird nur, was weiterhin „nicht mehr genutzt“ ist; alles andere
wird mit Grund übersprungen (z. B. „Inzwischen verwendet: Flow …“). „Anhalten“ wirkt sofort, auch während der Live-Prüfung (nicht bearbeitete
Verbindungen: „Angehalten – nicht gelöscht“). Antwortet Microsoft beim Löschen mit „nicht gefunden“ (404), gleicht das Cockpit mit der
Verbindungsliste ab: nur wenn die Verbindung dort wirklich fehlt, gilt sie als „bereits gelöscht“ (erledigt), sonst Fehler. Während einer Prüfung ist
„Löschen“ in der Zeile gesperrt. Jede Löschung steht im Aktionsprotokoll (Code `conndelete`). Löschen ist endgültig – wer die Verbindung später doch braucht, legt sie neu an.

**Berechtigungen:** wie die übrigen Admin-Aktionen (Admin-Gruppe, aktive Rolle Power Platform Administrator, Zustimmung für die Power-Apps- und
Power-Automate-Schnittstellen) – keine neuen API-Berechtigungen. Für eine vollständige Prüfung zusätzlich in jedem Environment mit Dataverse eine
organisationsweite Leseberechtigung auf „Verbindungsreferenz“, „Copilot“ (bot) und „Copilot-Komponente“ (botcomponent), z. B. Systemadministrator.

## Solutions ohne gültigen Besitzer bereinigen

**Wo:** Inventar → Solutions → Knopf **„Ohne gültigen Besitzer“** (eigene Bereinigungsansicht).

**Kandidaten (laut CoE):** Ersteller im CoE nicht erfasst, Ersteller gelöscht bzw. nicht mehr in Entra, Ersteller deaktiviert oder eingetragener
Besitzer ungültig. Ist ein gültiger Besitzer eingetragen, ist die Solution kein Kandidat. Ist Ersteller oder Besitzer ein **Dienstprinzipal bzw.
Anwendungsbenutzer**, gilt er als gültig – die Solution erscheint als „nicht bearbeitbar“. System-, Microsoft-, CDS-Default- und CoE-Solutions sind
schon in der Abfrage ausgeschlossen; Solutions in Environments, die das CoE nicht (mehr) kennt, werden separat genannt und nicht gezählt.

**Nutzung:** „ungenutzt“ heißt: seit **„Monate ohne Nutzung“** (Einstellung, Standard 8) wurden weder die Solution noch ihre Apps/Flows geändert,
keine ihrer Apps gestartet und keiner ihrer Flows ist gelaufen (laut **„Flow Last Run On“**, siehe unten). **„Nutzung unklar“** (nicht auswählbar),
wenn ein Flow eingeschaltet ist und seine Läufe nicht sicher prüfbar sind, das CoE keine App-Starts erfasst, der Audit-Log-Abgleich veraltet ist (jüngster erfasster App-Start älter als 14 Tage), App-Starts erst seit kürzerer Zeit als der Frist erfasst werden oder
eine verwaltete Solution laut CoE keine Apps/Flows enthält. Bei Model-driven Apps (das CoE erfasst ihre Starts nicht) prüft die Live-Vorschau über
ihre Tabellen. Die CoE-Daten können bis zu ~7 Tage alt sein. Unter den Kacheln steht **„Nutzung unklar“ nach Grund** (Inhalt nicht lesbar, Flow
eingeschaltet und Spalte „Flow Last Run On“ fehlt bzw. nicht aktuell befüllt bzw. zu kurz lückenlos bzw. im Environment nicht befüllt, App-Starts
nicht bzw. zu kurz erfasst, verwaltet ohne Apps/Flows, kein Änderungsdatum) – so ist sichtbar, warum keine Solution als ungenutzt gilt.

**Flow-Läufe – Spalte „Flow Last Run On“ (seit 1.24.1):** Das CoE-Dataverse kennt die Läufe eines Flows nicht von sich aus. Befüllt euer Team in
der CoE-Tabelle **Flow** (`admin_flow`) die Spalte **„Flow Last Run On“** (`admin_flowlastrunon`, Datum und Uhrzeit), nutzt das Cockpit sie als
Nachweis: Ein Lauf innerhalb der Frist zählt als Nutzung („Flow „X“ gelaufen“, auch in „Zuletzt genutzt“), und ein **eingeschalteter** Flow, dessen
letzter erfasster Lauf vor der Frist liegt, macht die Solution nicht mehr automatisch „Nutzung unklar“. Weil die Spalte nur den letzten Lauf hält und
ein Ausfall der Befüllung sonst wie „nicht gelaufen“ aussähe, gilt das nur, wenn alles Folgende erfüllt ist (eine Handvoll Abfragen beim Laden, nur
wenn eingeschaltete Flows vorkommen; sonst „Nutzung unklar“ mit dem Grund in der Aufschlüsselung):
- Spalte vorhanden (sonst „Spalte „Flow Last Run On“ fehlt im CoE“).
- **Tenant aktuell:** jüngster Wert höchstens **14 Tage** alt (sonst Hinweis „„Flow Last Run On“ veraltet …“).
- **Lückenlos befüllt:** gleiche Abschnittsprüfung wie bei den App-Starts (7 bzw. 30 Tage), tenantweit; bei einer Lücke gilt die Befüllung erst ab
  danach. Reicht das nicht über die Frist zurück → „Flow-Läufe zu kurz lückenlos erfasst“.
- **Environment aktuell:** der jüngste Wert im Environment des Flows ist höchstens **14 Tage** alt (sonst „„Flow Last Run On“ im Environment nicht
  aktuell befüllt“ – typisch, wenn eure Befüllung ein Environment nicht mehr erreicht, z. B. fehlende Rechte des Dienstkontos).
- **Wert beim Flow selbst:** Ein **leerer** Wert ist kein Beleg (nicht erfasst oder nie gelaufen) → „„Flow Last Run On“ für den Flow leer“.
- **Werte in der Zukunft** (fehlerhafte Befüllung) zählen für „aktuell“ nicht (Abfragen nur bis morgen).
- In der Zeile steht dann der Hinweis „Eingeschaltet: Flow „X“ – laut „Flow Last Run On“ seit … nicht gelaufen (zuletzt …)“.

**Grenze:** Ein früherer, inzwischen behobener Ausfall der Befüllung **nur in einem Environment** ist aus der Spalte nicht erkennbar (die Lückenprüfung
läuft tenantweit). Deshalb liest die **Live-Vorschau** vor dem Löschen zusätzlich den **Laufverlauf im Environment** (siehe „Gesperrt“ unten) – die
Befüllung bitte trotzdem überwachen.

**Inhalt laut CoE (seit 1.24.1):** Apps und Flows je Solution kommen über die N:N-Beziehungen des CoE. Dataverse liefert diese bei Abfragen mehrerer
Datensätze oft nur teilweise oder leer und daneben einen Folgelink (`<Beziehung>@odata.nextLink`). Das Cockpit folgt diesem Link (nur zum selben
Host, bis 5.000 Apps bzw. Flows je Solution). Bis 1.24.0 galt jede solche Solution als „Nutzung unklar“ (Inhalt nicht vollständig gelesen) – deshalb
konnte „Seit > 8 Monaten ungenutzt“ 0 zeigen. Nur wenn eine Folgeseite nicht lesbar ist, bleibt die Solution „Nutzung unklar“.

**Audit-Log-Lücke:** Beim Laden prüft das Cockpit, ob das CoE durchgehend App-Starts erfasst hat – vom ältesten erfassten Start (höchstens 60 Monate
zurück) bis heute − 2 Tage, für die **jüngsten 24 Monate in Abschnitten zu 7 Tagen**, davor zu 30 Tagen (bis zu rund 140 kleine Abfragen gegen das
CoE-Dataverse, 8 gleichzeitig, einmal je Laden). Ein Abschnitt ohne einen einzigen erfassten Start gilt als Lücke (z. B. Audit-Log-Flow ausgefallen):
Hinweis „Audit-Log-Lücke: zwischen … und … keine App-Starts erfasst – App-Starts gelten erst ab … als lückenlos“. Solutions mit Apps, deren Frist in
diese Zeit reicht, sind dann „Nutzung unklar“ und auch in der Live-Vorschau gesperrt. **Grenze:** Erkannt wird ein Ausfall, der
mindestens einen ganzen Abschnitt leer lässt – in den jüngsten 24 Monaten also Ausfälle unter etwa zwei Wochen nicht sicher, davor unter etwa zwei
Monaten; die letzten zwei Tage werden nicht geprüft. In sehr kleinen Tenants kann eine ruhige Woche als Lücke erscheinen – das macht Solutions mit Apps nur „Nutzung unklar“, gelöscht wird
dadurch nie etwas.

**Kacheln:** Die Nutzungs-Kacheln zählen nur bearbeitbare Solutions. Gesperrte (z. B. Dienstprinzipal, keine Dataverse-Adresse) stehen in einer eigenen
Zeile „n nicht bearbeitbar (…)“ mit „anzeigen“. Konnte die Environment-Liste nicht gelesen werden, lautet der Grund „Environments konnten nicht gelesen
werden – bitte neu laden.“

**Gesamt löschen (max. 25 je Lauf):**
1. **Live-Vorschau** je Solution im Ziel-Environment (mit der eigenen Anmeldung, als **Systemadministrator** – fehlt die Rolle, hilft „Mich als
   Systemadministrator hinzufügen“; solange das läuft, ist „Löschen“ gesperrt): „wird gelöscht“ (mit Anzahl der Datensätze), „bleibt“ und
   **„gesperrt“** mit Gründen. Im Zweifel wird nicht gelöscht:
   - **Ersteller live geprüft:** gesperrt, wenn er im Environment noch aktiv ist, ein Anwendungsbenutzer, SYSTEM/INTEGRATION oder nicht lesbar ist –
     auch dann, wenn laut CoE nur der eingetragene Besitzer ungültig ist („Ersteller ist im Environment noch aktiv: … – bitte als Besitzer eintragen“).
   - **Bleibt:** Komponenten, die auch in einer anderen Solution liegen (auch der „Common Data Services Default Solution“), nur angepasste/verwaltete,
     reine Verweise (z. B. Tabelle Konto) – und **alles, was zu einer bleibenden Tabelle gehört** (Spalten, Formulare, Ansichten, Schlüssel, auch an
     Systemtabellen), sowie der Wert einer bleibenden Umgebungsvariable.
   - **Gesperrt** u. a.: **Flow eingeschaltet** und
     (a) laut **„Flow Last Run On“** (für den Flow und den jüngsten Wert im Environment **live im CoE nachgelesen**) innerhalb der Frist gelaufen
     bzw. nicht belegbar (Spalte fehlt/veraltet/Lücke, im Environment nicht aktuell befüllt, Wert leer, Flow im CoE für dieses Environment nicht
     erfasst, mehrfach erfasst oder als gelöscht markiert, Abfrage fehlgeschlagen; zugeordnet über `admin_workflowentityid` = Dataverse-ID des
     Flows oder `admin_flowid` = Dataverse-ID, ältere CoE-Versionen ohne diese Spalte nur über `admin_flowid`), oder
     (b) laut **Ausführungsverlauf in Power Automate** (Admin-Schnittstelle `…/scopes/admin/environments/{env}/flows/{flow}/runs`, Flow-ID aus
     `admin_flowid`; laut Microsoft transaktional, 28–30 Tage, enthält auch **laufende bzw. wartende Läufe**, z. B. auf eine Genehmigung) im
     Zeitraum gelaufen, gerade laufend oder nicht lesbar – eine leere Antwort allein gilt nicht als Beleg (nicht nachgewiesen, dass die
     Admin-Schnittstelle alle Läufe liefert), deshalb zusätzlich (c), oder
     (c) laut **Laufverlauf im Environment** (Dataverse-Tabelle **„Flow Run“**, `flowruns`, nur Solution-Flows; Aufbewahrung laut Organisation
     `flowruntimetoliveinseconds`, Standard 28 Tage) im Zeitraum gelaufen – ebenso gesperrt, wenn der Laufverlauf nicht lesbar oder abgeschaltet
     ist (Aufbewahrung 0 bzw. unbekannt) oder nicht bis vor den jüngsten „Flow Last Run On“ des Environments zurückreicht, sonst wäre die Zeit
     dazwischen unbelegt. Geprüft wird das laut Aufbewahrung, **unverändert seit diesem Tag** (die Aufbewahrung gilt je Lauf ab seiner Erfassung;
     war sie zwischendurch 0 oder kürzer, fehlen Läufe – deshalb sperrt jede Änderung der Einstellungen des Environments seit diesem Tag, erkennbar am
     Änderungsdatum der Organisationseinstellungen, auch wenn eine andere Einstellung geändert wurde) **und tatsächlich** (ein vor diesem Tag
     geschriebener Lauf ist noch vorhanden; lange Läufe werden erst am Ende geschrieben). In einem Environment ohne ältere Solution-Flow-Läufe sperrt
     das im Zweifel. Meldet die Tabelle **„Flow Event“** seit diesem Tag eine unvollständige Erfassung (z. B. `ElasticTableNoRoleForUser` – ein
     Flow-Besitzer hat kein Leserecht auf „Flow Run“, dann speichert Microsoft seine Läufe nicht; hohe Last, Speicher voll, Aufbewahrung 0) oder
     ist sie nicht lesbar → gesperrt. **Grenze:** Microsoft schreibt „Flow Run“ nicht verlustfrei, und fehlende „Flow Event“-Meldungen beweisen keine
     Vollständigkeit – deshalb müssen alle drei Quellen (a)–(c) passen.
     Ist er nachweislich nicht gelaufen, steht er als Warnung in der Vorschau und wird beim Löschen zuerst ausgeschaltet (nicht verwaltet; bei
     verwalteten entfernt ihn die Deinstallation). Scheitert danach das Löschen, sagt das Ergebnis „… ist jetzt ausgeschaltet, aber nicht
     gelöscht“ (eine neue Live-Vorschau sperrt ihn wegen dieser Änderung – im Environment manuell löschen oder wieder einschalten); Daten kürzlich geändert, wird von außen verwendet, Beziehung legt eine Nachschlagespalte an einer bleibenden
     Tabelle an, **Sicherheitsrolle Benutzern/Teams zugewiesen** (auch Kopien in Geschäftsbereichen), Model-driven App arbeitet auf einer bleibenden
     Tabelle, Patch/Upgrade, über 300 Komponenten, Komponenten ohne prüfbare Nutzung (Plug-ins, Copilot-Agenten, eigene Connectors, Power Pages,
     KI-Modelle …) – **auch bei verwalteten Solutions**, **ausführbare Webressourcen** (HTML, JavaScript, XML, XAP, XSL, RESX – ihre Nutzung über
     Menüband, Skripte oder Links ist nicht prüfbar; Bilder/CSS/SVG/ICO werden mitgelöscht), Webressource ohne lesbare Art, Anzahl der Datensätze nicht
     ermittelbar (veraltete Zählung wird live nachgezählt – nie „mind. 1“).
   - **Nur verwaltete Solutions (Deinstallation) zusätzlich gesperrt:** benutzerdefinierte N:N-Beziehungen, bei denen nicht beide Tabellen mitgehen
     (Zuordnungen gingen verloren), 1:N-Beziehungen mit Nachschlagespalte an einer bleibenden Tabelle, wenn die Spalte nicht selbst geprüft wird,
     Alternativschlüssel an bleibenden Tabellen (Upsert durch Integrationen). Systembeziehungen bleiben.
2. **Datenverlust bestätigen:** Gehen Daten verloren (Tabellen oder Spalten mit Datensätzen – bei verwalteten Solutions auch eigene Spalten an
   bleibenden Tabellen), muss das **je Solution mit einem eigenen Häkchen** bestätigt werden (Hinweis: lesende Nutzung durch Power BI, Integrationen
   oder Apps außerhalb von Solutions kann das Cockpit nicht prüfen). Ohne Häkchen wird die Solution übersprungen; die Bestätigung steht im Protokoll.
   Die Einträge stehen in fester Reihenfolge (Tabellen vor Spalten).
3. Grund (mind. 5 Zeichen) und „LÖSCHEN“ → Start; „Stopp“ hält nach der laufenden Solution an. Jede neue (auch Teil-)Vorschau, etwa nach „Mich als
   Systemadministrator hinzufügen“, leert das LÖSCHEN-Feld. Sind alle gewählten Solutions bereits gelöscht, heißt der Knopf „CoE nachziehen (n)“
   (ohne „LÖSCHEN“).
4. **Verwaltete** Solutions entfernt Microsofts Deinstallation (`UninstallSolutionAsync`, das Cockpit wartet bis zu 30 Minuten auf das Ergebnis).
   **Nicht verwaltete:** Das Cockpit löscht den eigenen Inhalt (Flows, Apps, Tabellen samt Daten, Spalten eigener Tabellen, Umgebungsvariablen,
   Verbindungsreferenzen …) **in der Reihenfolge der Abhängigkeiten** und **zuletzt die Solution**. Hat sich eine Solution seit der Vorschau geändert
   (auch die Zahl der Datensätze), wird sie nicht gelöscht. Lehnt Microsoft einen Schritt ab, hält das Cockpit an und nennt den Grund – „Ein erneuter
   Start kann mit dem Rest fortsetzen“ steht nur bei vorübergehenden Fehlern (Drosselung, Serverfehler, Netzwerk, Dataverse zieht noch nach).
   **Umgebungsvariablen:** Schemaname, Standardwert und aktueller Wert werden **vor dem ersten Lösch- bzw. Deinstallationsschritt** in den
   Protokolleintrag geschrieben (Eintrag noch „In Arbeit“, Ergebnis „Wird ausgeführt … Umgebungsvariablen (Werte vor dem Löschen): …“) – bricht der Lauf
   danach ab (Fenster geschlossen, Absturz), sind die Werte trotzdem gesichert. Scheitert dieses Vorab-Schreiben, wird trotzdem gelöscht, und das
   Ergebnis sagt es. Typ „Geheimnis“ ohne Wert; nicht lesbare Werte → Hinweis „Werte nicht lesbar (…)“, kein Abbruch. Hinweis: Wer die Liste „CoE
   Cockpit Aktionen“ lesen darf, sieht diese (nicht geheimen) Werte.
   **Anzeige und Protokoll:** Die Ergebnisliste im Dialog zeigt den vollständigen Text (Umgebungsvariablen alle, je Wert bis 200 Zeichen) und lässt sich
   mit **„Ergebnisse als CSV“** speichern – **vor dem Schließen** sichern: Danach lädt die Tabelle neu, und erfolgreich gelöschte Solutions stehen nicht
   mehr darin (Tooltip und CSV der Tabelle zeigen das Ergebnis nur für Solutions, die in der Liste bleiben, z. B. nach einem Fehler). Das
   Protokoll (Spalte „Result“, höchstens 4.000 Zeichen) ist nach Wichtigkeit gefüllt: Status bzw. Ursache, Hinweis zum erneuten Start und „Noch
   vorhanden“, dann „Datenverlust bestätigt“, dann die Umgebungsvariablen (höchstens 2.400 Zeichen – Werte stufenweise auf 200, 60, 30 Zeichen
   gekürzt, reicht das nicht, die übrigen nur mit Schemanamen unter „weitere ohne Wert (Text zu lang)“), danach Verbindungen, CoE-Hinweis, „Bleibt“
   und zuletzt „Gelöscht“ (bei Bedarf „… und n weitere“). Fehlermeldungen (auch die der Verbindungen) stehen im Protokoll einzeilig, ohne HTML,
   höchstens 300 Zeichen.
5. **Verbindungen** der gelöschten Verbindungsreferenzen werden danach frisch geprüft und nur gelöscht, wenn sie nirgends sonst verwendet werden
   (sonst „Verbindung behalten: … (Grund)“ im Ergebnis). Bricht das Löschen einer nicht verwalteten Solution ab, gilt das ebenso für Verbindungen, deren
   Verbindungsreferenzen schon gelöscht sind (Grund im Protokoll: „… der teilweise gelöschten Solution“). Scheitert die Deinstallation einer verwalteten
   Solution, werden keine Verbindungen angefasst.
6. Das Cockpit markiert die Solution im CoE als gelöscht (ohne CoE-Schreibrechte holt das der nächste CoE-Lauf nach), lädt die Solutions-Tabelle
   neu und protokolliert alles in „CoE Cockpit Aktionen“ (Code `solpurge`, Verbindungen `conndelete`).
7. **E-Mail an dich** (ab 1.25.0, Flow ab 1.4.0.0): Wurde eine Solution der Auswahl **nicht gelöscht** (gesperrt – z. B. weil eine Komponente
   noch verwendet wird –, Rolle fehlt, nicht prüfbar, abgelehnt, Fehler, Datenverlust nicht bestätigt, Lauf vorher angehalten) oder blieben bei einer
   gelöschten **Komponenten erhalten** (auch in anderen Solutions, Verweise auf System- bzw. verwaltete Komponenten, Teile von Tabellen, die bleiben), legt das
   Cockpit nach dem Lauf **einen** Auftrag „E-Mail-Benachrichtigung“ (`mailnotice`) an. Der Flow schickt ihn an die Person, die gelöscht hat –
   Betreff z. B. „CoE Cockpit: 2 Solutions nicht gelöscht, bei 1 blieben Komponenten erhalten“, Text: Zeitpunkt, Begründung und je Solution mit
   Environment und allen Gründen die Abschnitte „NICHT GELÖSCHT“ (dieser Lauf hat nichts daran gelöscht oder geändert), „NICHT VOLLSTÄNDIG GELÖSCHT“ (das Löschen bzw. die
   Deinstallation hatte begonnen und scheiterte – ein Teil kann schon gelöscht sein, bitte im Environment prüfen) und „GELÖSCHT, ABER KOMPONENTEN
   BLIEBEN ERHALTEN“ (je Solution höchstens 1.500 Zeichen bzw. 25 Komponenten, bei vielen Solutions entsprechend weniger, insgesamt 20.000 Zeichen).
   War eine Solution beim Löschen schon von anderer Seite gelöscht, meldet die E-Mail sie nicht. Wurde alles gelöscht und blieb nichts erhalten,
   kommt keine E-Mail. Nicht ausgeführte Solutions der Auswahl stehen mit Grund auch in der Ergebnisliste des Dialogs (und in „Ergebnisse als CSV“).
   Wird gar nicht gestartet (nichts löschbar), gibt es keinen Lauf und keine E-Mail – die Gründe stehen dann in der Vorschau. Die Regel selbst bleibt:
   Komponenten, die noch verwendet werden, sperren die ganze Solution; Komponenten, die auch zu einer anderen Solution gehören, bleiben erhalten.

**Nicht umkehrbar:** Gelöschte Tabellendaten lassen sich nur über eine Wiederherstellung des Environments (Backup) zurückholen.

## DLP-Auswirkungsanalyse

Nachbau der CoE-App **„Data Policy Impact Analysis“** (DLP Editor V2) im Cockpit – mit denselben Datenquellen:

| Was | Woher |
|---|---|
| Angewendete Richtlinien | **live** über die Admin-Schnittstelle `api.bap.microsoft.com/providers/PowerPlatform.Governance/v2/policies` – dieselbe wie der Connector „Power Platform for Admins V2“ (den auch die CoE-App nutzt) und die PowerShell-Befehle `Get-/New-/Set-/Remove-DlpPolicy`. Token für **PowerApps Service – User**. |
| Ohne aktive Rolle | Richtlinien aus der CoE-Tabelle **„DLP Policy“** (Stand letzter Sync; Environments und blockierte/Business-Connectors aus den N:N-Beziehungen, Standardgruppe dort nicht erfasst) – nur die Liste; Bearbeiten, Kopieren, Neue Richtlinie und Löschen sind ausgeblendet. |
| Connectors | CoE-Tabelle **„Connector“** (ohne Custom Connectors – die regelt Microsoft über URL-Muster im Admin Center) |
| Auswirkung | CoE-Felder **„App Connections“ / „Flow Connections“** der Apps und Flows in den Environments, für die die Richtlinie gilt (bis 50.000 je Typ) |
| Entwürfe | CoE-Tabelle **„Data Policy Drafts“** – dieselben Entwürfe wie in der CoE-App |
| Aufgabenliste | CoE-Tabelle **„DLP Impact Analysis“** – Einträge wie der CoE-Flow „DLP Editor \| Parse impacted resources“; Entscheidung, Status und Benachrichtigung der Maker weiter in der CoE-App |

**Auswirkung:** Betroffen ist eine App bzw. ein Flow, der einen **blockierten** Connector nutzt oder **Business- und Non-Business-Connectors mischt**
(Connectors ohne Zuordnung zählen zur Standardgruppe). Beim Bearbeiten einer bestehenden Richtlinie zeigt das Cockpit zusätzlich, was **neu** betroffen wäre
und was schon mit der bisherigen Richtlinie gegen sie verstößt. Grundlage ist der letzte CoE-Sync.

**Sichtbarkeit:** Bearbeiten/Analysieren, Kopieren, Neue Richtlinie, Löschen und alle Speichern-Schaltflächen sehen nur Mitglieder der SharePoint-Gruppe
mit **aktiver** Rolle „Power Platform Administrator“ (wie bei allen Aktionen). Alle anderen sehen nur die Liste der Richtlinien, die Entwürfe und die
Aufgabenliste sowie „Im Admin Center öffnen“.

**Speichern im Tenant** (mit Pflicht-Begründung und Eintrag im Aktionsprotokoll):
- **Änderungen übernehmen**: liest die Richtlinie unmittelbar vorher neu; hat sie inzwischen jemand anderes geändert, wird **nicht** gespeichert
  (Status „Abgelehnt“). Zurückgeschrieben wird die **vollständige** Richtlinie – Aktions- und Endpunkt-Regeln bleiben unverändert.
- **Als neue Richtlinie anlegen**: nach „Kopieren“ oder „Neue Richtlinie“ bzw. aus einem Entwurf.
- **Löschen**: nur nach Eingabe des Richtliniennamens. Entwürfe löschen ändert nichts im Tenant.
- Connectors, die Microsoft nicht blockieren lässt (z. B. SharePoint, Office 365 Outlook, Teams, Dataverse), lassen sich nicht nach „Blockiert“ verschieben.

Die DLP-Schnittstelle ist – wie die Power-Apps-/Power-Automate-Admin-Aufrufe der übrigen Aktionen – nicht als eigene REST-API dokumentiert,
sondern nur über den Connector und PowerShell. Geprüft: Sie erlaubt Aufrufe aus dem Browser (CORS, alle Methoden) und verlangt ein Token für
`https://service.powerapps.com/` – genau das, was „PowerApps Service – User“ freigibt. Ohne Admin-Rolle liefert sie „Zugriff verweigert“; dann zeigt das Cockpit den CoE-Stand.
Die Entwürfe und die Aufgabenliste brauchen Schreibrechte auf diese CoE-Tabellen (z. B. „Power Platform Admin SR“).

## Pipelines-Hosts

Übersicht über **alle** Power Platform Pipelines – nur lesen, mit den Rechten der angemeldeten Person. Nötig ist eine **Sicherheitsrolle im
Host-Environment** (z. B. „Systemadministrator“ oder „Deployment Pipeline Administrator“): Power-Platform-Admins bekommen den Systemadministrator
nicht mehr automatisch, sondern weisen ihn sich im Power Platform Admin Center beim Environment unter „Mitgliedschaft“ selbst zu (nach jeder
PIM-Aktivierung erneut). Ohne Rolle zählt der Host als „ohne Zugriff“, und „Betroffen ab Februar 2027“ weist auf das unvollständige Ergebnis hin.

- **Hosts finden:** Das Cockpit fragt jedes Environment mit Dataverse aus dem CoE nach der Tabelle „Deployment Environment“
  (`deploymentenvironments`, eine Zeile; Dataverse-for-Teams-Environments ohne API-Zugriff werden übersprungen). Wo Einträge stehen, ist ein
  Pipelines-Host. Welche Environments nicht geprüft werden konnten (ohne Zugriff bzw. nicht erreichbar), zeigt „Welche?“ – dort fehlen
  ggf. eigene Hosts (Sicherheitsrolle im Environment nötig). Das Ergebnis bleibt 24 Stunden im Browser (mit Environments ohne Zugriff 6 Stunden, mit nicht erreichbaren 1 Stunde; nicht
  gemerkt, wenn die Mehrheit den Zugriff verweigert);
  „Hosts neu suchen“ startet sie neu. Der Host aus den Webpart-Einstellungen ist immer dabei.
  **Im Hintergrund:** Mit aktiver Adminrolle startet die Suche 15 Sekunden nach dem Laden des Cockpits von selbst (falls kein gültiges
  Ergebnis im Browser liegt) – „Pipelines-Hosts“ und „Betroffen ab Februar 2027“ zeigen die Daten dann sofort bzw. hängen sich an die
  laufende Suche an (nie zwei Suchen gleichzeitig). Ein Environment, das nicht innerhalb von 45 Sekunden antwortet, zählt als
  „nicht erreichbar“ und hält die Suche nicht auf.
- **Daten je Host** (Microsoft Learn „Pipeline table reference“): Pipelines (`deploymentpipeline`), Phasen mit Ziel und Vorgänger
  (`deploymentstage`), Environments mit Rolle, Environment-ID, Prüfstatus und Fehlermeldung (`deploymentenvironment`), die letzten
  1.000 Bereitstellungen (`deploymentstagerun`). Die Entwicklungs-Environments je Pipeline kommen aus der N:N-Beziehung Pipeline ↔ Environment
  (Name aus den Metadaten, per `$expand`); ist sie nicht lesbar, leitet das Cockpit sie aus den Bereitstellungen ab.
- **Managed-Status** der Environments aus dem CoE („Governance Protection Level“). Ziel-Environments müssen Managed sein.
- **Platform host:** Persönliche Pipelines der Maker liegen in einem von Microsoft verwalteten Host. Er ist ein Dataverse wie die eigenen Hosts
  (dieselben Pipelines-Tabellen), steht aber in keiner Environment-Liste – die Suche findet ihn deshalb nicht. Seine Adresse in den
  Webpart-Einstellungen eintragen (Abschnitt **ALM-Pipelines → „Platform host (persönliche Pipelines) – Dataverse-URL“**, auch im
  SharePoint-Eigenschaftenbereich). Adresse finden: Power Platform Admin Center → *Deployment* → *Pipelines* → **F12** → *Netzwerk* →
  Liste leeren, **dann** im Host-Feld „Platform host“ wählen → die neu erscheinende Anfrage `deploymentpipelines` → der Teil
  `https://org….crm4.dynamics.com` (beim Öffnen der Seite lädt das Admin Center zuerst einen anderen Host – dessen Adresse ist die falsche).
  Gehört die eingetragene Adresse zu einem Environment aus dem CoE, ist es ein eigener Host: Das Cockpit benennt ihn dann nicht um, sondern
  weist auf die falsche Adresse hin. Dann zeigt „Pipelines-Hosts“
  die persönlichen Pipelines (Kachel „Platform host“), und **„Betroffen ab Februar 2027“** zählt ihre Ziel-Environments als „bleibt Managed“.
  Lesen dürfen ihn Tenant-Administratoren (Rolle „Power Platform Administrator“ aktiv). Ohne Adresse weist die Februar-Auswertung darauf hin,
  dass persönliche Pipelines fehlen. Microsoft dokumentiert diesen Weg nicht – das Admin Center liest den Platform host aber genauso.
- **Betroffen ab Februar 2027** nutzt dieselben Daten: Pipeline-Ziele bleiben Managed.

## Meine Rollen (PIM)

Jede Person sieht im Cockpit **nur die Entra-Rollen, für die sie in Privileged Identity Management berechtigt ist** (keine anderen Rollen des Tenants, keine dauerhaften Zuweisungen), und kann sie aktivieren und vorzeitig beenden –
live über Microsoft Graph (`/roleManagement/directory`):

| Was | Schnittstelle |
|---|---|
| Berechtigte Rollen | `GET roleEligibilityScheduleInstances/filterByCurrentUser(on='principal')` |
| Aktive Rollen | `GET roleAssignmentScheduleInstances/filterByCurrentUser(on='principal')` |
| Ausstehende Anfragen | `GET roleAssignmentScheduleRequests/filterByCurrentUser(on='principal')` (Status „PendingApproval“) |
| Regeln der Rolle | `GET /policies/roleManagementPolicyAssignments` (Dauer, Begründung, Ticket, MFA, Genehmigung, Authentifizierungskontext) |
| Aktivieren / Beenden | `POST roleAssignmentScheduleRequests` mit `selfActivate` bzw. `selfDeactivate` – immer für die angemeldete Person |

- **Nur Selbst-Aktionen:** Das Cockpit schickt ausschließlich `selfActivate`/`selfDeactivate` mit der eigenen Objekt-ID. Rollen für andere
  zuweisen oder Berechtigungen ändern kann man darüber nicht. Microsoft prüft jede Anfrage gegen die Regeln der Rolle und protokolliert sie
  im **Entra-Audit-Log** (keine zusätzliche SharePoint-Liste).
- **MFA:** Verlangt die Rolle MFA, klappt die Aktivierung, wenn die SharePoint-Sitzung mit MFA angemeldet wurde; sonst meldet das Cockpit das
  und verweist aufs PIM-Portal. Rollen mit **Authentifizierungskontext** (Conditional Access) und Berechtigungen **über Gruppen** (PIM für
  Gruppen) gehen nur im PIM-Portal.
- **Neu anmelden?** Normalerweise nicht. Laut Microsoft legt PIM die aktive Zuweisung innerhalb von Sekunden an; Anwendungen, die sich den
  alten Stand gemerkt haben, sehen sie aber evtl. erst später – „bei manchen Anwendungen hilft Ab- und wieder Anmelden“
  ([Microsoft Learn](https://learn.microsoft.com/entra/id-governance/privileged-identity-management/pim-how-to-activate-role)). Das Cockpit
  holt deshalb nach dem Aktivieren selbst frische Tokens (nach 20 s, 1 Min., 2 Min.; „Erneut prüfen“ jederzeit). Neu anmelden muss man nur,
  wenn das Abzeichen nach einigen Minuten noch nicht grün ist oder die Rolle MFA verlangt und die Sitzung ohne MFA angemeldet wurde.
- Eine gerade aktivierte Rolle lässt sich laut Microsoft erst nach 5 Minuten wieder beenden.
- **Berechtigungen** (Skript `-Pim`): Microsoft Graph `RoleEligibilitySchedule.Read.Directory`, `RoleAssignmentSchedule.ReadWrite.Directory`,
  `RoleManagementPolicy.Read.Directory`. **Achtung:** Wie alle SPFx-Berechtigungen gilt `RoleAssignmentSchedule.ReadWrite.Directory` für
  **alle** Webparts im Tenant. Eine normale Person kann damit nur eigene berechtigte Rollen aktivieren; ein Webpart, das ein Administrator für
  privilegierte Rollen öffnet, könnte damit aber in dessen Namen Rollen zuweisen. Deshalb nur vertrauenswürdige Lösungen im App-Katalog zulassen.
  Ausschalten: Webpart-Einstellungen → Ansichten → „Meine Rollen (PIM)“.
- „Vorzeitig beenden“ gibt es nur für Rollen, die du selbst über PIM aktiviert hast (nicht für befristete Zuweisungen oder Rollen über Gruppen).

## Copilot-Credits und Abrechnungspläne (live)

Diese beiden Ansichten (Navigation → **Lizenzen & Kapazität**) brauchen weder CoE noch Dataverse. Sie lesen mit den Rechten des
angemeldeten Benutzers direkt aus der **Power Platform API** (`https://api.powerplatform.com`, Bereich Licensing):

| Abfrage | Zweck |
|---|---|
| `GET /licensing/entitlements/MCSMessages` | Tenant-Summen: gekauft, zugewiesen, verbraucht, Pay-as-you-go |
| `GET /licensing/tenantCapacity/currencyReports` | Rückfall für gekauft/zugewiesen |
| `GET /licensing/allocationsByEnvironment` | Zuweisungen je Environment inkl. „Aus der Tenant-Kapazität ziehen“ |
| `GET /licensing/entitlements/MCSMessages/resources` | Verbrauch im laufenden Monat (findet Environments ohne Zuweisung) |
| `GET /licensing/environments/{id}/entitlements` | Details je Environment: Zuweisung, Verbrauch, Status, Pay-as-you-go, Typ, Managed |
| `GET /licensing/billingPolicies` + `/{id}/environments` | Abrechnungspläne und verknüpfte Environments |
| `GET /environmentmanagement/environments` | Namen aller Environments („Alle Environments prüfen“) |

**Voraussetzungen**
1. Freigabe der Power Platform API für SharePoint-Webparts: Anforderungen unter „API-Zugriff“ genehmigen oder
   `.\scripts\Grant-CoeCockpitPermissions.ps1 -PowerPlatformApi` ausführen (legt bei Bedarf auch den Dienstprinzipal „Power Platform API“ an).
2. Wer die Ansicht öffnet, braucht die **aktive** Rolle **Power Platform Administrator** (oder Globaler Administrator) – bei PIM vorher aktivieren,
   danach die Seite neu laden (Tokens werden bis zu einer Stunde zwischengespeichert; notfalls ab- und wieder anmelden).

Fehlt eines davon, zeigt das Cockpit statt der Daten einen klaren Hinweis (mit Link zur PIM-Aktivierung). Ein- und ausblenden lassen sich
die Ansichten in den Webpart-Eigenschaften unter „Lizenzen & Kapazität (live)“.

### Speicheranalyse je Environment (ab 1.26.0)

In „Dataverse-Speicher“ hat jedes Environment mit Dataverse den Knopf **„Analysieren“**. Das Panel ermittelt **live im Dataverse des
Environments** (mit den Rechten der angemeldeten Person), was den Speicher belegt:

| Bereich | Wie ermittelt |
|---|---|
| Datenbank: Tabellen nach Datensätzen | `EntityDefinitions` (ohne private und virtuelle Tabellen), dann `RetrieveTotalRecordCount` in Gruppen zu 40 Tabellen, 4 gleichzeitig |
| Datei: Notizen-Anhänge, E-Mail-Anhänge, Datei-/Bildspalten | Summe der Dateigrößen per `$apply=aggregate(... with sum)` auf `annotations`, `activitymimeattachments`, `fileattachments` |
| Größte Notizen-Anhänge | `annotations` nach `filesize` absteigend, Top 10 |
| Log: Überwachung, Plug-in-Ablaufverfolgung | Anzahl aus der Zählung; Überwachung je Tabelle per `groupby` |

- **Näherung, ausdrücklich:** Microsoft gibt die Größe je Tabelle in MB über keine Schnittstelle heraus (nur in der Oberfläche des Admin
  Centers). Die Zeilenzahl ist eine Momentaufnahme von Microsoft (bis zu 24 h alt) und ein Näherungswert für den Datenbank-Anteil – breite
  Tabellen brauchen je Zeile mehr Platz. Das Panel verlinkt das Environment im Admin Center für die exakten MB.
- **Aufräum-Hinweise** bei bekannten Systemtabellen (Systemaufträge, Prozessprotokolle, Importe, Flow-Ausführungen, Überwachung,
  Plug-in-Ablaufverfolgung …) – das Cockpit löscht nichts, es zeigt nur, wo es sich lohnt.
- **Grenzen:** Dataverse summiert bzw. gruppiert höchstens 50.000 Einträge. Darüber zeigt das Panel die Anzahl und einen Hinweis statt der
  Größe. Tabellen ohne Zählung werden einzeln abgetrennt und als „nicht zählbar“ genannt; die übrigen werden trotzdem gezählt.
- **Rechte:** Die Analyse braucht im Environment Leserechte auf alle Tabellen – praktisch die Rolle „Systemadministrator“. Fehlt sie, bietet
  das Panel **„Mich als Systemadministrator hinzufügen“** an (Aktion `envselfadmin`, protokolliert, nur für Gruppenmitglieder mit aktiver
  Rolle „Power Platform Administrator“) und startet die Analyse danach neu.
  **Ab 1.26.1:** Auch Systemadministratoren fehlt auf einzelne Systemtabellen das Leserecht – das ließ früher die ganze 40er-Gruppe und damit
  die Analyse scheitern. Jetzt werden gesperrte Gruppen erst gemerkt; dann prüft das Cockpit die eigene Rolle (`WhoAmI`, eigene Rollen und
  Team-Rollen, Vorlage „Systemadministrator“). Mit der Rolle werden die Gruppen halbiert, bis die gesperrte Tabelle allein steht
  („darfst du nicht lesen“), die übrigen werden gezählt. Ohne die Rolle – oder wenn sie nicht feststellbar und mehr als die Hälfte gesperrt
  ist – bleibt es bei „Kein Zugriff“ mit „Mich als Systemadministrator hinzufügen“, jetzt mit der Meldung von Dataverse.
- **Ergebnis** bleibt bis zum Neuladen der Seite erhalten („Erneut analysieren“ fragt neu ab); „Tabellen als CSV“ exportiert alle Tabellen.
- Keine neue Berechtigung nötig (Dataverse-Zugriff „user_impersonation“ ist schon genehmigt).

### Copilot-Credits zuweisen (ab 1.26.0)

In „Copilot-Credits“ hat jede Zeile den Knopf **„Ändern“** (Spalte „Zuweisung“). Der Dialog liest die Zuweisung des Environments und die
freie Menge im Tenant **live** bei Microsoft, dann gibst du die neue **manuelle Zuweisung** (ganze Zahl, Tausenderpunkte erlaubt) und
„Aus der verfügbaren Tenant-Kapazität ziehen“ an. Ohne Admin Center.

| Schritt | Aufruf |
|---|---|
| Zuweisung lesen | `GET /licensing/allocationsByEnvironment/{environmentId}` (404 → aus `GET /licensing/allocationsByEnvironment` suchen; fehlt es dort: 0) |
| Freie Menge prüfen | `GET /licensing/tenantCapacity/currencyReports` (gekauft − zugewiesen) |
| Ändern | `PATCH /licensing/allocationsByEnvironment` mit `{ environmentId, currencyAllocations: [...] }` |
| Kontrolle | erneut lesen (bis zu dreimal mit kurzer Pause) |

- **Nichts geht verloren:** Microsoft ersetzt mit dem PATCH die ganze Konfiguration des Environments. Das Cockpit schickt deshalb alle
  Währungen (z. B. AI-Builder-Credits) und Regeln (Alert, PayGo, Deny …) unverändert mit und ändert nur bei Copilot-Credits (`MCSMessages`)
  die Menge und – falls umgeschaltet – die Regel `TenantPool`. Automatisch zugewiesene Credits (`autoAllocated`) bleiben unberührt.
- **Kein Überschreiben fremder Änderungen:** Wurde die Zuweisung seit dem Öffnen des Dialogs geändert (Admin Center, zweite Person),
  lehnt das Cockpit ab und ändert nichts.
- **Prüfungen vorab:** ganze Zahl von 0 bis 100.000.000; mehr zuweisen nur bis „Noch zuweisbar“ (sonst gesperrt bzw. abgelehnt);
  Warnung, wenn die neue Menge unter dem bisherigen Verbrauch liegt (Agents laufen dann nur mit Tenant-Kapazität oder Pay-as-you-go weiter).
- **Regel der Umgebungsgruppe:** Ist „Aus der Tenant-Kapazität ziehen“ durch eine Umgebungsgruppe festgelegt (`TenantPoolLockedByPolicy`),
  erklärt das Cockpit das und ändert nichts.
- **Wer darf:** wie alle Aktionen – Mitglied der Gruppe „CoE Cockpit Admins“, aktive Rolle **Power Platform Administrator**, Aktionsliste
  eingerichtet. Sonst ist „Ändern“ gesperrt (mit Grund im Tooltip). Jede Änderung steht im **Aktionsprotokoll** (Aktion `creditalloc`,
  „alt → neu“, Grund, Ergebnis).
- **Neue Berechtigung:** Power Platform API **`Licensing.Allocations.ReadWrite`** (im Paket angefordert; im SharePoint Admin Center unter
  „API-Zugriff“ genehmigen oder `.\scripts\Grant-CoeCockpitPermissions.ps1 -Actions`). Fehlt sie, meldet das Cockpit genau das.

Weitere Überziehungsregeln (z. B. Warnschwellen) und das Verknüpfen von Abrechnungsplänen bleiben im Admin Center (Lizenzierung → Copilot Studio).

## Versandprotokoll (SharePoint-Liste)

Die Liste **„CoE Cockpit Benachrichtigungen“** legt das Cockpit beim ersten Vermerk selbst auf der Website an, auf der es eingebunden ist
(Spalten: Title = Environment, EnvironmentId, SentAt, SentBy, SentByEmail, Method, Recipients, Subject). Dafür braucht die Person beim
ersten Mal **Besitzer-Rechte** auf der Website; danach reichen **Bearbeiten-Rechte** auf der Liste. Es wird keine zusätzliche API-Berechtigung
benötigt (Zugriff mit den SharePoint-Rechten des angemeldeten Benutzers).

## Verlauf der Kennzahlen (SharePoint-Liste)

Ab 1.27.0 speichert die Übersicht **einmal täglich** (beim ersten vollständigen Laden des Tages, je Browser zusätzlich gesperrt) eine Momentaufnahme in der
Liste **„CoE Cockpit Kennzahlen“** auf der Website des Cockpits: Titel = Tag (`yyyy-mm-dd`), Zahlenspalten `Apps, Flows, Environments, Makers, Bots,
Connectors, DesktopFlows, PowerPages, OrphanApps, OrphanFlows, SuspendedFlows, UnusedApps, Guests, ConnErrors, DbUsedMb, FileUsedMb, LogUsedMb,
DbTotalMb, FileTotalMb, LogTotalMb` und `SnapshotBy`.

- Gezählt wird immer mit den **Standard-Definitionen** des Cockpits (Microsoft-Standard-Apps ausgeblendet) – unabhängig von eigenen Filtern einer
  Cockpit-Seite. So schreiben alle Seiten dieselbe Reihe.
- Gibt es den Tag schon, werden nur leere Felder ergänzt – nichts wird überschrieben (außer `ConnErrors` nach einem neuen Prüflauf). Fehlen Werte
  (z. B. Drosselung), versucht der Browser es an diesem Tag bis zu dreimal erneut.
- Fehlen der Liste Spalten (z. B. erstes Anlegen abgebrochen), ergänzt das Cockpit sie beim nächsten Speichern; bis dahin werden die vorhandenen gelesen.
- **Unvollständige Werte werden nicht gespeichert** (Zählgrenze erreicht, Abfrage fehlgeschlagen) – lieber eine Lücke als eine falsche 0. Lücken
  zeigt das Diagramm mit dem letzten bekannten Wert (im Tooltip „kein Wert, letzter Stand“); vor dem ersten gemessenen Tag wird nichts gezeichnet.
- **Speicher**: nur der Tenant-Verbrauch live aus der Power Platform API (wenn „Copilot-Credits“ eingeschaltet) – eine Messart, damit die Kurve
  nicht zwischen zwei Quellen springt. Ohne API bleibt Speicher leer.
- **Fehlerhafte Verbindungen** (`ConnErrors`) kommen dazu, sobald in „Verbindungen“ ein Prüflauf über **alle Environments** in dieser Sitzung
  abgeschlossen ist (nicht abgebrochen, keine älteren Ergebnisse aus dem Zwischenspeicher, höchstens 2 % „nicht prüfbar“).
- Die Liste legt das Cockpit beim ersten Speichern selbst an (dafür einmal **Besitzer-Rechte** auf der Website; danach reichen Bearbeiten-Rechte).
  Besucher ohne Schreibrecht sehen den Verlauf, speichern aber nichts (ohne Hinweis). Alternativ legt das Skript `Ensure-CoeCockpitLists.ps1` sie an.
- Abschaltbar: Webpart-Einstellungen → Ansichten → „Verlauf der Kennzahlen“.

## Bereiche außerhalb des CoE (Adminrolle)

Fast alles liest das Cockpit aus dem CoE-Environment. Zwei Bereiche liegen in anderen Environments und werden dort mit den
Rechten des angemeldeten Benutzers gelesen:

| Bereich | Environment | Benötigt |
|---|---|---|
| Default Environment → Solutions | Default Environment | Leserechte auf `solution` (z. B. Environment Maker) |
| Solution → Bots, Desktop Flows, Power Pages | Environment der Solution | Leserechte auf `solutioncomponents`, `workflows`, `bots`, `powerpagesites` (z. B. System Administrator) |
| ALM-Pipelines, Pipelines-Hosts | Pipelines-Host-Environment(s) | Leserechte auf die Pipelines-Tabellen (z. B. System Administrator, Deployment Pipeline Administrator; als Power Platform Administrator vorhanden) |

Power-Platform-Admins aktivieren dafür die Rolle **Power Platform-Administrator** (Entra PIM) und übernehmen – falls nötig –
im Power Platform Admin Center beim Environment unter *Mitgliedschaft* → *Mich hinzufügen* die Rolle System Administrator.
Das Cockpit prüft den Zugriff beim Start und zeigt vorab, welche Bereiche gerade nicht sichtbar sind.

## Default Environment – Hinweise

- Apps und Flows werden über die Umgebungs-Verknüpfung im CoE-Inventar gefiltert (`_admin_appenvironment_value` bzw. `_admin_flowenvironment_value`).
- Solutions werden direkt aus dem Dataverse des Default Environments gelesen (Tabelle `solution`, nur sichtbare Solutions).
  Dafür braucht der Benutzer dort Leserechte (z. B. Environment Maker). Hat das Default Environment keine Dataverse-Datenbank,
  zeigt das Webpart einen entsprechenden Hinweis.
- Die API-Berechtigung „Dynamics CRM“ gilt für alle Dataverse-Umgebungen – es ist keine zusätzliche Genehmigung nötig.

## Konfiguration

| Eigenschaft | Beschreibung |
|---|---|
| URL der CoE-Umgebung | Dataverse-URL der Umgebung mit dem CoE Starter Kit |
| Übersicht (Dashboard) als Startseite anzeigen | Übersicht ein-/ausblenden |
| Bereich „Default Environment“ anzeigen | Reiter ein-/ausblenden |
| Reiter „Betroffen ab 15.12.“ anzeigen | Reiter ein-/ausblenden |
| Ansicht „Sicherheit & Freigaben“ anzeigen | Ansicht ein-/ausblenden |
| Ansichten „Copilot-Credits“ und „Abrechnungspläne“ anzeigen | Live-Ansichten über die Power Platform API ein-/ausblenden |
| Ansicht „Verbindungen“ anzeigen | Inventar → „Verbindungen“ ein-/ausblenden (Standard: an) |
| Monate ohne Nutzung | 3, 6, **8** (Standard), 12, 18 oder 24 – Frist für „nicht mehr genutzt“ bei Verbindungen und Solutions ohne gültigen Besitzer |
| E-Mail-Vorlagen | Webpart-Einstellungen → „E-Mail & Vorlagen“ (Texte, Platzhalter, Vorschau; je Komponententyp optional) |
| E-Mail an Maker: Automatischen Versand anbieten | Schaltflächen „Direkt senden“ und „Automatisch senden“ (Microsoft Graph, Mail.Send) ein-/ausblenden |
| E-Mail an Maker: Anrede | Sie oder Du |
| E-Mail an Maker: Frist für die Rückmeldung | 7, 10, 14 oder 21 Tage (spätestens 3 Tage vor dem Stichtag; kurz davor der Tag vor dem Stichtag) |
| E-Mail an Maker: Link zur Microsoft-Information | Leer = offizielle Ankündigung: https://learn.microsoft.com/en-us/power-platform/important-changes-coming#deprecation-of-unmanaged-developer-environments-and-the-power-apps-developer-plan |
| E-Mail an Maker: Formular (optional) | z. B. Microsoft Forms; `{environment}` im Link wird durch den Namen ersetzt. Ohne Formular antworten die Maker per E-Mail. |
| E-Mail an Maker: CC / Grußzeile | z. B. Team-Postfach in CC, damit Rückmeldungen dort ankommen (wird auch als „Antwort an“ gesetzt) |
| Pipelines-Host-Environment | Auswahlliste mit allen Environments mit Dataverse aus dem CoE-Inventar; „Keine“ blendet die ALM-Pipelines aus |
| Spalte mit dem Managed-Status | Auswahlliste mit den Spalten der CoE-Environment-Tabelle. Standard: **automatisch erkennen** |
| Default Environment | Auswahlliste mit allen Umgebungen aus dem CoE-Inventar. Standard: **automatisch erkennen** (Umgebungstyp „Default“) |
| Tabellen | Über den Tabellen-Editor (Button im Eigenschaftenbereich oder „Tabellen verwalten“ im Bearbeitungsmodus) |
| Design | Webpart-Einstellungen → **„Design“** (siehe unten): Vorlagen (Standard „ÖBB Leitstand“), Farben & Kontrast, Logo, Kopf, Navigation, Tabellen, Form, Schrift |
| Titel / Untertitel | Überschrift des Webparts |
| Kennzahlen anzeigen | Kennzahlen-Leiste ein-/ausblenden |
| Zeilenhöhe | Kompakt 32, Standard 40 oder Komfortabel 44 px (jede Person kann in der Tabelle für sich umstellen) |
| Einträge pro Seite | 10, 25, 50 oder 100 |
| Maximale Anzahl geladener Einträge | 1.000 – 50.000 pro Tabelle (Standard 20.000) |

### Design (Vorlagen, Farben, Logo)

Webpart-Einstellungen (Bearbeitungsmodus) → **„Design“**. Änderungen sind sofort sichtbar und werden mit der Seite gespeichert
(„Erneut veröffentlichen“). Standard ist **„ÖBB Leitstand“** – auch für bestehende Seiten ohne gespeichertes Design.

**Grundidee „Leitstand“:** ein L-förmiger Rahmen in ÖBB-Nachtblau (Kopf + Seitenleiste), eine ruhige, kühle Arbeitsfläche und klare
Farbrollen, die sich nie mischen:
- **Markenfarbe** (ÖBB-Rot) nur als Signal: Wortmarke, aktive Stelle in der Navigation, Signallinie – nie Schaltfläche, nie Status.
- **Bedienfarbe** (Leitblau) für Links, Auswahl, Fokus und die Hauptschaltfläche.
- **Status** mit eigener Farbe **und Form** (● ok, ▲ Warnung, ◆ ernst, ⬢ kritisch, ⓘ Hinweis) und Text; mit „Nur Abweichungen farbig“
  bleiben normale Werte ruhig, nur Abweichungen werden zu farbigen Marken.

**Vorlagen** (alle danach frei änderbar; Logo, eigene Bilder und Begrüßung bleiben beim Wechsel erhalten):

| Vorlage | Charakter |
|---|---|
| **ÖBB Leitstand** (Standard) | Nachtblauer Rahmen, Gleisbild-Motiv im Kopf, dichte Tabellen (32 px), Kennzahlen als Leiste, „Lagebild“ auf der Übersicht |
| **ÖBB Leitstand Nacht** | wie Leitstand, dunkle Arbeitsfläche für lange Sitzungen |
| **ÖBB Corporate** | ruhig und hell: Rahmen im Kopf, helle Navigation, Kacheln mit Schatten, Begrüßung „Servus, {vorname}!“ |
| **ÖBB Analytics** | starke Übersicht mit Kennzahl-Banner und Kacheln, Hinweis-Punkte in der Navigation |
| **SharePoint-Standard** | Farben und Schrift aus dem Theme der Website, ohne Marke |
| Weitere Vorlagen | ÖBB Rot, ÖBB Banner, Nachtblau, Glas, Graphit, Petrol (ältere Vorlagen, bleiben für bestehende Seiten erhalten) |

**Einstellungen im Bereich „Design“:**
- **Farben & Kontrast:** Markenfarbe, Bedienfarbe (oder Farbe des SharePoint-Themes), Rahmenfarbe für Kopf und Navigation, Arbeitsfläche
  *Hell* (dunkle SharePoint-Abschnitte automatisch *Nacht*), *Nacht* oder *Wie SharePoint-Theme*. Alle Neutral-, Rahmen- und
  Statusfarben werden daraus abgeleitet und gegen **WCAG 2.1 AA** abgesichert; ein Prüfkasten zeigt die tatsächlichen Kontrastwerte –
  zu helle Wunschfarben werden automatisch nachgedunkelt.
- **Kopfbereich:** Logo (**ÖBB-Wortmarke** – automatisch Weiß auf dunklem bzw. ÖBB-Rot auf hellem Grund –, eigenes Logo per Upload,
  Symbol oder kein Logo), Höhe (Kompakt 44 / Normal 56 / Groß 80 px), Motiv (Gleisbild, Streckennetz, Punkte oder ohne) mit Stärke,
  Signallinie (aus, über der Navigation, volle Breite), optionale Begrüßung mit `{vorname}`.
- **Navigation & Tabellen:** Seitenleiste in Rahmenfarbe, hell oder weiß, einklappbar (je Person gemerkt), optional Hinweis-Punkte;
  Zeilenhöhe Kompakt 32 / Standard 40 / Komfortabel 44 px (jede Person kann sie in der Tabelle für sich umstellen); Statusfarben;
  Zebrastreifen; Kennzahlen als Leiste, Kacheln oder aus; Übersicht als Lagebild oder Farbbanner.
- **Form & Schrift:** Ecken eckig, knapp, weich oder rund; Karten mit Rahmen oder Schatten; Schrift (ÖBB-Hausschrift Frutiger Next, wenn
  auf den Geräten installiert, sonst Segoe UI; oder die Schrift der Website).
- **Erweitert:** ältere Kopf-Stile (Farbverlauf, Muster, eigenes Kopfbild), Seitenhintergrund (Farbe, Muster, Bild), Glas-Karten.

**Bilder** (eigenes Logo, Kopf- oder Hintergrundbild): „Hochladen“ legt sie in der Bibliothek **„Websiteobjekte“** der Website im Ordner
**„CoE Cockpit“** ab (PNG, JPG, GIF, SVG, WebP, max. 5 MB; Bearbeitungsrechte auf der Website nötig); bereits hochgeladene Bilder stehen in
einer Auswahlliste; alternativ eine https-Adresse oder einen Pfad der Website eintragen. Adressen werden streng geprüft.

**ÖBB-Wortmarke:** Vektor aus [Simple Icons](https://simpleicons.org) (CC0), dort nach der offiziellen ÖBB-Logo-Seite nachgezeichnet;
die Marke gehört den ÖBB. Sie erscheint nur in ÖBB-Rot oder Weiß.

Gespeichert wird alles in der Webpart-Eigenschaft `design` (Zeilenhöhe in `density`); Bilder nur als Adresse.

### Tabellen-Konfiguration (JSON)

Im Tabellen-Editor gibt es einen Reiter **JSON Import/Export**. Beispiel für eine zusätzliche Tabelle:

```json
{
  "key": "solutions",
  "title": "Solutions",
  "logicalName": "admin_solution",
  "icon": "Package",
  "showInKpis": true,
  "columns": [
    { "field": "admin_displayname", "label": "Solution", "type": "title" },
    { "field": "_admin_environment_value", "label": "Umgebung", "type": "text" },
    { "field": "modifiedon", "label": "Geändert", "type": "date" }
  ],
  "links": []
}
```

Spaltentypen: `title`, `text`, `person`, `status`, `choice`, `boolean`, `date`, `datetime`, `number`, `url`.
Lookup-Spalten werden mit `_<feldname>_value` angegeben; das Webpart zeigt automatisch den Anzeigenamen des verknüpften Datensatzes.
Status-Farben: `success`, `warning`, `danger`, `info`, `accent`, `neutral`.

Links (`links`) sind Vorlagen mit `{feld}`-Platzhaltern, z. B. `https://admin.powerplatform.microsoft.com/manage/environments/environment/{admin_environmentname}/hub`.
Links ins Power Platform Admin Center im alten Format (`…/environments/{ID}/hub`, zeigt dort nur noch eine leere Seite) schreibt das Webpart
automatisch auf das aktuelle Format um – auch in gespeicherten Tabellen-Einstellungen. Liegt das Environment laut CoE in Europa
(Region „Europe“ oder Dataverse-Adresse auf `crm4.dynamics.com`), wird `?geo=Emea` angehängt.

## Projektstruktur

```
src/webparts/coeCockpit/
├─ CoeCockpitWebPart.ts          Webpart, Eigenschaftenbereich, Theme
├─ components/
│  ├─ CoeCockpit.tsx             Hauptansicht (Kopf, Kennzahlen, Reiter, Toolbar, Tabelle)
│  ├─ OverviewView.tsx           Übersicht (Dashboard)
│  ├─ SecurityView.tsx           Sicherheit & Freigaben
│  ├─ CopilotCreditsView.tsx     Copilot-Credits und Abrechnungspläne (live, Power Platform API)
│  ├─ SolutionContents.tsx       Inhalt einer Solution (Detailansicht)
│  ├─ ConnectionsView.tsx        Verbindungen (live, Nutzungsprüfung, Löschen)
│  ├─ SolutionCleanupView.tsx    Solutions ohne gültigen Besitzer (Vorschau, Gesamt-Löschen)
│  ├─ GlobalSearch.tsx           Suche über alle Bereiche
│  ├─ Charts.tsx                 Diagramme (Verlauf, Balken, Sparklines)
│  ├─ CoeCockpit.module.scss     Design-System (CSS-Variablen aus dem Theme)
│  ├─ DataTable.tsx              Tabelle mit Sortierung und Ladezustand
│  ├─ Cells.tsx                  Zellen-Darstellung (Status, Person, Datum …)
│  ├─ KpiStrip.tsx               Kennzahlen-Kacheln
│  ├─ RecordPanel.tsx            Detailansicht
│  ├─ TableEditor.tsx            Tabellen-Editor
│  └─ themeVars.ts               Theme → CSS-Variablen
├─ models/                       Konfigurationsmodell und Standardtabellen
│  ├─ connections.ts             Verbindungen: Scan je Environment, Nutzungsprüfung (verifyConnections)
│  ├─ solutionCleanup.ts         Kandidaten „ohne gültigen Besitzer“ aus dem CoE
│  └─ solutionPurge.ts           Live-Vorschau und Gesamt-Löschen im Ziel-Environment
├─ services/DataverseService.ts  Dataverse Web API (Metadaten, Daten, Zählung)
├─ services/PowerPlatformApiService.ts  Power Platform API (Licensing) mit Versions-Fallback und Seitenabruf
└─ utils/format.ts               Formatierung, CSV, Hilfsfunktionen
```

## Nächste Ausbaustufe

- Copilot-Credits zuweisen direkt aus dem Cockpit (Power Platform API `licensing/allocationsV2`, Rolle Power Platform Administrator).
