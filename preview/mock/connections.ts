/* Simulierte Verbindungen (Connections) für die Ansicht „Verbindungen“: Admin-Listen von Verbindungen, Apps und Flows, Flow-Details,
   Löschen und die Dataverse-Tabelle „Verbindungsreferenz“ je Environment. Die Fälle hängen am Anzeigenamen des Environments:

   HR Produktion        – Verbindungsliste mit Folgeseiten (5 je Seite). Verwendet: SharePoint (Flow), SharePoint mit Fehler (angehaltener Flow),
                          Outlook (Verbindungsreferenz cr_hr_outlook), Excel (App, Verbindungen erst im Einzelabruf), Genehmigungen
                          (Flow „Von Ausführenden“). Nicht prüfbar: Logic flows. Jung: Teams. Nicht mehr genutzt: SQL, Planner,
                          OneDrive (Fehler), DocuSign (Löschen → 404 „bereits gelöscht“), Forms (Ziel für __coeConnLateUse),
                          Lager-API (eigener Connector, Name > 80 Zeichen), Azure Blob.
   HR Test              – SharePoint verwendet, Outlook und Excel nicht mehr genutzt.
   Finanzen Produktion  – Dataverse: keine Rechte (403) → alles „nicht prüfbar“.
   Vertrieb Produktion  – Dataverse: nur Benutzer-Reichweite (Basic) → alles „nicht prüfbar“.
   Marketing Kampagnen  – 1.000 Verbindungen ohne Folgeseite (Liste womöglich unvollständig) → alles „nicht prüfbar“.
   Trial – Lukas Huber  – Flow-Liste antwortet mit 500 → „nicht prüfbar“.
   Einkauf Sandbox      – eine App ohne Verbindungsangaben (auch im Einzelabruf) → „nicht prüfbar“.
   Contoso (default)    – > 300 Flows (aus dem CoE): Vorauswahl über das CoE. Adobe PDF über einen seit dem Sync geänderten Flow,
                          1DocStop „Rechnungen“ über einen CoE-Flow mit diesem Connector, Salesforce über einen dem CoE unbekannten Flow;
                          1DocStop „Archiv alt“ und Power BI nicht mehr genutzt, Planner jung.
   Alle anderen Environments: keine Verbindungen.

   Test-Schalter: window.__coeConnLateUse = ['<Name>'] – der Flow „Umfrage auswerten“ (HR Produktion) verwendet ab sofort diese Verbindungen;
   window.__coeConnDup = ['<Name>'] – diese Verbindungen stehen doppelt in der Verbindungsliste ihres Environments;
   window.__coeConnDeleteDeny = 'forbidden' – Löschen einer Verbindung antwortet mit 403;
   window.__coeConnPurgeCase = 'free' | 'used' – Einkauf Sandbox wird prüfbar und enthält die Verbindung der Verbindungsreferenz
   „Office 365 Outlook (Reisekosten)“ (solpurge.ts); bei 'used' verwendet die App „Bestellanforderung“ den Connector ebenfalls.

   Weitere Test-Schalter (Prüfbefunde 1.24.0):
   window.__coeConnFlowFail = ['<Flow-Name>' | '@changed' | '@via'] – Einzelabruf dieser Flows antwortet mit 500 ('@changed' = der seit dem
     CoE-Sync geänderte Contoso-Flow, '@via' = der CoE-Flow mit 1DocStop);
   window.__coeConnFlowDelay = <ms> – Antwortzeit der Flow-Einzelabrufe (Standard 25 ms);
   window.__coeConnNextHost = '<Host>' – Folgeseiten der Flow-Liste zeigen auf diesen Host (z. B. 'emea.api.flow.microsoft.com');
   window.__coeConnThrottle = { match: '<Teil der URL>', count: n, retryAfter?: '<Sekunden oder HTTP-Datum>' } – die nächsten n passenden
     Aufrufe antworten mit 429;
   window.__coeConnDelete404 = { '<Verbindung>': 'listed' | 'unreadable' } – Löschen antwortet mit 404, die Verbindung bleibt bestehen;
     'unreadable': die nächste Verbindungsliste des Environments antwortet mit 500;
   window.__coeConnLiveDv = { '<Environment>': '<URL>' | null | 'error' | 'provisioning' } – Dataverse laut Verwaltungsschnittstelle (BAP):
     andere Adresse, ohne Dataverse, Fehler 500, Datenbank ohne Adresse (Standard: Adresse des Environments);
   window.__coeConnAgents = { '<Environment>': 'missing' | 'forbidden' | 'unmapped' | ['<logischer Name>', …] } – Copilot-Agenten im
     Environment: Tabelle fehlt (404), nicht lesbar (403), vorhanden ohne lesbare Zuordnung zu Verbindungsreferenzen, vorhanden mit
     Zuordnung zu diesen Verbindungsreferenzen ([] = Agenten vorhanden, Zuordnung leer) (Standard: keine Agenten);

   Prüfbefunde Runde 2 (1.24.0):
   window.__coeConnBotDepth = { '<Environment>': { bot?: <Reichweite>, component?: <Reichweite> } } – Reichweite des Leserechts auf
     Copilot-Agenten (prvReadbot) bzw. Agent-Komponenten (prvReadbotcomponent): 'Basic' | 'Local' | 'Deep' | 'Global', 'none' (kein Recht)
     oder 'error' (Abfrage antwortet mit 500) (Standard: organisationsweit über die allgemeine Simulation);
   window.__coeConnFlowGone = ['<Flow-Name oder Anzeigename>' | '@changed' | '@via'] – Einzelabruf dieser Flows antwortet mit 404 (FlowNotFound),
     obwohl sie in der Flow-Liste stehen;
   window.__coeConnAppGone = ['<App-Name oder Anzeigename>'] – Einzelabruf dieser Apps antwortet mit 404 (AppNotFound), obwohl sie in der
     App-Liste stehen;
   window.__coeConnMock.addRef('<Environment>', { logical, connection, connector }) – Verbindungsreferenz im Dataverse anlegen;
   window.__coeConnMock.setCoeUrl('<Environment>', '<URL>') – Dataverse-Adresse im CoE ändern (vor dem ersten Laden der Environments). */
import { COE_HOST, DATABASES, IDatabase, ITableDef } from './data';
import { IMockResponse } from './odata';

interface IConnWindow {
  __coeConnLateUse?: string[];
  __coeConnDeleteDeny?: '' | 'forbidden';
  __coeConnPurgeCase?: '' | 'free' | 'used';
  __coeConnFlowFail?: string[];
  __coeConnFlowDelay?: number;
  __coeConnNextHost?: string;
  __coeConnThrottle?: { match: string; count: number; retryAfter?: string };
  __coeConnDelete404?: { [connection: string]: 'listed' | 'unreadable' };
  __coeConnLiveDv?: { [envDisplayName: string]: string | null };
  __coeConnAgents?: { [envDisplayName: string]: 'missing' | 'forbidden' | 'unmapped' | string[] };
  __coeConnBotDepth?: { [envDisplayName: string]: { bot?: string; component?: string } };
  __coeConnFlowGone?: string[];
  __coeConnAppGone?: string[];
  __coeAdminDeny?: '' | 'forbidden' | 'consent' | 'busy';
  __coeConnMock?: {
    addRef: (envDisplayName: string, ref: { logical: string; connection: string | null; connector: string }) => boolean;
    setCoeUrl: (envDisplayName: string, url: string) => boolean;
  };
}
const w = window as unknown as IConnWindow;

const DAY = 86400000;
const API = '/providers/Microsoft.PowerApps/apis/';
const iso = (daysAgo: number): string => new Date(Date.now() - daysAgo * DAY).toISOString();

function respond(status: number, body?: unknown, headers: { [name: string]: string } = {}): IMockResponse {
  const text = body === undefined ? '' : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: { get: (name: string) => { const k = Object.keys(headers).filter(h => h.toLowerCase() === String(name).toLowerCase())[0]; return k ? headers[k] : null; } },
    json: () => Promise.resolve(text ? JSON.parse(text) : undefined),
    text: () => Promise.resolve(text)
  };
}

interface IMockConn { name: string; connector: string; display: string; by: string; upn: string; created: number; modified: number; error?: string }
interface IMockApp { name: string; display: string; refs?: string[]; single?: string[]; appType?: string }
interface IFlowRef { connector: string; connectionName?: string; logical?: string; source?: string; array?: boolean }
interface IMockFlow { name: string; display: string; state: string; refs: () => IFlowRef[]; array?: boolean; modified?: string }
interface IScenario {
  conns: () => IMockConn[];
  pageSize?: number;
  apps: IMockApp[];
  flows: IMockFlow[];
  flowListStatus?: number;
  privilege?: 'forbidden' | 'basic';
  dvRefs?: { logical: string; connection: string | null; connector: string }[];
  /** Flows zusätzlich aus dem CoE (große Environments) */
  coeFlows?: boolean;
}

const conn = (name: string, connector: string, display: string, by: string, created: number, modified: number, error?: string): IMockConn => ({
  name, connector, display, by, upn: `${by.toLowerCase().replace(/ä/g, 'ae').replace(/ö/g, 'oe').replace(/ü/g, 'ue').replace(/\s+/g, '.')}@contoso.com`, created, modified, error
});

/** Verbindung hinter der Verbindungsreferenz der Solution „Reisekosten“ (preview/mock/solpurge.ts) */
const MOCK_CONN_PURGE = 'a5d1c0de9a7b4c1e8f0012345678abcd';

/** Namen der Verbindungen (stabil – Tests greifen darauf zu) */
export const MOCK_CONN = {
  hrSharePoint: 'shared-sharepoint-4d7e1a20-hr01',
  hrSharePointError: 'shared-sharepoint-9b2c5f31-hr02',
  hrOutlook: 'shared-office365outl-2a8d6e47-hr03',
  hrExcel: 'shared-excelonlinebu-5c1f0b92-hr04',
  hrApprovals: 'shared-approvals-8e4a3d15-hr05',
  hrLogicFlows: 'shared-logicflows-3b9e7c26-hr06',
  hrSql: 'shared-sqlserver-6f0d2b84-hr07',
  hrPlanner: 'shared-planner-1e7c4a59-hr08',
  hrOneDrive: 'shared-onedriveforbus-7a3f9e60-hr09',
  hrDocuSign: 'shared-docusign-0c6b8d73-hr10',
  hrForms: 'shared-microsoftforms-4b2e6f18-hr11',
  hrLager: 'shared-contosolagerapi-5f2c8a1e-7d4b-4e90-b3a6-1c9d0e2f7a58-lagerbuchungen-nord-sued',
  hrBlob: 'shared-azureblobstora-9d1a5c37-hr13',
  hrTeams: 'shared-teams-2f8b4e91-hr14',
  htSharePoint: 'shared-sharepoint-3c5d7e9f-ht01',
  htOutlook: 'shared-office365outl-6a8b0c2d-ht02',
  htExcel: 'shared-excelonlinebu-1d3f5a7c-ht03',
  dcAdobe: 'shared-adobepdfservi-4e6a8c0b-dc01',
  dcDocStop: 'shared-1docstop-7b9d1f3e-dc02',
  dcDocStopOld: 'shared-1docstop-2c4e6a8d-dc03',
  dcSalesforce: 'shared-salesforce-5d7f9b1c-dc04',
  dcPowerBi: 'shared-powerbi-8e0a2c4f-dc05',
  dcPlanner: 'shared-planner-3f5b7d9a-dc06'
};
const C = MOCK_CONN;

const SCENARIOS: { [envDisplayName: string]: IScenario } = {
  'HR Produktion': {
    pageSize: 5,
    conns: () => [
      conn(C.hrSharePoint, 'shared_sharepoint', 'anna.berger@contoso.com', 'Anna Berger', 400, 300),
      conn(C.hrSharePointError, 'shared_sharepoint', 'personal.archiv@contoso.com', 'Lukas Huber', 500, 450, 'Die Anmeldung ist abgelaufen. Bitte die Verbindung neu anmelden.'),
      conn(C.hrOutlook, 'shared_office365outlook', 'bewerbung@contoso.com', 'Laura Gruber', 600, 500),
      conn(C.hrExcel, 'shared_excelonlinebusiness', 'tobias.wagner@contoso.com', 'Tobias Wagner', 700, 650),
      conn(C.hrApprovals, 'shared_approvals', 'Genehmigungen', 'Julia Pichler', 700, 700),
      conn(C.hrLogicFlows, 'shared_logicflows', 'Logic flows', 'Florian Moser', 800, 800),
      conn(C.hrSql, 'shared_sqlserver', 'sql-hr-prod.database.windows.net HRDB', 'Maximilian Steiner', 800, 700),
      conn(C.hrPlanner, 'shared_planner', 'sophie.hofer@contoso.com', 'Sophie Hofer', 500, 400),
      conn(C.hrOneDrive, 'shared_onedriveforbusiness', 'david.leitner@contoso.com', 'David Leitner', 900, 800, 'Das Token ist abgelaufen (AADSTS700082).'),
      conn(C.hrDocuSign, 'shared_docusign', 'DocuSign HR', 'Katharina Bauer', 600, 600),
      conn(C.hrForms, 'shared_microsoftforms', 'umfragen@contoso.com', 'Lena Fuchs', 450, 420),
      conn(C.hrLager, 'shared_contosolagerapi', 'Lager-API (Service-Konto)', 'Stefan Eder', 1000, 900),
      conn(C.hrBlob, 'shared_azureblobstorage', 'hrarchivstorage', 'Marie Schmid', 365, 365),
      conn(C.hrTeams, 'shared_microsoftteams', 'michael.winkler@contoso.com', 'Michael Winkler', 20, 20)
    ],
    apps: [
      { name: 'a1f0c3e2-0000-4000-8000-00000000hr01', display: 'Schichtplaner', single: ['shared_excelonlinebusiness'] },
      { name: 'b2e1d4f3-0000-4000-8000-00000000hr02', display: 'Urlaubsportal', refs: ['shared_sharepoint', 'shared_office365users'] },
      { name: 'c3d2e5a4-0000-4000-8000-00000000hr03', display: 'Info-Seite', refs: [] }
    ],
    flows: [
      {
        name: 'hr-flow-urlaubsantrag', display: 'Urlaubsantrag genehmigen', state: 'Started',
        refs: () => [{ connector: 'shared_sharepoint', connectionName: C.hrSharePoint }, { connector: 'shared_office365users', connectionName: 'shared-office365user-fremd-0001' }]
      },
      { name: 'hr-flow-personalakte', display: 'Personalakte archivieren', state: 'Suspended', array: true, refs: () => [{ connector: 'shared_sharepoint', connectionName: C.hrSharePointError }] },
      { name: 'hr-flow-bewerbung', display: 'Bewerbungseingang', state: 'Started', refs: () => [{ connector: 'shared_office365outlook', logical: 'cr_hr_outlook' }] },
      { name: 'hr-flow-reisekosten', display: 'Reisekosten freigeben', state: 'Stopped', refs: () => [{ connector: 'shared_approvals', source: 'Invoker' }] },
      {
        name: 'hr-flow-umfrage', display: 'Umfrage auswerten', state: 'Started',
        refs: () => [{ connector: 'shared_microsoftforms', connectionName: 'shared-microsoftforms-fremd-0002' } as IFlowRef].concat((w.__coeConnLateUse || []).map(n => {
          const c = SCENARIOS['HR Produktion'].conns().filter(x => x.name === n)[0];
          return { connector: c ? c.connector : 'shared_microsoftforms', connectionName: n };
        }))
      },
      // ohne Verbindungen (nur integrierte Aktionen); Test-Schalter __coeConnFlowGone: Einzelabruf antwortet mit 404
      { name: 'hr-flow-altexport', display: 'Alter Export', state: 'Started', refs: () => [] }
    ],
    dvRefs: [
      { logical: 'cr_hr_outlook', connection: C.hrOutlook, connector: 'shared_office365outlook' },
      { logical: 'cr_hr_sharepoint_neu', connection: null, connector: 'shared_sharepoint' }
    ]
  },
  'HR Test': {
    conns: () => [
      conn(C.htSharePoint, 'shared_sharepoint', 'test.hr@contoso.com', 'Anna Berger', 500, 400),
      conn(C.htOutlook, 'shared_office365outlook', 'test.hr@contoso.com', 'Anna Berger', 500, 400),
      conn(C.htExcel, 'shared_excelonlinebusiness', 'test.hr@contoso.com', 'Sarah Weber', 600, 550)
    ],
    apps: [],
    flows: [{ name: 'ht-flow-test', display: 'Testlauf Urlaubsantrag', state: 'Started', refs: () => [{ connector: 'shared_sharepoint', connectionName: C.htSharePoint }] }],
    dvRefs: []
  },
  'Finanzen Produktion': {
    privilege: 'forbidden',
    conns: () => [
      conn('shared-sharepoint-0a1b2c3d-fi01', 'shared_sharepoint', 'finanzen@contoso.com', 'Thomas Mayer', 700, 600),
      conn('shared-sqlserver-4e5f6a7b-fi02', 'shared_sqlserver', 'sql-fin.database.windows.net FIBU', 'Elena Lang', 900, 800)
    ],
    apps: [],
    flows: []
  },
  'Vertrieb Produktion': {
    privilege: 'basic',
    conns: () => [
      conn('shared-salesforce-8c9d0e1f-vt01', 'shared_salesforce', 'vertrieb@contoso.com', 'Andreas Brunner', 800, 700),
      conn('shared-office365outl-2a3b4c5d-vt02', 'shared_office365outlook', 'vertrieb@contoso.com', 'Andreas Brunner', 800, 700)
    ],
    apps: [],
    flows: []
  },
  'Marketing Kampagnen': {
    conns: () => Array.from({ length: 1000 }, (_x, i) => conn(`shared-office365outl-mkt-${String(i + 1).padStart(4, '0')}`, 'shared_office365outlook',
      `kampagne${i + 1}@contoso.com`, 'Theresa Wimmer', 600, 500)),
    apps: [],
    flows: []
  },
  'Trial – Lukas Huber': {
    flowListStatus: 500,
    conns: () => [
      conn('shared-office365outl-7e8f9a0b-tr01', 'shared_office365outlook', 'lukas.huber@contoso.com', 'Lukas Huber', 500, 500),
      conn('shared-onedriveforbus-1c2d3e4f-tr02', 'shared_onedriveforbusiness', 'lukas.huber@contoso.com', 'Lukas Huber', 500, 500)
    ],
    apps: [],
    flows: []
  },
  'Einkauf Sandbox': {
    conns: () => [
      conn('shared-sharepoint-5a6b7c8d-ek01', 'shared_sharepoint', 'einkauf@contoso.com', 'Markus Egger', 600, 600),
      conn('shared-sqlserver-9e0f1a2b-ek02', 'shared_sqlserver', 'sql-einkauf HRDB', 'Markus Egger', 600, 600)
    ].concat(w.__coeConnPurgeCase ? [conn(MOCK_CONN_PURGE, 'shared_office365', 'reisekosten@contoso.com', 'Gerhard Altmann', 900, 900)] : []),
    apps: [{
      name: 'd4e5f6a7-0000-4000-8000-00000000ek01', display: 'Bestellanforderung',
      // Testfall „Solution gesamt löschen“: App mit Verbindungsangaben (Environment prüfbar); 'used' → App nutzt auch Office 365 Outlook
      get refs(): string[] | undefined {
        return !w.__coeConnPurgeCase ? undefined : w.__coeConnPurgeCase === 'used' ? ['shared_sharepoint', 'shared_office365'] : ['shared_sharepoint'];
      }
    }],
    flows: []
  },
  'Contoso (default)': {
    coeFlows: true,
    conns: () => [
      conn(C.dcAdobe, 'shared_adobepdfservices', 'Adobe PDF (Rechnungswesen)', 'Hannah Reiter', 500, 450),
      conn(C.dcDocStop, 'shared_1docstop', 'Rechnungen', 'Christoph Haas', 600, 500),
      conn(C.dcDocStopOld, 'shared_1docstop', 'Archiv alt', 'Christoph Haas', 900, 850),
      conn(C.dcSalesforce, 'shared_salesforce', 'crm@contoso.com', 'Lisa Schwarz', 400, 350),
      conn(C.dcPowerBi, 'shared_powerbi', 'daniel.koller@contoso.com', 'Daniel Koller', 700, 650),
      conn(C.dcPlanner, 'shared_planner', 'johanna.maier@contoso.com', 'Johanna Maier', 10, 10)
    ],
    apps: [
      { name: 'e5f6a7b8-0000-4000-8000-00000000dc01', display: 'Intranet-Kachel', refs: ['shared_sharepoint'] },
      { name: 'f6a7b8c9-0000-4000-8000-00000000dc02', display: 'Kontaktsuche', refs: ['shared_office365users'] }
    ],
    flows: [
      { name: 'dc-flow-salesforce', display: 'Salesforce-Abgleich', state: 'Started', refs: () => [{ connector: 'shared_salesforce', connectionName: C.dcSalesforce }] },
      { name: 'dc-flow-freigabe', display: 'Neuer Freigabe-Flow', state: 'Started', refs: () => [{ connector: 'shared_sharepoint', connectionName: 'shared-sharepoint-fremd-0003' }] },
      { name: 'dc-flow-leer', display: 'Testflow ohne Verbindungen', state: 'Stopped', refs: () => [] }
    ]
  }
};

// ---------- Environments (aus dem CoE der Vorschau) ----------
interface IEnvInfo { name: string; display: string; host: string; sku: string; scenario?: IScenario }
let envCache: { [envName: string]: IEnvInfo } | undefined;

function envs(): { [envName: string]: IEnvInfo } {
  if (!envCache) {
    const map: { [envName: string]: IEnvInfo } = {};
    const coe = DATABASES.filter(d => d.host === COE_HOST)[0];
    (coe ? coe.tables.admin_environment.rows : []).forEach(e => {
      const name = String(e.admin_environmentname || '');
      const display = String(e.admin_displayname || '');
      if (name) {
        map[name.toLowerCase()] = {
          name, display, host: String(e.admin_environmentcdsinstanceurl || '').replace(/^https:\/\//, '').replace(/\/$/, '').toLowerCase(),
          sku: String(e.admin_environmentsku || 'Production'), scenario: SCENARIOS[display]
        };
      }
    });
    envCache = map;
  }
  return envCache;
}

const envOf = (seg: string): IEnvInfo | undefined => envs()[decodeURIComponent(seg).toLowerCase()];

// ---------- Contoso (default): Flows aus dem CoE ----------
interface ICoeFlow { name: string; display: string; state: string; created: string; modified: string; conns: string[] }
let coeFlowCache: { [envName: string]: { list: ICoeFlow[]; changed: string; viaConnector: string } } = {};

function coeFlows(env: IEnvInfo): { list: ICoeFlow[]; changed: string; viaConnector: string } {
  const key = env.name.toLowerCase();
  if (!coeFlowCache[key]) {
    const coe = DATABASES.filter(d => d.host === COE_HOST)[0];
    const list: ICoeFlow[] = (coe ? coe.tables.admin_flow.rows : [])
      .filter(f => String(f.admin_flowenvironmentid || '').toLowerCase() === key && f.admin_flowdeleted !== true)
      .map(f => ({
        name: String(f.admin_flowidstring || f.admin_flowid), display: String(f.admin_displayname || ''), state: String(f.admin_flowstate || 'Started'),
        created: String(f.admin_flowcreatedon || ''), modified: String(f.admin_flowmodifiedon || ''),
        conns: String(f.admin_flowconnections || '').split(',').map(s => s.trim()).filter(s => !!s)
      }))
      .sort((a, b) => (a.name < b.name ? -1 : 1));
    // (d) seit dem CoE-Sync geändert: verwendet jetzt zusätzlich Adobe PDF; (c) CoE-Flow mit 1DocStop verwendet „Rechnungen“
    const changed = list.filter(f => f.conns.indexOf('shared_adobepdfservices') < 0 && Date.now() - Date.parse(f.modified) > 30 * DAY)[0];
    const via = list.filter(f => f !== changed && f.conns.indexOf('shared_1docstop') >= 0)[0];
    coeFlowCache[key] = { list, changed: changed ? changed.name : '', viaConnector: via ? via.name : '' };
  }
  return coeFlowCache[key];
}

/** Flows eines Environments wie die Admin-Liste (ohne Verbindungen) */
function flowsOf(env: IEnvInfo): { name: string; display: string; state: string; modified: string; created: string }[] {
  const sc = env.scenario;
  if (!sc) {
    return [];
  }
  const own = sc.flows.map(f => ({ name: f.name, display: f.display, state: f.state, modified: iso(5), created: iso(400) }));
  if (!sc.coeFlows) {
    return own;
  }
  const c = coeFlows(env);
  return c.list.map(f => ({ name: f.name, display: f.display, state: f.state, created: f.created, modified: f.name === c.changed ? iso(1) : f.modified })).concat(own);
}

function flowRefs(env: IEnvInfo, flowName: string): { refs: IFlowRef[]; array: boolean } | undefined {
  const sc = env.scenario;
  if (!sc) {
    return undefined;
  }
  const own = sc.flows.filter(f => f.name.toLowerCase() === flowName.toLowerCase())[0];
  if (own) {
    return { refs: own.refs(), array: !!own.array };
  }
  if (!sc.coeFlows) {
    return undefined;
  }
  const c = coeFlows(env);
  const f = c.list.filter(x => x.name.toLowerCase() === flowName.toLowerCase())[0];
  if (!f) {
    return undefined;
  }
  // Verbindungen anderer Personen – nur die Fälle (c) und (d) verwenden Verbindungen aus der Liste
  const refs: IFlowRef[] = f.conns.map(cn => ({
    connector: cn,
    connectionName: f.name === c.viaConnector && cn === 'shared_1docstop' ? C.dcDocStop : `coe-${f.name.slice(0, 8)}-${cn.replace(/^shared_/, '')}`
  }));
  if (f.name === c.changed) {
    refs.push({ connector: 'shared_adobepdfservices', connectionName: C.dcAdobe });
  }
  return { refs, array: false };
}

// ---------- gelöschte Verbindungen (je Sitzung) ----------
const deleted: { [key: string]: true } = {};
const delKey = (env: IEnvInfo, name: string): string => `${env.name.toLowerCase()}|${name.toLowerCase()}`;

function connsOf(env: IEnvInfo): IMockConn[] {
  return env.scenario ? env.scenario.conns().filter(c => !deleted[delKey(env, c.name)]) : [];
}

function apiConn(env: IEnvInfo, c: IMockConn): unknown {
  return {
    name: c.name,
    id: `/providers/Microsoft.PowerApps/scopes/admin/environments/${env.name}/apis/${c.connector}/connections/${c.name}`,
    type: 'Microsoft.PowerApps/scopes/admin/environments/apis/connections',
    properties: {
      apiId: `${API}${c.connector}`,
      displayName: c.display,
      statuses: c.error ? [{ status: 'Error', target: 'token', error: { code: 'Unauthorized', message: c.error } }] : [{ status: 'Connected' }],
      createdBy: { id: '6d1c3b2a-0000-4000-8000-0000000000c1', displayName: c.by, email: c.upn, type: 'User', userPrincipalName: c.upn },
      createdTime: iso(c.created),
      lastModifiedTime: iso(c.modified),
      environment: { id: `/providers/Microsoft.PowerApps/environments/${env.name}`, name: env.name }
    }
  };
}

const appRefs = (list: string[]): { [k: string]: unknown } => {
  const out: { [k: string]: unknown } = {};
  list.forEach((c, i) => { out[`ref${i}`] = { id: `/providers/microsoft.powerapps/apis/${c}`, displayName: c.replace(/^shared_/, ''), isCustomApiConnection: false }; });
  return out;
};

function apiFlowRefs(refs: IFlowRef[], array: boolean): unknown {
  const items = refs.map(r => {
    const o: { [k: string]: unknown } = { id: `${API}${r.connector}`, displayName: r.connector.replace(/^shared_/, '') };
    if (r.connectionName) { o.connectionName = r.connectionName; }
    if (r.logical) { o.connectionReferenceLogicalName = r.logical; }
    if (r.source === 'Invoker') { o.runtimeSource = 'Invoker'; } else { o.source = 'Embedded'; }
    return o;
  });
  if (array) {
    return items;
  }
  const map: { [k: string]: unknown } = {};
  items.forEach((o, i) => { map[`${refs[i].connector}${i ? `_${i}` : ''}`] = o; });
  return map;
}

/** Seite einer Liste mit nextLink (skip im Parameter $skiptoken); nextHost = anderer Host der Folgeseiten (z. B. regional) */
function page<T>(url: URL, all: T[], size: number, nextHost?: string): IMockResponse {
  const skip = Number(url.searchParams.get('$skiptoken') || 0);
  const body: { value: T[]; nextLink?: string } = { value: all.slice(skip, skip + size) };
  if (skip + size < all.length) {
    const next = new URL(url.toString());
    next.searchParams.set('$skiptoken', String(skip + size));
    body.nextLink = nextHost ? `https://${nextHost}${next.pathname}${next.search}` : next.toString();
  }
  return respond(200, body);
}

/** Testfall „Drosselung“: passender Aufruf → 429 (zählt herunter) */
function throttled(url: string): IMockResponse | undefined {
  const t = w.__coeConnThrottle;
  if (!t || !(t.count > 0) || url.indexOf(t.match) < 0) {
    return undefined;
  }
  t.count--;
  return respond(429, { error: { code: 'TooManyRequests', message: 'Rate limit is exceeded. Try again later.' } }, t.retryAfter ? { 'Retry-After': t.retryAfter } : {});
}

/** Antwortzeit eines Verbindungs-Aufrufs (Flow-Einzelabrufe per Test-Schalter langsamer) */
export function connDelay(method: string, url: string): number {
  let p = '';
  try {
    p = new URL(url).pathname;
  } catch {
    return 25;
  }
  return method === 'GET' && R_FLOW.test(p) && (w.__coeConnFlowDelay || 0) > 0 ? Number(w.__coeConnFlowDelay) : 25;
}

/** Testfall „Liste nicht lesbar“ nach einem 404 beim Löschen: nächste Verbindungsliste dieses Environments → 500 */
const listFailOnce: { [env: string]: true } = {};

// ---------- Routen ----------
const R_CONNS = /^\/providers\/Microsoft\.PowerApps\/scopes\/admin\/environments\/([^/]+)\/connections$/i;
const R_DELETE = /^\/providers\/Microsoft\.PowerApps\/scopes\/admin\/environments\/([^/]+)\/apis\/([^/]+)\/connections\/([^/]+)$/i;
const R_APPS = /^\/providers\/Microsoft\.PowerApps\/scopes\/admin\/environments\/([^/]+)\/apps$/i;
const R_APP = /^\/providers\/Microsoft\.PowerApps\/scopes\/admin\/environments\/([^/]+)\/apps\/([^/]+)$/i;
const R_FLOWS = /^\/providers\/Microsoft\.ProcessSimple\/scopes\/admin\/environments\/([^/]+)\/(v2\/)?flows$/i;
const R_FLOW = /^\/providers\/Microsoft\.ProcessSimple\/scopes\/admin\/environments\/([^/]+)\/flows\/([^/]+)$/i;

/** Gehört der Aufruf zu den Verbindungen (dann beantwortet ihn mockConnCall)? */
export function connRoute(method: string, url: string): boolean {
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return false;
  }
  const p = u.pathname;
  if (method === 'GET' && (R_CONNS.test(p) || R_APPS.test(p) || R_FLOWS.test(p))) {
    return true;
  }
  if (method === 'DELETE' && R_DELETE.test(p)) {
    return true;
  }
  if (method === 'GET') {
    const a = R_APP.exec(p);
    if (a) {
      const env = envOf(a[1]);
      return !!env && !!env.scenario && env.scenario.apps.some(x => x.name.toLowerCase() === decodeURIComponent(a[2]).toLowerCase());
    }
    const f = R_FLOW.exec(p);
    if (f) {
      const env = envOf(f[1]);
      return !!env && !!env.scenario;
    }
  }
  return false;
}

/** Antwort auf einen Aufruf, für den connRoute() true liefert. */
export function mockConnCall(method: string, url: string): IMockResponse {
  const u = new URL(url);
  const p = u.pathname;
  const notFound = (what: string): IMockResponse => respond(404, { error: { code: 'NotFound', message: `${what} wurde nicht gefunden.` } });

  const thr = throttled(url);
  if (thr) {
    return thr;
  }

  const del = method === 'DELETE' ? R_DELETE.exec(p) : null;
  if (del) {
    const env = envOf(del[1]);
    if (w.__coeConnDeleteDeny === 'forbidden') {
      return respond(403, { error: { code: 'Forbidden', message: 'The caller does not have permission to delete this connection (Power Platform Administrator role required).' } });
    }
    const name = decodeURIComponent(del[3]);
    // 404, obwohl die Verbindung besteht (z. B. falscher Connector-Pfad bzw. verwaister eigener Connector)
    const keep = (w.__coeConnDelete404 || {})[name];
    if (keep) {
      if (keep === 'unreadable' && env) {
        listFailOnce[env.name.toLowerCase()] = true;
      }
      return respond(404, { error: { code: 'ApiNotFound', message: `The API '${decodeURIComponent(del[2])}' could not be found.` } });
    }
    const c = env ? connsOf(env).filter(x => x.name.toLowerCase() === name.toLowerCase())[0] : undefined;
    if (!env || !c || c.connector.toLowerCase() !== decodeURIComponent(del[2]).toLowerCase() || c.name === C.hrDocuSign) {
      if (env && c) {
        deleted[delKey(env, c.name)] = true; // DocuSign: war schon weg (jemand anderes hat gelöscht)
      }
      return notFound(`Die Verbindung „${name}“`);
    }
    deleted[delKey(env, c.name)] = true;
    return respond(204);
  }

  const lc = R_CONNS.exec(p);
  if (lc) {
    const env = envOf(lc[1]);
    if (!env) {
      return notFound('Das Environment');
    }
    if (listFailOnce[env.name.toLowerCase()]) {
      delete listFailOnce[env.name.toLowerCase()];
      return respond(500, { error: { code: 'InternalServerError', message: 'Die Verbindungsliste ist vorübergehend nicht verfügbar.' } });
    }
    const all = connsOf(env).map(c => apiConn(env, c));
    // Test-Schalter: dieselbe Verbindung doppelt in der Liste (kommt bei Microsoft beim Blättern vor)
    const dup = (window as unknown as { __coeConnDup?: string[] }).__coeConnDup || [];
    connsOf(env).filter(c => dup.indexOf(c.name) >= 0).forEach(c => all.push(apiConn(env, c)));
    if (env.scenario && env.scenario.pageSize) {
      return page(u, all, env.scenario.pageSize);
    }
    return respond(200, { value: all });
  }

  const la = R_APPS.exec(p);
  if (la) {
    const env = envOf(la[1]);
    const apps = env && env.scenario ? env.scenario.apps : [];
    return respond(200, {
      value: apps.map(a => ({
        name: a.name,
        properties: a.refs ? { displayName: a.display, appType: a.appType || 'ClassicCanvasApp', connectionReferences: appRefs(a.refs) } : { displayName: a.display, appType: a.appType || 'ClassicCanvasApp' }
      }))
    });
  }

  const ga = R_APP.exec(p);
  if (ga) {
    const env = envOf(ga[1]);
    const a = env && env.scenario ? env.scenario.apps.filter(x => x.name.toLowerCase() === decodeURIComponent(ga[2]).toLowerCase())[0] : undefined;
    if (!a) {
      return notFound('Die App');
    }
    if ((w.__coeConnAppGone || []).some(x => x.toLowerCase() === a.name.toLowerCase() || x === a.display)) {
      return respond(404, { error: { code: 'AppNotFound', message: `Could not find App '${a.name}'.` } });
    }
    const refs = a.refs || a.single;
    return respond(200, { name: a.name, properties: refs ? { displayName: a.display, connectionReferences: appRefs(refs) } : { displayName: a.display } });
  }

  const lf = R_FLOWS.exec(p);
  if (lf) {
    const env = envOf(lf[1]);
    if (env && env.scenario && env.scenario.flowListStatus) {
      return respond(env.scenario.flowListStatus, { error: { code: 'InternalServerError', message: 'Die Flow-Liste ist vorübergehend nicht verfügbar.' } });
    }
    const list = env ? flowsOf(env).map(f => ({
      name: f.name, id: `/providers/Microsoft.ProcessSimple/environments/${env.name}/flows/${f.name}`,
      properties: { displayName: f.display, state: f.state, createdTime: f.created, lastModifiedTime: f.modified }
    })) : [];
    // Seitengröße wie angefordert ($top), höchstens 1000
    return page(u, list, Math.min(Number(u.searchParams.get('$top')) || 1000, 1000), w.__coeConnNextHost || undefined);
  }

  const gf = R_FLOW.exec(p);
  if (gf) {
    const env = envOf(gf[1]);
    const name = decodeURIComponent(gf[2]);
    const r = env ? flowRefs(env, name) : undefined;
    if (!env || !r) {
      return notFound(`Der Flow „${name}“`);
    }
    const special = env.scenario && env.scenario.coeFlows ? coeFlows(env) : undefined;
    const f = flowsOf(env).filter(x => x.name.toLowerCase() === name.toLowerCase())[0];
    const hit = (list: string[] | undefined): boolean => (list || []).some(x => x.toLowerCase() === name.toLowerCase() || (!!f && x === f.display)
      || (!!special && ((x === '@changed' && special.changed === name) || (x === '@via' && special.viaConnector === name))));
    if (hit(w.__coeConnFlowGone)) {
      return respond(404, { error: { code: 'FlowNotFound', message: `Could not find flow '${name}'.` } });
    }
    if (hit(w.__coeConnFlowFail)) {
      return respond(500, { error: { code: 'InternalServerError', message: 'Der Flow konnte nicht gelesen werden.' } });
    }
    return respond(200, {
      name,
      properties: {
        displayName: f ? f.display : name, state: f ? f.state : 'Started', lastModifiedTime: f ? f.modified : iso(5),
        connectionReferences: apiFlowRefs(r.refs, r.array)
      }
    });
  }
  return notFound('Die Ressource');
}

// ---------- Dataverse je Environment ----------
/**
 * Copilot-Agenten der Fälle (Abfrage „bots?$select=botid&$top=1“) und Zuordnung Agent ↔ Verbindungsreferenz (Filter über
 * botcomponent_connectionreference) – nur für Environments mit Fall, sonst undefined (dann antwortet die allgemeine Dataverse-Simulation).
 */
function agentCall(u: URL, env: IEnvInfo): IMockResponse | undefined {
  const path = decodeURIComponent(u.pathname).replace(/^\/api\/data\/v9\.2\//, '');
  const mode = (w.__coeConnAgents || {})[env.display];
  if (path === 'bots' && u.searchParams.get('$select') === 'botid' && u.searchParams.get('$top') === '1') {
    if (mode === 'missing') {
      return respond(404, { error: { code: '0x80060888', message: "Resource not found for the segment 'bots'." } });
    }
    if (mode === 'forbidden') {
      return respond(403, { error: { code: '0x80040220', message: 'Principal user is missing prvReadbot privilege.' } });
    }
    return respond(200, { value: mode ? [{ botid: '0b070000-0000-4000-8000-000000000001' }] : [] });
  }
  if (path === 'connectionreferences' && String(u.searchParams.get('$filter') || '').indexOf('botcomponent_connectionreference') >= 0) {
    if (!Array.isArray(mode)) {
      return respond(400, { error: { code: '0x80060888', message: "Could not find a property named 'botcomponent_connectionreference' on type 'Microsoft.Dynamics.CRM.connectionreference'." } });
    }
    const d = DATABASES.filter(x => x.host.toLowerCase() === env.host)[0];
    const rows = d && d.tables.connectionreference ? d.tables.connectionreference.rows : [];
    return respond(200, {
      value: rows.filter(r => mode.some(m => m.toLowerCase() === String(r.connectionreferencelogicalname || '').toLowerCase()))
        .map(r => ({ connectionreferenceid: r.connectionreferenceid, connectorid: r.connectorid }))
    });
  }
  return undefined;
}

/**
 * Reichweite des Leserechts auf Copilot-Agenten bzw. Agent-Komponenten (Test-Schalter __coeConnBotDepth) – sonst undefined (dann antwortet
 * die allgemeine Simulation organisationsweit).
 */
function botDepth(u: URL, env: IEnvInfo): IMockResponse | undefined {
  const m = /RetrieveUserPrivilegeByPrivilegeName\(PrivilegeName='([^']+)'\)$/i.exec(decodeURIComponent(u.pathname));
  const c = m ? (w.__coeConnBotDepth || {})[env.display] : undefined;
  const which = m ? m[1].toLowerCase() : '';
  const depth = !c ? undefined : which === 'prvreadbot' ? c.bot : which === 'prvreadbotcomponent' ? c.component : undefined;
  if (!depth) {
    return undefined;
  }
  if (depth === 'error') {
    return respond(500, { error: { code: '0x80040216', message: 'An unexpected error occurred while retrieving the privilege.' } });
  }
  return respond(200, {
    RolePrivileges: depth === 'none' ? [] : [{ Depth: depth, PrivilegeId: '00000000-0000-4000-8000-0000000000bb', BusinessUnitId: '6d1c3b2a-0000-4000-8000-0000000000b0', PrivilegeName: m ? m[1] : '' }]
  });
}

/**
 * Dataverse der Fälle: Leserecht auf Verbindungsreferenzen (RetrieveUserPrivilegeByPrivilegeName – nur für die Fälle mit fehlenden
 * Rechten), Copilot-Agenten und deren Zuordnung zu Verbindungsreferenzen; sonst undefined.
 */
export function mockConnDataverse(url: string): Promise<IMockResponse> | undefined {
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return undefined;
  }
  const host = u.hostname.toLowerCase();
  const env = Object.keys(envs()).map(k => envs()[k]).filter(e => e.host === host && !!e.scenario)[0];
  const agent = env ? agentCall(u, env) : undefined;
  if (agent) {
    return new Promise(resolve => setTimeout(() => resolve(agent), 60));
  }
  const reach = env ? botDepth(u, env) : undefined;
  if (reach) {
    return new Promise(resolve => setTimeout(() => resolve(reach), 60));
  }
  if (decodeURIComponent(u.pathname).indexOf('prvReadconnectionreference') < 0) {
    return undefined;
  }
  const priv = env && env.scenario ? env.scenario.privilege : undefined;
  if (!priv) {
    return undefined;
  }
  return new Promise(resolve => setTimeout(() => resolve(priv === 'forbidden'
    ? respond(403, { error: { code: '0x80040220', message: 'The user with SystemUserId=6d1c3b2a-0000-4000-8000-00000000c0e0 in OrganizationContext is not a member of the organization.' } })
    : respond(200, { RolePrivileges: [{ Depth: 'Basic', PrivilegeId: '00000000-0000-4000-8000-0000000000ab', BusinessUnitId: '6d1c3b2a-0000-4000-8000-0000000000b0', PrivilegeName: 'prvReadconnectionreference' }] })), 120));
}

let seeded = false;

function refTable(rows: Record<string, unknown>[]): ITableDef {
  return {
    logicalName: 'connectionreference', entitySet: 'connectionreferences', displayName: 'Verbindungsreferenz',
    primaryId: 'connectionreferenceid', primaryName: 'connectionreferencelogicalname',
    attrs: [
      { name: 'connectionreferenceid', type: 'Uniqueidentifier', label: 'Verbindungsreferenz' },
      { name: 'connectionreferencelogicalname', type: 'String', label: 'Logischer Name' },
      { name: 'connectionreferencedisplayname', type: 'String', label: 'Anzeigename' },
      { name: 'connectionid', type: 'String', label: 'Verbindungs-ID' },
      { name: 'connectorid', type: 'String', label: 'Connector-ID' }
    ],
    rows
  };
}

/** Environments, deren Verbindungsreferenzen schon angelegt sind (je Host nur einmal – Tests dürfen Zeilen danach löschen) */
const seededHosts: { [host: string]: boolean } = {};

function seedHost(d: IDatabase): void {
  const host = d.host.toLowerCase();
  if (seededHosts[host]) {
    return;
  }
  seededHosts[host] = true;
  const env = Object.keys(envs()).map(k => envs()[k]).filter(e => e.host === host && !!e.scenario && !e.scenario.privilege)[0];
  if (!env || !env.scenario) {
    return;
  }
  const rows = (env.scenario.dvRefs || []).map((r, i) => ({
    connectionreferenceid: `7c0e${String(i).padStart(4, '0')}-0000-4000-8000-${d.host.length.toString(16).padStart(12, '0')}`,
    connectionreferencelogicalname: r.logical,
    connectionreferencedisplayname: r.logical,
    connectionid: r.connection,
    connectorid: `${API}${r.connector}`
  }));
  const existing = d.tables.connectionreference;
  if (!existing) {
    d.tables.connectionreference = refTable(rows);
    return;
  }
  // Tabelle gibt es schon (z. B. aus den Mocks „Solution gesamt löschen“): fehlende Spalten und Zeilen ergänzen statt überspringen
  refTable([]).attrs.forEach(a => {
    if (!existing.attrs.some(x => x.name === a.name)) {
      existing.attrs.push(a);
    }
  });
  rows.forEach(r => {
    if (!existing.rows.some(x => String(x.connectionreferenceid).toLowerCase() === r.connectionreferenceid.toLowerCase())) {
      existing.rows.push(r);
    }
  });
}

/**
 * Einhänge-Punkt in envDb (data.ts): legt die Tabelle „Verbindungsreferenz“ in den Environments der Fälle an. Beim ersten Aufruf
 * für alle Fälle (nicht jedes Environment läuft durch envDb), danach für das übergebene Environment.
 */
export function seedConnectionReferences(d: IDatabase): void {
  if (!seeded) {
    seeded = true;
    DATABASES.forEach(seedHost);
  }
  seedHost(d);
}

// ---------- Dataverse-Status je Environment (Verwaltungsschnittstelle BAP, wie Microsoft) ----------
const R_BAP_ENV = /^\/providers\/Microsoft\.BusinessAppPlatform\/scopes\/admin\/environments\/([^/]+)$/i;

/** Gehört der Aufruf zur Dataverse-Prüfung der Verbindungen (GET eines Environments mit api-version 2021-04-01)? */
export function connBapRoute(method: string, url: string): boolean {
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return false;
  }
  return method === 'GET' && /^api\.bap\.microsoft\.com$/i.test(u.hostname) && R_BAP_ENV.test(u.pathname) && u.searchParams.get('api-version') === '2021-04-01';
}

/** Antwort auf connBapRoute(): Environment mit linkedEnvironmentMetadata (Testfälle über window.__coeConnLiveDv). */
export function mockConnBap(url: string): IMockResponse {
  const u = new URL(url);
  const m = R_BAP_ENV.exec(u.pathname);
  const env = m ? envOf(m[1]) : undefined;
  if (w.__coeAdminDeny === 'forbidden') {
    return respond(403, { error: { code: 'Forbidden', message: 'The caller does not have permission to perform this action (Power Platform Administrator role required).' } });
  }
  if (!env) {
    return respond(404, { error: { code: 'EnvironmentNotFound', message: `The environment '${m ? decodeURIComponent(m[1]) : ''}' could not be found.` } });
  }
  const cases = w.__coeConnLiveDv || {};
  const has = Object.prototype.hasOwnProperty.call(cases, env.display);
  const c = has ? cases[env.display] : undefined;
  if (c === 'error') {
    return respond(500, { error: { code: 'InternalServerError', message: 'Die Verwaltungsschnittstelle ist vorübergehend nicht verfügbar.' } });
  }
  const instanceUrl = has ? (c && c !== 'provisioning' ? c : '') : env.host ? `https://${env.host}/` : '';
  const unique = `unq${env.name.replace(/-/g, '').slice(0, 12)}`;
  const meta = c === 'provisioning' ? { uniqueName: unique, instanceState: 'NotReady' }
    : instanceUrl ? { instanceUrl, uniqueName: unique, instanceState: 'Ready', version: '9.2.25111.00000' } : undefined;
  return respond(200, {
    id: `/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/${env.name}`, name: env.name,
    properties: {
      displayName: env.display, environmentSku: env.sku, isDefault: /^default$/i.test(env.sku),
      states: { management: { id: 'Ready' } }, linkedEnvironmentMetadata: meta
    }
  });
}

// ---------- Hilfen für Tests ----------
function envByDisplay(display: string): IEnvInfo | undefined {
  return Object.keys(envs()).map(k => envs()[k]).filter(e => e.display === display)[0];
}

w.__coeConnMock = {
  /** Verbindungsreferenz im Dataverse des Environments anlegen */
  addRef: (display, ref) => {
    const env = envByDisplay(display);
    const d = env ? DATABASES.filter(x => x.host.toLowerCase() === env.host)[0] : undefined;
    if (!env || !d) {
      return false;
    }
    seedConnectionReferences(d);
    if (!d.tables.connectionreference) {
      d.tables.connectionreference = refTable([]);
    }
    const n = d.tables.connectionreference.rows.length;
    d.tables.connectionreference.rows.push({
      connectionreferenceid: `7c1e${String(n).padStart(4, '0')}-0000-4000-8000-${Date.now().toString(16).slice(-12).padStart(12, '0')}`,
      connectionreferencelogicalname: ref.logical, connectionreferencedisplayname: ref.logical, connectionid: ref.connection, connectorid: `${API}${ref.connector}`
    });
    return true;
  },
  /** Dataverse-Adresse im CoE ändern (die Simulation der Environments behält die echte Adresse) */
  setCoeUrl: (display, url) => {
    const env = envByDisplay(display);
    const coe = DATABASES.filter(d => d.host === COE_HOST)[0];
    const row = env && coe ? coe.tables.admin_environment.rows.filter(r => String(r.admin_environmentname || '') === env.name)[0] : undefined;
    if (!row) {
      return false;
    }
    row.admin_environmentcdsinstanceurl = url || null;
    return true;
  }
};

/** Für Tests der Vorschau: Fälle zurücksetzen */
export function resetConnMock(): void {
  Object.keys(deleted).forEach(k => { delete deleted[k]; });
  Object.keys(listFailOnce).forEach(k => { delete listFailOnce[k]; });
  coeFlowCache = {};
  envCache = undefined;
}
