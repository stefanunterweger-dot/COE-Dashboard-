/* Simulierte Ziel-Environments für „Solution gesamt löschen“ (1.24.0): Systemtabellen (Solutions, Komponenten, Metadaten),
   Funktionen (Rollenprüfung, RetrieveDependenciesFor…, RetrieveTotalRecordCount, UninstallSolutionAsync, asyncoperations)
   und Beispiel-Kandidaten im CoE. Keine Zufallszahlen – alle IDs und Daten sind fest, die übrigen Beispieldaten bleiben unverändert.
   Testhilfe: window.__solPurgeMock.touch('<uniquename>') ändert die Version (Hash der Vorschau), window.__solPurgeMock.calls protokolliert. */
import type { IAttr, IDatabase, ITableDef } from './data';
import type { IMockResponse } from './odata';

type Row = Record<string, unknown>;
const DAY = 86400000;
const NOW = Date.now();
const ago = (days: number): string => new Date(NOW - days * DAY).toISOString().replace(/\.\d{3}Z$/, 'Z');
/** feste GUID: Präfix (8 Hex-Zeichen) + laufende Nummer */
const fid = (prefix: string, n: number): string => `${prefix}-0000-4000-8000-${String(n).padStart(12, '0')}`;
const SOL = (n: number): string => fid('5011a000', n);   // CoE-Zeilen (admin_solution)
const ENVSOL = (n: number): string => fid('5011b000', n); // Solution-ID im Environment
const CMP = (n: number): string => fid('5011c000', n);    // Komponenten (Datensätze)
const MKR = (n: number): string => fid('5011d000', n);    // Maker
const RES = (n: number): string => fid('5011e000', n);    // Apps/Flows (CoE-ID = ID im Environment)
const META_ID = (n: number): string => fid('5011f000', n); // Metadaten (Tabellen, Spalten)
/** deterministische Zahl aus einem Text (für Datumsangaben der übrigen Beispiel-Solutions) */
const hashNum = (s: string): number => {
  let h = 5381;
  for (let i = 0; i < s.length; i++) {
    h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  }
  return Math.abs(h);
};
const DEFAULT_SOLUTION_ID = 'fd140aaf-4df4-11dd-bd17-0019b9312238';
const SYSADMIN_TEMPLATE = '627090ff-40a3-4053-8790-584edc5be201';
const CONNREF_TYPE = 10150;

const A = (name: string, type: string, label: string, target?: string): IAttr => ({ name, type, label, target });
const STD = (): IAttr[] => [A('statecode', 'State', 'Status'), A('createdon', 'DateTime', 'Erstellt am'), A('modifiedon', 'DateTime', 'Geändert am')];
function table(logicalName: string, entitySet: string, displayName: string, primaryId: string, primaryName: string, attrs: IAttr[], rows: Row[] = []): ITableDef {
  return { logicalName, entitySet, displayName, primaryId, primaryName, attrs: [A(primaryId, 'Uniqueidentifier', displayName)].concat(attrs, STD()), rows };
}
/** fehlende Spalten an eine vorhandene Tabelle anhängen (z. B. „ismanaged“) */
function ensureAttrs(t: ITableDef | undefined, attrs: IAttr[]): void {
  if (!t) {
    return;
  }
  attrs.forEach(a => {
    if (!t.attrs.some(x => x.name === a.name)) {
      t.attrs.push(a);
    }
  });
}

// ---------- Systemtabellen je Environment (Einhängen in envDb) ----------

/** Ergänzt die Tabellen eines Environments um alles, was die Live-Vorschau des Gesamt-Löschens liest. */
export function solPurgeEnvTables(d: IDatabase): void {
  const add = (t: ITableDef): void => {
    if (!d.tables[t.logicalName]) {
      d.tables[t.logicalName] = t;
    }
  };
  ensureAttrs(d.tables.solutioncomponent, [A('rootcomponentbehavior', 'Integer', 'Verhalten der Stammkomponente'), A('ismetadata', 'Boolean', 'Ist Metadaten')]);
  ['workflow', 'canvasapp', 'appmodule'].forEach(n => ensureAttrs(d.tables[n], [A('ismanaged', 'Boolean', 'Verwaltet')]));
  ensureAttrs(d.tables.appmodule, [A('uniquename', 'String', 'Eindeutiger Name')]);
  add(table('solution', 'solutions', 'Lösung', 'solutionid', 'friendlyname', [
    A('friendlyname', 'String', 'Anzeigename'), A('uniquename', 'String', 'Name'), A('version', 'String', 'Version'), A('ismanaged', 'Boolean', 'Paket-Typ'),
    A('isvisible', 'Boolean', 'Ist sichtbar'), A('publisherid', 'Lookup', 'Herausgeber', 'publisher'), A('installedon', 'DateTime', 'Installiert am'),
    A('description', 'Memo', 'Beschreibung')
  ]));
  // auch die vorhandene Solution-Tabelle (Default-Environment) kennt Patches
  ensureAttrs(d.tables.solution, [A('parentsolutionid', 'Lookup', 'Übergeordnete Lösung', 'solution')]);
  add(table('publisher', 'publishers', 'Herausgeber', 'publisherid', 'friendlyname', [A('friendlyname', 'String', 'Anzeigename'), A('uniquename', 'String', 'Name')]));
  add(table('msdyn_solutioncomponentsummary', 'msdyn_solutioncomponentsummaries', 'Lösungskomponentenübersicht', 'msdyn_solutioncomponentsummaryid', 'msdyn_displayname', [
    A('msdyn_solutionid', 'Uniqueidentifier', 'Lösung'), A('msdyn_objectid', 'Uniqueidentifier', 'Objekt-ID'), A('msdyn_componenttypename', 'String', 'Typ'),
    A('msdyn_displayname', 'String', 'Anzeigename'), A('msdyn_name', 'String', 'Name'), A('msdyn_primaryentityname', 'String', 'Primäre Entität')
  ]));
  add(table('environmentvariabledefinition', 'environmentvariabledefinitions', 'Umgebungsvariablendefinition', 'environmentvariabledefinitionid', 'schemaname', [
    A('schemaname', 'String', 'Schemaname'), A('displayname', 'String', 'Anzeigename'), A('ismanaged', 'Boolean', 'Verwaltet')
  ]));
  add(table('environmentvariablevalue', 'environmentvariablevalues', 'Umgebungsvariablenwert', 'environmentvariablevalueid', 'schemaname', [
    A('schemaname', 'String', 'Schemaname'), A('ismanaged', 'Boolean', 'Verwaltet')
  ]));
  add(table('webresource', 'webresourceset', 'Webressource', 'webresourceid', 'name', [
    A('name', 'String', 'Name'), A('displayname', 'String', 'Anzeigename'), A('ismanaged', 'Boolean', 'Verwaltet')
  ]));
  add(table('systemform', 'systemforms', 'Formular', 'formid', 'name', [A('name', 'String', 'Name'), A('objecttypecode', 'String', 'Tabelle'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  add(table('savedquery', 'savedqueries', 'Ansicht', 'savedqueryid', 'name', [A('name', 'String', 'Name'), A('returnedtypecode', 'String', 'Tabelle'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  add(table('savedqueryvisualization', 'savedqueryvisualizations', 'Diagramm', 'savedqueryvisualizationid', 'name', [
    A('name', 'String', 'Name'), A('primaryentitytypecode', 'String', 'Tabelle'), A('ismanaged', 'Boolean', 'Verwaltet')
  ]));
  add(table('sitemap', 'sitemaps', 'Siteübersicht', 'sitemapid', 'sitemapname', [A('sitemapname', 'String', 'Name'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  add(table('role', 'roles', 'Sicherheitsrolle', 'roleid', 'name', [A('name', 'String', 'Name'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  ensureConnRefTable(d);
}

const CONNREF_ATTRS = (): IAttr[] => [
  A('connectionreferencelogicalname', 'String', 'Logischer Name'), A('connectionreferencedisplayname', 'String', 'Anzeigename'),
  A('connectionid', 'String', 'Verbindungs-ID'), A('connectorid', 'String', 'Connector-ID'), A('ismanaged', 'Boolean', 'Verwaltet')
];
/** Verbindungsreferenzen: Tabelle anlegen bzw. (falls schon vorhanden, z. B. aus den Verbindungs-Mocks) um fehlende Spalten ergänzen */
function ensureConnRefTable(d: IDatabase): ITableDef {
  if (!d.tables.connectionreference) {
    d.tables.connectionreference = table('connectionreference', 'connectionreferences', 'Verbindungsreferenz', 'connectionreferenceid', 'connectionreferencedisplayname', CONNREF_ATTRS());
  }
  ensureAttrs(d.tables.connectionreference, CONNREF_ATTRS());
  return d.tables.connectionreference;
}

function publisherId(d: IDatabase, friendly: string): string {
  const t = d.tables.publisher;
  if (!t) {
    return '';
  }
  const hit = t.rows.filter(r => String(r.friendlyname) === friendly)[0];
  if (hit) {
    return String(hit.publisherid);
  }
  const id = fid('5011ab00', hashNum(`${d.host}|${friendly}`) % 1000000);
  t.rows.push({ publisherid: id, friendlyname: friendly, uniquename: friendly.toLowerCase().replace(/[^a-z0-9]/g, ''), statecode: 0, createdon: ago(1800), modifiedon: ago(1800) });
  return id;
}

/** Solution-Zeile im Environment zu einer CoE-Solution (dieselbe ID wie admin_solutionenvtguid); setzt feste Datumswerte im CoE. */
export function solPurgeEnvSolution(d: IDatabase, sol: Row, envSolId: string): void {
  if (!sol.admin_solutionmodifiedon) {
    const age = 20 + (hashNum(envSolId) % 880);
    sol.admin_solutionmodifiedon = ago(age);
    sol.admin_solutioninstalledon = ago(age + 30 + (hashNum(String(sol.admin_name)) % 300));
  }
  const t = d.tables.solution;
  if (!t || t.rows.some(r => String(r.solutionid).toLowerCase() === envSolId.toLowerCase())) {
    return;
  }
  const managed = sol.admin_solutionismanaged === true;
  t.rows.push({
    solutionid: envSolId, uniquename: sol.admin_name, friendlyname: sol.admin_solutiondisplayname || sol.admin_name, version: managed ? '2.1.0.0' : '1.0.0.0',
    ismanaged: managed, isvisible: true, _publisherid_value: publisherId(d, String(sol.admin_solutionpublisher || 'Contoso IT')), _parentsolutionid_value: null,
    installedon: sol.admin_solutioninstalledon, description: null, statecode: 0, createdon: sol.admin_solutioninstalledon, modifiedon: sol.admin_solutionmodifiedon
  });
}

// ---------- Metadaten und Funktionen je Environment ----------
interface IMetaAttr { id: string; logical: string; label: string; custom: boolean; managed: boolean }
interface IMetaTable { id: string; logical: string; set: string; label: string; custom: boolean; managed: boolean; attrs: IMetaAttr[] }
interface IDep { id: string; type: number }
interface IEnvMeta {
  tables: IMetaTable[];
  /** RetrieveDependenciesForDelete: Objekt-ID → abhängige Komponenten */
  deps: { [objectId: string]: IDep[] };
  /** RetrieveDependenciesForUninstall: uniquename → abhängige Komponenten */
  uninstallDeps: { [uniq: string]: IDep[] };
  /** ohne Rolle „Systemadministrator“, bis applyAdminRole für diese Power-Platform-ID aufgerufen wurde */
  noRoleUntil?: string;
  connrefs: Row[];
}
const META: { [host: string]: IEnvMeta } = {};
let DBS: IDatabase[] = [];
const OPS: { [id: string]: { host: string; uniq: string; polls: number } } = {};
let opCount = 0;

interface ISolPurgeWindow {
  __solPurgeMock?: { calls: string[]; touch: (uniq: string) => boolean };
  __coeDeletes?: string[];
  __coeAdminCalls?: { method: string; url: string; body: unknown }[];
  __coeDenyHosts?: string[];
}
const w = window as unknown as ISolPurgeWindow;

function dbOf(host: string): IDatabase | undefined {
  return DBS.filter(d => d.host.toLowerCase() === host.toLowerCase())[0];
}

// ---------- Beispiel-Kandidaten ----------
export interface ISolPurgeSeed {
  dbs: IDatabase[];
  envDb: (host: string) => IDatabase;
  makers: Row[];
  humans: Row[];
  solutions: Row[];
  apps: Row[];
  flows: Row[];
  environments: Row[];
}

/** Legt die Beispiel-Kandidaten an (CoE-Zeilen + Inhalt in den Ziel-Environments). Einmal nach dem Befüllen der Solutions aufrufen. */
export function seedSolPurgeFixtures(s: ISolPurgeSeed): void {
  DBS = s.dbs;
  const env = (name: string): Row => s.environments.filter(e => e.admin_displayname === name)[0];
  const hostOf = (e: Row): string => String(e.admin_environmentcdsinstanceurl || '').replace(/^https:\/\//, '').replace(/\/$/, '');
  const envA = env('Einkauf Sandbox');
  const envB = env('Marketing Kampagnen');
  const envC = env('HR Test');
  if (!envA || !envB || !envC) {
    return;
  }
  const valid = s.humans.filter(h => h.admin_displayname === 'Lena Brunner')[0] || s.humans[10];

  // Maker: gelöscht (orphaned, Konto laut CoE noch aktiv), deaktiviert, Dienstprinzipal (vom CoE fälschlich als gelöscht markiert)
  const maker = (n: number, name: string, upn: string, enabled: boolean, orphaned: boolean, spn: boolean): Row => {
    const m: Row = {
      admin_makerid: MKR(n), admin_displayname: name, admin_userprincipalname: upn, admin_useremail: upn, admin_department: spn ? '' : 'Einkauf',
      admin_company: 'Contoso GmbH', admin_country: 'Österreich', admin_city: 'Wien', admin_jobtitle: spn ? '' : 'Sachbearbeiter:in',
      admin_userisguest: false, admin_accountenabled: enabled, admin_makerisorphaned: orphaned, admin_userisserviceprinciple: spn,
      admin_numberofapps: 0, admin_numberofflows: 0, admin_numberofenvironments: 0, statecode: 0, createdon: ago(1600), modifiedon: ago(5)
    };
    s.makers.push(m);
    return m;
  };
  const mOrph = maker(1, 'Gerhard Altmann', 'gerhard.altmann@contoso.com', true, true, false);
  const mDis = maker(2, 'Ines Wallner', 'ines.wallner@contoso.com', false, false, false);
  const mSpn = maker(3, 'Kampagnen-Automation (Dienstprinzipal)', '', true, true, true);

  const app = (n: number, e: Row, name: string, owner: Row, launched: number | null, modified: number): Row => {
    const a: Row = {
      admin_appid: RES(n), admin_displayname: name, _admin_appowner_value: owner.admin_makerid, _admin_appenvironment_value: e.admin_environmentid,
      admin_appenvironmentid: e.admin_environmentname, admin_powerappstype: 597910000, cr5d5_appisorphaned: 'No',
      admin_applastlaunchedon: launched === null ? null : ago(launched), admin_appmodifiedon: ago(modified), admin_appcreatedon: ago(modified + 200),
      admin_appdeleted: false, admin_appplanclassification: 'Standard', admin_appsharedusers: 3, admin_appsharedgroups: 0, admin_launchesinthepast30days: null,
      admin_issolutionapp: true, statecode: 0, createdon: ago(modified + 200), modifiedon: ago(4)
    };
    s.apps.push(a);
    return a;
  };
  const flow = (n: number, e: Row, name: string, owner: Row, state: string, modified: number): Row => {
    const f: Row = {
      admin_flowid: RES(n), admin_displayname: name, _admin_flowcreator_value: owner.admin_makerid, _admin_derivedowner_value: owner.admin_makerid,
      _admin_flowenvironment_value: e.admin_environmentid, admin_flowenvironmentid: e.admin_environmentname, admin_flowidstring: RES(n),
      admin_flowstate: state, cr5d5_flowisorphaned: 'No', cr5d5_flowtrigger: 'Request : manual', admin_flowmodifiedon: ago(modified),
      admin_flowcreatedon: ago(modified + 300), admin_flowdeleted: false, admin_flowispublished: true, admin_issolutionflow: true,
      statecode: 0, createdon: ago(modified + 300), modifiedon: ago(4)
    };
    s.flows.push(f);
    return f;
  };
  interface ISolSpec {
    n: number; uniq: string; name: string; e: Row; managed?: boolean; publisher?: string; creator?: Row; owner?: Row; former?: string;
    modified: number; apps?: Row[]; flows?: Row[]; version?: string; envRow?: boolean;
  }
  const coeSol = (x: ISolSpec): Row => {
    const row: Row = {
      admin_solutionid: SOL(x.n), admin_name: x.uniq, admin_solutiondisplayname: x.name, _admin_solutionenvironment_value: x.e.admin_environmentid,
      _admin_solutioncreator_value: x.creator ? x.creator.admin_makerid : null, _admin_solutionowner_value: x.owner ? x.owner.admin_makerid : null,
      admin_solutioncreatordisplayname: x.creator ? x.creator.admin_displayname : (x.former || null),
      admin_solutionpublisher: x.publisher || 'Contoso IT', admin_solutionismanaged: !!x.managed, admin_solutiondeleted: false,
      admin_solutionenvtguid: ENVSOL(x.n), admin_solutionenvtobjectguidstring: `${String(x.e.admin_environmentid)}_${ENVSOL(x.n)}`,
      admin_solutionmodifiedon: ago(x.modified), admin_solutioninstalledon: ago(x.modified + 120), admin_solutioncreatedon: ago(x.modified + 120),
      statecode: 0, createdon: ago(x.modified + 120), modifiedon: ago(3),
      __nav_admin_PPSolution_Apps: (x.apps || []).map(a => a.admin_appid), __nav_admin_PPSolution_Flow: (x.flows || []).map(f => f.admin_flowid)
    };
    s.solutions.push(row);
    const d = s.envDb(hostOf(x.e));
    if (x.envRow !== false && d.tables.solution) {
      d.tables.solution.rows.push({
        solutionid: ENVSOL(x.n), uniquename: x.uniq, friendlyname: x.name, version: x.version || (x.managed ? '3.2.0.1' : '1.0.0.3'), ismanaged: !!x.managed,
        isvisible: true, _publisherid_value: publisherId(d, x.publisher || 'Contoso IT'), _parentsolutionid_value: null, installedon: ago(x.modified + 120),
        description: null, statecode: 0, createdon: ago(x.modified + 120), modifiedon: ago(x.modified)
      });
    }
    return row;
  };

  const a1 = app(1, envA, 'Reisekosten-App', mOrph, 420, 430);
  const a5 = app(5, envA, 'Besucheranmeldung', valid, 20, 300);
  const f1 = flow(11, envA, 'Reisekosten – Genehmigung', mOrph, 'Stopped', 400);
  const f2 = flow(12, envA, 'Lagerbestand – Abgleich', mOrph, 'Stopped', 500);
  const f3 = flow(13, envB, 'Kampagne – Versand', mOrph, 'Stopped', 450);
  const f4 = flow(14, envC, 'Urlaubsantrag – Erinnerung', mOrph, 'Stopped', 380);
  const f6 = flow(16, envA, 'Fuhrpark – Fahrtenbuch', mOrph, 'Started', 400);
  const f11 = flow(21, envA, 'Altdaten – Export', mOrph, 'Stopped', 700);

  coeSol({ n: 1, uniq: 'ContosoReisekosten', name: 'Reisekosten', e: envA, creator: mOrph, modified: 410, apps: [a1], flows: [f1] });
  coeSol({ n: 2, uniq: 'ContosoLagerbestand', name: 'Lagerbestand', e: envA, creator: mDis, modified: 520, flows: [f2] });
  coeSol({ n: 3, uniq: 'ContosoKampagnenplaner', name: 'Kampagnenplaner', e: envB, managed: true, publisher: 'Contoso Marketing', creator: mSpn, modified: 460, flows: [f3] });
  coeSol({ n: 4, uniq: 'ContosoUrlaubsplaner', name: 'Urlaubsplaner', e: envC, creator: mOrph, modified: 390, flows: [f4] });
  coeSol({ n: 5, uniq: 'ContosoGaesteverwaltung', name: 'Besuchermanagement', e: envA, former: 'Walter Kern', modified: 300, apps: [a5] });
  coeSol({ n: 6, uniq: 'ContosoFuhrpark', name: 'Fuhrpark', e: envA, creator: mDis, modified: 400, flows: [f6] });
  coeSol({ n: 7, uniq: 'ContosoInventur', name: 'Inventur', e: envA, creator: mOrph, owner: valid, modified: 500 });
  coeSol({ n: 8, uniq: 'ContosoSchulungen', name: 'Schulungsplanung', e: envB, creator: valid, owner: mDis, modified: 600 });
  coeSol({ n: 9, uniq: 'Crd7c1e5', name: 'Common Data Services Default Solution', e: envA, publisher: 'CDS Default Publisher', creator: mOrph, modified: 30 });
  coeSol({ n: 10, uniq: 'msdynce_Sales', name: 'Dynamics 365 Sales', e: envB, managed: true, publisher: 'Microsoft Dynamics 365', creator: mDis, modified: 200 });
  coeSol({ n: 11, uniq: 'ContosoLangzeitarchiv', name: 'Altdaten-Archiv', e: envA, creator: mOrph, modified: 700, flows: [f11] });

  // ----- Environment A (Einkauf Sandbox): Reisekosten (löschbar), Lagerbestand (von außen verwendet), Altdaten (Hash-Test) -----
  const dA = s.envDb(hostOf(envA));
  const dB = s.envDb(hostOf(envB));
  const dC = s.envDb(hostOf(envC));
  [dA, dB, dC].forEach(d => {
    if (d.tables.solutioncomponentdefinition && !d.tables.solutioncomponentdefinition.rows.some(r => r.solutioncomponenttype === CONNREF_TYPE)) {
      d.tables.solutioncomponentdefinition.rows.push({ solutioncomponentdefinitionid: fid('5011ac00', CONNREF_TYPE), solutioncomponenttype: CONNREF_TYPE, primaryentityname: 'connectionreference' });
    }
  });
  const comp = (d: IDatabase, sol: string, type: number, objectid: string, behavior: number, summary?: { type: string; name: string; entity?: string }): void => {
    d.tables.solutioncomponent.rows.push({
      solutioncomponentid: fid('5011cc00', d.tables.solutioncomponent.rows.length + 1 + hashNum(d.host) % 1000 * 1000), _solutionid_value: sol,
      componenttype: type, objectid, rootcomponentbehavior: behavior, ismetadata: [1, 2, 3, 9, 10].indexOf(type) >= 0
    });
    if (summary && d.tables.msdyn_solutioncomponentsummary) {
      d.tables.msdyn_solutioncomponentsummary.rows.push({
        msdyn_solutioncomponentsummaryid: fid('5011cd00', d.tables.msdyn_solutioncomponentsummary.rows.length + 1), msdyn_solutionid: sol, msdyn_objectid: objectid,
        msdyn_componenttypename: summary.type, msdyn_displayname: summary.name, msdyn_name: summary.name, msdyn_primaryentityname: summary.entity || null
      });
    }
  };
  const push = (d: IDatabase, logical: string, row: Row): void => { d.tables[logical].rows.push({ statecode: 0, createdon: ago(900), modifiedon: ago(600), ...row }); };

  // Default-Solution (neutral) und eine weitere nicht verwaltete Solution „Contoso Gemeinsam“
  push(dA, 'solution', { solutionid: DEFAULT_SOLUTION_ID, uniquename: 'Default', friendlyname: 'Default Solution', version: '1.0', ismanaged: false, isvisible: false, _publisherid_value: publisherId(dA, 'Default Publisher'), _parentsolutionid_value: null });
  push(dA, 'solution', { solutionid: ENVSOL(50), uniquename: 'ContosoGemeinsam', friendlyname: 'Contoso Gemeinsam', version: '1.0.0.0', ismanaged: false, isvisible: true, _publisherid_value: publisherId(dA, 'Contoso IT'), _parentsolutionid_value: null, modifiedon: ago(30) });

  // Reisekosten: Flow (aus), Canvas App, eigene Tabelle mit 42 Datensätzen (+ Formular), Spalte an „Konto“, Verbindungsreferenz, Umgebungsvariable,
  // Webressource (auch in „Contoso Gemeinsam“ → bleibt), Verweis auf die Systemtabelle „Konto“ (bleibt)
  const s1 = ENVSOL(1);
  push(dA, 'workflow', { workflowid: f1.admin_flowid, name: f1.admin_displayname, category: 5, statecode: 0, ismanaged: false, modifiedon: ago(400) });
  comp(dA, s1, 29, String(f1.admin_flowid), 0, { type: 'Workflow', name: String(f1.admin_displayname) });
  push(dA, 'canvasapp', { canvasappid: a1.admin_appid, displayname: a1.admin_displayname, name: 'cr8a1_reisekostenapp_8f2a1', ismanaged: false });
  comp(dA, s1, 300, String(a1.admin_appid), 0, { type: 'Canvas App', name: String(a1.admin_displayname) });
  comp(dA, DEFAULT_SOLUTION_ID, 300, String(a1.admin_appid), 0);
  comp(dA, s1, 1, META_ID(1), 0, { type: 'Entity', name: 'Reiseantrag', entity: 'cr8a1_reiseantrag' });
  push(dA, 'systemform', { formid: CMP(20), name: 'Reiseantrag (Hauptformular)', objecttypecode: 'cr8a1_reiseantrag', ismanaged: false });
  comp(dA, s1, 60, CMP(20), 0, { type: 'System Form', name: 'Reiseantrag (Hauptformular)', entity: 'cr8a1_reiseantrag' });
  push(dA, 'savedquery', { savedqueryid: CMP(21), name: 'Aktive Reiseanträge', returnedtypecode: 'cr8a1_reiseantrag', ismanaged: false });
  comp(dA, s1, 1, META_ID(10), 2, { type: 'Entity', name: 'Konto', entity: 'account' });
  comp(dA, s1, 2, META_ID(11), 0, { type: 'Attribute', name: 'Reisebudget', entity: 'account' });
  ensureConnRefTable(dA);
  const connRef: Row = {
    connectionreferenceid: CMP(30), connectionreferencelogicalname: 'cr8a1_sharedoffice365_5011c', connectionreferencedisplayname: 'Office 365 Outlook (Reisekosten)',
    connectionid: 'a5d1c0de9a7b4c1e8f0012345678abcd', connectorid: '/providers/Microsoft.PowerApps/apis/shared_office365', ismanaged: false,
    statecode: 0, createdon: ago(900), modifiedon: ago(400)
  };
  comp(dA, s1, CONNREF_TYPE, CMP(30), 0, { type: 'Connection Reference', name: 'Office 365 Outlook (Reisekosten)' });
  push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: CMP(40), schemaname: 'cr8a1_GenehmigerEmail', displayname: 'Genehmiger-E-Mail', ismanaged: false });
  comp(dA, s1, 380, CMP(40), 0, { type: 'Environment Variable Definition', name: 'Genehmiger-E-Mail' });
  push(dA, 'environmentvariablevalue', { environmentvariablevalueid: CMP(41), schemaname: 'cr8a1_GenehmigerEmail', ismanaged: false });
  comp(dA, s1, 381, CMP(41), 0, { type: 'Environment Variable Value', name: 'cr8a1_GenehmigerEmail' });
  push(dA, 'webresource', { webresourceid: CMP(50), name: 'cr8a1_/img/logo.png', displayname: 'Logo Reisekosten', ismanaged: false });
  comp(dA, s1, 61, CMP(50), 0, { type: 'Web Resource', name: 'Logo Reisekosten' });
  comp(dA, ENVSOL(50), 61, CMP(50), 0);
  // Datentabelle der eigenen Tabelle (jüngste Änderung vor 380 Tagen)
  dA.tables.cr8a1_reiseantrag = table('cr8a1_reiseantrag', 'cr8a1_reiseantrags', 'Reiseantrag', 'cr8a1_reiseantragid', 'cr8a1_name', [A('cr8a1_name', 'String', 'Name')],
    Array.from({ length: 42 }, (_x, i) => ({ cr8a1_reiseantragid: fid('5011ce00', i + 1), cr8a1_name: `Reise ${i + 1}`, statecode: 0, createdon: ago(900 - i * 10), modifiedon: ago(380 + i * 12) })));

  // Lagerbestand: Flow (aus) + Umgebungsvariable, die ein Flow außerhalb der Solution verwendet → gesperrt
  const s2 = ENVSOL(2);
  push(dA, 'workflow', { workflowid: f2.admin_flowid, name: f2.admin_displayname, category: 5, statecode: 0, ismanaged: false, modifiedon: ago(500) });
  comp(dA, s2, 29, String(f2.admin_flowid), 0, { type: 'Workflow', name: String(f2.admin_displayname) });
  push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: CMP(60), schemaname: 'cr8a1_Lagerort', displayname: 'Lagerort', ismanaged: false });
  comp(dA, s2, 380, CMP(60), 0, { type: 'Environment Variable Definition', name: 'Lagerort' });
  push(dA, 'workflow', { workflowid: CMP(61), name: 'Inventur-Export (andere Solution)', category: 5, statecode: 1, ismanaged: false, modifiedon: ago(10) });

  // Altdaten-Archiv: nur ein Flow (aus) – für den Test „geändert seit der Vorschau“
  const s11 = ENVSOL(11);
  push(dA, 'workflow', { workflowid: f11.admin_flowid, name: f11.admin_displayname, category: 5, statecode: 0, ismanaged: false, modifiedon: ago(700) });
  comp(dA, s11, 29, String(f11.admin_flowid), 0, { type: 'Workflow', name: String(f11.admin_displayname) });

  // ----- Environment B (Marketing Kampagnen): Kampagnenplaner (verwaltet → Deinstallation), Schulungsplanung -----
  const s3 = ENVSOL(3);
  push(dB, 'workflow', { workflowid: f3.admin_flowid, name: f3.admin_displayname, category: 5, statecode: 0, ismanaged: true, modifiedon: ago(450) });
  comp(dB, s3, 29, String(f3.admin_flowid), 0, { type: 'Workflow', name: String(f3.admin_displayname) });
  comp(dB, s3, 1, META_ID(30), 0, { type: 'Entity', name: 'Kampagne', entity: 'mkt_kampagne' });
  comp(dB, s3, 26, CMP(70), 0, { type: 'Saved Query', name: 'Aktive Kampagnen', entity: 'mkt_kampagne' });
  dB.tables.mkt_kampagne = table('mkt_kampagne', 'mkt_kampagnes', 'Kampagne', 'mkt_kampagneid', 'mkt_name', [A('mkt_name', 'String', 'Name')],
    Array.from({ length: 7 }, (_x, i) => ({ mkt_kampagneid: fid('5011cf00', i + 1), mkt_name: `Kampagne ${2023 + (i % 3)}/${i + 1}`, statecode: 0, createdon: ago(800), modifiedon: ago(400 + i * 20) })));
  const s8 = ENVSOL(8);
  push(dB, 'workflow', { workflowid: CMP(80), name: 'Schulungseinladung', category: 5, statecode: 0, ismanaged: false, modifiedon: ago(600) });
  comp(dB, s8, 29, CMP(80), 0, { type: 'Workflow', name: 'Schulungseinladung' });

  // ----- Environment C (HR Test): ohne Rolle „Systemadministrator“, bis „Mich als Systemadministrator hinzufügen“ -----
  const s4 = ENVSOL(4);
  push(dC, 'workflow', { workflowid: f4.admin_flowid, name: f4.admin_displayname, category: 5, statecode: 0, ismanaged: false, modifiedon: ago(380) });
  comp(dC, s4, 29, String(f4.admin_flowid), 0, { type: 'Workflow', name: String(f4.admin_displayname) });

  META[dA.host.toLowerCase()] = {
    tables: [
      { id: META_ID(1), logical: 'cr8a1_reiseantrag', set: 'cr8a1_reiseantrags', label: 'Reiseantrag', custom: true, managed: false, attrs: [
        { id: META_ID(2), logical: 'cr8a1_reiseantragid', label: 'Reiseantrag', custom: true, managed: false },
        { id: META_ID(3), logical: 'cr8a1_name', label: 'Name', custom: true, managed: false },
        { id: META_ID(4), logical: 'cr8a1_betrag', label: 'Betrag', custom: true, managed: false }
      ] },
      { id: META_ID(10), logical: 'account', set: 'accounts', label: 'Konto', custom: false, managed: true, attrs: [
        { id: META_ID(12), logical: 'accountid', label: 'Konto', custom: false, managed: true },
        { id: META_ID(13), logical: 'name', label: 'Kontoname', custom: false, managed: true },
        { id: META_ID(11), logical: 'cr8a1_reisebudget', label: 'Reisebudget', custom: true, managed: false }
      ] }
    ],
    deps: {
      // Verbindungsreferenz und Umgebungsvariable werden vom Flow derselben Solution verwendet (innerhalb der Löschmenge)
      [CMP(30)]: [{ id: String(f1.admin_flowid), type: 29 }],
      [CMP(40)]: [{ id: String(f1.admin_flowid), type: 29 }],
      // Formular gehört zur eigenen Tabelle (geht mit ihr)
      [META_ID(1)]: [{ id: CMP(20), type: 60 }],
      // Umgebungsvariable „Lagerort“: von einem Flow außerhalb der Solution verwendet
      [CMP(60)]: [{ id: CMP(61), type: 29 }]
    },
    uninstallDeps: {},
    connrefs: [connRef]
  };
  META[dB.host.toLowerCase()] = {
    tables: [
      { id: META_ID(30), logical: 'mkt_kampagne', set: 'mkt_kampagnes', label: 'Kampagne', custom: true, managed: true, attrs: [
        { id: META_ID(31), logical: 'mkt_kampagneid', label: 'Kampagne', custom: true, managed: true },
        { id: META_ID(32), logical: 'mkt_name', label: 'Name', custom: true, managed: true }
      ] }
    ],
    deps: {},
    uninstallDeps: {},
    connrefs: []
  };
  META[dC.host.toLowerCase()] = { tables: [], deps: {}, uninstallDeps: {}, noRoleUntil: String(envC.admin_environmentname), connrefs: [] };
  ensureFixtureRows(dA.host);

  w.__solPurgeMock = {
    calls: [],
    /** ändert die Version einer Solution im Environment (wie ein Import nach der Vorschau) */
    touch: (uniq: string): boolean => {
      let hit = false;
      DBS.forEach(d => (d.tables.solution ? d.tables.solution.rows : []).forEach(r => {
        if (String(r.uniquename).toLowerCase() === uniq.toLowerCase()) {
          const parts = String(r.version || '1.0.0.0').split('.');
          parts[parts.length - 1] = String(Number(parts[parts.length - 1] || 0) + 1);
          r.version = parts.join('.');
          hit = true;
        }
      }));
      return hit;
    }
  };
}

/** Bereits eingefügte Verbindungsreferenzen (Host|ID) – einmal eingefügt, nie wieder: sonst „lebt“ eine gelöschte Referenz wieder auf */
const fixtureRowsDone: { [key: string]: boolean } = {};

/** Verbindungsreferenzen der Beispiele sicherstellen (auch wenn eine andere Vorschau-Datei die Tabelle später anlegt) */
function ensureFixtureRows(host: string): void {
  const meta = META[host.toLowerCase()];
  const d = dbOf(host);
  if (!meta || !d || !meta.connrefs.length) {
    return;
  }
  const t = ensureConnRefTable(d);
  meta.connrefs.forEach(r => {
    const key = `${host.toLowerCase()}|${String(r.connectionreferenceid).toLowerCase()}`;
    if (fixtureRowsDone[key]) {
      return;
    }
    fixtureRowsDone[key] = true;
    if (!t.rows.some(x => String(x.connectionreferenceid).toLowerCase() === String(r.connectionreferenceid).toLowerCase())) {
      t.rows.push({ ...r });
    }
  });
}

// ---------- Anfragen ----------
function respond(status: number, body?: unknown): IMockResponse {
  const text = body === undefined ? '' : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: { get: () => null },
    json: () => Promise.resolve(text ? JSON.parse(text) : undefined),
    text: () => Promise.resolve(text)
  };
}
const notFound = (what: string): IMockResponse => respond(404, { error: { code: '0x80040217', message: `${what} Does Not Exist` } });
const label = (l: string): Row => ({ UserLocalizedLabel: { Label: l, LanguageCode: 1031 } });
const later = (r: IMockResponse, ms: number = 140): Promise<IMockResponse> => new Promise(resolve => setTimeout(() => resolve(r), ms));

function hasRole(meta: IEnvMeta | undefined): boolean {
  if (!meta || !meta.noRoleUntil) {
    return true;
  }
  const env = meta.noRoleUntil.toLowerCase();
  return (w.__coeAdminCalls || []).some(c => /\/user\/applyAdminRole$/i.test(c.url.split('?')[0]) && c.url.toLowerCase().indexOf(`/environments/${env}/`) >= 0);
}

/**
 * Beantwortet die Funktionen und Metadaten-Aufrufe der Live-Vorschau und des Gesamt-Löschens in den Ziel-Environments.
 * undefined = nicht zuständig (dann die allgemeine OData-Simulation).
 */
export function mockSolPurge(method: string, url: string, body?: string): Promise<IMockResponse> | undefined {
  let u: URL;
  try {
    u = new URL(url);
  } catch {
    return undefined;
  }
  if (!/^\/api\/data\/v9\.2\//.test(u.pathname)) {
    return undefined;
  }
  const host = u.hostname.toLowerCase();
  const d = dbOf(host);
  if (!d) {
    return undefined;
  }
  const meta = META[host];
  if (meta) {
    ensureFixtureRows(host);
  }
  const path = decodeURIComponent(u.pathname.replace(/^\/api\/data\/v9\.2\//, ''));
  const log = (): void => { if (w.__solPurgeMock) { w.__solPurgeMock.calls.push(`${method} ${host} ${path}${u.search ? decodeURIComponent(u.search) : ''}`); } };
  const denied = (w.__coeDenyHosts || []).map(h => h.toLowerCase());
  const answer = (r: IMockResponse): Promise<IMockResponse> => {
    log();
    return later(denied.indexOf(host) >= 0 ? respond(403, { error: { code: '0x80040220', message: 'Principal user is missing prvReadSolution privilege.' } }) : r);
  };
  const tables = meta ? meta.tables : [];
  const tableById = (id: string): IMetaTable | undefined => tables.filter(t => t.id.toLowerCase() === id.toLowerCase())[0];
  const tableByName = (n: string): IMetaTable | undefined => tables.filter(t => t.logical === n.toLowerCase())[0];
  const p1 = u.searchParams.get('@p1') || '';

  if (method === 'GET') {
    // Rolle „Systemadministrator“ der angemeldeten Person
    if (/^systemusers\([0-9a-f-]{36}\)\/systemuserroles_association$/i.test(path)) {
      return answer(respond(200, { value: hasRole(meta) ? [{ roleid: fid('5011aa00', 1), name: 'Systemadministrator', _roletemplateid_value: SYSADMIN_TEMPLATE }] : [] }));
    }
    if (/^RetrieveDependenciesForDelete\(ObjectId=@p1,ComponentType=@p2\)$/i.test(path)) {
      const deps = (meta && meta.deps[p1.toLowerCase()]) || [];
      return answer(respond(200, { value: deps.map(x => ({ dependentcomponentobjectid: x.id, dependentcomponenttype: x.type, requiredcomponentobjectid: p1, requiredcomponenttype: Number(u.searchParams.get('@p2')), dependencytype: 2 })) }));
    }
    if (/^RetrieveDependenciesForUninstall\(SolutionUniqueName=@p1\)$/i.test(path)) {
      const uniq = p1.replace(/^'|'$/g, '');
      const deps = (meta && meta.uninstallDeps[uniq.toLowerCase()]) || [];
      return answer(respond(200, { value: deps.map(x => ({ dependentcomponentobjectid: x.id, dependentcomponenttype: x.type, dependencytype: 2 })) }));
    }
    if (/^RetrieveTotalRecordCount\(EntityNames=@p1\)$/i.test(path)) {
      const names = (p1.match(/'([^']+)'/g) || []).map(x => x.replace(/'/g, ''));
      return answer(respond(200, { EntityRecordCountCollection: { Count: names.length, IsReadOnly: false, Keys: names, Values: names.map(n => (d.tables[n.toLowerCase()] ? d.tables[n.toLowerCase()].rows.length : 0)) } }));
    }
    let m = /^EntityDefinitions\(([0-9a-f-]{36})\)(\/Attributes)?$/i.exec(path);
    if (m) {
      const t = tableById(m[1]);
      if (!t) {
        return answer(notFound(`Entity With Id = ${m[1]}`));
      }
      if (m[2]) {
        return answer(respond(200, { value: t.attrs.map(a => ({ MetadataId: a.id, LogicalName: a.logical })) }));
      }
      return answer(respond(200, { MetadataId: t.id, LogicalName: t.logical, EntitySetName: t.set, IsCustomEntity: t.custom, IsManaged: t.managed, DisplayName: label(t.label) }));
    }
    m = /^EntityDefinitions\(LogicalName='([^']+)'\)\/Attributes\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const t = tableByName(m[1]);
      const a = t ? t.attrs.filter(x => x.id.toLowerCase() === m![2].toLowerCase())[0] : undefined;
      return answer(a ? respond(200, { MetadataId: a.id, LogicalName: a.logical, IsCustomAttribute: a.custom, IsManaged: a.managed, DisplayName: label(a.label) })
        : notFound(`Attribute With Id = ${m[2]}`));
    }
    m = /^EntityDefinitions\(LogicalName='([^']+)'\)$/i.exec(path);
    if (m && /MetadataId|IsCustomEntity/.test(u.searchParams.get('$select') || '') && tableByName(m[1])) {
      const t = tableByName(m[1])!;
      return answer(respond(200, { MetadataId: t.id, LogicalName: t.logical, EntitySetName: t.set, IsCustomEntity: t.custom, IsManaged: t.managed, DisplayName: label(t.label) }));
    }
    m = /^(RelationshipDefinitions|GlobalOptionSetDefinitions)\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      return answer(notFound(`${m[1]} With Id = ${m[2]}`));
    }
    m = /^asyncoperations\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const op = OPS[m[1].toLowerCase()];
      if (!op) {
        return answer(notFound(`asyncoperation With Id = ${m[1]}`));
      }
      op.polls++;
      if (op.polls < 3) {
        return answer(respond(200, { asyncoperationid: m[1], statecode: 2, statuscode: 20, message: null, friendlymessage: null }));
      }
      uninstalled(op.host, op.uniq);
      return answer(respond(200, { asyncoperationid: m[1], statecode: 3, statuscode: 30, message: null, friendlymessage: null }));
    }
    return undefined;
  }

  if (method === 'POST' && path === 'UninstallSolutionAsync') {
    const uniq = String((JSON.parse(body || '{}') as { SolutionUniqueName?: string }).SolutionUniqueName || '');
    const sol = d.tables.solution ? d.tables.solution.rows.filter(r => String(r.uniquename).toLowerCase() === uniq.toLowerCase() && r.ismanaged === true)[0] : undefined;
    if (!sol) {
      return answer(respond(404, { error: { code: '0x8004f015', message: `Die verwaltete Solution „${uniq}“ wurde nicht gefunden.` } }));
    }
    const id = fid('5011ad00', ++opCount);
    OPS[id] = { host, uniq, polls: 0 };
    return answer(respond(200, { '@odata.context': `https://${host}/api/data/v9.2/$metadata#Microsoft.Dynamics.CRM.UninstallSolutionAsyncResponse`, AsyncOperationId: id }));
  }

  if (method === 'DELETE') {
    let m = /^EntityDefinitions\(([0-9a-f-]{36})\)\/Attributes\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const t = tableById(m[1]);
      const i = t ? t.attrs.map(a => a.id.toLowerCase()).indexOf(m[2].toLowerCase()) : -1;
      if (!t || i < 0) {
        return answer(notFound(`Attribute With Id = ${m[2]}`));
      }
      t.attrs.splice(i, 1);
      (w.__coeDeletes = w.__coeDeletes || []).push(path);
      return answer(respond(204));
    }
    m = /^EntityDefinitions\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const t = tableById(m[1]);
      if (!t) {
        return answer(notFound(`Entity With Id = ${m[1]}`));
      }
      tables.splice(tables.indexOf(t), 1);
      delete d.tables[t.logical];
      (w.__coeDeletes = w.__coeDeletes || []).push(path);
      return answer(respond(204));
    }
    m = /^(RelationshipDefinitions|GlobalOptionSetDefinitions)\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      return answer(notFound(`${m[1]} With Id = ${m[2]}`));
    }
  }
  return undefined;
}

/** Nach erfolgreicher Deinstallation: Solution, ihre Komponenten und verwaltete Tabellen entfernen */
function uninstalled(host: string, uniq: string): void {
  const d = dbOf(host);
  if (!d || !d.tables.solution) {
    return;
  }
  const sol = d.tables.solution.rows.filter(r => String(r.uniquename).toLowerCase() === uniq.toLowerCase())[0];
  if (!sol) {
    return;
  }
  const id = String(sol.solutionid).toLowerCase();
  d.tables.solution.rows.splice(d.tables.solution.rows.indexOf(sol), 1);
  const comps = d.tables.solutioncomponent ? d.tables.solutioncomponent.rows.filter(r => String(r._solutionid_value).toLowerCase() === id) : [];
  const meta = META[host.toLowerCase()];
  comps.forEach(c => {
    d.tables.solutioncomponent.rows.splice(d.tables.solutioncomponent.rows.indexOf(c), 1);
    if (Number(c.componenttype) === 29 && d.tables.workflow) {
      // rows ist bei den Tabellen aus data.ts nur lesbar (Getter) – daher splice statt Zuweisung
      const wf = d.tables.workflow.rows;
      const i = wf.map(r => String(r.workflowid).toLowerCase()).indexOf(String(c.objectid).toLowerCase());
      if (i >= 0) {
        wf.splice(i, 1);
      }
    }
    if (Number(c.componenttype) === 1 && meta) {
      const t = meta.tables.filter(x => x.id.toLowerCase() === String(c.objectid).toLowerCase())[0];
      if (t) {
        meta.tables.splice(meta.tables.indexOf(t), 1);
        delete d.tables[t.logical];
      }
    }
  });
}
