/* Simulierte Ziel-Environments für „Solution gesamt löschen“ (1.24.0): Systemtabellen (Solutions, Komponenten, Metadaten),
   Funktionen (Rollenprüfung, RetrieveDependenciesFor…, RetrieveTotalRecordCount, UninstallSolutionAsync, asyncoperations)
   und Beispiel-Kandidaten im CoE. Keine Zufallszahlen – alle IDs und Daten sind fest, die übrigen Beispieldaten bleiben unverändert.
   Testhilfe: window.__solPurgeMock.touch('<uniquename>') ändert die Version (Hash der Vorschau), window.__solPurgeMock.calls protokolliert,
   window.__solPurgeMock.scenario('<name>', an?) schaltet Prüffälle zu bzw. ab (siehe SCENARIOS unten),
   window.__solPurgeMock.failDelete('<objectId>', status?) lässt das DELETE dieser Komponente mit dem Status scheitern (ohne Status: wieder normal;
   5xx mit „Retry-After: 0“, damit die Wiederholungen nicht warten).
   DELETEs beachten Abhängigkeiten (RetrieveDependenciesForDelete): Steht eine abhängige Komponente noch, lehnt die Simulation mit 400 ab.
   Für die Abdeckungsprüfung der App-Starts (7-Tage-Abschnitte) gibt es synthetische, gelöschte Apps ohne Environment und Solution (siehe unten). */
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
const META_ID = (n: number): string => fid('5011f000', n); // Metadaten (Tabellen, Spalten, Beziehungen)
const SU = (n: number): string => fid('5011ba00', n);     // Benutzer im Environment (systemuser)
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
  // reines Environment (keine statische Vorschau-Datenbank mit eigener Solution-Tabelle) – nur dort eine eigene Benutzertabelle anlegen,
  // damit Lookups der übrigen Vorschau-Datenbanken (z. B. Pipelines) weiter ihre Benutzer finden
  const pureEnv = !d.tables.solution;
  ensureAttrs(d.tables.solutioncomponent, [A('rootcomponentbehavior', 'Integer', 'Verhalten der Stammkomponente'), A('ismetadata', 'Boolean', 'Ist Metadaten'),
    A('rootsolutioncomponentid', 'Uniqueidentifier', 'Stammkomponente')]);
  ['workflow', 'canvasapp', 'appmodule'].forEach(n => ensureAttrs(d.tables[n], [A('ismanaged', 'Boolean', 'Verwaltet')]));
  ensureAttrs(d.tables.appmodule, [A('uniquename', 'String', 'Eindeutiger Name'), A('appmoduleidunique', 'Uniqueidentifier', 'Eindeutige App-ID')]);
  add(table('solution', 'solutions', 'Lösung', 'solutionid', 'friendlyname', [
    A('friendlyname', 'String', 'Anzeigename'), A('uniquename', 'String', 'Name'), A('version', 'String', 'Version'), A('ismanaged', 'Boolean', 'Paket-Typ'),
    A('isvisible', 'Boolean', 'Ist sichtbar'), A('publisherid', 'Lookup', 'Herausgeber', 'publisher'), A('installedon', 'DateTime', 'Installiert am'),
    A('description', 'Memo', 'Beschreibung')
  ]));
  // auch die vorhandene Solution-Tabelle (Default-Environment) kennt Patches und den Ersteller
  ensureAttrs(d.tables.solution, [A('parentsolutionid', 'Lookup', 'Übergeordnete Lösung', 'solution'), A('createdby', 'Lookup', 'Erstellt von', 'systemuser')]);
  if (d.tables.systemuser) {
    ensureAttrs(d.tables.systemuser, SYSTEMUSER_ATTRS());
  } else if (pureEnv) {
    add(table('systemuser', 'systemusers', 'Benutzer', 'systemuserid', 'fullname', SYSTEMUSER_ATTRS()));
  }
  add(table('systemuserroles', 'systemuserrolescollection', 'Rollenzuweisung (Benutzer)', 'systemuserroleid', 'systemuserroleid', [
    A('systemuserid', 'Uniqueidentifier', 'Benutzer'), A('roleid', 'Uniqueidentifier', 'Rolle')
  ]));
  add(table('teamroles', 'teamrolescollection', 'Rollenzuweisung (Team)', 'teamroleid', 'teamroleid', [A('teamid', 'Uniqueidentifier', 'Team'), A('roleid', 'Uniqueidentifier', 'Rolle')]));
  add(table('appmodulecomponent', 'appmodulecomponents', 'App-Komponente', 'appmodulecomponentid', 'objectid', [
    A('appmoduleidunique', 'Lookup', 'App', 'appmodule'), A('componenttype', 'Integer', 'Komponententyp'), A('objectid', 'Uniqueidentifier', 'Objekt-ID')
  ]));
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
  ensureAttrs(d.tables.environmentvariablevalue, [A('environmentvariabledefinitionid', 'Lookup', 'Umgebungsvariable', 'environmentvariabledefinition'),
    A('value', 'Memo', 'Wert')]);
  // Standardwert und Typ (100000005 = Geheimnis) – stehen vor dem Löschen im Protokoll (Geheimnisse ohne Wert)
  ensureAttrs(d.tables.environmentvariabledefinition, [A('defaultvalue', 'Memo', 'Standardwert'), A('type', 'Integer', 'Typ')]);
  add(table('webresource', 'webresourceset', 'Webressource', 'webresourceid', 'name', [
    A('name', 'String', 'Name'), A('displayname', 'String', 'Anzeigename'), A('ismanaged', 'Boolean', 'Verwaltet')
  ]));
  // Art der Webressource (1 HTML, 2 CSS, 3 JS, 5 PNG, 11 SVG …) – ausführbare Arten sperren
  ensureAttrs(d.tables.webresource, [A('webresourcetype', 'Integer', 'Typ')]);
  add(table('systemform', 'systemforms', 'Formular', 'formid', 'name', [A('name', 'String', 'Name'), A('objecttypecode', 'String', 'Tabelle'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  add(table('savedquery', 'savedqueries', 'Ansicht', 'savedqueryid', 'name', [A('name', 'String', 'Name'), A('returnedtypecode', 'String', 'Tabelle'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  add(table('savedqueryvisualization', 'savedqueryvisualizations', 'Diagramm', 'savedqueryvisualizationid', 'name', [
    A('name', 'String', 'Name'), A('primaryentitytypecode', 'String', 'Tabelle'), A('ismanaged', 'Boolean', 'Verwaltet')
  ]));
  add(table('sitemap', 'sitemaps', 'Siteübersicht', 'sitemapid', 'sitemapname', [A('sitemapname', 'String', 'Name'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  add(table('role', 'roles', 'Sicherheitsrolle', 'roleid', 'name', [A('name', 'String', 'Name'), A('ismanaged', 'Boolean', 'Verwaltet')]));
  ensureAttrs(d.tables.role, [A('parentrootroleid', 'Lookup', 'Stammrolle', 'role')]);
  ensureConnRefTable(d);
  // Laufverlauf der Cloud-Flows (Dataverse-Tabelle „Flow Run“, Aufbewahrung laut Organisation – Standard 28 Tage); in der Vorschau nur ein
  // älterer Lauf eines anderen Flows (belegt, dass der Verlauf weit genug zurückreicht)
  add(table('organization', 'organizations', 'Organisation', 'organizationid', 'name', [A('name', 'String', 'Name'),
    A('flowruntimetoliveinseconds', 'Integer', 'Aufbewahrung Flow-Läufe (Sekunden)')], [{ organizationid: '0e1a0000-0000-4000-8000-00000000000a', name: 'Vorschau',
    flowruntimetoliveinseconds: 2419200, statecode: 0, modifiedon: ago(90) }]));
  add(table('flowrun', 'flowruns', 'Flow Run', 'flowrunid', 'name', [A('name', 'String', 'Name'), A('starttime', 'DateTime', 'Startzeit'),
    A('status', 'String', 'Status'), A('workflow', 'Lookup', 'Workflow', 'workflow')], [{ flowrunid: '0e1b0000-0000-4000-8000-000000000001',
    name: '08584000000000000000', starttime: ago(20), status: 'Succeeded', _workflow_value: '0e1b0000-0000-4000-8000-0000000000ff', statecode: 0,
    createdon: ago(20), modifiedon: ago(20) }]));
  // Meldungen zur Vollständigkeit von „Flow Run“ (in der Vorschau keine)
  add(table('flowevent', 'flowevents', 'Flow Event', 'floweventid', 'name', [A('name', 'String', 'Name'), A('eventcode', 'String', 'EventCode'),
    A('eventtype', 'String', 'EventType'), A('level', 'String', 'Level')]));
}

const SYSTEMUSER_ATTRS = (): IAttr[] => [
  A('fullname', 'String', 'Vollständiger Name'), A('applicationid', 'Uniqueidentifier', 'Anwendungs-ID'), A('isdisabled', 'Boolean', 'Deaktiviert'),
  A('azureactivedirectoryobjectid', 'Uniqueidentifier', 'Entra-Objekt-ID'), A('accessmode', 'Integer', 'Zugriffsmodus')
];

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
interface IMetaAttr { id: string; logical: string; label: string; custom: boolean; managed: boolean; type?: string }
/**
 * Beziehung: 1:N = a hat die Nachschlagespalte (ReferencingEntity, Spalte refAttr), b ist das Ziel; N:N = a/b (Entity1/Entity2),
 * Zwischentabelle intersect
 */
interface IMetaRel { id: string; schema: string; kind: '1n' | 'nn'; a: string; b: string; custom: boolean; managed: boolean; refAttr?: string; intersect?: string }
/** Alternativschlüssel einer Tabelle */
interface IMetaKey { id: string; logical: string; schema: string; label: string }
interface IMetaTable { id: string; logical: string; set: string; label: string; custom: boolean; managed: boolean; attrs: IMetaAttr[]; keys?: IMetaKey[] }
interface IDep { id: string; type: number }
interface IEnvMeta {
  tables: IMetaTable[];
  rels: IMetaRel[];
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
/** Testfall: DELETE dieser Objekt-IDs mit diesem Status ablehnen (z. B. 400 = Abhängigkeit) */
const FAIL_DELETE: { [id: string]: number } = {};
/** Testfall: RetrieveTotalRecordCount meldet für diese Tabellen 0 (Momentaufnahme veraltet), obwohl sie Datensätze haben */
const STALE_COUNT: { [logical: string]: boolean } = {};
/** Unterkomponenten einer Tabelle (gehen mit ihr) – zählen beim Löschen der Tabelle nicht als Abhängigkeit */
const SUB_TYPES = [2, 14, 24, 26, 59, 60];

interface ISolPurgeWindow {
  __solPurgeMock?: {
    calls: string[]; touch: (uniq: string) => boolean; scenario: (name: string, on?: boolean) => boolean; scenarios: string[];
    failDelete: (objectId: string, status?: number) => void;
  };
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
  // Benutzer im Environment (createdby der Solutions): gelöschte bzw. deaktivierte Maker sind dort deaktiviert
  const suOf: { [makerId: string]: string } = {
    [String(mOrph.admin_makerid)]: SU(1), [String(mDis.admin_makerid)]: SU(2), [String(mSpn.admin_makerid)]: SU(3), [String(valid.admin_makerid)]: SU(5)
  };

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
  /** lastRun: „Flow Last Run On“ vor so vielen Tagen (null = nie erfasst) */
  const flow = (n: number, e: Row, name: string, owner: Row, state: string, modified: number, lastRun: number | null = null): Row => {
    const f: Row = {
      admin_flowid: RES(n), admin_displayname: name, _admin_flowcreator_value: owner.admin_makerid, _admin_derivedowner_value: owner.admin_makerid,
      _admin_flowenvironment_value: e.admin_environmentid, admin_flowenvironmentid: e.admin_environmentname, admin_flowidstring: RES(n),
      admin_flowstate: state, cr5d5_flowisorphaned: 'No', cr5d5_flowtrigger: 'Request : manual', admin_flowmodifiedon: ago(modified),
      admin_flowlastrunon: lastRun === null ? null : ago(lastRun), admin_workflowentityid: RES(n),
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
  /** Ersteller im Environment: der Maker bzw. – bei „Ersteller im CoE nicht erfasst“ – der frühere Ersteller (Walter Kern) */
  const createdByOf = (x: ISolSpec): string | null => (x.creator ? suOf[String(x.creator.admin_makerid)] || null : x.former === 'Walter Kern' ? SU(4) : null);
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
        description: null, statecode: 0, createdon: ago(x.modified + 120), modifiedon: ago(x.modified), _createdby_value: createdByOf(x)
      });
    }
    return row;
  };

  const a1 = app(1, envA, 'Reisekosten-App', mOrph, 420, 430);
  const a5 = app(5, envA, 'Besucheranmeldung', valid, 20, 300);
  const f1 = flow(11, envA, 'Reisekosten – Genehmigung', mOrph, 'Stopped', 400, 398);
  const f2 = flow(12, envA, 'Lagerbestand – Abgleich', mOrph, 'Stopped', 500);
  const f3 = flow(13, envB, 'Kampagne – Versand', mOrph, 'Stopped', 450, 390);
  const f4 = flow(14, envC, 'Urlaubsantrag – Erinnerung', mOrph, 'Stopped', 380, 370);
  // eingeschaltet, laut „Flow Last Run On“ zuletzt vor 300 Tagen gelaufen → bei 8 Monaten ungenutzt (vor 1.24.1: immer „Nutzung unklar“)
  const f6 = flow(16, envA, 'Fuhrpark – Fahrtenbuch', mOrph, 'Started', 400, 300);
  const f11 = flow(21, envA, 'Altdaten – Export', mOrph, 'Stopped', 700);
  const f12 = flow(22, envB, 'Eventplaner – Anmeldung', mDis, 'Stopped', 470);

  // Synthetische App-Starts für die Abdeckungsprüfung (Abschnitte zu 7 Tagen, bis heute − 2 Tage): alle 5 Tage ein Start zwischen 1 und 416 Tagen – die
  // Zufalls-Apps werden jenseits von ~400 Tagen dünn, der Standardmock hätte sonst eine scheinbare Audit-Log-Lücke vor dem ältesten Start
  // (Reisekosten-App, 420 Tage). Im CoE gelöscht (admin_appdeleted, statecode 1), ohne Environment, Besitzer und Solution: erscheinen in
  // keiner Liste und Kachel; data.ts lässt sie bei den Zufallsdaten (Rollen, Verbindungen, Audit-Log) aus (__coverage).
  for (let k = 1, days = 1; days <= 416; k++, days += 5) {
    s.apps.push({
      admin_appid: fid('5011e100', k), admin_displayname: `Abdeckung ${k} (gelöscht)`, _admin_appowner_value: null, _admin_appenvironment_value: null,
      admin_appenvironmentid: null, admin_powerappstype: 597910000, cr5d5_appisorphaned: 'No', admin_applastlaunchedon: ago(days), admin_appmodifiedon: ago(days),
      admin_appcreatedon: null, admin_appdeleted: true, admin_appplanclassification: null, admin_appsharedusers: 0, admin_appsharedgroups: 0,
      admin_launchesinthepast30days: null, admin_issolutionapp: false, admin_appsharedwithtenant: false, admin_appsharedguestuser: false,
      admin_dlppoliciesviolated: null, admin_appisquarantined: false, admin_quarantineapp: false, admin_appconnections: null,
      statecode: 1, createdon: ago(days + 30), modifiedon: ago(days), __coverage: true
    });
  }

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
  // verwaltet, Ersteller deaktiviert (echter Benutzer) → Deinstallation; eigene Tabelle mit rootcomponentbehavior 1 (nicht 0)
  const sol12 = coeSol({ n: 12, uniq: 'ContosoEventplaner', name: 'Eventplaner', e: envB, managed: true, publisher: 'Contoso Marketing', creator: mDis, modified: 480, flows: [f12] });

  // ----- Environment A (Einkauf Sandbox): Reisekosten (löschbar), Lagerbestand (von außen verwendet), Altdaten (Hash-Test) -----
  const dA = s.envDb(hostOf(envA));
  const dB = s.envDb(hostOf(envB));
  const dC = s.envDb(hostOf(envC));
  [dA, dB, dC].forEach(d => {
    if (d.tables.solutioncomponentdefinition && !d.tables.solutioncomponentdefinition.rows.some(r => r.solutioncomponenttype === CONNREF_TYPE)) {
      d.tables.solutioncomponentdefinition.rows.push({ solutioncomponentdefinitionid: fid('5011ac00', CONNREF_TYPE), solutioncomponenttype: CONNREF_TYPE, primaryentityname: 'connectionreference' });
    }
  });
  let compNo = 0;
  /** Komponente einer Solution (liefert solutioncomponentid); root = solutioncomponentid der Stammkomponente (z. B. Tabelle einer Spalte) */
  const comp = (d: IDatabase, sol: string, type: number, objectid: string, behavior: number, summary?: { type: string; name: string; entity?: string }, root?: string): string => {
    const id = fid('5011cc00', ++compNo + hashNum(d.host) % 1000 * 1000);
    d.tables.solutioncomponent.rows.push({
      solutioncomponentid: id, _solutionid_value: sol, componenttype: type, objectid, rootcomponentbehavior: behavior,
      ismetadata: [1, 2, 3, 9, 10].indexOf(type) >= 0, rootsolutioncomponentid: root || null
    });
    if (summary && d.tables.msdyn_solutioncomponentsummary) {
      d.tables.msdyn_solutioncomponentsummary.rows.push({
        msdyn_solutioncomponentsummaryid: fid('5011cd00', d.tables.msdyn_solutioncomponentsummary.rows.length + 1), msdyn_solutionid: sol, msdyn_objectid: objectid,
        msdyn_componenttypename: summary.type, msdyn_displayname: summary.name, msdyn_name: summary.name, msdyn_primaryentityname: summary.entity || null
      });
    }
    return id;
  };
  /** Komponente (und Übersichtszeile) wieder entfernen – für das Abschalten eines Prüffalls */
  const uncomp = (d: IDatabase, sol: string, objectid: string): void => {
    const sc = d.tables.solutioncomponent.rows;
    for (let i = sc.length - 1; i >= 0; i--) {
      if (String(sc[i]._solutionid_value).toLowerCase() === sol.toLowerCase() && String(sc[i].objectid).toLowerCase() === objectid.toLowerCase()) {
        sc.splice(i, 1);
      }
    }
    const sm = d.tables.msdyn_solutioncomponentsummary ? d.tables.msdyn_solutioncomponentsummary.rows : [];
    for (let i = sm.length - 1; i >= 0; i--) {
      if (String(sm[i].msdyn_solutionid).toLowerCase() === sol.toLowerCase() && String(sm[i].msdyn_objectid).toLowerCase() === objectid.toLowerCase()) {
        sm.splice(i, 1);
      }
    }
  };
  const dropRow = (d: IDatabase, logical: string, idField: string, id: string): void => {
    const rows = d.tables[logical] ? d.tables[logical].rows : [];
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][idField]).toLowerCase() === id.toLowerCase()) {
        rows.splice(i, 1);
      }
    }
  };
  const push = (d: IDatabase, logical: string, row: Row): void => { d.tables[logical].rows.push({ statecode: 0, createdon: ago(900), modifiedon: ago(600), ...row }); };
  // Benutzer je Environment: gelöschte/deaktivierte Maker deaktiviert, Dienstprinzipal als Anwendungsbenutzer, SYSTEM ohne Entra-Objekt
  [dA, dB, dC].forEach(d => {
    if (!d.tables.systemuser) {
      return;
    }
    const user = (n: number, fullname: string, disabled: boolean, extra?: Row): void => {
      if (!d.tables.systemuser.rows.some(r => String(r.systemuserid) === SU(n))) {
        push(d, 'systemuser', { systemuserid: SU(n), fullname, applicationid: null, isdisabled: disabled, azureactivedirectoryobjectid: fid('5011bb00', n), accessmode: 0, ...extra });
      }
    };
    user(1, 'Gerhard Altmann', true);
    user(2, 'Ines Wallner', true);
    user(3, '# Kampagnen-Automation', false, { applicationid: fid('5011bc00', 3), accessmode: 4 });
    user(4, 'Walter Kern', true);
    user(5, String(valid.admin_displayname || 'Lena Brunner'), false);
    user(6, 'SYSTEM', false, { azureactivedirectoryobjectid: null, accessmode: 3 });
  });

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
  const rootReise = comp(dA, s1, 1, META_ID(1), 0, { type: 'Entity', name: 'Reiseantrag', entity: 'cr8a1_reiseantrag' });
  push(dA, 'systemform', { formid: CMP(20), name: 'Reiseantrag (Hauptformular)', objecttypecode: 'cr8a1_reiseantrag', ismanaged: false });
  comp(dA, s1, 60, CMP(20), 0, { type: 'System Form', name: 'Reiseantrag (Hauptformular)', entity: 'cr8a1_reiseantrag' }, rootReise);
  push(dA, 'savedquery', { savedqueryid: CMP(21), name: 'Aktive Reiseanträge', returnedtypecode: 'cr8a1_reiseantrag', ismanaged: false });
  const rootKonto = comp(dA, s1, 1, META_ID(10), 2, { type: 'Entity', name: 'Konto', entity: 'account' });
  // Spalte an der Systemtabelle „Konto“ – gehört zur bleibenden Tabelle, wird nie einzeln gelöscht
  comp(dA, s1, 2, META_ID(11), 0, { type: 'Attribute', name: 'Reisebudget', entity: 'account' }, rootKonto);
  // Beziehung mit Nachschlagespalte an der eigenen Tabelle (Reiseantrag → Konto) – geht vor der Tabelle
  comp(dA, s1, 10, META_ID(21), 0, { type: 'Relationship', name: 'cr8a1_reiseantrag_account' });
  ensureConnRefTable(dA);
  const connRef: Row = {
    connectionreferenceid: CMP(30), connectionreferencelogicalname: 'cr8a1_sharedoffice365_5011c', connectionreferencedisplayname: 'Office 365 Outlook (Reisekosten)',
    connectionid: 'a5d1c0de9a7b4c1e8f0012345678abcd', connectorid: '/providers/Microsoft.PowerApps/apis/shared_office365', ismanaged: false,
    statecode: 0, createdon: ago(900), modifiedon: ago(400)
  };
  comp(dA, s1, CONNREF_TYPE, CMP(30), 0, { type: 'Connection Reference', name: 'Office 365 Outlook (Reisekosten)' });
  push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: CMP(40), schemaname: 'cr8a1_GenehmigerEmail', displayname: 'Genehmiger-E-Mail', ismanaged: false,
    type: 100000000, defaultvalue: 'genehmigung@contoso.com' });
  comp(dA, s1, 380, CMP(40), 0, { type: 'Environment Variable Definition', name: 'Genehmiger-E-Mail' });
  push(dA, 'environmentvariablevalue', { environmentvariablevalueid: CMP(41), schemaname: 'cr8a1_GenehmigerEmail', ismanaged: false, _environmentvariabledefinitionid_value: CMP(40),
    value: 'reise-genehmigung@contoso.com' });
  comp(dA, s1, 381, CMP(41), 0, { type: 'Environment Variable Value', name: 'cr8a1_GenehmigerEmail' });
  push(dA, 'webresource', { webresourceid: CMP(50), name: 'cr8a1_/img/logo.png', displayname: 'Logo Reisekosten', webresourcetype: 5, ismanaged: false });
  comp(dA, s1, 61, CMP(50), 0, { type: 'Web Resource', name: 'Logo Reisekosten' });
  comp(dA, ENVSOL(50), 61, CMP(50), 0);
  // Datentabelle der eigenen Tabelle (jüngste Änderung vor 380 Tagen)
  dA.tables.cr8a1_reiseantrag = table('cr8a1_reiseantrag', 'cr8a1_reiseantrags', 'Reiseantrag', 'cr8a1_reiseantragid', 'cr8a1_name', [A('cr8a1_name', 'String', 'Name')],
    Array.from({ length: 42 }, (_x, i) => ({ cr8a1_reiseantragid: fid('5011ce00', i + 1), cr8a1_name: `Reise ${i + 1}`, statecode: 0, createdon: ago(900 - i * 10), modifiedon: ago(380 + i * 12) })));

  // Lagerbestand: Flow (aus) + Umgebungsvariable, die ein Flow außerhalb der Solution verwendet → gesperrt
  const s2 = ENVSOL(2);
  push(dA, 'workflow', { workflowid: f2.admin_flowid, name: f2.admin_displayname, category: 5, statecode: 0, ismanaged: false, modifiedon: ago(500) });
  comp(dA, s2, 29, String(f2.admin_flowid), 0, { type: 'Workflow', name: String(f2.admin_displayname) });
  push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: CMP(60), schemaname: 'cr8a1_Lagerort', displayname: 'Lagerort', ismanaged: false, type: 100000000, defaultvalue: 'Wien' });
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
  // Eventplaner (verwaltet): Flow (aus), eigene Tabelle mit 5 alten Datensätzen (rootcomponentbehavior 1), Ansicht
  const s12 = ENVSOL(12);
  push(dB, 'workflow', { workflowid: f12.admin_flowid, name: f12.admin_displayname, category: 5, statecode: 0, ismanaged: true, modifiedon: ago(470) });
  comp(dB, s12, 29, String(f12.admin_flowid), 0, { type: 'Workflow', name: String(f12.admin_displayname) });
  comp(dB, s12, 1, META_ID(40), 1, { type: 'Entity', name: 'Veranstaltung', entity: 'evt_veranstaltung' });
  comp(dB, s12, 26, CMP(90), 0, { type: 'Saved Query', name: 'Aktive Veranstaltungen', entity: 'evt_veranstaltung' });
  dB.tables.evt_veranstaltung = table('evt_veranstaltung', 'evt_veranstaltungs', 'Veranstaltung', 'evt_veranstaltungid', 'evt_name', [A('evt_name', 'String', 'Name')],
    Array.from({ length: 5 }, (_x, i) => ({ evt_veranstaltungid: fid('5011ca00', i + 1), evt_name: `Sommerfest ${2021 + i}`, statecode: 0, createdon: ago(900), modifiedon: ago(420 + i * 15) })));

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
    rels: [
      { id: META_ID(21), schema: 'cr8a1_reiseantrag_account', kind: '1n', a: 'cr8a1_reiseantrag', b: 'account', custom: true, managed: false, refAttr: 'cr8a1_kontoid' }
    ],
    deps: {
      // Verbindungsreferenz und Umgebungsvariable werden vom Flow derselben Solution verwendet (innerhalb der Löschmenge)
      [CMP(30)]: [{ id: String(f1.admin_flowid), type: 29 }],
      [CMP(40)]: [{ id: String(f1.admin_flowid), type: 29 }],
      // Formular gehört zur eigenen Tabelle (geht mit ihr); die Beziehung muss vor der Tabelle weg
      [META_ID(1)]: [{ id: CMP(20), type: 60 }, { id: META_ID(21), type: 10 }],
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
      ] },
      { id: META_ID(40), logical: 'evt_veranstaltung', set: 'evt_veranstaltungs', label: 'Veranstaltung', custom: true, managed: true, attrs: [
        { id: META_ID(44), logical: 'evt_veranstaltungid', label: 'Veranstaltung', custom: true, managed: true },
        { id: META_ID(45), logical: 'evt_name', label: 'Name', custom: true, managed: true }
      ], keys: [{ id: META_ID(54), logical: 'evt_eventnummer', schema: 'evt_Eventnummer', label: 'Eventnummer' }] },
      { id: META_ID(43), logical: 'account', set: 'accounts', label: 'Konto', custom: false, managed: true, attrs: [
        { id: META_ID(46), logical: 'accountid', label: 'Konto', custom: false, managed: true },
        { id: META_ID(47), logical: 'name', label: 'Kontoname', custom: false, managed: true },
        { id: META_ID(41), logical: 'evt_eventbudget', label: 'Eventbudget', custom: true, managed: true, type: 'Money' },
        { id: META_ID(55), logical: 'evt_eventnotiz', label: 'Eventnotiz', custom: true, managed: true, type: 'Memo' }
      ], keys: [{ id: META_ID(53), logical: 'evt_kontonummer', schema: 'evt_Kontonummer', label: 'Kontonummer (Event-Import)' }] }
    ],
    rels: [],
    deps: {},
    uninstallDeps: {},
    connrefs: []
  };
  META[dC.host.toLowerCase()] = { tables: [], rels: [], deps: {}, uninstallDeps: {}, noRoleUntil: String(envC.admin_environmentname), connrefs: [] };
  ensureFixtureRows(dA.host);
  const metaA = META[dA.host.toLowerCase()];
  const metaB = META[dB.host.toLowerCase()];
  /** Beziehung als Komponente einer Solution hinzufügen bzw. (an = false) entfernen */
  const relComp = (d: IDatabase, meta: IEnvMeta, sol: string, on: boolean, r: IMetaRel): void => {
    uncomp(d, sol, r.id);
    meta.rels = meta.rels.filter(x => x.id !== r.id);
    if (on) {
      meta.rels.push(r);
      comp(d, sol, 10, r.id, 0, { type: 'Relationship', name: r.schema });
    }
  };
  /** Webressource in „Reisekosten“ hinzufügen bzw. entfernen */
  const webRes = (on: boolean, n: number, name: string, display: string, type: number | null): void => {
    dropRow(dA, 'webresource', 'webresourceid', CMP(n));
    uncomp(dA, s1, CMP(n));
    if (on) {
      push(dA, 'webresource', { webresourceid: CMP(n), name, displayname: display, webresourcetype: type, ismanaged: false });
      comp(dA, s1, 61, CMP(n), 0, { type: 'Web Resource', name: display });
    }
  };

  // ---------- Prüffälle (window.__solPurgeMock.scenario(name, an)) – jeweils ab- und wieder zuschaltbar ----------
  const solRow = (d: IDatabase, id: string): Row | undefined => (d.tables.solution ? d.tables.solution.rows.filter(r => String(r.solutionid).toLowerCase() === id.toLowerCase())[0] : undefined);
  const coeRow = (n: number): Row | undefined => s.solutions.filter(r => String(r.admin_solutionid) === SOL(n))[0];
  const userRow = (d: IDatabase, n: number): Row | undefined => (d.tables.systemuser ? d.tables.systemuser.rows.filter(r => String(r.systemuserid) === SU(n))[0] : undefined);
  const saved: { [key: string]: unknown } = {};
  const remember = (key: string, value: unknown): void => { if (!(key in saved)) { saved[key] = value; } };
  const restore = (key: string): unknown => { const v = saved[key]; delete saved[key]; return v; };
  const SCENARIOS: { [name: string]: (on: boolean) => void } = {
    /** Sicherheitsrolle „Archiv-Leser“ (mit Kopie im Geschäftsbereich) in „Altdaten-Archiv“ */
    role: on => {
      dropRow(dA, 'role', 'roleid', CMP(100));
      dropRow(dA, 'role', 'roleid', CMP(101));
      uncomp(dA, s11, CMP(100));
      if (on) {
        push(dA, 'role', { roleid: CMP(100), name: 'Archiv-Leser', ismanaged: false, _parentrootroleid_value: CMP(100) });
        push(dA, 'role', { roleid: CMP(101), name: 'Archiv-Leser', ismanaged: false, _parentrootroleid_value: CMP(100) });
        comp(dA, s11, 20, CMP(100), 0, { type: 'Role', name: 'Archiv-Leser' });
      }
    },
    /** … der Kopie im Geschäftsbereich ist ein Benutzer zugewiesen */
    roleAssigned: on => {
      dropRow(dA, 'systemuserroles', 'systemuserroleid', CMP(102));
      if (on) {
        push(dA, 'systemuserroles', { systemuserroleid: CMP(102), systemuserid: SU(5), roleid: CMP(101) });
      }
    },
    /** Plug-in-Assembly in der verwalteten Solution „Eventplaner“ */
    managedPlugin: on => {
      uncomp(dB, s12, CMP(110));
      if (on) {
        comp(dB, s12, 91, CMP(110), 0, { type: 'Plugin Assembly', name: 'Contoso.Eventplaner.Plugins' });
      }
    },
    /** Ersteller von „Reisekosten“ (Gerhard Altmann) ist im Environment noch aktiv */
    creatorActive: on => { const u = userRow(dA, 1); if (u) { u.isdisabled = !on; } },
    /** Ersteller von „Altdaten-Archiv“ im Environment: Anwendungsbenutzer bzw. SYSTEM */
    creatorAppUser: on => { const r = solRow(dA, s11); if (r) { r._createdby_value = on ? SU(3) : SU(1); } },
    creatorSystem: on => { const r = solRow(dA, s11); if (r) { r._createdby_value = on ? SU(6) : SU(1); } },
    /** „Altdaten-Archiv“: Ersteller im CoE nicht erfasst, im Environment eine aktive, gültige Person */
    noCreator: on => {
      const c = coeRow(11);
      const r = solRow(dA, s11);
      if (c && r) {
        c._admin_solutioncreator_value = on ? null : mOrph.admin_makerid;
        c.admin_solutioncreatordisplayname = 'Gerhard Altmann';
        r._createdby_value = on ? SU(5) : SU(1);
      }
    },
    /** Tabelle „Reiseantrag“ liegt auch in der „Common Data Services Default Solution“ */
    cdsDefault: on => { uncomp(dA, ENVSOL(9), META_ID(1)); if (on) { comp(dA, ENVSOL(9), 1, META_ID(1), 0); } },
    /** Beziehung mit Nachschlagespalte an der bleibenden Tabelle „Konto“ (Ziel: Reiseantrag) */
    relationship: on => {
      uncomp(dA, s1, META_ID(20));
      metaA.rels = metaA.rels.filter(r => r.id !== META_ID(20));
      if (on) {
        metaA.rels.push({ id: META_ID(20), schema: 'cr8a1_account_reiseantrag', kind: '1n', a: 'account', b: 'cr8a1_reiseantrag', custom: true, managed: false });
        comp(dA, s1, 10, META_ID(20), 0, { type: 'Relationship', name: 'cr8a1_account_reiseantrag' });
      }
    },
    /** Umgebungsvariable „Genehmiger-E-Mail“ liegt auch in „Contoso Gemeinsam“ – ihr Wert muss bleiben */
    envValueKept: on => { uncomp(dA, ENVSOL(50), CMP(40)); if (on) { comp(dA, ENVSOL(50), 380, CMP(40), 0); } },
    /** „Altdaten-Archiv“: untergeordneter Flow, den der Hauptflow aufruft – steht in der Komponentenliste vor dem Hauptflow */
    flowChain: on => {
      dropRow(dA, 'workflow', 'workflowid', CMP(130));
      uncomp(dA, s11, CMP(130));
      delete metaA.deps[CMP(130)];
      if (on) {
        push(dA, 'workflow', { workflowid: CMP(130), name: 'Altdaten – Teilablauf', category: 5, statecode: 0, ismanaged: false, modifiedon: ago(700) });
        comp(dA, s11, 29, CMP(130), 0, { type: 'Workflow', name: 'Altdaten – Teilablauf' });
        const sc = dA.tables.solutioncomponent.rows;
        const child = sc.pop() as Row;
        const parentIdx = sc.map(r => String(r.objectid).toLowerCase()).indexOf(String(f11.admin_flowid).toLowerCase());
        sc.splice(parentIdx < 0 ? sc.length : parentIdx, 0, child);
        metaA.deps[CMP(130)] = [{ id: String(f11.admin_flowid), type: 29 }];
      }
    },
    /** DELETE des Hauptflows von „Altdaten-Archiv“ wird abgelehnt (400 – z. B. Abhängigkeit) */
    failDelete: on => { const id = String(f11.admin_flowid).toLowerCase(); if (on) { FAIL_DELETE[id] = 400; } else { delete FAIL_DELETE[id]; } },
    /** „Schulungsplanung“ ist im Environment bereits gelöscht */
    gone: on => {
      const t = dB.tables.solution;
      const r = solRow(dB, s8);
      if (on && r) {
        remember('gone', r);
        t.rows.splice(t.rows.indexOf(r), 1);
      } else if (!on && saved.gone) {
        t.rows.push(restore('gone') as Row);
      }
    },
    /** Spalte „Eventbudget“ an der Systemtabelle „Konto“ in „Eventplaner“ (3 Datensätze mit Wert, alt) */
    managedColumn: on => {
      uncomp(dB, s12, META_ID(41));
      delete dB.tables.account;
      if (on) {
        comp(dB, s12, 2, META_ID(41), 0, { type: 'Attribute', name: 'Eventbudget', entity: 'account' });
        dB.tables.account = table('account', 'accounts', 'Konto', 'accountid', 'name', [A('name', 'String', 'Kontoname'), A('evt_eventbudget', 'Money', 'Eventbudget'),
          A('evt_eventnotiz', 'Memo', 'Eventnotiz'), A('evt_kontonummer', 'String', 'Kontonummer')],
          Array.from({ length: 4 }, (_x, i) => ({
            accountid: fid('5011c900', i + 1), name: `Kunde ${i + 1}`, evt_eventbudget: i < 3 ? 1000 * (i + 1) : null, evt_eventnotiz: i < 2 ? `Notiz ${i + 1}` : null,
            evt_kontonummer: `K-${1000 + i}`, statecode: 0, createdon: ago(900), modifiedon: ago(500 + i)
          })));
      }
    },
    /** … zweite Spalte „Eventnotiz“ an „Konto“ (2 Datensätze mit Wert) – zwei Datenverlust-Einträge (feste Reihenfolge, Hash stabil) */
    managedColumn2: on => {
      uncomp(dB, s12, META_ID(55));
      if (on) {
        comp(dB, s12, 2, META_ID(55), 0, { type: 'Attribute', name: 'Eventnotiz', entity: 'account' });
      }
    },
    /** „Eventplaner“: N:N-Beziehung zwischen den bleibenden Tabellen „Konto“ und „Kontakt“ */
    managedNN: on => relComp(dB, metaB, s12, on, { id: META_ID(48), schema: 'evt_account_contact', kind: 'nn', a: 'account', b: 'contact', custom: true, managed: true,
      intersect: 'evt_account_contact' }),
    /** „Eventplaner“: N:N-Beziehung zwischen „Veranstaltung“ (geht mit) und der bleibenden Tabelle „Konto“ */
    managedNNEvt: on => relComp(dB, metaB, s12, on, { id: META_ID(49), schema: 'evt_veranstaltung_account', kind: 'nn', a: 'evt_veranstaltung', b: 'account', custom: true,
      managed: true, intersect: 'evt_veranstaltung_account' }),
    /** „Eventplaner“: 1:N mit Nachschlagespalte an der bleibenden Tabelle „Konto“ (Spalte nicht als Komponente der Solution erfasst) */
    managedLookup: on => relComp(dB, metaB, s12, on, { id: META_ID(51), schema: 'evt_veranstaltung_account_haupt', kind: '1n', a: 'account', b: 'evt_veranstaltung', custom: true,
      managed: true, refAttr: 'evt_hauptveranstaltung' }),
    /** „Eventplaner“: 1:N mit Nachschlagespalte an „Veranstaltung“ (geht mit) – ohne eigene Prüfung */
    managedLookupOwn: on => relComp(dB, metaB, s12, on, { id: META_ID(52), schema: 'evt_account_veranstaltung', kind: '1n', a: 'evt_veranstaltung', b: 'account', custom: true,
      managed: true, refAttr: 'evt_kontoid' }),
    /** „Eventplaner“: Alternativschlüssel an der bleibenden Tabelle „Konto“ (Upsert-Integrationen) */
    managedKey: on => {
      uncomp(dB, s12, META_ID(53));
      if (on) {
        comp(dB, s12, 14, META_ID(53), 0, { type: 'Entity Key', name: 'Kontonummer (Event-Import)', entity: 'account' });
      }
    },
    /** „Eventplaner“: Alternativschlüssel an „Veranstaltung“ (geht mit) */
    managedKeyOwn: on => {
      uncomp(dB, s12, META_ID(54));
      if (on) {
        comp(dB, s12, 14, META_ID(54), 0, { type: 'Entity Key', name: 'Eventnummer', entity: 'evt_veranstaltung' });
      }
    },
    /** „Reisekosten“: ausführbare Webressource (JavaScript) */
    webResourceJs: on => webRes(on, 51, 'cr8a1_/js/reiseantrag.js', 'Formularskript Reiseantrag', 3),
    /** „Reisekosten“: Bild-Webressource (SVG), nur in dieser Solution */
    webResourceImg: on => webRes(on, 52, 'cr8a1_/img/hintergrund.svg', 'Hintergrundbild', 11),
    /** „Reisekosten“: Webressource ohne lesbare Art */
    webResourceNoType: on => webRes(on, 53, 'cr8a1_/daten/vorlage', 'Vorlage', null),
    /** „Reisekosten“: Umgebungsvariable vom Typ „Geheimnis“ mit Wert (darf nie ins Protokoll) */
    envSecret: on => {
      dropRow(dA, 'environmentvariabledefinition', 'environmentvariabledefinitionid', CMP(42));
      dropRow(dA, 'environmentvariablevalue', 'environmentvariablevalueid', CMP(43));
      uncomp(dA, s1, CMP(42));
      uncomp(dA, s1, CMP(43));
      if (on) {
        push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: CMP(42), schemaname: 'cr8a1_ApiSchluessel', displayname: 'API-Schlüssel', ismanaged: false,
          type: 100000005, defaultvalue: null });
        comp(dA, s1, 380, CMP(42), 0, { type: 'Environment Variable Definition', name: 'API-Schlüssel' });
        push(dA, 'environmentvariablevalue', { environmentvariablevalueid: CMP(43), schemaname: 'cr8a1_ApiSchluessel', ismanaged: false, _environmentvariabledefinitionid_value: CMP(42),
          value: 'GEHEIM-reise-api-7f3c9' });
        comp(dA, s1, 381, CMP(43), 0, { type: 'Environment Variable Value', name: 'cr8a1_ApiSchluessel' });
      }
    },
    /** „Reisekosten“: 9 weitere Umgebungsvariablen mit sehr langen Werten (Protokoll darf die Werte trotz 4.000-Zeichen-Grenze nicht verlieren) */
    envLong: on => {
      for (let i = 0; i < 9; i++) {
        const def = CMP(200 + i);
        const val = CMP(220 + i);
        dropRow(dA, 'environmentvariabledefinition', 'environmentvariabledefinitionid', def);
        dropRow(dA, 'environmentvariablevalue', 'environmentvariablevalueid', val);
        uncomp(dA, s1, def);
        uncomp(dA, s1, val);
        if (on) {
          const long = (k: string): string => `${k}-${i}: ` + new Array(60).join('https://contoso.sharepoint.com/sites/reise/Lists/Konfiguration ');
          push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: def, schemaname: `cr8a1_Konfig${i}`, displayname: `Konfiguration ${i}`, ismanaged: false,
            type: 100000000, defaultvalue: long('standard') });
          comp(dA, s1, 380, def, 0, { type: 'Environment Variable Definition', name: `Konfiguration ${i}` });
          push(dA, 'environmentvariablevalue', { environmentvariablevalueid: val, schemaname: `cr8a1_Konfig${i}`, ismanaged: false, _environmentvariabledefinitionid_value: def,
            value: long('aktuell') });
          comp(dA, s1, 381, val, 0, { type: 'Environment Variable Value', name: `cr8a1_Konfig${i}` });
        }
      }
    },
    /** „Reisekosten“: 30 weitere Umgebungsvariablen mit langen Werten – selbst auf 30 Zeichen gekürzt passen nicht alle Werte ins Protokoll */
    envMany: on => {
      for (let i = 0; i < 30; i++) {
        const def = CMP(500 + i);
        const val = CMP(530 + i);
        dropRow(dA, 'environmentvariabledefinition', 'environmentvariabledefinitionid', def);
        dropRow(dA, 'environmentvariablevalue', 'environmentvariablevalueid', val);
        uncomp(dA, s1, def);
        uncomp(dA, s1, val);
        if (on) {
          const nr = String(i + 1).padStart(2, '0');
          const long = (k: string): string => `${k}-${nr}: ` + new Array(8).join('https://contoso.sharepoint.com/sites/reise/Lists/Einstellungen ');
          push(dA, 'environmentvariabledefinition', { environmentvariabledefinitionid: def, schemaname: `cr8a1_Einstellung${nr}`, displayname: `Einstellung ${nr}`,
            ismanaged: false, type: 100000000, defaultvalue: long('standard') });
          comp(dA, s1, 380, def, 0, { type: 'Environment Variable Definition', name: `Einstellung ${nr}` });
          push(dA, 'environmentvariablevalue', { environmentvariablevalueid: val, schemaname: `cr8a1_Einstellung${nr}`, ismanaged: false, _environmentvariabledefinitionid_value: def,
            value: long('aktuell') });
          comp(dA, s1, 381, val, 0, { type: 'Environment Variable Value', name: `cr8a1_Einstellung${nr}` });
        }
      }
    },
    /** „Reisekosten“: 120 Bild-Webressourcen (PNG) mit langen Namen – viele Komponenten (Texte bei einem Abbruch, Protokoll höchstens 4.000 Zeichen) */
    manyWebRes: on => {
      for (let i = 1; i <= 120; i++) {
        const nr = String(i).padStart(3, '0');
        webRes(on, 299 + i, `cr8a1_/img/belege/belegvorlage_reisekostenabrechnung_${nr}.png`, `Belegvorlage Reisekostenabrechnung Abteilung ${nr}`, 5);
      }
    },
    /** „Eventplaner“ (verwaltet): Umgebungsvariable mit Wert – die Deinstallation entfernt sie (Werte stehen vorab im Protokoll) */
    managedEnvVar: on => {
      dropRow(dB, 'environmentvariabledefinition', 'environmentvariabledefinitionid', CMP(160));
      dropRow(dB, 'environmentvariablevalue', 'environmentvariablevalueid', CMP(161));
      uncomp(dB, s12, CMP(160));
      uncomp(dB, s12, CMP(161));
      if (on) {
        push(dB, 'environmentvariabledefinition', { environmentvariabledefinitionid: CMP(160), schemaname: 'evt_Anmeldeschluss', displayname: 'Anmeldeschluss', ismanaged: true,
          type: 100000000, defaultvalue: '14 Tage vor Beginn' });
        comp(dB, s12, 380, CMP(160), 0, { type: 'Environment Variable Definition', name: 'Anmeldeschluss' });
        push(dB, 'environmentvariablevalue', { environmentvariablevalueid: CMP(161), schemaname: 'evt_Anmeldeschluss', ismanaged: true, _environmentvariabledefinitionid_value: CMP(160),
          value: '21 Tage vor Beginn' });
        comp(dB, s12, 381, CMP(161), 0, { type: 'Environment Variable Value', name: 'evt_Anmeldeschluss' });
      }
    },
    /**
     * Audit-Log-Ausfall von 72 bis 17 Tagen (diese Starts liegen nun 73 Tage zurück): mit 30-Tage-Abschnitten ab heute − 14 Tage (14–44, 44–74 Tage)
     * hätte jeder Abschnitt noch Starts – die 7-Tage-Abschnitte erkennen den Ausfall
     */
    auditGapSpan: on => {
      if (on) {
        remember('auditGapSpan', s.apps.map(a => a.admin_applastlaunchedon));
        s.apps.forEach(a => {
          const t = a.admin_applastlaunchedon ? Date.parse(String(a.admin_applastlaunchedon)) : NaN;
          if (t < NOW - 17 * DAY && t > NOW - 72 * DAY) {
            a.admin_applastlaunchedon = ago(73);
          }
        });
      } else if (saved.auditGapSpan) {
        const old = restore('auditGapSpan') as unknown[];
        s.apps.forEach((a, k) => { if (k < old.length) { a.admin_applastlaunchedon = old[k]; } });
      }
    },
    /**
     * Kürzlich beendeter Audit-Log-Ausfall: keine erfassten Starts zwischen 19 und 2 Tagen (diese Starts liegen nun 20 Tage zurück), danach wieder
     * Starts – mit dem früheren Prüfende heute − 14 Tage unerkannt, mit heute − 2 Tage erkannt
     */
    auditGapRecent: on => {
      if (on) {
        remember('auditGapRecent', s.apps.map(a => a.admin_applastlaunchedon));
        s.apps.forEach(a => {
          const t = a.admin_applastlaunchedon ? Date.parse(String(a.admin_applastlaunchedon)) : NaN;
          if (t < NOW - 2 * DAY && t > NOW - 19 * DAY) {
            a.admin_applastlaunchedon = ago(20);
          }
        });
      } else if (saved.auditGapRecent) {
        const old = restore('auditGapRecent') as unknown[];
        s.apps.forEach((a, k) => { if (k < old.length) { a.admin_applastlaunchedon = old[k]; } });
      }
    },
    /** Audit-Log-Lücke, die mitten in einem 30-Tage-Abschnitt endet: keine erfassten Starts zwischen 300 und 78 Tagen, eine App vor 77 Tagen gestartet */
    auditGapMid: on => {
      const i = s.apps.map(a => String(a.admin_appid)).indexOf(RES(32));
      if (i >= 0) {
        s.apps.splice(i, 1);
      }
      if (on) {
        remember('auditGapMid', s.apps.map(a => a.admin_applastlaunchedon));
        s.apps.forEach(a => {
          const t = a.admin_applastlaunchedon ? Date.parse(String(a.admin_applastlaunchedon)) : NaN;
          if (t < NOW - 78 * DAY && t > NOW - 300 * DAY) {
            a.admin_applastlaunchedon = ago(305);
          }
        });
        app(32, envA, 'Kantinenplan', valid, 77, 100);
      } else if (saved.auditGapMid) {
        const old = restore('auditGapMid') as unknown[];
        s.apps.forEach((a, k) => { if (k < old.length) { a.admin_applastlaunchedon = old[k]; } });
      }
    },
    /** RetrieveTotalRecordCount veraltet: meldet 0 für „Reiseantrag“ und „Veranstaltung“, obwohl Datensätze vorhanden sind */
    staleCount: on => ['cr8a1_reiseantrag', 'evt_veranstaltung'].forEach(n => { if (on) { STALE_COUNT[n] = true; } else { delete STALE_COUNT[n]; } }),
    /** „Altdaten-Archiv“: Canvas App „Archiv-Suche“ (im Environment und im CoE, nicht in der CoE-Zuordnung der Solution), zuletzt vor 300 Tagen gestartet */
    archivApp: on => {
      dropRow(dA, 'canvasapp', 'canvasappid', RES(31));
      uncomp(dA, s11, RES(31));
      const i = s.apps.map(a => String(a.admin_appid)).indexOf(RES(31));
      if (i >= 0) {
        s.apps.splice(i, 1);
      }
      if (on) {
        push(dA, 'canvasapp', { canvasappid: RES(31), displayname: 'Archiv-Suche', name: 'cr8a1_archivsuche_3c41e', ismanaged: false });
        comp(dA, s11, 300, RES(31), 0, { type: 'Canvas App', name: 'Archiv-Suche' });
        app(31, envA, 'Archiv-Suche', mOrph, 300, 320);
      }
    },
    /** DELETE der Canvas App „Archiv-Suche“ lehnt Dataverse ab (400) – die Power-Apps-Verwaltung meldet Erfolg, Dataverse zieht nicht nach */
    canvasFail: on => { const id = RES(31).toLowerCase(); if (on) { FAIL_DELETE[id] = 400; } else { delete FAIL_DELETE[id]; } },
    /** Audit-Log-Lücke: keine App-Starts zwischen 170 und 60 Tagen (diese Starts liegen nun 175 Tage zurück) */
    auditGap: on => {
      if (on) {
        remember('auditGap', s.apps.map(a => a.admin_applastlaunchedon));
        s.apps.forEach(a => {
          const t = a.admin_applastlaunchedon ? Date.parse(String(a.admin_applastlaunchedon)) : NaN;
          if (t < NOW - 60 * DAY && t > NOW - 170 * DAY) {
            a.admin_applastlaunchedon = ago(175);
          }
        });
      } else if (saved.auditGap) {
        const old = restore('auditGap') as unknown[];
        s.apps.forEach((a, i) => { if (i < old.length) { a.admin_applastlaunchedon = old[i]; } });
      }
    },
    /** … ein Konto mit Eventbudget wurde vor 10 Tagen geändert */
    managedColumnRecent: on => {
      const t = dB.tables.account;
      if (t && t.rows[0]) {
        t.rows[0].modifiedon = on ? ago(10) : ago(500);
      }
    },
    /** Model-driven App „Reiseverwaltung“ in „Reisekosten“ – arbeitet auf „Reiseantrag“ und „Konto“ (modelAppOwn: nur „Reiseantrag“) */
    modelApp: on => {
      dropRow(dA, 'appmodule', 'appmoduleid', CMP(140));
      dropRow(dA, 'appmodulecomponent', 'appmodulecomponentid', CMP(142));
      dropRow(dA, 'appmodulecomponent', 'appmodulecomponentid', CMP(143));
      uncomp(dA, s1, CMP(140));
      if (on) {
        push(dA, 'appmodule', { appmoduleid: CMP(140), name: 'Reiseverwaltung', uniquename: 'cr8a1_Reiseverwaltung', appmoduleidunique: CMP(141), ismanaged: false });
        comp(dA, s1, 80, CMP(140), 0, { type: 'Model-driven App', name: 'Reiseverwaltung' });
        push(dA, 'appmodulecomponent', { appmodulecomponentid: CMP(142), _appmoduleidunique_value: CMP(141), componenttype: 1, objectid: META_ID(1) });
        push(dA, 'appmodulecomponent', { appmodulecomponentid: CMP(143), _appmoduleidunique_value: CMP(141), componenttype: 1, objectid: META_ID(10) });
      }
    },
    modelAppOwn: on => {
      dropRow(dA, 'appmodulecomponent', 'appmodulecomponentid', CMP(143));
      if (!on && dA.tables.appmodule.rows.some(r => String(r.appmoduleid) === CMP(140))) {
        push(dA, 'appmodulecomponent', { appmodulecomponentid: CMP(143), _appmoduleidunique_value: CMP(141), componenttype: 1, objectid: META_ID(10) });
      }
    },
    /** Audit-Log-Synchronisierung veraltet: alle App-Starts im CoE 30 Tage älter */
    auditStale: on => {
      if (on) {
        remember('auditStale', s.apps.map(a => a.admin_applastlaunchedon));
        s.apps.forEach(a => { if (a.admin_applastlaunchedon) { a.admin_applastlaunchedon = new Date(Date.parse(String(a.admin_applastlaunchedon)) - 30 * DAY).toISOString().replace(/\.\d{3}Z$/, 'Z'); } });
      } else if (saved.auditStale) {
        const old = restore('auditStale') as unknown[];
        s.apps.forEach((a, i) => { a.admin_applastlaunchedon = old[i]; });
      }
    },
    /** App-Starts erst seit 60 Tagen erfasst (ältere Starts fehlen) */
    auditRecentStart: on => {
      if (on) {
        remember('auditRecentStart', s.apps.map(a => a.admin_applastlaunchedon));
        s.apps.forEach(a => { if (a.admin_applastlaunchedon && Date.parse(String(a.admin_applastlaunchedon)) < NOW - 60 * DAY) { a.admin_applastlaunchedon = null; } });
      } else if (saved.auditRecentStart) {
        const old = restore('auditRecentStart') as unknown[];
        s.apps.forEach((a, i) => { a.admin_applastlaunchedon = old[i]; });
      }
    },
    /** „Flow Last Run On“ veraltet: alle Werte 30 Tage älter */
    runsStale: on => {
      if (on) {
        remember('runsStale', s.flows.map(f => f.admin_flowlastrunon));
        s.flows.forEach(f => { if (f.admin_flowlastrunon) { f.admin_flowlastrunon = new Date(Date.parse(String(f.admin_flowlastrunon)) - 30 * DAY).toISOString().replace(/\.\d{3}Z$/, 'Z'); } });
      } else if (saved.runsStale) {
        const old = restore('runsStale') as unknown[];
        s.flows.forEach((f, i) => { if (i < old.length) { f.admin_flowlastrunon = old[i]; } });
      }
    },
    /** „Flow Last Run On“ erst seit 60 Tagen befüllt (ältere Werte fehlen) */
    runsRecentStart: on => {
      if (on) {
        remember('runsRecentStart', s.flows.map(f => f.admin_flowlastrunon));
        s.flows.forEach(f => { if (f.admin_flowlastrunon && Date.parse(String(f.admin_flowlastrunon)) < NOW - 60 * DAY) { f.admin_flowlastrunon = null; } });
      } else if (saved.runsRecentStart) {
        const old = restore('runsRecentStart') as unknown[];
        s.flows.forEach((f, i) => { if (i < old.length) { f.admin_flowlastrunon = old[i]; } });
      }
    },
    /** Lücke bei „Flow Last Run On“: keine Werte zwischen 170 und 60 Tagen (diese Läufe liegen nun 175 Tage zurück) */
    runsGap: on => {
      if (on) {
        remember('runsGap', s.flows.map(f => f.admin_flowlastrunon));
        s.flows.forEach(f => {
          const t = f.admin_flowlastrunon ? Date.parse(String(f.admin_flowlastrunon)) : NaN;
          if (t < NOW - 60 * DAY && t > NOW - 170 * DAY) {
            f.admin_flowlastrunon = ago(175);
          }
        });
      } else if (saved.runsGap) {
        const old = restore('runsGap') as unknown[];
        s.flows.forEach((f, i) => { if (i < old.length) { f.admin_flowlastrunon = old[i]; } });
      }
    },
    /** Im Environment „Einkauf Sandbox“ ist „Flow Last Run On“ nirgends befüllt (Ablauf erreicht das Environment nicht) */
    runsEnvNone: on => {
      const inA = (f: Row): boolean => String(f._admin_flowenvironment_value) === String(envA.admin_environmentid);
      if (on) {
        remember('runsEnvNone', s.flows.map(f => f.admin_flowlastrunon));
        s.flows.forEach(f => { if (inA(f)) { f.admin_flowlastrunon = null; } });
      } else if (saved.runsEnvNone) {
        const old = restore('runsEnvNone') as unknown[];
        s.flows.forEach((f, i) => { if (i < old.length) { f.admin_flowlastrunon = old[i]; } });
      }
    },
    /** Im Environment „Einkauf Sandbox“ endet die Befüllung vor 30 Tagen (Werte dort 30 Tage älter; die übrigen Environments sind aktuell) */
    runsEnvStale: on => {
      const inA = (f: Row): boolean => String(f._admin_flowenvironment_value) === String(envA.admin_environmentid);
      if (on) {
        remember('runsEnvStale', s.flows.map(f => f.admin_flowlastrunon));
        s.flows.forEach(f => { if (inA(f) && f.admin_flowlastrunon) { f.admin_flowlastrunon = new Date(Date.parse(String(f.admin_flowlastrunon)) - 30 * DAY).toISOString().replace(/\.\d{3}Z$/, 'Z'); } });
      } else if (saved.runsEnvStale) {
        const old = restore('runsEnvStale') as unknown[];
        s.flows.forEach((f, i) => { if (i < old.length) { f.admin_flowlastrunon = old[i]; } });
      }
    },
    /** wie runsEnvStale, zusätzlich ein Flow im Environment mit „Flow Last Run On“ in einem Jahr (fehlerhafte Befüllung) – zählt nicht als aktuell */
    runsEnvFuture: on => {
      const inA = (f: Row): boolean => String(f._admin_flowenvironment_value) === String(envA.admin_environmentid);
      if (on) {
        remember('runsEnvFuture', s.flows.map(f => f.admin_flowlastrunon));
        s.flows.forEach(f => { if (inA(f) && f.admin_flowlastrunon) { f.admin_flowlastrunon = new Date(Date.parse(String(f.admin_flowlastrunon)) - 30 * DAY).toISOString().replace(/\.\d{3}Z$/, 'Z'); } });
        const other = s.flows.filter(f => inA(f) && f !== f6 && f !== f11)[0];
        if (other) {
          other.admin_flowlastrunon = ago(-365);
        }
      } else if (saved.runsEnvFuture) {
        const old = restore('runsEnvFuture') as unknown[];
        s.flows.forEach((f, i) => { if (i < old.length) { f.admin_flowlastrunon = old[i]; } });
      }
    },
    /** „Flow Last Run On“ von „Fuhrpark – Fahrtenbuch“ leer (nicht erfasst) */
    fuhrparkEmpty: on => { f6.admin_flowlastrunon = on ? null : ago(300); },
    /** „Fuhrpark – Fahrtenbuch“ lief vor 3 Tagen */
    fuhrparkRan: on => { f6.admin_flowlastrunon = ago(on ? 3 : 300); },
    /** „Altdaten – Export“ lief laut Laufverlauf im Environment („Flow Run“) vor 5 Tagen – „Flow Last Run On“ weiß davon noch nichts */
    flowRunRecent: on => {
      const t = dA.tables.flowrun;
      if (t) {
        t.rows = t.rows.filter(r => r.flowrunid !== CMP(170));
        if (on) {
          t.rows.push({ flowrunid: CMP(170), name: '08584000000000000001', starttime: ago(5), status: 'Succeeded', _workflow_value: f11.admin_flowid, statecode: 0,
            createdon: ago(5), modifiedon: ago(5) });
        }
      }
    },
    /** Laufverlauf im Environment „Einkauf Sandbox“ abgeschaltet (Aufbewahrung 0) */
    flowRunTtlZero: on => { const o = (dA.tables.organization || { rows: [] as Row[] }).rows[0]; if (o) { o.flowruntimetoliveinseconds = on ? 0 : 2419200; } },
    /** … nur eine Stunde Aufbewahrung (reicht nicht bis zum jüngsten „Flow Last Run On“ zurück) */
    flowRunTtlShort: on => { const o = (dA.tables.organization || { rows: [] as Row[] }).rows[0]; if (o) { o.flowruntimetoliveinseconds = on ? 3600 : 2419200; } },
    /** … Laufverlauf erst seit Kurzem erfasst (kein Lauf vor mehr als 2 Tagen geschrieben, obwohl die Aufbewahrung 28 Tage beträgt) */
    flowRunShallow: on => {
      const t = dA.tables.flowrun;
      if (on && t) {
        saved.flowRunShallow = t.rows;
        t.rows = t.rows.filter(r => Date.parse(String(r.modifiedon)) > NOW - 2 * DAY);
      } else if (!on && t && saved.flowRunShallow) {
        t.rows = restore('flowRunShallow') as Row[];
      }
    },
    /** … ein langer Lauf (vor 20 Tagen gestartet, vor 1 Tag beendet und erst dann geschrieben) – belegt die Tiefe nicht */
    flowRunLongRun: on => {
      const t = dA.tables.flowrun;
      const r = t ? t.rows.filter(x => x.flowrunid === '0e1b0000-0000-4000-8000-000000000001')[0] : undefined;
      if (r) {
        r.modifiedon = on ? ago(1) : ago(20);
        r.createdon = on ? ago(1) : ago(20);
      }
    },
    /** … Einstellungen des Environments gestern geändert (Aufbewahrung könnte zwischendurch kürzer gewesen sein) */
    orgChanged: on => { const o = (dA.tables.organization || { rows: [] as Row[] }).rows[0]; if (o) { o.modifiedon = on ? ago(1) : ago(90); } },
    /** … „Flow Event“: ein Flow-Besitzer hat kein Leserecht auf „Flow Run“ (Läufe werden ausgelassen) */
    flowEventNoRole: on => {
      const t = dA.tables.flowevent;
      if (t) {
        t.rows = t.rows.filter(r => r.floweventid !== CMP(171));
        if (on) {
          t.rows.push({ floweventid: CMP(171), name: 'FlowRunIngestion', eventcode: 'ElasticTableNoRoleForUser', eventtype: 'FlowRunIngestion', level: 'Warning',
            statecode: 0, createdon: ago(1), modifiedon: ago(1) });
        }
      }
    },
    /** „Altdaten – Export“ läuft laut Ausführungsverlauf in Power Automate gerade (seit 20 Tagen, wartet z. B. auf eine Genehmigung) */
    flowApiRunning: on => {
      const ww = window as unknown as { __flowApiRuns?: { [k: string]: unknown[] } };
      ww.__flowApiRuns = ww.__flowApiRuns || {};
      if (on) {
        ww.__flowApiRuns[String(f11.admin_flowid).toLowerCase()] = [{ name: '08584000000000000002', properties: { startTime: ago(20), status: 'Running' } }];
      } else {
        delete ww.__flowApiRuns[String(f11.admin_flowid).toLowerCase()];
      }
    },
    /** … lief laut Ausführungsverlauf in Power Automate vor 3 Tagen (weder im CoE noch in „Flow Run“) */
    flowApiRecent: on => {
      const ww = window as unknown as { __flowApiRuns?: { [k: string]: unknown[] } };
      ww.__flowApiRuns = ww.__flowApiRuns || {};
      if (on) {
        ww.__flowApiRuns[String(f11.admin_flowid).toLowerCase()] = [{ name: '08584000000000000003', properties: { startTime: ago(3), endTime: ago(3), status: 'Succeeded' } }];
      } else {
        delete ww.__flowApiRuns[String(f11.admin_flowid).toLowerCase()];
      }
    },
    /** … alter Lauf mit Endstatus, aber ohne Endzeit (unvollständige Antwort) */
    flowApiNoEnd: on => {
      const ww = window as unknown as { __flowApiRuns?: { [k: string]: unknown[] } };
      ww.__flowApiRuns = ww.__flowApiRuns || {};
      if (on) {
        ww.__flowApiRuns[String(f11.admin_flowid).toLowerCase()] = [{ name: '08584000000000000004', properties: { startTime: ago(400), status: 'Succeeded' } }];
      } else {
        delete ww.__flowApiRuns[String(f11.admin_flowid).toLowerCase()];
      }
    },
    /** … Ausführungsverlauf in Power Automate nicht lesbar (403) */
    flowApiDenied: on => { (window as unknown as { __flowApiRunsDeny?: boolean }).__flowApiRunsDeny = on; },
    /** … Flow-ID in Power Automate (admin_flowid) weicht von der Dataverse-ID ab: Workflow und Solution-Komponente tragen eine andere ID,
     *  das CoE führt sie in admin_workflowentityid */
    altdatenIdDiffers: on => {
      const a = String(f11.admin_flowid).toLowerCase();
      const b = '0e1c0000-0000-4000-8000-000000000021';
      const from = on ? a : b;
      const to = on ? b : a;
      dA.tables.workflow.rows.forEach(r => { if (String(r.workflowid).toLowerCase() === from) { r.workflowid = to; } });
      dA.tables.solutioncomponent.rows.forEach(r => { if (String(r.objectid).toLowerCase() === from) { r.objectid = to; } });
      f11.admin_workflowentityid = to;
    },
    /** … Tabelle „Flow Run“ nicht lesbar */
    flowRunUnreadable: on => {
      if (on && dA.tables.flowrun) {
        saved.flowRunUnreadable = dA.tables.flowrun;
        delete dA.tables.flowrun;
      } else if (!on && saved.flowRunUnreadable) {
        dA.tables.flowrun = restore('flowRunUnreadable') as ITableDef;
      }
    },
    /** „Altdaten – Export“ eingeschaltet (CoE und Environment), laut „Flow Last Run On“ zuletzt vor 400 Tagen gelaufen */
    altdatenOn: on => {
      f11.admin_flowstate = on ? 'Started' : 'Stopped';
      f11.admin_flowlastrunon = on ? ago(400) : null;
      const w = dA.tables.workflow.rows.filter(r => String(r.workflowid).toLowerCase() === String(f11.admin_flowid).toLowerCase())[0];
      if (w) {
        w.statecode = on ? 1 : 0;
        w.statuscode = on ? 2 : 1;
      }
    },
    /** … lief laut CoE vor 20 Tagen (nach dem Laden der Liste – nur die Live-Vorschau sieht es) */
    altdatenRan: on => { f11.admin_flowlastrunon = on ? ago(20) : ago(400); },
    /** … „Flow Last Run On“ für den Flow leer (nicht erfasst) */
    altdatenEmpty: on => { f11.admin_flowlastrunon = on ? null : ago(400); },
    /** … CoE-Zeile des Flows im Environment fehlt (anderes Environment eingetragen) */
    altdatenOtherEnv: on => { f11._admin_flowenvironment_value = on ? envB.admin_environmentid : envA.admin_environmentid; },
    /** „Eventplaner“ laut CoE ohne Apps und Flows */
    managedNoContent: on => { sol12.__nav_admin_PPSolution_Flow = on ? [] : [f12.admin_flowid]; },
    /** CoE-Zeile einer Solution in einem Environment, das das CoE nicht (mehr) kennt */
    envMissing: on => {
      const i = s.solutions.map(r => String(r.admin_solutionid)).indexOf(SOL(13));
      if (i >= 0) {
        s.solutions.splice(i, 1);
      }
      if (on) {
        s.solutions.push({
          admin_solutionid: SOL(13), admin_name: 'ContosoMigration', admin_solutiondisplayname: 'Migrationshilfe', _admin_solutionenvironment_value: fid('5011ae00', 1),
          _admin_solutioncreator_value: mOrph.admin_makerid, _admin_solutionowner_value: null, admin_solutioncreatordisplayname: 'Gerhard Altmann',
          admin_solutionpublisher: 'Contoso IT', admin_solutionismanaged: false, admin_solutiondeleted: false, admin_solutionenvtguid: ENVSOL(13),
          admin_solutionenvtobjectguidstring: `${fid('5011ae00', 1)}_${ENVSOL(13)}`, admin_solutionmodifiedon: ago(500), admin_solutioninstalledon: ago(620),
          admin_solutioncreatedon: ago(620), statecode: 0, createdon: ago(620), modifiedon: ago(3), __nav_admin_PPSolution_Apps: [], __nav_admin_PPSolution_Flow: []
        });
      }
    },
    /** „Lagerbestand“ (Maker deaktiviert) ohne Änderungs-/Installationsdatum im CoE (Verwaiste Ressourcen: „unbekannt“ statt „nie“) */
    orphanNoDate: on => {
      const c = coeRow(2);
      if (!c) {
        return;
      }
      if (on) {
        remember('orphanNoDate', [c.admin_solutionmodifiedon, c.admin_solutioninstalledon]);
        c.admin_solutionmodifiedon = null;
        c.admin_solutioninstalledon = null;
      } else if (saved.orphanNoDate) {
        const old = restore('orphanNoDate') as unknown[];
        c.admin_solutionmodifiedon = old[0];
        c.admin_solutioninstalledon = old[1];
      }
    }
  };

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
    },
    scenario: (name: string, on: boolean = true): boolean => {
      const fn = SCENARIOS[name];
      if (!fn) {
        return false;
      }
      fn(on);
      return true;
    },
    scenarios: Object.keys(SCENARIOS),
    failDelete: (objectId: string, status?: number): void => {
      const id = objectId.toLowerCase();
      if (status) {
        FAIL_DELETE[id] = status;
      } else {
        delete FAIL_DELETE[id];
      }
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
function respond(status: number, body?: unknown, headers?: { [name: string]: string }): IMockResponse {
  const text = body === undefined ? '' : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: { get: (name: string) => (headers && headers[name.toLowerCase()]) || null },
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
  const rels = meta ? meta.rels : [];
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
      const count = (n: string): number => (STALE_COUNT[n.toLowerCase()] || !d.tables[n.toLowerCase()] ? 0 : d.tables[n.toLowerCase()].rows.length);
      return answer(respond(200, { EntityRecordCountCollection: { Count: names.length, IsReadOnly: false, Keys: names, Values: names.map(count) } }));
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
      return answer(respond(200, { MetadataId: t.id, LogicalName: t.logical, EntitySetName: t.set, PrimaryIdAttribute: `${t.logical}id`, IsCustomEntity: t.custom,
        IsManaged: t.managed, DisplayName: label(t.label) }));
    }
    m = /^EntityDefinitions\(LogicalName='([^']+)'\)\/Keys\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const t = tableByName(m[1]);
      const k = t ? (t.keys || []).filter(x => x.id.toLowerCase() === m![2].toLowerCase())[0] : undefined;
      return answer(k && t ? respond(200, { MetadataId: k.id, LogicalName: k.logical, SchemaName: k.schema, EntityLogicalName: t.logical, DisplayName: label(k.label) })
        : notFound(`EntityKey With Id = ${m[2]}`));
    }
    m = /^EntityDefinitions\(LogicalName='([^']+)'\)\/Attributes\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const t = tableByName(m[1]);
      const a = t ? t.attrs.filter(x => x.id.toLowerCase() === m![2].toLowerCase())[0] : undefined;
      return answer(a ? respond(200, { MetadataId: a.id, LogicalName: a.logical, IsCustomAttribute: a.custom, IsManaged: a.managed, DisplayName: label(a.label), AttributeType: a.type || 'String' })
        : notFound(`Attribute With Id = ${m[2]}`));
    }
    m = /^EntityDefinitions\(LogicalName='([^']+)'\)$/i.exec(path);
    if (m && /MetadataId|IsCustomEntity/.test(u.searchParams.get('$select') || '') && tableByName(m[1])) {
      const t = tableByName(m[1])!;
      return answer(respond(200, { MetadataId: t.id, LogicalName: t.logical, EntitySetName: t.set, PrimaryIdAttribute: `${t.logical}id`, IsCustomEntity: t.custom,
        IsManaged: t.managed, DisplayName: label(t.label) }));
    }
    m = /^RelationshipDefinitions\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const r = rels.filter(x => x.id.toLowerCase() === m![1].toLowerCase())[0];
      if (!r) {
        return answer(notFound(`RelationshipDefinitions With Id = ${m[1]}`));
      }
      const base: Row = { MetadataId: r.id, SchemaName: r.schema, IsCustomRelationship: r.custom, IsManaged: r.managed };
      return answer(respond(200, r.kind === 'nn'
        ? { ...base, '@odata.type': '#Microsoft.Dynamics.CRM.ManyToManyRelationshipMetadata', RelationshipType: 'ManyToManyRelationship', Entity1LogicalName: r.a, Entity2LogicalName: r.b,
          IntersectEntityName: r.intersect || r.schema.toLowerCase() }
        : { ...base, '@odata.type': '#Microsoft.Dynamics.CRM.OneToManyRelationshipMetadata', RelationshipType: 'OneToManyRelationship', ReferencingEntity: r.a, ReferencedEntity: r.b,
          ReferencingAttribute: r.refAttr || `${r.b}id`, ReferencedAttribute: `${r.b}id` }));
    }
    m = /^GlobalOptionSetDefinitions\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      return answer(notFound(`GlobalOptionSetDefinitions With Id = ${m[1]}`));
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
    // Abhängigkeiten wie Dataverse: steht eine abhängige Komponente noch, wird das Löschen abgelehnt
    const rec = /^([a-z_][a-z0-9_]*)\(([0-9a-f-]{36})\)$/i.exec(path);
    if (rec && meta) {
      const id = rec[2].toLowerCase();
      if (FAIL_DELETE[id] >= 500) {
        // vorübergehender Fehler (z. B. 503): „Retry-After: 0“, damit die Wiederholungen des Webparts nicht warten
        return answer(respond(FAIL_DELETE[id], { error: { code: '0x80040265', message: 'Der Dienst ist vorübergehend nicht verfügbar (Vorschau).' } }, { 'retry-after': '0' }));
      }
      if (FAIL_DELETE[id]) {
        return answer(respond(FAIL_DELETE[id], { error: { code: '0x8004f01f', message: 'Die Komponente kann nicht gelöscht werden – sie wird von einer anderen Komponente verwendet (Vorschau).' } }));
      }
      const table = /^EntityDefinitions$/i.test(rec[1]);
      const blocking = (meta.deps[id] || []).filter(x => !(table && SUB_TYPES.indexOf(x.type) >= 0) && exists(d, meta, x.id));
      if (blocking.length) {
        return answer(respond(400, { error: { code: '0x8004f01f', message: `The ${rec[1]}(${id}) component cannot be deleted because it is referenced by ${blocking.length} other component(s): ${blocking.map(x => x.id).join(', ')}.` } }));
      }
    }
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
      // Formulare und Ansichten der Tabelle gehen mit ihr
      [['systemform', 'objecttypecode'], ['savedquery', 'returnedtypecode']].forEach(([n, f]) => {
        const rows = d.tables[n] ? d.tables[n].rows : [];
        for (let i = rows.length - 1; i >= 0; i--) {
          if (String(rows[i][f]).toLowerCase() === t.logical) {
            rows.splice(i, 1);
          }
        }
      });
      (w.__coeDeletes = w.__coeDeletes || []).push(path);
      return answer(respond(204));
    }
    m = /^RelationshipDefinitions\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      const r = rels.filter(x => x.id.toLowerCase() === m![1].toLowerCase())[0];
      if (!r || !meta) {
        return answer(notFound(`RelationshipDefinitions With Id = ${m[1]}`));
      }
      meta.rels = meta.rels.filter(x => x !== r);
      (w.__coeDeletes = w.__coeDeletes || []).push(path);
      return answer(respond(204));
    }
    m = /^GlobalOptionSetDefinitions\(([0-9a-f-]{36})\)$/i.exec(path);
    if (m) {
      return answer(notFound(`GlobalOptionSetDefinitions With Id = ${m[1]}`));
    }
  }
  return undefined;
}

/** Gibt es die Komponente (Datensatz, Tabelle, Spalte, Beziehung) im Environment noch? */
function exists(d: IDatabase, meta: IEnvMeta, id: string): boolean {
  const lid = id.toLowerCase();
  if (meta.tables.some(t => t.id.toLowerCase() === lid || t.attrs.some(a => a.id.toLowerCase() === lid)) || meta.rels.some(r => r.id.toLowerCase() === lid)) {
    return true;
  }
  return Object.keys(d.tables).some(k => {
    const t = d.tables[k];
    return t.rows.some(r => String(r[t.primaryId]).toLowerCase() === lid);
  });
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
