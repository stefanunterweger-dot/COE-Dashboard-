/* Simulierte SharePoint-REST-API: Versandprotokoll, Aktionsliste, Gruppen – und ein simulierter Flow. */
import { IMockResponse } from './odata';
import { DATABASES } from './data';

interface IList { exists: boolean; fields: string[]; items: Record<string, unknown>[]; unique: boolean; nextId: number }
interface IGroup { Id: number; Title: string; members: string[] }
interface IStore { lists: { [title: string]: IList }; groups: IGroup[]; nextGroupId: number }
interface ISpWindow { __spStore?: IList; __spAll?: IStore; __spReset?: () => void; __spFlowDelayMs?: number; __spFlowOff?: boolean; __spNotMember?: boolean; __flowMailFail?: boolean }

const NOTIFY = 'CoE Cockpit Benachrichtigungen';
const ACTIONS = 'CoE Cockpit Aktionen';
const KPI = 'CoE Cockpit Kennzahlen';
const KPI_COLS = ['Apps', 'Flows', 'Environments', 'Makers', 'Bots', 'Connectors', 'DesktopFlows', 'PowerPages', 'OrphanApps', 'OrphanFlows', 'SuspendedFlows',
  'UnusedApps', 'Guests', 'ConnErrors', 'DbUsedMb', 'FileUsedMb', 'LogUsedMb', 'DbTotalMb', 'FileTotalMb', 'LogTotalMb', 'SnapshotBy'];

/**
 * Verlauf der Kennzahlen: 200 Tage zurück (ohne heute, mit Lücken), Werte steuern auf den heutigen Stand der Vorschau-Daten zu –
 * verwaiste Apps und gesperrte Flows sinken (Aufräumen wirkt), der Bestand wächst langsam. Ohne Zufall.
 */
function kpiList(): IList {
  const l = emptyList();
  l.exists = true;
  l.fields = KPI_COLS.slice();
  const coe = DATABASES[0].tables;
  const n = (t: string, f?: (r: Record<string, unknown>) => boolean): number => (coe[t] ? coe[t].rows.filter(f || (() => true)).length : 0);
  const now = {
    Apps: n('admin_app', r => !r.admin_appdeleted), Flows: n('admin_flow', r => !r.admin_flowdeleted), Environments: n('admin_environment', r => !r.admin_environmentdeleted),
    Makers: n('admin_maker'), Bots: n('admin_pva'), DesktopFlows: n('admin_rpa'),
    OrphanApps: n('admin_app', r => !r.admin_appdeleted && r.cr5d5_appisorphaned === 'Yes'), OrphanFlows: n('admin_flow', r => !r.admin_flowdeleted && r.cr5d5_flowisorphaned === 'Yes'),
    SuspendedFlows: n('admin_flow', r => !r.admin_flowdeleted && r.admin_flowstate === 'Suspended'), Guests: 14, ConnErrors: 3, DbUsedMb: 412000, FileUsedMb: 655000, LogUsedMb: 21000
  };
  const day = (d: number): string => {
    const x = new Date(Date.now() - d * 86400000);
    const p = (v: number): string => (v < 10 ? `0${v}` : String(v));
    return `${x.getFullYear()}-${p(x.getMonth() + 1)}-${p(x.getDate())}`;
  };
  for (let d = 200; d >= 1; d--) {
    if (d % 9 === 4) { continue; } // Tage, an denen niemand die Übersicht geöffnet hat
    const t = d / 200; // 1 = vor 200 Tagen, 0 = heute
    const wave = Math.sin(d / 5) * 0.03;
    const item: Record<string, unknown> = {
      Id: l.nextId++, Title: day(d), SnapshotBy: 'Alex Admin',
      Apps: Math.round(now.Apps * (1 - 0.12 * t)), Flows: Math.round(now.Flows * (1 - 0.15 * t)), Environments: Math.round(now.Environments * (1 - 0.1 * t)),
      Makers: Math.round(now.Makers * (1 - 0.08 * t)), Bots: Math.round(now.Bots * (1 - 0.3 * t)), DesktopFlows: Math.round(now.DesktopFlows * (1 - 0.1 * t)),
      OrphanApps: Math.round(now.OrphanApps * (1 + 0.9 * t + wave)), OrphanFlows: Math.round(now.OrphanFlows * (1 + 0.6 * t + wave)),
      SuspendedFlows: Math.round(now.SuspendedFlows * (1 + 0.5 * t + wave * 3)), UnusedApps: null, Guests: Math.round(now.Guests * (1 + 0.4 * t)),
      ConnErrors: d <= 60 && d % 3 === 0 ? Math.round(now.ConnErrors + d / 6) : null,
      DbUsedMb: Math.round(now.DbUsedMb * (1 - 0.18 * t)), FileUsedMb: Math.round(now.FileUsedMb * (1 - 0.1 * t)), LogUsedMb: Math.round(now.LogUsedMb * (1 - 0.05 * t)),
      DbTotalMb: 480000, FileTotalMb: 1560000, LogTotalMb: 22000
    };
    l.items.push(item);
  }
  return l;
}
const ME = 'i:0#.f|membership|alex.admin@contoso.com';
const w = window as unknown as ISpWindow;

const emptyList = (): IList => ({ exists: false, fields: [], items: [], unique: false, nextId: 1 });
function all(): IStore {
  if (!w.__spAll) {
    w.__spAll = {
      lists: { [NOTIFY]: emptyList(), [ACTIONS]: emptyList(), [KPI]: (window as unknown as { __spNoKpi?: boolean }).__spNoKpi ? emptyList() : kpiList() },
      groups: [{ Id: 3, Title: 'Power Platform Besitzer', members: [ME] }, { Id: 4, Title: 'Power Platform Mitglieder', members: [ME] }, { Id: 5, Title: 'Power Platform Besucher', members: [] }],
      nextGroupId: 10
    };
  }
  // Kurzzugriff für Tests: Versandprotokoll
  w.__spStore = w.__spAll.lists[NOTIFY];
  return w.__spAll;
}
w.__spReset = () => { all().lists[NOTIFY] = emptyList(); w.__spStore = all().lists[NOTIFY]; };

/** Vorbelegung: ein Environment, das ein anderer Admin schon verständigt hat. */
export function seedNotifyEntry(item: Record<string, unknown>): void {
  const l = all().lists[NOTIFY];
  l.exists = true;
  l.fields = ['EnvironmentId', 'SentAt', 'SentBy', 'SentByEmail', 'Method', 'Recipients', 'Subject'];
  l.items.push({ ...item, Id: l.nextId++, Created: new Date().toISOString() });
}

/** Vorbelegung der Aktionen: Gruppe mit dem angemeldeten Admin, eingerichtete Liste. */
export function seedActions(): void {
  const s = all();
  if (!s.groups.some(g => g.Title === 'CoE Cockpit Admins')) {
    s.groups.push({ Id: 9, Title: 'CoE Cockpit Admins', members: [ME] });
  }
  const l = s.lists[ACTIONS];
  l.exists = true;
  l.unique = true;
  l.fields = ['Action', 'ResourceType', 'ResourceId', 'CoeRecordId', 'ResourceName', 'EnvironmentId', 'TargetUser', 'TargetName', 'TargetIsGroup', 'Reason', 'Status', 'Result', 'CompletedAt', 'RequestedBy'];
}

function respond(status: number, body?: unknown, headers?: { [k: string]: string }): IMockResponse {
  const text = body === undefined ? '' : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300, status, json: () => Promise.resolve(text ? JSON.parse(text) : {}), text: () => Promise.resolve(text),
    headers: { get: (n: string) => (headers ? headers[n] || headers[n.toLowerCase()] || null : null) }
  };
}
/** ETag eines Listeneintrags wie in SharePoint: ändert sich mit jeder Änderung (hier: aus dem Inhalt berechnet) */
function etagOf(it: Record<string, unknown>): string {
  const t = JSON.stringify(it);
  let h = 0;
  for (let i = 0; i < t.length; i++) { h = (h * 31 + t.charCodeAt(i)) | 0; }
  return `"${(h >>> 0).toString(16)}"`;
}
const notFound = (what: string): IMockResponse => respond(404, { 'odata.error': { code: '-1, System.ArgumentException', message: { lang: 'de-DE', value: `${what} ist nicht vorhanden.` } } });

/** Adresse der angemeldeten Person in der Vorschau (Erstellt von) – der echte Flow schreibt nur an sie */
const AUTHOR_MAIL = 'alex.admin@contoso.com';
/** E-Mails des simulierten Flows (1.4.0.0) – für Tests: window.__flowMails */
function flowMail(subject: string, body: string): void {
  const ww = w as unknown as { __flowMails?: { to: string; subject: string; body: string }[] };
  (ww.__flowMails = ww.__flowMails || []).push({ to: AUTHOR_MAIL, subject, body });
}
/** „Solution löschen“ nicht erledigt → E-Mail an die anfragende Person (wie Flow 1.4.0.0); scheitert sie, steht das im Ergebnis. Bei „Erledigt“ keine. */
function solFailMail(item: Record<string, unknown>): void {
  if (item.Action === 'solpurgeflow') {
    // 1.5.0.0: E-Mail bei jedem Ergebnis
    flowMail(`CoE Cockpit: Solution „${String(item.ResourceName || '')}“ – ${item.Status === 'Erledigt' ? 'gelöscht' : item.Status === 'Abgelehnt' ? 'nicht gelöscht' : /^Nicht bereinigt/.test(String(item.Result || '')) ? 'nicht bereinigt' : 'teilweise bereinigt'}`,
      `Status: ${String(item.Status)}\nErgebnis: ${String(item.Result || '')}`);
    return;
  }
  if (item.Action === 'soldelete' && item.Status !== 'Erledigt') {
    if (w.__flowMailFail) {
      item.Result = `${String(item.Result || '')} (E-Mail-Benachrichtigung an ${AUTHOR_MAIL} nicht gesendet: Die Verbindung „CoE Cockpit – Office 365 Outlook“ `
        + 'ist nicht eingerichtet (Vorschau – simulierter Flow).)';
      return;
    }
    flowMail(`CoE Cockpit: Solution „${String(item.ResourceName || '')}“ nicht gelöscht`, `Status: ${String(item.Status)}\nGrund: ${String(item.Result || '')}`);
  }
}

/**
 * Simulierter Flow „CoE Cockpit | Aktion ausführen“ (ab 1.2.0.0 nur noch „Solution löschen“; 1.3.0.0: Auftrag neu lesen, max. 30 Minuten;
 * 1.4.0.0: E-Mail bei nicht gelöschter Solution, Benachrichtigungen „mailnotice“ ohne Frist): In Arbeit → Erledigt, CoE-Daten anpassen.
 */
function simulateFlow(item: Record<string, unknown>): void {
  if (w.__spFlowOff) {
    return;
  }
  const delay = w.__spFlowDelayMs === undefined ? 1200 : w.__spFlowDelayMs;
  setTimeout(() => {
    // 1.3.0.0: Auftrag neu lesen – zurückgezogen (nicht mehr „Angefordert“) → nichts tun; älter als 30 Minuten → „Abgelehnt“
    if (item.Status && item.Status !== 'Angefordert') {
      return;
    }
    if (item.Action !== 'mailnotice' && Date.now() - Date.parse(String(item.Created)) > 30 * 60000) {
      item.Status = 'Abgelehnt';
      item.Result = 'Nicht ausgeführt: Der Flow hat den Auftrag erst nach mehr als 30 Minuten abgeholt (Vorschau – simulierter Flow).';
      item.CompletedAt = new Date().toISOString();
      solFailMail(item);
      return;
    }
    item.Status = 'In Arbeit';
    item.Result = 'Übernommen von Flow-Lauf 08584VORSCHAU (simulierter Flow)';
    setTimeout(() => {
      const coe = DATABASES[0].tables;
      // Wie der echte Flow: Solution im Environment über ResourceId (= Solution-ID im Environment, nicht die CoE-ID)
      const id = String(item.ResourceId || '').toLowerCase();
      const sol = coe.admin_solution.rows.filter(r => String(r.admin_solutionenvtguid || '').toLowerCase() === id)[0];
      if (item.Action === 'mailnotice') {
        if (w.__flowMailFail) {
          item.Status = 'Fehler';
          item.Result = 'E-Mail nicht gesendet: Die Verbindung „CoE Cockpit – Office 365 Outlook“ ist nicht eingerichtet (Vorschau – simulierter Flow).';
        } else {
          flowMail(`CoE Cockpit: ${String(item.ResourceName || '')}`, String(item.Reason || ''));
          item.Status = 'Erledigt';
          item.Result = `E-Mail an ${AUTHOR_MAIL} gesendet (Vorschau – simulierter Flow).`;
        }
        item.CompletedAt = new Date().toISOString();
        return;
      }
      if ((item.Action === 'soldelete' || item.Action === 'solpurgeflow') && !sol) {
        item.Status = 'Fehler';
        item.Result = 'Solution im Environment nicht gefunden (404) – Vorschau – simulierter Flow.';
        item.CompletedAt = new Date().toISOString();
        solFailMail(item);
        return;
      }
      let result = 'Ausgeführt (Vorschau – simulierter Flow).';
      switch (item.Action) {
        case 'soldelete':
          if (sol && sol.admin_solutionismanaged === false) {
            sol.admin_solutiondeleted = true;
            result = 'Die Solution wurde gelöscht; ihre Komponenten bleiben im Environment (Vorschau – simulierter Flow).';
          } else {
            item.Status = 'Abgelehnt';
            item.Result = 'Verwaltete Solution – nicht gelöscht.';
            item.CompletedAt = new Date().toISOString();
            solFailMail(item);
            return;
          }
          break;
        case 'solpurgeflow':
          // Flow 1.4.0.0 (Vorschau-Schalter window.__coeFlowVersion = '1.4') kennt die Aktion nicht
          if (String((w as unknown as { __coeFlowVersion?: string }).__coeFlowVersion || '') === '1.4') {
            item.Status = 'Abgelehnt';
            item.Result = `Die Aktion „${item.Action}“ führt das CoE Cockpit (ab Version 1.14) direkt aus, nicht dieser Flow. Bitte das Webpart aktualisieren.`;
            item.CompletedAt = new Date().toISOString();
            return;
          }
          if (sol && sol.admin_solutionismanaged === false) {
            sol.admin_solutiondeleted = true;
            result = 'Gelöscht: 2 Flows, 1 Umgebungsvariable (Wert gesichert), 1 Verbindungsreferenz und die Solution selbst (Vorschau – simulierter Flow).';
          } else {
            item.Status = 'Abgelehnt';
            item.Result = 'Nicht gelöscht: Die Solution ist verwaltet (managed) – Deinstallation nur über das Admin Center bzw. ALM.';
            item.CompletedAt = new Date().toISOString();
            solFailMail(item);
            return;
          }
          break;
        default:
          item.Status = 'Abgelehnt';
          item.Result = `Die Aktion „${item.Action}“ führt das CoE Cockpit (ab Version 1.14) direkt aus, nicht dieser Flow. Bitte das Webpart aktualisieren.`;
          item.CompletedAt = new Date().toISOString();
          return;
      }
      item.Status = 'Erledigt';
      item.Result = result;
      item.CompletedAt = new Date().toISOString();
      solFailMail(item);
    }, delay);
  }, delay);
}

/**
 * Einfacher $filter wie SharePoint: nur Vergleiche „(Feld eq 'Wert')“, verknüpft mit and bzw. or (Groß-/Kleinschreibung egal).
 * Andere Ausdrücke werden wie bisher ignoriert (alle Einträge).
 */
function eqFilter(u: string): (x: Record<string, unknown>) => boolean {
  const raw = (/[?&]\$filter=([^&]+)/.exec(u) || [])[1];
  if (!raw) {
    return () => true;
  }
  const f = decodeURIComponent(raw.replace(/\+/g, ' '));
  const clauses: [string, string][] = [];
  const re = /\(?\s*(\w+)\s+eq\s+'((?:[^']|'')*)'\s*\)?/g;
  let m: RegExpExecArray | null;
  let rest = f;
  while ((m = re.exec(f)) !== null) {
    clauses.push([m[1], m[2].replace(/''/g, "'")]);
    rest = rest.replace(m[0], ' ');
  }
  if (!clauses.length || /[^\s()]/.test(rest.replace(/\b(and|or)\b/gi, ' '))) {
    return () => true;
  }
  const isOr = /\bor\b/i.test(rest);
  const test = (x: Record<string, unknown>, c: [string, string]): boolean => String(x[c[0]] === undefined || x[c[0]] === null ? '' : x[c[0]]).toLowerCase() === c[1].toLowerCase();
  return x => (isOr ? clauses.some(c => test(x, c)) : clauses.every(c => test(x, c)));
}

export function mockSharePoint(method: 'GET' | 'POST', url: string, body?: unknown, headers?: { [k: string]: string }): Promise<IMockResponse> {
  return new Promise(resolve => setTimeout(() => resolve(typeof body === 'string' || body === undefined
    ? handle(method, url, body as string | undefined, headers || {})
    : handleAsset(method, url, body, headers || {})), 80));
}

// ---- Websiteobjekte (Bilder für das Design) ----
const ASSET_ROOT = '/sites/powerplatform/SiteAssets';
interface IAssetFile { Name: string; ServerRelativeUrl: string; TimeLastModified: string }
interface IAssetWindow { __spAssets?: { folders: string[]; files: { [folder: string]: IAssetFile[] } }; __spAssetUploads?: number; __spAssetDeny?: boolean }
const aw = window as unknown as IAssetWindow;

function svgBlob(svg: string): string {
  return URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }));
}

/** Beispielbilder der Vorschau: neutrales Platzhalter-Logo und ein abstraktes Hintergrundbild */
function assets(): NonNullable<IAssetWindow['__spAssets']> {
  if (!aw.__spAssets) {
    const logo = '<svg xmlns="http://www.w3.org/2000/svg" width="360" height="96" viewBox="0 0 360 96"><rect x="4" y="14" width="68" height="68" rx="16" fill="#0f6cbd"/>'
      + '<path d="M24 48a14 14 0 1 1 28 0a14 14 0 1 1-28 0z" fill="none" stroke="#fff" stroke-width="7"/><text x="90" y="62" font-family="Segoe UI, Arial, sans-serif" font-size="40" font-weight="700" fill="#1f2937">contoso</text></svg>';
    const bg = '<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080"><defs>'
      + '<linearGradient id="s" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#1e3a5f"/><stop offset="0.55" stop-color="#3b6e8f"/><stop offset="1" stop-color="#e8b38a"/></linearGradient></defs>'
      + '<rect width="1920" height="1080" fill="url(#s)"/><circle cx="1450" cy="640" r="120" fill="#ffd9a8" opacity="0.85"/>'
      + '<path d="M0 760 L320 520 L560 700 L860 420 L1180 720 L1500 500 L1920 780 L1920 1080 L0 1080 Z" fill="#24384d"/>'
      + '<path d="M0 860 L400 700 L760 840 L1100 660 L1480 860 L1920 720 L1920 1080 L0 1080 Z" fill="#16212e"/></svg>';
    aw.__spAssets = {
      folders: [`${ASSET_ROOT}/CoE Cockpit`],
      files: {
        [`${ASSET_ROOT}/CoE Cockpit`]: [
          { Name: 'beispiel-logo-contoso.svg', ServerRelativeUrl: svgBlob(logo), TimeLastModified: '2026-11-30T08:00:00Z' },
          { Name: 'beispiel-hintergrund-berge.svg', ServerRelativeUrl: svgBlob(bg), TimeLastModified: '2026-11-29T08:00:00Z' }
        ]
      }
    };
  }
  return aw.__spAssets;
}

function assetRoute(method: 'GET' | 'POST', u: string): IMockResponse | undefined {
  const a = assets();
  if (method === 'POST' && /\/_api\/web\/lists\/EnsureSiteAssetsLibrary\(\)$/.test(u)) {
    return respond(200, { Id: '5a1e7c00-0000-4000-8000-0000000a55e7', Title: 'Websiteobjekte' });
  }
  if (method === 'GET' && /\/_api\/web\/lists\(guid'[^']+'\)\/RootFolder/.test(u)) {
    return respond(200, { ServerRelativeUrl: ASSET_ROOT });
  }
  if (method === 'GET' && /\/_api\/web\/lists\?.*EntityTypeName eq 'SiteAssets'/.test(u)) {
    return respond(200, { value: [{ Id: '5a1e7c00-0000-4000-8000-0000000a55e7', RootFolder: { ServerRelativeUrl: ASSET_ROOT } }] });
  }
  let m = /GetFolderByServerRelativePath\(decodedurl='(.+?)'\)\/Files\?/.exec(u);
  if (method === 'GET' && m) {
    const folder = m[1].replace(/''/g, "'");
    return a.folders.indexOf(folder) >= 0 ? respond(200, { value: (a.files[folder] || []).slice().sort((x, y) => y.TimeLastModified.localeCompare(x.TimeLastModified)) }) : notFound(`Der Ordner „${folder}“`);
  }
  m = /GetFolderByServerRelativePath\(decodedurl='(.+?)'\)\?\$select=Exists/.exec(u);
  if (method === 'GET' && m) {
    return respond(200, { Exists: a.folders.indexOf(m[1].replace(/''/g, "'")) >= 0 });
  }
  m = /\/_api\/web\/folders\/add\('(.+?)'\)$/.exec(u);
  if (method === 'POST' && m) {
    const folder = m[1].replace(/''/g, "'");
    if (a.folders.indexOf(folder) < 0) {
      a.folders.push(folder);
    }
    return respond(200, { ServerRelativeUrl: folder });
  }
  return undefined;
}

function handleAsset(method: 'GET' | 'POST', url: string, body: unknown, headers: { [k: string]: string }): IMockResponse {
  const u = decodeURIComponent(url);
  const m = /GetFolderByServerRelativePath\(decodedurl='(.+?)'\)\/Files\/AddUsingPath\(decodedurl='(.+?)',overwrite=true\)/.exec(u);
  if (method === 'POST' && m) {
    if (aw.__spAssetDeny) {
      return respond(403, { 'odata.error': { code: '-2147024891, System.UnauthorizedAccessException', message: { lang: 'de-DE', value: 'Zugriff verweigert.' } } });
    }
    const folder = m[1].replace(/''/g, "'");
    const name = m[2].replace(/''/g, "'");
    const a = assets();
    if (a.folders.indexOf(folder) < 0) {
      return notFound(`Der Ordner „${folder}“`);
    }
    const blobUrl = URL.createObjectURL(new Blob([body as ArrayBuffer], { type: headers['Content-Type'] || 'application/octet-stream' }));
    const file = { Name: name, ServerRelativeUrl: blobUrl, TimeLastModified: new Date().toISOString() };
    a.files[folder] = (a.files[folder] || []).filter(f => f.Name !== name).concat([file]);
    aw.__spAssetUploads = (aw.__spAssetUploads || 0) + 1;
    return respond(200, file);
  }
  return respond(400, { 'odata.error': { code: '-1', message: { lang: 'de-DE', value: `Unerwartete Anfrage ${method} ${u}` } } });
}

function handle(method: 'GET' | 'POST', url: string, body: string | undefined, headers: { [k: string]: string }): IMockResponse {
  const s = all();
  const u = decodeURIComponent(url);
  const json = (): Record<string, unknown> => (body ? JSON.parse(body) as Record<string, unknown> : {});
  const assetHit = assetRoute(method, u);
  if (assetHit) {
    return assetHit;
  }

  // ---- Gruppen und Benutzer ----
  let m = /\/_api\/web\/sitegroups\/getbyname\('(.+?)'\)/.exec(u);
  if (m) {
    const g = s.groups.filter(x => x.Title.toLowerCase() === m![1].replace(/''/g, "'").toLowerCase())[0];
    return g ? respond(200, { Id: g.Id, Title: g.Title }) : notFound(`Die Gruppe „${m[1]}“`);
  }
  if (method === 'GET' && /\/_api\/web\/sitegroups\?/.test(u)) {
    return respond(200, { value: s.groups.map(g => ({ Id: g.Id, Title: g.Title })) });
  }
  if (method === 'POST' && /\/_api\/web\/sitegroups$/.test(u)) {
    const b = json();
    const g = { Id: s.nextGroupId++, Title: String(b.Title), members: [] as string[] };
    s.groups.push(g);
    return respond(201, { Id: g.Id, Title: g.Title });
  }
  m = /\/_api\/web\/sitegroups\((\d+)\)\/users$/.exec(u);
  if (m && method === 'POST') {
    const g = s.groups.filter(x => x.Id === Number(m![1]))[0];
    if (g) { g.members.push(String(json().LoginName)); }
    return respond(201, {});
  }
  if (/\/_api\/web\/sitegroups\(\d+\)\/SetUserAsOwner/.test(u)) {
    return respond(200, {});
  }
  if (/\/_api\/web\/associatedownergroup/.test(u)) {
    return respond(200, { Id: 3 });
  }
  if (/\/_api\/web\/currentuser\/groups/.test(u)) {
    return respond(200, { value: w.__spNotMember ? [] : s.groups.filter(g => g.members.indexOf(ME) >= 0).map(g => ({ Title: g.Title })) });
  }
  if (/\/_api\/web\/currentuser/.test(u)) {
    return respond(200, { LoginName: ME, Id: 7 });
  }

  // ---- Listen ----
  if (method === 'POST' && /\/_api\/web\/lists$/.test(u)) {
    const title = String(json().Title);
    s.lists[title] = s.lists[title] || emptyList();
    s.lists[title].exists = true;
    w.__spStore = s.lists[NOTIFY];
    return respond(201, { Id: 'f0000000-0000-4000-8000-000000000001', Title: title });
  }
  m = /GetByTitle\('(.+?)'\)/.exec(u);
  if (!m || !s.lists[m[1]]) {
    return respond(400, { 'odata.error': { message: { value: `Unsupported ${u}` } } });
  }
  const list = s.lists[m[1]];
  if (!list.exists) {
    return notFound('Die Liste');
  }
  if (method === 'GET' && /\/fields\?/.test(u)) {
    return respond(200, { value: ['Title', 'ID', 'Created', 'Modified'].concat(list.fields).map(f => ({ InternalName: f })) });
  }
  if (method === 'POST' && /\/fields\/CreateFieldAsXml$/.test(u)) {
    const xml = (json() as { parameters: { SchemaXml: string } }).parameters.SchemaXml;
    list.fields.push((/Name="([^"]+)"/.exec(xml) || [])[1] || '');
    return respond(201, {});
  }
  if (method === 'POST' && /\/breakroleinheritance/.test(u)) {
    list.unique = true;
    return respond(200, {});
  }
  if (method === 'POST' && /\/roleassignments\/addroleassignment/.test(u)) {
    return respond(200, {});
  }
  if (method === 'POST' && /\/items$/.test(u)) {
    const item = json();
    const unknown = Object.keys(item).filter(k => k !== 'Title' && list.fields.indexOf(k) < 0);
    if (unknown.length) {
      return respond(400, { 'odata.error': { message: { value: `Die Eigenschaft '${unknown[0]}' ist nicht vorhanden.` } } });
    }
    const stored = { ...item, Id: list.nextId++, Created: new Date().toISOString() };
    list.items.push(stored);
    // wie die Auslösebedingung des Flows: nur Aufträge mit Status „Angefordert“
    if (m[1] === ACTIONS && (!stored.Status || stored.Status === 'Angefordert')) {
      simulateFlow(stored);
    }
    return respond(201, stored);
  }
  const byId = /\/items\((\d+)\)/.exec(u);
  if (method === 'POST' && byId && /merge/i.test(headers['X-HTTP-Method'] || headers['x-http-method'] || '')) {
    const it = list.items.filter(x => x.Id === Number(byId[1]))[0];
    if (!it) {
      return notFound('Das Element');
    }
    // IF-MATCH mit ETag: nur, wenn der Eintrag seit dem Lesen unverändert ist (sonst 412 wie SharePoint)
    const ifMatch = headers['IF-MATCH'] || headers['If-Match'] || headers['if-match'] || '*';
    if (ifMatch !== '*' && ifMatch !== etagOf(it)) {
      return respond(412, { 'odata.error': { code: '-1, Microsoft.SharePoint.Client.ClientServiceException', message: { lang: 'de-DE', value: 'Die Version des Elements stimmt nicht überein.' } } });
    }
    const log = w as unknown as { __spMerges?: Array<{ list: string; id: number; ifMatch: string }> };
    (log.__spMerges = log.__spMerges || []).push({ list: m[1], id: it.Id as number, ifMatch });
    Object.assign(it, json());
    return respond(204);
  }
  if (method === 'GET' && byId) {
    const it = list.items.filter(x => x.Id === Number(byId[1]))[0];
    if (!it) {
      return notFound('Das Element');
    }
    const etag = etagOf(it);
    const accept = headers['Accept'] || headers['accept'] || '';
    const r = respond(200, /minimalmetadata|verbose/i.test(accept) ? { ...it, 'odata.etag': etag } : it, { ETag: etag });
    // Testhilfe: window.__spAfterItemGet(item, accept) ändert den Eintrag nach dem Lesen (z. B. Flow übernimmt gleichzeitig)
    const after = (w as unknown as { __spAfterItemGet?: (x: Record<string, unknown>, accept: string) => void }).__spAfterItemGet;
    if (after) {
      after(it, accept);
    }
    return r;
  }
  if (method === 'GET' && /\/items\?/.test(u)) {
    // wie SharePoint: ab 5.000 Einträgen nur noch nach indizierten Spalten sortieren (ID immer) – sonst Schwellenwert-Fehler
    const orderby = (/\$orderby=([^&]+)/.exec(u) || [])[1] || '';
    if (orderby && !/^ID(%20|\s|\+)/.test(orderby) && list.items.length > 5000) {
      return respond(500, { 'odata.error': { message: { value: 'The attempted operation is prohibited because it exceeds the list view threshold.' } } });
    }
    // von Tests direkt eingefügte Einträge bekommen wie in SharePoint eine ID
    list.items.forEach(x => { if (x.Id === undefined) { x.Id = list.nextId++; } });
    const desc = /desc/i.test(decodeURIComponent(orderby));
    const top = Number((/\$top=(\d+)/.exec(u) || [])[1] || 100);
    const after = Number((/p_ID=(\d+)/.exec(u) || [])[1] || 0);
    const match = eqFilter(u);
    const sorted = list.items.slice().sort((a, b) => desc ? Number(b.Id) - Number(a.Id) : Number(a.Id) - Number(b.Id))
      .filter(x => desc || Number(x.Id) > after)
      .filter(match);
    const pageItems = sorted.slice(0, top);
    const body: Record<string, unknown> = { value: pageItems };
    if (!desc && sorted.length > top) {
      const base = u.replace(/&\$skiptoken=Paged(%3D|=)TRUE(%26|&)p_ID=\d+/, '');
      body['odata.nextLink'] = `${base}&$skiptoken=Paged%3DTRUE%26p_ID=${pageItems[pageItems.length - 1].Id}`;
    }
    return respond(200, body);
  }
  if (method === 'GET') {
    return respond(200, { Id: 'f0000000-0000-4000-8000-000000000001', HasUniqueRoleAssignments: list.unique });
  }
  return respond(400, {});
}
