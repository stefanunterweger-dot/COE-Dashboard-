/* Simulierte Dataverse Web API (v9.2) – beantwortet genau die Aufrufe des DataverseService. */
import { DATABASES, IDatabase, ITableDef } from './data';

const FORMATTED = '@OData.Community.Display.V1.FormattedValue';
const LOOKUP_NAME = '@Microsoft.Dynamics.CRM.lookuplogicalname';

export interface IMockResponse {
  ok: boolean;
  status: number;
  headers?: { get(name: string): string | null };
  json(): Promise<unknown>;
  text(): Promise<string>;
}

class ODataError extends Error {
  constructor(public status: number, message: string) { super(message); }
}

function respond(status: number, body: unknown): IMockResponse {
  const text = JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    json: () => Promise.resolve(JSON.parse(text)),
    text: () => Promise.resolve(text)
  };
}

function findDb(host: string): IDatabase | undefined {
  return DATABASES.filter(d => d.host.toLowerCase() === host.toLowerCase())[0];
}

function tableByLogical(db: IDatabase, name: string): ITableDef {
  const t = db.tables[name.toLowerCase()];
  if (!t) {
    throw new ODataError(404, `Could not find an entity with name '${name}'. Entity '${name}' does not exist.`);
  }
  return t;
}

function tableBySet(db: IDatabase, set: string): ITableDef {
  for (const k of Object.keys(db.tables)) {
    if (db.tables[k].entitySet === set) {
      return db.tables[k];
    }
  }
  throw new ODataError(404, `Resource not found for the segment '${set}'.`);
}

/** Feldname ($select/$filter) → Attribut. */
function attrFor(t: ITableDef, field: string): { name: string; type: string; target?: string; options?: { [v: number]: string } } {
  const lookup = /^_(.+)_value$/.exec(field);
  const a = t.attrs.filter(x => (lookup ? x.name === lookup[1] && x.type === 'Lookup' : x.name === field && x.type !== 'Lookup'))[0];
  if (!a) {
    throw new ODataError(400, `Could not find a property named '${field}' on type 'Microsoft.Dynamics.CRM.${t.logicalName}'.`);
  }
  return a;
}

const dateFmt = new Intl.DateTimeFormat('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });

/** Datensatz mit Annotationen wie Dataverse (Prefer: odata.include-annotations="*"). */
function project(t: ITableDef, row: Record<string, unknown>, fields: string[] | undefined): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  const list = fields || t.attrs.map(a => (a.type === 'Lookup' ? `_${a.name}_value` : a.name));
  list.forEach(f => {
    const a = attrFor(t, f);
    const v = row[f] === undefined ? null : row[f];
    out[f] = v;
    if (v === null) {
      return;
    }
    if (a.type === 'Lookup' && a.target) {
      const target = lookupTarget(a.target);
      const ref = target ? target.rows.filter(r => r[target.primaryId] === v)[0] : undefined;
      out[f + FORMATTED] = ref ? String(ref[target!.primaryName]) : String(v);
      out[f + LOOKUP_NAME] = a.target;
    } else if (a.type === 'Boolean') {
      out[f + FORMATTED] = v ? 'Ja' : 'Nein';
    } else if (a.type === 'DateTime') {
      out[f + FORMATTED] = dateFmt.format(new Date(String(v)));
    } else if (a.type === 'Picklist' && a.options) {
      out[f + FORMATTED] = a.options[Number(v)] || String(v);
    } else if (a.type === 'Integer' || a.type === 'Decimal') {
      out[f + FORMATTED] = new Intl.NumberFormat('de-AT').format(Number(v));
    }
  });
  return out;
}

function lookupTarget(logical: string): ITableDef | undefined {
  for (const d of DATABASES) {
    if (d.tables[logical]) {
      return d.tables[logical];
    }
  }
  return undefined;
}

/** Zieltabelle eines Lookups – zuerst in derselben Umgebung (z. B. „solution“ im jeweiligen Environment), sonst irgendwo. */
function targetTable(t: ITableDef, logical: string): ITableDef | undefined {
  const home = DATABASES.filter(d => d.tables[t.logicalName] === t)[0];
  return (home && home.tables[logical]) || lookupTarget(logical);
}

/** Einwertige Navigation (Lookup), z. B. admin_SolutionCreator → admin_maker. Groß-/Kleinschreibung wie der Lookup-Name. */
function navLookup(t: ITableDef, nav: string): { attr: { name: string }; target: ITableDef } {
  const a = t.attrs.filter(x => x.type === 'Lookup' && !!x.target && x.name.toLowerCase() === nav.toLowerCase())[0];
  const target = a ? targetTable(t, a.target!) : undefined;
  if (!a || !target) {
    throw new ODataError(400, `Could not find a property named '${nav}' on type 'Microsoft.Dynamics.CRM.${t.logicalName}'.`);
  }
  return { attr: a, target };
}

/** Wert eines Feldes oder eines Navigationspfades („admin_SolutionCreator/admin_accountenabled“) je Zeile. */
function fieldGetter(t: ITableDef, field: string): (r: Record<string, unknown>) => unknown {
  const parts = field.split('/');
  if (parts.length === 1) {
    attrFor(t, field);
    return r => (r[field] === undefined ? null : r[field]);
  }
  if (parts.length !== 2) {
    throw new ODataError(400, `Navigation path '${field}' is not supported.`);
  }
  const nav = navLookup(t, parts[0]);
  const sub = parts[1];
  attrFor(nav.target, sub);
  const index: { [id: string]: Record<string, unknown> } = {};
  nav.target.rows.forEach(x => { index[String(x[nav.target.primaryId]).toLowerCase()] = x; });
  return r => {
    const id = r[`_${nav.attr.name}_value`];
    const row = id === null || id === undefined || id === '' ? undefined : index[String(id).toLowerCase()];
    return row && row[sub] !== undefined ? row[sub] : null;
  };
}

/** $expand auf oberster Ebene an Kommas trennen (nicht innerhalb von Klammern). */
function splitExpand(s: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let cur = '';
  for (let i = 0; i < s.length; i++) {
    const ch = s.charAt(i);
    if (ch === '(') { depth++; }
    if (ch === ')') { depth--; }
    if (ch === ',' && depth === 0) { out.push(cur.trim()); cur = ''; continue; }
    cur += ch;
  }
  if (cur.trim()) { out.push(cur.trim()); }
  return out;
}

// ---------- $filter ----------
type Pred = (r: Record<string, unknown>) => boolean;
interface ITok { k: 'id' | 'str' | 'num' | 'guid' | 'date' | 'lp' | 'rp' | 'comma'; v: string }

function tokenize(s: string): ITok[] {
  const out: ITok[] = [];
  let i = 0;
  while (i < s.length) {
    const c = s.charAt(i);
    if (/\s/.test(c)) { i++; continue; }
    if (c === '(') { out.push({ k: 'lp', v: c }); i++; continue; }
    if (c === ')') { out.push({ k: 'rp', v: c }); i++; continue; }
    if (c === ',') { out.push({ k: 'comma', v: c }); i++; continue; }
    if (c === "'") {
      let j = i + 1; let v = '';
      while (j < s.length) {
        if (s.charAt(j) === "'" && s.charAt(j + 1) === "'") { v += "'"; j += 2; continue; }
        if (s.charAt(j) === "'") { break; }
        v += s.charAt(j); j++;
      }
      out.push({ k: 'str', v }); i = j + 1; continue;
    }
    const rest = s.substring(i);
    const g = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i.exec(rest);
    if (g) { out.push({ k: 'guid', v: g[0].toLowerCase() }); i += g[0].length; continue; }
    const d = /^\d{4}-\d{2}-\d{2}(T[0-9:.]+(Z|[+-]\d{2}:\d{2})?)?/.exec(rest);
    if (d) { out.push({ k: 'date', v: d[0] }); i += d[0].length; continue; }
    const n = /^-?\d+(\.\d+)?/.exec(rest);
    if (n) { out.push({ k: 'num', v: n[0] }); i += n[0].length; continue; }
    const id = /^[A-Za-z_][A-Za-z0-9_]*(\/[A-Za-z_][A-Za-z0-9_]*)*/.exec(rest);
    if (id) { out.push({ k: 'id', v: id[0] }); i += id[0].length; continue; }
    throw new ODataError(400, `Syntax error at position ${i} in '${s}'.`);
  }
  return out;
}

function parseFilter(t: ITableDef, s: string): Pred {
  const toks = tokenize(s);
  let p = 0;
  const peek = (): ITok | undefined => toks[p];
  const isWord = (w: string): boolean => !!peek() && peek()!.k === 'id' && peek()!.v.toLowerCase() === w;
  const expect = (k: ITok['k']): ITok => {
    const tok = toks[p++];
    if (!tok || tok.k !== k) { throw new ODataError(400, `Syntax error in $filter '${s}'.`); }
    return tok;
  };
  const literal = (): unknown => {
    const tok = toks[p++];
    if (!tok) { throw new ODataError(400, `Syntax error in $filter '${s}'.`); }
    if (tok.k === 'str' || tok.k === 'guid' || tok.k === 'date') { return tok.v; }
    if (tok.k === 'num') { return Number(tok.v); }
    if (tok.k === 'id') {
      const w = tok.v.toLowerCase();
      if (w === 'true') { return true; }
      if (w === 'false') { return false; }
      if (w === 'null') { return null; }
    }
    throw new ODataError(400, `Syntax error in $filter '${s}'.`);
  };
  const norm = (v: unknown): unknown => (typeof v === 'string' ? v.toLowerCase() : v === undefined ? null : v);
  const compare = (a: unknown, b: unknown): number => {
    if (a === null || b === null) { return NaN; }
    const da = typeof a === 'string' && /^\d{4}-\d{2}-\d{2}/.test(a) ? Date.parse(a) : a;
    const db = typeof b === 'string' && /^\d{4}-\d{2}-\d{2}/.test(b) ? Date.parse(b) : b;
    if (typeof da === 'number' && typeof db === 'number') { return da - db; }
    return String(norm(a)).localeCompare(String(norm(b)));
  };

  const primary = (): Pred => {
    if (peek() && peek()!.k === 'lp') {
      p++;
      const e = orExpr();
      expect('rp');
      return e;
    }
    const id = expect('id');
    if (peek() && peek()!.k === 'lp') {
      const fn = id.v.toLowerCase();
      p++;
      const field = expect('id').v;
      const getF = fieldGetter(t, field);
      expect('comma');
      // Platzhalter-Schutz wie in Dataverse: „[x]“ steht für das Zeichen x
      const val = String(literal()).toLowerCase().replace(/\[(.)\]/g, '$1');
      expect('rp');
      return r => {
        const raw = getF(r);
        const v = String(raw === null || raw === undefined ? '' : raw).toLowerCase();
        if (fn === 'contains') { return v.indexOf(val) >= 0; }
        if (fn === 'startswith') { return v.indexOf(val) === 0; }
        if (fn === 'endswith') { return v.length >= val.length && v.substring(v.length - val.length) === val; }
        throw new ODataError(400, `Unknown function '${fn}'.`);
      };
    }
    const field = id.v;
    const get = fieldGetter(t, field);
    const op = expect('id').v.toLowerCase();
    const val = literal();
    return r => {
      const v = get(r);
      switch (op) {
        case 'eq': return norm(v) === norm(val);
        case 'ne': return norm(v) !== norm(val);
        case 'gt': return compare(v, val) > 0;
        case 'ge': return compare(v, val) >= 0;
        case 'lt': return compare(v, val) < 0;
        case 'le': return compare(v, val) <= 0;
        default: throw new ODataError(400, `Unknown operator '${op}'.`);
      }
    };
  };
  const unary = (): Pred => {
    if (isWord('not')) { p++; const e = unary(); return r => !e(r); }
    return primary();
  };
  const andExpr = (): Pred => {
    let e = unary();
    while (isWord('and')) { p++; const l = e; const rr = unary(); e = r => l(r) && rr(r); }
    return e;
  };
  const orExpr = (): Pred => {
    let e = andExpr();
    while (isWord('or')) { p++; const l = e; const rr = andExpr(); e = r => l(r) || rr(r); }
    return e;
  };
  const result = orExpr();
  if (p < toks.length) { throw new ODataError(400, `Syntax error in $filter '${s}'.`); }
  return result;
}

// ---------- Anfrage ----------
function collection(t: ITableDef, all: Record<string, unknown>[], q: URLSearchParams, url: string, maxPage: number): IMockResponse {
  const select = q.get('$select') ? q.get('$select')!.split(',').map(s => s.trim()).filter(Boolean) : undefined;
  if (select) { select.forEach(f => attrFor(t, f)); }
  let rows = all.slice();
  const filter = q.get('$filter');
  if (filter) {
    const pred = parseFilter(t, filter);
    rows = rows.filter(pred);
  }
  const orderby = q.get('$orderby');
  if (orderby) {
    const parts = orderby.split(',').map(s => s.trim().split(/\s+/));
    parts.forEach(([f]) => attrFor(t, f));
    rows.sort((a, b) => {
      for (const [f, dir] of parts) {
        const va = a[f]; const vb = b[f];
        if (va === vb) { continue; }
        if (va === null || va === undefined) { return dir === 'desc' ? 1 : -1; }
        if (vb === null || vb === undefined) { return dir === 'desc' ? -1 : 1; }
        const c = typeof va === 'number' && typeof vb === 'number' ? va - vb : String(va).localeCompare(String(vb), 'de');
        if (c !== 0) { return dir === 'desc' ? -c : c; }
      }
      return 0;
    });
  }
  const top = Number(q.get('$top') || 0);
  if (top > 0) {
    rows = rows.slice(0, top);
  }
  const skip = Number(q.get('$skiptoken') || 0);
  const pageRows = rows.slice(skip, skip + maxPage);
  const body: Record<string, unknown> = { value: shapeRows(t, pageRows, select, q, `${new URL(url).origin}/api/data/v9.2/`) };
  if (q.get('$count') === 'true') {
    body['@odata.count'] = Math.min(rows.length, 5000);
  }
  if (skip + maxPage < rows.length) {
    const next = new URL(url);
    next.searchParams.set('$skiptoken', String(skip + maxPage));
    body['@odata.nextLink'] = next.toString();
  }
  return respond(200, body);
}

/**
 * Wie Dataverse erweiterte Beziehungen bei Abfragen MEHRERER Datensätze liefert (window.__coeNestedPaging):
 * 'partial' (Standard) – nur der erste Eintrag inline plus „<nav>@odata.nextLink“ (ab zwei Einträgen);
 * 'empty' – leere Liste plus Link (sobald es Einträge gibt); 'off' – alles inline, kein Link.
 */
function nestedPaging(): 'partial' | 'empty' | 'off' {
  const m = (window as unknown as { __coeNestedPaging?: string }).__coeNestedPaging;
  return m === 'empty' || m === 'off' ? m : 'partial';
}

/**
 * Zeilen mit $select projizieren und $expand anhängen: N:N-Navigation (Liste) bzw. einwertige Navigation (Lookup → Zeile), je mit ($select=…).
 * collectionBase gesetzt = Abfrage mehrerer Datensätze: N:N-Listen wie bei Dataverse ggf. nur teilweise plus Folgelink (nestedPaging).
 */
function shapeRows(t: ITableDef, pageRows: Record<string, unknown>[], select: string[] | undefined, q: URLSearchParams, collectionBase?: string): Record<string, unknown>[] {
  const expands = splitExpand(q.get('$expand') || '').map(e => {
    const m = /^([A-Za-z_][A-Za-z0-9_]*)(?:\((.*)\))?$/.exec(e);
    if (!m) {
      throw new ODataError(400, `Could not find a property named '${e}' on type 'Microsoft.Dynamics.CRM.${t.logicalName}'.`);
    }
    const selOpt = (m[2] || '').split(';').map(o => o.trim()).filter(o => o.indexOf('$select=') === 0)[0];
    const sel = selOpt ? selOpt.substring(8).split(',').map(x => x.trim()).filter(Boolean) : undefined;
    if (t.navs && t.navs[m[1]]) {
      const target = targetTable(t, t.navs[m[1]])!;
      return { name: m[1], many: true, target, sel, attr: '' };
    }
    const nav = navLookup(t, m[1]);
    if (sel) { sel.forEach(f => attrFor(nav.target, f)); }
    return { name: m[1], many: false, target: nav.target, sel, attr: nav.attr.name };
  });
  return pageRows.map(r => {
    const out = project(t, r, select);
    expands.forEach(x => {
      if (x.many) {
        const ids = ((r[`__nav_${x.name}`] || []) as unknown[]).map(v => String(v).toLowerCase());
        const all = x.target.rows.filter(v => ids.indexOf(String(v[x.target.primaryId]).toLowerCase()) >= 0).map(v => project(x.target, v, x.sel));
        const mode = nestedPaging();
        if (collectionBase && mode !== 'off' && all.length > (mode === 'empty' ? 0 : 1)) {
          out[x.name] = mode === 'empty' ? [] : all.slice(0, 1);
          out[`${x.name}@odata.nextLink`] = `${collectionBase}${t.entitySet}(${String(r[t.primaryId])})/${x.name}${x.sel ? `?$select=${x.sel.join(',')}` : ''}`;
        } else {
          out[x.name] = all;
        }
      } else {
        const id = r[`_${x.attr}_value`];
        const row = id === null || id === undefined || id === '' ? undefined
          : x.target.rows.filter(v => String(v[x.target.primaryId]).toLowerCase() === String(id).toLowerCase())[0];
        out[x.name] = row ? project(x.target, row, x.sel) : null;
      }
    });
    return out;
  });
}

function handle(url: string, headers: { [k: string]: string }): IMockResponse {
  const u = new URL(url);
  const db = findDb(u.hostname);
  if (!db) {
    throw new TypeError('Failed to fetch');
  }
  // Vorschau: Konto ohne (aktivierte) Adminrolle in diesen Umgebungen
  const denied = ((window as unknown as { __coeDenyHosts?: string[] }).__coeDenyHosts || []).map(h => h.toLowerCase());
  if (denied.indexOf(u.hostname.toLowerCase()) >= 0) {
    throw new ODataError(403, 'The user with SystemUserId=00000000-0000-0000-0000-000000000000 in OrganizationContext is not a member of the organization.');
  }
  const path = decodeURIComponent(u.pathname.replace(/^\/api\/data\/v9\.2\//, ''));
  const q = u.searchParams;
  const prefer = headers.Prefer || headers.prefer || '';
  const maxPage = Number((/odata\.maxpagesize=(\d+)/.exec(prefer) || [])[1] || 5000);

  // Schreibrecht auf eine CoE-Tabelle (RetrieveUserPrivilegeByPrivilegeName) – Test: window.__coeDenyCoeWrite
  if (/^systemusers\([^)]+\)\/Microsoft\.Dynamics\.CRM\.RetrieveUserPrivilegeByPrivilegeName/.test(path)) {
    const deny = !!(window as unknown as { __coeDenyCoeWrite?: boolean }).__coeDenyCoeWrite;
    return respond(200, { RolePrivileges: deny ? [] : [{ Depth: 'Global', PrivilegeId: '00000000-0000-4000-8000-0000000000aa', PrivilegeName: 'prvWrite' }] });
  }
  if (/\/Microsoft\.Dynamics\.CRM\.PicklistAttributeMetadata$/.test(path)) {
    return respond(404, { error: { code: '0x80040217', message: 'Keine Auswahlspalte (Vorschau)' } });
  }
  if (path === 'WhoAmI') {
    return respond(200, { UserId: '6d1c3b2a-0000-4000-8000-00000000c0e0', BusinessUnitId: '6d1c3b2a-0000-4000-8000-0000000000b0', OrganizationId: '6d1c3b2a-0000-4000-8000-0000000000a0' });
  }
  if (path === 'EntityDefinitions') {
    return respond(200, {
      value: Object.keys(db.tables).map(k => db.tables[k]).map(t => ({
        LogicalName: t.logicalName, EntitySetName: t.entitySet,
        DisplayName: { UserLocalizedLabel: { Label: t.displayName } },
        IsCustomEntity: /^admin_/.test(t.logicalName), IsValidForAdvancedFind: true, IsIntersect: false, IsPrivate: false
      }))
    });
  }
  const mm = /^EntityDefinitions\(LogicalName='([^']+)'\)\/ManyToManyRelationships$/.exec(path);
  if (mm) {
    const t = tableByLogical(db, mm[1]);
    return respond(200, {
      value: Object.keys(t.navs || {}).map(nav => ({
        SchemaName: nav, Entity1LogicalName: t.logicalName, Entity2LogicalName: t.navs![nav], Entity1NavigationPropertyName: nav, Entity2NavigationPropertyName: nav
      }))
    });
  }
  let m = /^EntityDefinitions\(LogicalName='([^']+)'\)(\/Attributes)?$/.exec(path);
  if (m) {
    const t = tableByLogical(db, m[1]);
    if (m[2]) {
      return respond(200, {
        value: t.attrs.map(a => ({
          LogicalName: a.name,
          AttributeType: a.type,
          DisplayName: { UserLocalizedLabel: { Label: a.label } },
          IsValidForRead: true,
          AttributeOf: null
        }))
      });
    }
    return respond(200, {
      LogicalName: t.logicalName,
      EntitySetName: t.entitySet,
      PrimaryIdAttribute: t.primaryId,
      PrimaryNameAttribute: t.primaryName,
      DisplayName: { UserLocalizedLabel: { Label: t.displayName } }
    });
  }

  // N:N-Navigation, z. B. admin_dlppolicies(<id>)/admin_policy_environments
  m = /^([a-z_][a-z0-9_]*)\(([0-9a-f-]{36})\)\/([a-z_]+)$/i.exec(path);
  if (m) {
    const parent = tableBySet(db, m[1]);
    const target = parent.navs && parent.navs[m[3]];
    if (!target) {
      throw new ODataError(400, `Could not find a property named '${m[3]}' on type 'Microsoft.Dynamics.CRM.${parent.logicalName}'.`);
    }
    const row = parent.rows.filter(r => String(r[parent.primaryId]).toLowerCase() === m![2].toLowerCase())[0];
    if (!row) {
      throw new ODataError(404, `${parent.logicalName} With Id = ${m[2]} Does Not Exist`);
    }
    const t = tableByLogical(db, target);
    const ids = ((row[`__nav_${m[3]}`] as unknown[]) || []).map(x => String(x).toLowerCase());
    return collection(t, t.rows.filter(r => ids.indexOf(String(r[t.primaryId]).toLowerCase()) >= 0), q, url, maxPage);
  }

  m = /^([a-z_][a-z0-9_]*)\(([0-9a-f-]{36})\)$/i.exec(path);
  if (m) {
    const t = tableBySet(db, m[1]);
    const row = t.rows.filter(r => String(r[t.primaryId]).toLowerCase() === m![2].toLowerCase())[0];
    if (!row) {
      throw new ODataError(404, `${t.logicalName} With Id = ${m[2]} Does Not Exist`);
    }
    if (q.get('$expand')) {
      // Einzelner Datensatz mit $select/$expand (z. B. solutions(<id>)?$expand=publisherid(...))
      const select = q.get('$select') ? q.get('$select')!.split(',').map(s => s.trim()).filter(Boolean) : undefined;
      if (select) { select.forEach(f => attrFor(t, f)); }
      return respond(200, shapeRows(t, [row], select, q)[0]);
    }
    return respond(200, project(t, row, undefined));
  }

  m = /^([a-z_][a-z0-9_]*)$/i.exec(path);
  if (m) {
    const t = tableBySet(db, m[1]);
    const apply = q.get('$apply');
    if (apply) {
      // filter(<ausdruck>)/aggregate($count as total) bzw. aggregate(<pk> with countdistinct as total)
      const gm = /^(?:filter\((.*)\)\/)?groupby\(\(([^)]+)\),aggregate\((.*)\)\)$/.exec(apply);
      if (gm && gm[2].indexOf(',') >= 0) {
        // groupby über mehrere Spalten (z. B. Environment + Besitzer)
        const fields = gm[2].split(',').map(f => f.trim());
        fields.forEach(f => attrFor(t, f));
        let rows = t.rows;
        if (gm[1]) { const pred = parseFilter(t, gm[1]); rows = rows.filter(pred); }
        const counts: { [k: string]: { vals: unknown[]; n: number } } = {};
        rows.forEach(r => {
          const vals = fields.map(f => (r[f] === undefined ? null : r[f]));
          const k = JSON.stringify(vals);
          counts[k] = counts[k] || { vals, n: 0 };
          counts[k].n++;
        });
        return respond(200, { value: Object.keys(counts).map(k => {
          const row: Record<string, unknown> = { n: counts[k].n };
          fields.forEach((f, i) => { row[f] = counts[k].vals[i]; });
          return row;
        }) });
      }
      if (gm) {
        const groupField = gm[2].trim();
        attrFor(t, groupField);
        let rows = t.rows;
        if (gm[1]) { const pred = parseFilter(t, gm[1]); rows = rows.filter(pred); }
        if (rows.length > 50000) { throw new ODataError(400, 'AggregateQueryRecordLimit exceeded. Cannot perform this operation.'); }
        const maxM = /^([a-z0-9_]+) with max as ([a-z]+)$/i.exec(gm[3].trim());
        if (maxM) {
          attrFor(t, maxM[1]);
          const best: { [k: string]: string } = {};
          rows.forEach(r => {
            const k = String(r[groupField] === undefined ? null : r[groupField]);
            const v = r[maxM[1]] as string | null;
            if (v && (!best[k] || v > best[k])) { best[k] = v; }
          });
          return respond(200, { value: Object.keys(best).map(k => ({ [groupField]: k === 'null' ? null : k, [maxM[2]]: best[k] })) });
        }
        const sumM = /^([a-z0-9_]+) with sum as ([a-z]+)$/i.exec(gm[3].trim());
        if (sumM) {
          attrFor(t, sumM[1]);
          const sums: { [k: string]: number } = {};
          rows.forEach(r => { const k = String(r[groupField] === undefined ? null : r[groupField]); sums[k] = (sums[k] || 0) + (Number(r[sumM[1]]) || 0); });
          return respond(200, { value: Object.keys(sums).map(k => ({ [groupField]: k === 'null' ? null : k, [sumM[2]]: sums[k] })) });
        }
        const counts: { [k: string]: number } = {};
        rows.forEach(r => { const k = String(r[groupField] === undefined ? null : r[groupField]); counts[k] = (counts[k] || 0) + 1; });
        const ga = attrFor(t, groupField);
        return respond(200, {
          value: Object.keys(counts).map(k => {
            const row: Record<string, unknown> = { [groupField]: k === 'null' ? null : (ga.type === 'Picklist' ? Number(k) : k), n: counts[k] };
            if (ga.type === 'Picklist' && ga.options && k !== 'null') { row[groupField + FORMATTED] = ga.options[Number(k)] || k; }
            return row;
          })
        });
      }
      const am = /^(?:filter\((.*)\)\/)?aggregate\((.*)\)$/.exec(apply);
      if (!am) { throw new ODataError(400, `Unsupported $apply '${apply}'.`); }
      const agg = /^(\$count|([a-z_]+) with countdistinct) as ([a-z_]+)$/i.exec(am[2].trim());
      if (!agg) { throw new ODataError(400, `Unsupported aggregate '${am[2]}'.`); }
      let rows = t.rows;
      if (am[1]) { const pred = parseFilter(t, am[1]); rows = rows.filter(pred); }
      if (rows.length > 50000) {
        throw new ODataError(400, 'AggregateQueryRecordLimit exceeded. Cannot perform this operation.');
      }
      return respond(200, { value: [{ [agg[3]]: rows.length }] });
    }
    return collection(t, t.rows, q, url, maxPage);
  }

  throw new ODataError(404, `Resource not found for the segment '${path}'.`);
}

/**
 * Testhilfe (Vorschau-Tests): window.__coeMockOdata = { delay?(url), status?(url), body?(url), strip?(url) } – je GET (URL dekodiert übergeben):
 * eigene Verzögerung in ms, Fehlerstatus statt Antwort, Rohtext dieser Fehlerantwort statt JSON (z. B. HTML-Fehlerseite eines Gateways;
 * mit „Retry-After: 0“, damit Wiederholungen nicht warten) bzw. Felder, die aus der Antwort entfernt werden (z. B. '@odata.count').
 * undefined = Standard. Nur für Prüffälle in den Vorschau-Tests, ohne Wirkung, solange nicht gesetzt.
 */
interface IMockOdataHooks {
  delay?(url: string): number | undefined;
  status?(url: string): number | undefined;
  body?(url: string): string | undefined;
  strip?(url: string): string[] | undefined;
}

/** Fehlerantwort mit Rohtext (kein JSON) und „Retry-After: 0“ */
function rawError(status: number, text: string): IMockResponse {
  return {
    ok: false,
    status,
    headers: { get: (name: string) => (/^retry-after$/i.test(name) ? '0' : null) },
    json: () => Promise.reject(new SyntaxError('Antwort ist kein JSON')),
    text: () => Promise.resolve(text)
  };
}

/** Antwort mit kurzer Verzögerung wie ein echter Server. */
export function mockGet(url: string, headers: { [k: string]: string }): Promise<IMockResponse> {
  const hooks = (window as unknown as { __coeMockOdata?: IMockOdataHooks }).__coeMockOdata;
  let plain = url;
  try {
    plain = decodeURIComponent(url);
  } catch {
    // URL bleibt kodiert
  }
  const custom = hooks && hooks.delay ? hooks.delay(plain) : undefined;
  const delay = typeof custom === 'number' ? custom : 220 + Math.random() * 420;
  return new Promise((resolve, reject) => {
    setTimeout(() => {
      try {
        const status = hooks && hooks.status ? hooks.status(plain) : undefined;
        if (status) {
          const raw = hooks && hooks.body ? hooks.body(plain) : undefined;
          resolve(raw !== undefined ? rawError(status, raw) : respond(status, { error: { code: '0x80060888', message: `Simulierter Fehler ${status} (Vorschau-Test)` } }));
          return;
        }
        const res = handle(url, headers);
        const strip = hooks && hooks.strip ? hooks.strip(plain) : undefined;
        if (strip && strip.length && res.ok) {
          res.json().then(body => {
            const copy = { ...(body as Record<string, unknown>) };
            strip.forEach(k => { delete copy[k]; });
            resolve(respond(res.status, copy));
          }, reject);
          return;
        }
        resolve(res);
      } catch (e) {
        if (e instanceof ODataError) {
          resolve(respond(e.status, { error: { code: '0x80060888', message: e.message } }));
        } else {
          reject(e);
        }
      }
    }, delay);
  });
}

/** PATCH eines Datensatzes (Webpart zieht nach direkten Aktionen das CoE-Inventar nach). */
export function mockPatch(url: string, body: string): Promise<IMockResponse> {
  return new Promise(resolve => setTimeout(() => {
    try {
      const u = new URL(url);
      const db = findDb(u.hostname);
      if (!db) {
        throw new ODataError(404, 'Unbekannte Umgebung');
      }
      const m = /^([a-z_][a-z0-9_]*)\(([0-9a-f-]+)\)$/i.exec(decodeURIComponent(u.pathname.replace(/^\/api\/data\/v9\.2\//, '')));
      if (!m) {
        throw new ODataError(400, 'Ungültiger Pfad');
      }
      const t = tableBySet(db, m[1]);
      const row = t.rows.filter(r => String(r[t.primaryId]).toLowerCase() === m[2].toLowerCase())[0];
      if (!row) {
        throw new ODataError(404, `${t.logicalName} With Id = ${m[2]} Does Not Exist`);
      }
      const values = JSON.parse(body || '{}') as { [k: string]: unknown };
      Object.keys(values).forEach(k => {
        const bind = /^(.+)@odata\.bind$/.exec(k);
        if (bind) {
          const id = (/\(([^)]+)\)/.exec(String(values[k])) || [])[1];
          row[`_${bind[1].toLowerCase()}_value`] = id;
        } else {
          row[k] = values[k];
        }
      });
      ((window as unknown as { __coePatches?: string[] }).__coePatches = (window as unknown as { __coePatches?: string[] }).__coePatches || []).push(`${m[1]}(${m[2]}) ${body}`);
      resolve(respond(204, undefined));
    } catch (e) {
      const err = e as ODataError;
      resolve(respond(err.status || 500, { error: { code: '0x80060888', message: err.message } }));
    }
  }, 150));
}


interface IWriteWindow { __coePosts?: { set: string; body: Record<string, unknown> }[]; __coeDeletes?: string[]; __coeDenyCoeWrite?: boolean }

/** POST (Datensatz anlegen) – z. B. DLP-Entwürfe und Aufgabenliste. Antwort 204 mit „OData-EntityId“ wie Dataverse. */
export function mockPost(url: string, body: string): Promise<IMockResponse> {
  return new Promise(resolve => setTimeout(() => {
    const w = window as unknown as IWriteWindow;
    try {
      const u = new URL(url);
      const db = findDb(u.hostname);
      if (!db) {
        throw new ODataError(404, 'Unbekannte Umgebung');
      }
      const set = decodeURIComponent(u.pathname.replace(/^\/api\/data\/v9\.2\//, ''));
      const t = tableBySet(db, set);
      if (w.__coeDenyCoeWrite) {
        throw new ODataError(403, `Principal user is missing prvCreate${t.logicalName} privilege.`);
      }
      const values = JSON.parse(body || '{}') as { [k: string]: unknown };
      const id = `${Math.random().toString(16).slice(2, 10).padEnd(8, '0')}-0000-4000-8000-${Date.now().toString(16).slice(-12).padStart(12, '0')}`;
      const now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
      const row: Record<string, unknown> = { [t.primaryId]: id, statecode: 0, createdon: now, modifiedon: now, _createdby_value: 'Vorschau-Benutzer', _modifiedby_value: 'Vorschau-Benutzer' };
      Object.keys(values).forEach(k => {
        const bind = /^(.+)@odata\.bind$/.exec(k);
        if (bind) {
          row[`_${bind[1].toLowerCase()}_value`] = (/\(([^)]+)\)/.exec(String(values[k])) || [])[1];
        } else {
          row[k] = values[k];
        }
      });
      t.rows.push(row);
      (w.__coePosts = w.__coePosts || []).push({ set, body: values });
      resolve({
        ok: true, status: 204,
        headers: { get: (n: string) => (/odata-entityid/i.test(n) ? `https://${u.hostname}/api/data/v9.2/${set}(${id})` : null) },
        json: () => Promise.resolve(undefined), text: () => Promise.resolve('')
      });
    } catch (e) {
      const err = e as ODataError;
      resolve(respond(err.status || 500, { error: { code: '0x80040220', message: err.message } }));
    }
  }, 120));
}

/** DELETE eines Datensatzes. */
export function mockDelete(url: string): Promise<IMockResponse> {
  return new Promise(resolve => setTimeout(() => {
    const w = window as unknown as IWriteWindow;
    try {
      const u = new URL(url);
      const db = findDb(u.hostname);
      if (!db) {
        throw new ODataError(404, 'Unbekannte Umgebung');
      }
      const m = /^([a-z_][a-z0-9_]*)\(([0-9a-f-]+)\)$/i.exec(decodeURIComponent(u.pathname.replace(/^\/api\/data\/v9\.2\//, '')));
      if (!m) {
        throw new ODataError(400, 'Ungültiger Pfad');
      }
      const t = tableBySet(db, m[1]);
      const rows = t.rows;
      const idx = rows.map(r => String(r[t.primaryId]).toLowerCase()).indexOf(m[2].toLowerCase());
      if (idx < 0) {
        throw new ODataError(404, `${t.logicalName} With Id = ${m[2]} Does Not Exist`);
      }
      rows.splice(idx, 1);
      (w.__coeDeletes = w.__coeDeletes || []).push(`${m[1]}(${m[2]})`);
      resolve(respond(204, undefined));
    } catch (e) {
      const err = e as ODataError;
      resolve(respond(err.status || 500, { error: { code: '0x80040217', message: err.message } }));
    }
  }, 120));
}
