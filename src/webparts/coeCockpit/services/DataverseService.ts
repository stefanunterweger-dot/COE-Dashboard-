import { NOT_SYSTEM_OWNER_TOKEN, resolveNotSystemOwner } from '../models/msApps';
import { AadHttpClient, AadHttpClientFactory, HttpClientResponse, IHttpClientOptions } from '@microsoft/sp-http';
import { IRecord, IRelatedConfig, ITableConfig } from '../models/ITableConfig';
import { combineFilters, displayValue, rawValue, templateFields } from '../utils/format';

const API_PATH = '/api/data/v9.2/';
const MAX_PAGE = 5000;
/** $count=true zählt in Dataverse höchstens bis hierher. */
const ODATA_COUNT_LIMIT = 5000;
/** Aggregat-Abfragen ($apply) zählen höchstens bis hierher (AggregateQueryRecordLimit). */
const AGGREGATE_LIMIT = 50000;

type CountMode = 'count' | 'distinct' | 'odata';
const FORMATTED_VALUE = '@OData.Community.Display.V1.FormattedValue';

export interface ICountResult {
  value: number;
  /** true = es sind mindestens so viele (Zählgrenze von Dataverse erreicht). */
  atLeast: boolean;
}

/** Filter plus Zeitraum (von einschließlich, bis ausschließlich). */
function windowFilter(filter: string | undefined, win: IDateWindow): string {
  const range = `${win.field} ge ${win.from.toISOString()} and ${win.field} lt ${win.to.toISOString()}`;
  return filter ? `(${filter}) and ${range}` : range;
}

function isAggregateLimit(e: unknown): boolean {
  const msg = e instanceof Error ? e.message : String(e);
  return /AggregateQueryRecordLimit|maximum record limit|0x8004E023/i.test(msg);
}

/** Zeitraum für Aggregat-Abfragen auf großen Tabellen (z. B. Audit-Log): wird bei der Aggregat-Grenze geteilt. */
export interface IDateWindow {
  field: string;
  from: Date;
  to: Date;
}

const TRUNCATED_AGGREGATE = 'Zu viele Datensätze für eine vollständige Auswertung (über 50.000 auch nach Aufteilen des Zeitraums) – Ergebnis wäre unvollständig.';
const TRUNCATED_ROWS = 'Zu viele Datensätze für eine vollständige Auswertung (über 50.000) – Ergebnis wäre unvollständig.';

/**
 * Auf das Laden der Datensätze ausweichen nur, wenn Dataverse die Aggregation ablehnt (nicht unterstützt) –
 * nicht bei Drosselung (429), Serverfehlern, fehlenden Rechten oder Netzwerkfehlern: dort würde das Laden von
 * bis zu 50.000 Zeilen die Last nur erhöhen. Auch nicht bei der Aggregat-Grenze: dann passen mehr als 50.000
 * Datensätze, das Laden wäre immer abgeschnitten (die Aufrufer melden das sofort).
 */
function canFallBack(e: unknown): boolean {
  if (isAggregateLimit(e) || !(e instanceof DataverseError) || missingProperty(e)) {
    return false;
  }
  return e.status >= 400 && e.status < 500 && [401, 403, 404, 408, 429].indexOf(e.status) < 0;
}

// ---------------------------------------------------------------------------------------------------------------
// Drosselung (Service Protection Limits): höchstens MAX_IN_FLIGHT gleichzeitige Anfragen je Dataverse-Host
// (gilt für alle Instanzen des Dienstes) und Wiederholung bei 429 bzw. 502/503/504.
// ---------------------------------------------------------------------------------------------------------------
const MAX_IN_FLIGHT = 12;
const MAX_RETRIES = 4;
const RETRY_IDEMPOTENT = [502, 503, 504];
interface IHostSlots { active: number; queue: (() => void)[] }
const hostSlots: { [host: string]: IHostSlots } = {};

function slotsFor(host: string): IHostSlots {
  const key = host.toLowerCase();
  return hostSlots[key] || (hostSlots[key] = { active: 0, queue: [] });
}

function acquireSlot(s: IHostSlots): Promise<void> {
  if (s.active < MAX_IN_FLIGHT) {
    s.active++;
    return Promise.resolve();
  }
  // Der Platz wird beim Freigeben direkt übergeben (active bleibt gleich)
  return new Promise<void>(resolve => s.queue.push(resolve));
}

function releaseSlot(s: IHostSlots): void {
  const next = s.queue.shift();
  if (next) {
    next();
  } else {
    s.active--;
  }
}

/** Antwort abwarten, höchstens ms Millisekunden (danach Fehler „Zeitüberschreitung“, Status 0 = nicht erreichbar). */
function withTimeout<T>(p: Promise<T>, ms: number): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error(`Zeitüberschreitung (keine Antwort nach ${Math.round(ms / 1000)} s)`)), ms);
    p.then(v => { window.clearTimeout(timer); resolve(v); }, e => { window.clearTimeout(timer); reject(e); });
  });
}

/** Wartezeit vor dem nächsten Versuch: Retry-After (Sekunden oder Datum), sonst 1, 2, 4, 8 s (+ Zufall), höchstens 30 s. */
function retryDelay(res: HttpClientResponse, attempt: number): number {
  const header = res.headers ? res.headers.get('Retry-After') : null;
  let ms = NaN;
  if (header) {
    const sec = Number(header);
    ms = !isNaN(sec) ? sec * 1000 : Date.parse(header) - Date.now();
  }
  if (isNaN(ms) || ms < 0) {
    ms = Math.pow(2, attempt) * 1000 + Math.random() * 500;
  }
  return Math.min(ms, 30000);
}

export interface IEntityMeta {
  logicalName: string;
  entitySetName: string;
  primaryId: string;
  primaryName: string;
  displayName: string;
}

export interface IAttributeMeta {
  logicalName: string;
  /** Name für $select (Lookups: _feld_value). */
  selectName: string;
  type: string;
  displayName: string;
  isPrimaryName: boolean;
}

export interface IRecordResult {
  records: IRecord[];
  meta: IEntityMeta;
  warnings: string[];
  truncated: boolean;
}

interface IODataPage {
  value: IRecord[];
  '@odata.nextLink'?: string;
  '@odata.count'?: number;
}

interface ILabel {
  UserLocalizedLabel?: { Label?: string } | null;
}

interface IEntityDefinition {
  LogicalName: string;
  EntitySetName: string;
  PrimaryIdAttribute: string;
  PrimaryNameAttribute: string;
  DisplayName?: ILabel;
}

interface IAttributeDefinition {
  LogicalName: string;
  AttributeType: string;
  DisplayName?: ILabel;
  IsValidForRead?: boolean;
  AttributeOf?: string | null;
}

export interface ITableInfo {
  logicalName: string;
  displayName: string;
  isCustom: boolean;
}

export interface IEnvironmentInfo {
  /** Primärschlüssel des CoE-Datensatzes (admin_environmentid). */
  id: string;
  name: string;
  type: string;
  /** Dataverse-URL der Umgebung (falls vorhanden). */
  dataverseUrl?: string;
}

/** Typ eines CoE-Environments (Production, Sandbox, Developer, Default …) – „Environment Sku“ bzw. älter „Environment Type“. */
export function environmentType(r: IRecord): string {
  // Originalwert (nicht übersetzt), damit Logik wie „Default“/„Developer“ unabhängig von der Anzeige bleibt
  return rawValue(r, 'admin_environmentsku') || displayValue(r, 'admin_environmenttype');
}

/** Ergänzt https:// und entfernt den abschließenden Schrägstrich. */
export function normalizeDataverseUrl(url: string | undefined): string | undefined {
  const v = (url || '').trim();
  if (!v) {
    return undefined;
  }
  return (/^https?:\/\//i.test(v) ? v : `https://${v}`).replace(/^http:/i, 'https:').replace(/\/+$/, '');
}

/** Sucht das Default Environment: konfigurierte ID, sonst Typ „Default“, sonst Name „(default)“. */
export function findDefaultEnvironment(envs: IEnvironmentInfo[], configuredId?: string): IEnvironmentInfo | undefined {
  const wanted = (configuredId || '').trim().toLowerCase().replace(/^default-/, '');
  if (wanted) {
    return envs.filter(e => e.id.toLowerCase().replace(/^default-/, '') === wanted)[0];
  }
  return envs.filter(e => e.type.toLowerCase() === 'default')[0] ||
    envs.filter(e => /\(default\)|^default\b/i.test(e.name))[0];
}

/** Umgebungs-ID für Links ins Maker Portal / Admin Center (Default-Umgebung: „Default-<Tenant-ID>“). */
export function environmentLinkId(env: IEnvironmentInfo): string {
  if (/^default-/i.test(env.id)) {
    return env.id;
  }
  return env.type.toLowerCase() === 'default' ? `Default-${env.id}` : env.id;
}

export class DataverseError extends Error {
  public status: number;
  constructor(message: string, status: number) {
    super(message);
    this.status = status;
    Object.setPrototypeOf(this, DataverseError.prototype);
  }
}

const LOOKUP_TYPES = ['Lookup', 'Owner', 'Customer'];
const SKIP_TYPES = ['Virtual', 'EntityName', 'CalendarRules', 'PartyList', 'ManagedProperty'];

export class DataverseService {
  public readonly baseUrl: string;
  private _factory: AadHttpClientFactory;
  private _client: Promise<AadHttpClient> | undefined;
  private _meta: { [logicalName: string]: Promise<IEntityMeta> } = {};
  private _attributes: { [logicalName: string]: Promise<IAttributeMeta[]> } = {};
  private _environments: Promise<IEnvironmentInfo[]> | undefined;
  private _countMode: CountMode | undefined;
  /** IDs der CoE-Maker „SYSTEM“ (für den Filter „Microsoft-Standard-Apps ausblenden“), einmal je Service gelesen */
  private _systemMakers: Promise<string[]> | undefined;

  /** Platzhalter im Filter auflösen (Microsoft-Standard-Apps: Besitzer nicht SYSTEM). */
  private async _resolveFilter(filter: string | undefined): Promise<string | undefined> {
    if (!filter || filter.indexOf(NOT_SYSTEM_OWNER_TOKEN) < 0) {
      return filter;
    }
    if (!this._systemMakers) {
      this._systemMakers = this._fetchAll('admin_makers', ['admin_makerid'], "admin_displayname eq 'SYSTEM'", undefined, 50)
        .then(r => r.records.map(x => String(x.admin_makerid || '')).filter(id => /^[0-9a-f-]{36}$/i.test(id)))
        .catch(() => { this._systemMakers = undefined; return [] as string[]; });
    }
    return resolveNotSystemOwner(filter, await this._systemMakers);
  }
  private _tables: Promise<ITableInfo[]> | undefined;

  /**
   * maxRetries: Wiederholungen bei 429/5xx (weniger z. B. bei der Suche über viele Environments).
   * timeoutMs: Höchstdauer je Anfrage (Token + Antwort, ohne Wartezeit in der Warteschlange) – 0 = ohne Grenze.
   */
  constructor(factory: AadHttpClientFactory, environmentUrl: string, private _maxRetries: number = MAX_RETRIES, private _timeoutMs: number = 0) {
    this._factory = factory;
    this.baseUrl = environmentUrl.trim().replace(/\/+$/, '');
  }

  /** Metadaten einer Tabelle (Entity-Set, Primärschlüssel, Primärname). */
  public getEntityMeta(logicalName: string): Promise<IEntityMeta> {
    const key = logicalName.trim().toLowerCase();
    if (!this._meta[key]) {
      const p = this._get<IEntityDefinition>(
        `EntityDefinitions(LogicalName='${key}')?$select=LogicalName,EntitySetName,PrimaryIdAttribute,PrimaryNameAttribute,DisplayName`
      ).then(d => ({
        logicalName: d.LogicalName,
        entitySetName: d.EntitySetName,
        primaryId: d.PrimaryIdAttribute,
        primaryName: d.PrimaryNameAttribute,
        displayName: labelOf(d.DisplayName) || d.LogicalName
      }));
      this._meta[key] = p;
      p.catch(() => { delete this._meta[key]; });
    }
    return this._meta[key];
  }

  /** Alle Tabellen der Umgebung, die sich anzeigen lassen (für die Auswahl im Tabellen-Editor). */
  public getTables(): Promise<ITableInfo[]> {
    if (!this._tables) {
      const p = this._get<{ value: (IEntityDefinition & { IsCustomEntity?: boolean; IsValidForAdvancedFind?: boolean; IsIntersect?: boolean; IsPrivate?: boolean })[] }>(
        'EntityDefinitions?$select=LogicalName,EntitySetName,DisplayName,IsCustomEntity,IsValidForAdvancedFind,IsIntersect,IsPrivate'
      ).then(res => res.value
        .filter(d => !!d.EntitySetName && d.IsValidForAdvancedFind !== false && !d.IsIntersect && !d.IsPrivate)
        .map(d => ({
          logicalName: d.LogicalName,
          displayName: labelOf(d.DisplayName) || d.LogicalName,
          isCustom: !!d.IsCustomEntity
        }))
        .sort((x, y) => x.displayName.localeCompare(y.displayName, 'de')));
      this._tables = p;
      p.catch(() => { this._tables = undefined; });
    }
    return this._tables;
  }

  /** Lesbare Spalten einer Tabelle (für den Tabellen-Editor und die Detailansicht). */
  public getAttributes(logicalName: string): Promise<IAttributeMeta[]> {
    const key = logicalName.trim().toLowerCase();
    if (!this._attributes[key]) {
      const p = Promise.all([
        this.getEntityMeta(key),
        this._get<{ value: IAttributeDefinition[] }>(
          `EntityDefinitions(LogicalName='${key}')/Attributes?$select=LogicalName,AttributeType,DisplayName,IsValidForRead,AttributeOf`
        )
      ]).then(([meta, res]) => res.value
        .filter(a => a.IsValidForRead !== false && !a.AttributeOf && SKIP_TYPES.indexOf(a.AttributeType) < 0)
        .map(a => ({
          logicalName: a.LogicalName,
          selectName: LOOKUP_TYPES.indexOf(a.AttributeType) >= 0 ? `_${a.LogicalName}_value` : a.LogicalName,
          type: a.AttributeType,
          displayName: labelOf(a.DisplayName) || a.LogicalName,
          isPrimaryName: a.LogicalName === meta.primaryName
        }))
        .sort((x, y) => x.displayName.localeCompare(y.displayName, 'de')));
      this._attributes[key] = p;
      p.catch(() => { delete this._attributes[key]; });
    }
    return this._attributes[key];
  }

  /**
   * Lädt Datensätze einer konfigurierten Tabelle.
   * Nicht vorhandene Spalten werden automatisch entfernt und als Warnung gemeldet.
   */
  public async getRecords(
    table: ITableConfig,
    maxRecords: number,
    onProgress?: (records: IRecord[], meta: IEntityMeta) => void
  ): Promise<IRecordResult> {
    const meta = await this.getEntityMeta(table.logicalName);
    let fields = collectFields(table, meta);
    let filter = table.filter && table.filter.trim() ? table.filter.trim() : undefined;
    const warnings: string[] = [];

    for (let attempt = 0; attempt < 20; attempt++) {
      try {
        const sortField = table.defaultSort && fields.indexOf(table.defaultSort.field) >= 0 ? table.defaultSort : undefined;
        const page = await this._fetchAll(meta.entitySetName, fields, filter, sortField, maxRecords,
          onProgress ? (records: IRecord[]) => onProgress(records, meta) : undefined);
        return { records: page.records, meta, warnings, truncated: page.truncated };
      } catch (e) {
        const missing = missingProperty(e);
        if (missing && fields.indexOf(missing) >= 0 && missing !== meta.primaryId) {
          fields = fields.filter(f => f !== missing);
          if (QUIET_OPTIONAL_FIELDS.indexOf(missing.toLowerCase()) < 0) {
            warnings.push(`Spalte „${missing}“ gibt es in dieser Tabelle nicht und wurde übersprungen.`);
          }
          continue;
        }
        if (missing && filter && filter.indexOf(missing) >= 0 && table.strictFilter) {
          // Filter begrenzt den Bereich (z. B. auf das Default Environment) – nie stillschweigend weglassen.
          throw new DataverseError(`Der Filter verwendet die unbekannte Spalte „${missing}“: ${filter}`, 400);
        }
        if (missing && filter && filter.indexOf(missing) >= 0) {
          warnings.push(`Der Filter verwendet die unbekannte Spalte „${missing}“ und wurde ignoriert.`);
          filter = undefined;
          continue;
        }
        throw e;
      }
    }
    throw new DataverseError('Die Daten konnten nicht geladen werden.', 400);
  }

  /** Alle Umgebungen aus dem CoE-Inventar (ohne gelöschte). */
  public getEnvironments(): Promise<IEnvironmentInfo[]> {
    if (!this._environments) {
      const table: ITableConfig = {
        key: '_environments',
        title: 'Environments',
        logicalName: 'admin_environment',
        icon: 'Globe',
        defaultSort: { field: 'admin_displayname', desc: false },
        columns: [
          { field: 'admin_displayname', label: 'Name', type: 'title' },
          // Typ: in aktuellen CoE-Versionen „Environment Sku“, in älteren „Environment Type“
          { field: 'admin_environmentsku', label: 'Typ', type: 'choice' },
          { field: 'admin_environmenttype', label: 'Typ (alt)', type: 'choice' },
          { field: 'admin_environmentcdsinstanceurl', label: 'Dataverse-URL', type: 'url' },
          { field: 'admin_environmentdeleted', label: 'Gelöscht', type: 'boolean' }
        ]
      };
      const p = this.getRecords(table, 5000).then(res => res.records
        .filter(r => r.admin_environmentdeleted !== true)
        .map(r => ({
          id: String(r[res.meta.primaryId] || ''),
          name: displayValue(r, 'admin_displayname') || String(r[res.meta.primaryId] || ''),
          type: environmentType(r),
          dataverseUrl: normalizeDataverseUrl(displayValue(r, 'admin_environmentcdsinstanceurl'))
        })));
      this._environments = p;
      p.catch(() => { this._environments = undefined; });
    }
    return this._environments;
  }

  /**
   * Exakte Anzahl der Datensätze.
   * 1. OData-Aggregation ($apply=…/aggregate) – zählt exakt bis 50.000 (Dataverse-Grenze für Aggregate).
   * 2. Rückfall auf $count=true – Dataverse zählt damit nur bis 5.000.
   * Welche Variante die Umgebung unterstützt, wird beim ersten Aufruf ermittelt und gemerkt.
   */
  public async getCount(logicalName: string, rawFilter?: string): Promise<ICountResult> {
    const meta = await this.getEntityMeta(logicalName);
    const filter = await this._resolveFilter(rawFilter);
    const prefix = filter ? `filter(${filter})/` : '';
    const variants: { mode: CountMode; apply: string }[] = [
      { mode: 'count', apply: `${prefix}aggregate($count as total)` },
      { mode: 'distinct', apply: `${prefix}aggregate(${meta.primaryId} with countdistinct as total)` }
    ];
    let firstError: unknown;
    for (const v of variants) {
      if (this._countMode && this._countMode !== v.mode) {
        continue;
      }
      try {
        const res = await this._get<{ value: { total?: number | string }[] }>(
          `${meta.entitySetName}?$apply=${encodeURIComponent(v.apply)}`
        );
        const total = res.value && res.value.length ? Number(res.value[0].total) : 0;
        if (!isNaN(total)) {
          this._countMode = v.mode;
          return { value: total, atLeast: false };
        }
      } catch (e) {
        if (isAggregateLimit(e)) {
          return { value: AGGREGATE_LIMIT, atLeast: true };
        }
        if (this._countMode) {
          throw e; // Variante funktioniert grundsätzlich – Fehler liegt an der Abfrage (z. B. Filter)
        }
        firstError = firstError || e;
      }
    }
    let q = `${meta.entitySetName}?$select=${meta.primaryId}&$count=true`;
    if (filter) {
      q += `&$filter=${encodeURIComponent(filter)}`;
    }
    try {
      const page = await this._get<IODataPage>(q, 1);
      const n = typeof page['@odata.count'] === 'number' ? page['@odata.count'] : page.value.length;
      // Aggregation wird nicht unterstützt – nur merken, wenn Dataverse sie wirklich ablehnt (nicht bei Drosselung/Serverfehlern)
      if (!this._countMode && firstError !== undefined && canFallBack(firstError)) {
        this._countMode = 'odata';
      }
      return { value: n, atLeast: n >= ODATA_COUNT_LIMIT };
    } catch (e) {
      throw firstError !== undefined && !missingProperty(e) ? firstError : e;
    }
  }

  /**
   * Anzahl je Wertepaar zweier Spalten, z. B. Apps je Environment und Besitzer.
   * Per OData-Aggregation; Rückfall: Datensätze laden und im Browser zählen.
   * Mit Zeitraum (window): Teilzeiträume laufen parallel und werden bei der Aggregat-Grenze (50.000 Datensätze) bzw.
   * bei 5.000 Ergebnisgruppen weiter geteilt; onProgress meldet erledigte und bekannte Teilzeiträume.
   */
  public async getGroupedPairs(logicalName: string, fieldA: string, fieldB: string, rawFilter?: string, window?: IDateWindow,
    onProgress?: (done: number, total: number) => void, cancel?: { stop: boolean }): Promise<{ a: string; b: string; n: number }[]> {
    const meta = await this.getEntityMeta(logicalName);
    const filter = await this._resolveFilter(rawFilter);
    const norm = (v: unknown): string => String(v === null || v === undefined ? '' : v).toLowerCase();
    // Ein gemeinsamer Sammler für alle Teilzeiträume (statt Kopien und Zusammenführen je Ebene)
    const acc: { [key: string]: { a: string; b: string; n: number } } = {};
    const collect = (rows: IRecord[]): void => {
      for (let i = 0; i < rows.length; i++) {
        const a = norm(rows[i][fieldA]);
        const b = norm(rows[i][fieldB]);
        const k = `${a}|${b}`;
        const n = Number(rows[i].n || 0);
        if (acc[k]) {
          acc[k].n += n;
        } else {
          acc[k] = { a, b, n };
        }
      }
    };
    const apply = (f: string | undefined): string => `${f ? `filter(${f})/` : ''}groupby((${fieldA},${fieldB}),aggregate($count as n))`;
    try {
      if (window) {
        await this._aggregateWindows(meta.entitySetName, filter, window, apply, collect, onProgress, cancel);
      } else {
        collect(await this._aggregateRows(meta.entitySetName, apply(filter), false));
      }
      return Object.keys(acc).map(k => acc[k]);
    } catch (e) {
      if (isAggregateLimit(e) || DataverseService._isGroupLimit(e)) {
        throw new Error(window ? TRUNCATED_AGGREGATE : TRUNCATED_ROWS);
      }
      if (!canFallBack(e)) {
        throw e;
      }
    }
    const rec = await this.getRecords({
      key: '_pairs', title: logicalName, logicalName, icon: 'Table', filter: window ? windowFilter(filter, window) : filter, strictFilter: true,
      columns: [{ field: fieldA, label: fieldA, type: 'text' }, { field: fieldB, label: fieldB, type: 'text' }]
    }, AGGREGATE_LIMIT);
    if (rec.truncated) {
      throw new Error(window ? TRUNCATED_AGGREGATE : TRUNCATED_ROWS);
    }
    const counts: { [key: string]: { a: string; b: string; n: number } } = {};
    rec.records.forEach(r => {
      const k = `${norm(r[fieldA])}|${norm(r[fieldB])}`;
      counts[k] = counts[k] || { a: norm(r[fieldA]), b: norm(r[fieldB]), n: 0 };
      counts[k].n++;
    });
    return Object.keys(counts).map(k => counts[k]);
  }

  /**
   * Größter Wert (z. B. jüngstes Datum) je Wert einer Spalte, z. B. letzte Aktivität je Environment.
   * Per OData-Aggregation; Rückfall: Datensätze laden und im Browser auswerten. Zeitraum: wie getGroupedPairs.
   */
  public async getGroupedMax(logicalName: string, groupField: string, rawFilter: string | undefined, maxField: string, window?: IDateWindow,
    onProgress?: (done: number, total: number) => void, cancel?: { stop: boolean }): Promise<{ [value: string]: string }> {
    const meta = await this.getEntityMeta(logicalName);
    const filter = await this._resolveFilter(rawFilter);
    const keep = (out: { [value: string]: string }, k: unknown, v: unknown): void => {
      const key = String(k === null || k === undefined ? '' : k).toLowerCase();
      const val = v === null || v === undefined ? '' : String(v);
      if (val && (!out[key] || val > out[key])) {
        out[key] = val;
      }
    };
    // Ein gemeinsamer Sammler für alle Teilzeiträume
    const acc: { [value: string]: string } = {};
    const collect = (rows: IRecord[]): void => {
      for (let i = 0; i < rows.length; i++) {
        keep(acc, rows[i][groupField], rows[i].m);
      }
    };
    const apply = (f: string | undefined): string => `${f ? `filter(${f})/` : ''}groupby((${groupField}),aggregate(${maxField} with max as m))`;
    try {
      if (window) {
        await this._aggregateWindows(meta.entitySetName, filter, window, apply, collect, onProgress, cancel);
      } else {
        collect(await this._aggregateRows(meta.entitySetName, apply(filter), false));
      }
      return acc;
    } catch (e) {
      if (isAggregateLimit(e) || DataverseService._isGroupLimit(e)) {
        throw new Error(window ? TRUNCATED_AGGREGATE : TRUNCATED_ROWS);
      }
      if (!canFallBack(e)) {
        throw e;
      }
    }
    const rec = await this.getRecords({
      key: '_max', title: logicalName, logicalName, icon: 'Table', filter: window ? windowFilter(filter, window) : filter, strictFilter: true,
      columns: [{ field: groupField, label: groupField, type: 'text' }, { field: maxField, label: maxField, type: 'date' }]
    }, AGGREGATE_LIMIT);
    if (rec.truncated) {
      throw new Error(window ? TRUNCATED_AGGREGATE : TRUNCATED_ROWS);
    }
    const out: { [value: string]: string } = {};
    rec.records.forEach(r => keep(out, r[groupField], r[maxField]));
    return out;
  }

  // --- Aggregat-Hilfen: Zeiträume parallel, Begrenzung je Host, gemerkte Fensterbreite --------------------------
  /**
   * Höchstens so viele Aggregat-Abfragen gleichzeitig je Host: schwere Abfragen zählen gegen das Ausführungszeit-Limit
   * von Dataverse (20 Minuten je 5 Minuten) – mehr parallel führt nur zu 429.
   */
  private static readonly _AGG_PARALLEL: number = 4;
  /** Eine gemerkte Fensterbreite gilt so lange (danach neu ermitteln, die Datenmenge ändert sich). */
  private static readonly _AGG_SPAN_TTL: number = 7 * 86400000;
  private static readonly _AGG_SPAN_PREFIX: string = 'coe-cockpit:aggspan:';
  private static readonly _GROUP_LIMIT: string = 'AggregateGroupLimit: mehr als 5.000 Ergebnisgruppen in einem Zeitraum.';
  private static _aggSlots: { [host: string]: { active: number; queue: (() => void)[] } } = {};
  private static _aggSpans: { [key: string]: number } = {};

  private static _isGroupLimit(e: unknown): boolean {
    return e instanceof Error && e.message === DataverseService._GROUP_LIMIT;
  }

  /** Funktionierende Fensterbreite (ms) für Tabelle + Filter: Modulspeicher, sonst localStorage (mit Zeitstempel). */
  private static _readAggSpan(key: string): number {
    if (DataverseService._aggSpans[key]) {
      return DataverseService._aggSpans[key];
    }
    try {
      const v = JSON.parse(window.localStorage.getItem(DataverseService._AGG_SPAN_PREFIX + key) || 'null') as { s?: number; t?: number } | null;
      if (v && typeof v.s === 'number' && v.s > 0 && typeof v.t === 'number' && Date.now() - v.t < DataverseService._AGG_SPAN_TTL) {
        DataverseService._aggSpans[key] = v.s;
        return v.s;
      }
    } catch {
      // ohne localStorage: nur im Modulspeicher
    }
    return 0;
  }

  private static _writeAggSpan(key: string, span: number): void {
    DataverseService._aggSpans[key] = span;
    // Lange Filter (z. B. Listen von Benutzernamen) nur im Modulspeicher – sie wiederholen sich kaum
    if (key.length > 400) {
      return;
    }
    try {
      window.localStorage.setItem(DataverseService._AGG_SPAN_PREFIX + key, JSON.stringify({ s: span, t: Date.now() }));
    } catch {
      // ohne localStorage: nur im Modulspeicher
    }
  }

  private _aggSlot(): { active: number; queue: (() => void)[] } {
    const host = this.baseUrl.toLowerCase();
    return DataverseService._aggSlots[host] || (DataverseService._aggSlots[host] = { active: 0, queue: [] });
  }

  private _aggAcquire(): Promise<void> {
    const s = this._aggSlot();
    if (s.active < DataverseService._AGG_PARALLEL) {
      s.active++;
      return Promise.resolve();
    }
    // Der Platz wird beim Freigeben direkt übergeben (active bleibt gleich)
    return new Promise<void>(resolve => s.queue.push(resolve));
  }

  private _aggRelease(): void {
    const s = this._aggSlot();
    const next = s.queue.shift();
    if (next) {
      next();
    } else {
      s.active--;
    }
  }

  /**
   * Ergebniszeilen einer Aggregat-Abfrage – folgt @odata.nextLink. strict: Liefert Dataverse ohne Folgelink eine volle
   * Seite (5.000 Gruppen), ist das Ergebnis womöglich abgeschnitten → Fehler „Gruppen-Grenze“ (der Zeitraum wird geteilt).
   */
  private async _aggregateRows(entitySet: string, apply: string, strict: boolean): Promise<IRecord[]> {
    let url: string | undefined = `${entitySet}?$apply=${encodeURIComponent(apply)}`;
    const rows: IRecord[] = [];
    for (let pages = 0; url && pages < 200; pages++) {
      const res: { value?: IRecord[]; '@odata.nextLink'?: string } = await this._get<{ value?: IRecord[]; '@odata.nextLink'?: string }>(url);
      const value = res.value || [];
      for (let i = 0; i < value.length; i++) {
        rows.push(value[i]);
      }
      url = res['@odata.nextLink'];
      if (!url && strict && value.length >= MAX_PAGE) {
        throw new Error(DataverseService._GROUP_LIMIT);
      }
    }
    return rows;
  }

  /**
   * Aggregat über einen Zeitraum, vollständig: Ist eine funktionierende Fensterbreite bekannt, wird der Zeitraum gleich
   * in solche Fenster geteilt (keine fehlschlagenden Abfragen); alle Fenster laufen parallel (begrenzt je Host).
   */
  private async _aggregateWindows(entitySet: string, filter: string | undefined, win: IDateWindow, apply: (f: string | undefined) => string,
    collect: (rows: IRecord[]) => void, onProgress?: (done: number, total: number) => void, cancel?: { stop: boolean }): Promise<void> {
    // Schlüssel mit der Aggregation: Paare (Person × App) und Höchstwerte (Person) haben verschiedene Dichten
    const key = `${this.baseUrl.toLowerCase()}|${entitySet}|${win.field}|${filter || ''}|${apply(undefined)}`;
    const from = win.from.getTime();
    const to = win.to.getTime();
    const saved = DataverseService._readAggSpan(key);
    // höchstens 16 Fenster vorab – dichte Fenster halbiert _splitWindow weiter (sonst würde die kleinste je nötige Breite
    // auch auf ruhige Zeiträume angewendet und vervielfacht die Zahl der Abfragen)
    const span = saved > 0 ? Math.max(saved, Math.ceil((to - from) / 16)) : 0;
    const parts: IDateWindow[] = [];
    if (span > 0 && span < to - from) {
      for (let t = from; t < to; t += span) {
        parts.push({ field: win.field, from: new Date(t), to: new Date(Math.min(t + span, to)) });
      }
    } else {
      parts.push(win);
    }
    const state: { done: number; total: number; split: boolean; okSpan: number; stop: boolean; cancel?: { stop: boolean }; onProgress?: (done: number, total: number) => void } = { done: 0, total: parts.length, split: false, okSpan: 0, stop: false, cancel, onProgress };
    try {
      await Promise.all(parts.map(p => this._splitWindow(entitySet, filter, p, apply, collect, state, 0)));
    } catch (e) {
      state.stop = true; // noch wartende Fenster nicht mehr abfragen
      throw e;
    }
    if (cancel && cancel.stop) {
      // vom Aufrufer abgebrochen: Ergebnis ist unvollständig – nie als vollständig zurückgeben
      throw new Error('Abgebrochen');
    }
    if (state.split && state.okSpan > 0) {
      DataverseService._writeAggSpan(key, state.okSpan);
    }
  }

  /**
   * Ein Fenster abfragen. Meldet Dataverse die Aggregat-Grenze (über 50.000 Datensätze) oder kommen 5.000 Gruppen zurück,
   * wird das Fenster halbiert und beide Hälften laufen parallel – so bleibt die Auswertung vollständig.
   */
  private async _splitWindow(entitySet: string, filter: string | undefined, win: IDateWindow, apply: (f: string | undefined) => string,
    collect: (rows: IRecord[]) => void,
    state: { done: number; total: number; split: boolean; okSpan: number; stop: boolean; cancel?: { stop: boolean }; onProgress?: (done: number, total: number) => void }, depth: number): Promise<void> {
    if (state.stop || (state.cancel && state.cancel.stop)) {
      return;
    }
    let rows: IRecord[] | undefined;
    let error: unknown;
    await this._aggAcquire();
    try {
      if (!state.stop && !(state.cancel && state.cancel.stop)) {
        rows = await this._aggregateRows(entitySet, apply(windowFilter(filter, win)), true);
      }
    } catch (e) {
      error = e;
    } finally {
      this._aggRelease();
    }
    if (state.stop) {
      return;
    }
    const size = win.to.getTime() - win.from.getTime();
    if (rows) {
      collect(rows);
      if (depth > 0 && (!state.okSpan || size < state.okSpan)) {
        state.okSpan = size;
      }
      state.done++;
      if (state.onProgress) {
        state.onProgress(state.done, state.total);
      }
      return;
    }
    if (!(isAggregateLimit(error) || DataverseService._isGroupLimit(error)) || depth >= 12 || size < 2 * 3600000) {
      throw error;
    }
    state.split = true;
    state.total++; // aus einem Fenster werden zwei
    const mid = new Date(Math.floor((win.from.getTime() + win.to.getTime()) / 2));
    await Promise.all([
      this._splitWindow(entitySet, filter, { field: win.field, from: win.from, to: mid }, apply, collect, state, depth + 1),
      this._splitWindow(entitySet, filter, { field: win.field, from: mid, to: win.to }, apply, collect, state, depth + 1)
    ]);
  }

  /**
   * Anzahl (oder Summe) je Wert einer Spalte, z. B. Flows je Environment.
   * Nutzt OData-Aggregation; wird sie nicht unterstützt oder ist die Datenmenge zu groß,
   * werden die Datensätze geladen und im Browser gezählt.
   */
  public async getGroupedCounts(
    logicalName: string, groupField: string, rawFilter?: string, sumField?: string, aggregateOnly?: boolean
  ): Promise<{ [value: string]: number }> {
    const meta = await this.getEntityMeta(logicalName);
    const filter = await this._resolveFilter(rawFilter);
    const aggregate = sumField ? `${sumField} with sum as n` : '$count as n';
    const apply = `${filter ? `filter(${filter})/` : ''}groupby((${groupField}),aggregate(${aggregate}))`;
    // Lookups nach ID gruppieren (der formatierte Wert wäre der Name), sonst nach Anzeigewert
    const useRaw = /^_.+_value$/.test(groupField);
    const keyOf = (r: IRecord): string => String(!useRaw && r[groupField + FORMATTED_VALUE] !== undefined
      ? r[groupField + FORMATTED_VALUE]
      : (r[groupField] === null || r[groupField] === undefined ? '' : r[groupField]));
    const out: { [value: string]: number } = {};
    try {
      const res = await this._get<{ value: IRecord[] }>(`${meta.entitySetName}?$apply=${encodeURIComponent(apply)}`);
      res.value.forEach(r => { out[keyOf(r)] = (out[keyOf(r)] || 0) + Number(r.n || 0); });
      return out;
    } catch (e) {
      if (aggregateOnly || !canFallBack(e)) {
        // aggregateOnly: bei großen Tabellen (z. B. Audit-Log) nicht auf Laden aller Datensätze ausweichen
        throw isAggregateLimit(e) && !aggregateOnly ? new Error(TRUNCATED_ROWS) : e;
      }
    }
    const table: ITableConfig = {
      key: '_grouped', title: logicalName, logicalName, icon: 'Table', filter,
      columns: [{ field: groupField, label: groupField, type: 'text' }].concat(sumField ? [{ field: sumField, label: sumField, type: 'number' }] : []) as ITableConfig['columns']
    };
    const rec = await this.getRecords(table, AGGREGATE_LIMIT);
    if (rec.truncated) {
      throw new Error(TRUNCATED_ROWS); // keine Teilmenge als vollständige Zählung ausgeben
    }
    rec.records.forEach(r => { out[keyOf(r)] = (out[keyOf(r)] || 0) + (sumField ? Number(r[sumField] || 0) : 1); });
    return out;
  }

  /**
   * Verknüpfte Datensätze eines Datensatzes (Reiter in der Detailansicht).
   * 1:N über eine Lookup-Spalte der verknüpften Tabelle, N:N über die Navigationseigenschaft der Beziehung.
   */
  public async getRelated(
    parentLogicalName: string, parentId: string, rel: IRelatedConfig, maxRecords: number, parentRecord?: IRecord
  ): Promise<IRecordResult> {
    if (rel.matchField) {
      const value = rel.parentField && parentRecord ? rawValue(parentRecord, rel.parentField) : parentId;
      if (!value) {
        return { records: [], meta: await this.getEntityMeta(rel.logicalName), warnings: [], truncated: false };
      }
      return this.getRecords({
        key: `_rel_${rel.key}`, title: rel.title, logicalName: rel.logicalName, icon: 'Table', strictFilter: true,
        filter: combineFilters(rel.filter, `${rel.matchField} eq '${value.replace(/'/g, "''")}'`),
        defaultSort: rel.defaultSort,
        columns: rel.columns
      }, maxRecords);
    }
    if (rel.lookupField) {
      return this.getRecords({
        key: `_rel_${rel.key}`, title: rel.title, logicalName: rel.logicalName, icon: 'Table', strictFilter: true,
        filter: combineFilters(rel.filter, `${rel.lookupField} eq ${parentId}`),
        defaultSort: rel.defaultSort,
        columns: rel.columns
      }, maxRecords);
    }
    if (!rel.navigationProperty) {
      throw new DataverseError(`Für „${rel.title}“ ist keine Verknüpfung konfiguriert.`, 400);
    }
    const [parent, meta] = await Promise.all([this.getEntityMeta(parentLogicalName), this.getEntityMeta(rel.logicalName)]);
    let fields = collectFields({ key: '_rel', title: rel.title, logicalName: rel.logicalName, icon: 'Table', columns: rel.columns }, meta);
    const warnings: string[] = [];
    for (let attempt = 0; attempt < 20; attempt++) {
      try {
        const base = `${parent.entitySetName}(${parentId})/${rel.navigationProperty}`;
        const page = await this._fetchAll(base, fields, rel.filter, undefined, maxRecords);
        return { records: page.records, meta, warnings, truncated: page.truncated };
      } catch (e) {
        const missing = missingProperty(e);
        if (missing && fields.indexOf(missing) >= 0 && missing !== meta.primaryId) {
          fields = fields.filter(f => f !== missing);
          if (QUIET_OPTIONAL_FIELDS.indexOf(missing.toLowerCase()) < 0) {
            warnings.push(`Spalte „${missing}“ gibt es in dieser Tabelle nicht und wurde übersprungen.`);
          }
          continue;
        }
        throw e;
      }
    }
    throw new DataverseError('Die verknüpften Datensätze konnten nicht geladen werden.', 400);
  }

  /** Einfache Abfrage eines Entity-Sets (folgt @odata.nextLink) – z. B. Systemtabellen eines Environments. */
  public async query(entitySet: string, select: string[], filter?: string, maxRecords: number = 5000): Promise<IRecord[]> {
    return (await this._fetchAll(entitySet, select, filter, undefined, maxRecords)).records;
  }

  /** Wie query(), meldet zusätzlich, ob bei maxRecords abgeschnitten wurde. */
  public queryAll(entitySet: string, select: string[], filter: string | undefined, maxRecords: number): Promise<{ records: IRecord[]; truncated: boolean }> {
    return this._fetchAll(entitySet, select, filter, undefined, maxRecords);
  }

  /** Datensatz aktualisieren (PATCH, nur bestehende Datensätze). entitySet z. B. „admin_apps“. */
  public async update(entitySet: string, id: string, values: { [field: string]: unknown }): Promise<void> {
    await this._send(`${this.baseUrl}${API_PATH}${entitySet}(${id})`, 'PATCH', {
      headers: {
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0',
        'If-Match': '*'
      },
      body: JSON.stringify(values)
    }, async res => {
      if (!res.ok) {
        throw await toError(res);
      }
    });
  }

  /** Datensatz anlegen (POST). Liefert die ID des neuen Datensatzes (aus „OData-EntityId“). */
  public async create(entitySet: string, values: { [field: string]: unknown }): Promise<string> {
    return this._send(`${this.baseUrl}${API_PATH}${entitySet}`, 'POST', {
      headers: {
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0'
      },
      body: JSON.stringify(values)
    }, async res => {
      if (!res.ok) {
        throw await toError(res);
      }
      const ref = (res.headers && (res.headers.get('OData-EntityId') || res.headers.get('odata-entityid'))) || '';
      return (/\(([0-9a-f-]{36})\)\s*$/i.exec(ref) || [])[1] || '';
    });
  }

  /** Datensatz löschen (DELETE). */
  public async remove(entitySet: string, id: string): Promise<void> {
    await this._send(`${this.baseUrl}${API_PATH}${entitySet}(${id})`, 'DELETE', {
      headers: { 'Accept': 'application/json', 'OData-MaxVersion': '4.0', 'OData-Version': '4.0' }
    }, async res => {
      if (!res.ok && res.status !== 404) {
        throw await toError(res);
      }
    });
  }

  /** Beliebige GET-Abfrage relativ zur Web API (z. B. mit $expand oder Metadaten); eine Seite. */
  public raw<T>(pathOrUrl: string, maxPageSize?: number): Promise<T> {
    return this._get<T>(pathOrUrl, maxPageSize);
  }

  /**
   * Per $expand gelesene 1:N- bzw. N:N-Beziehung eines Datensatzes vervollständigen. Dataverse liefert bei Abfragen mehrerer
   * Datensätze (mit odata.maxpagesize) für die erweiterte Beziehung oft nur einen Teil – oder gar nichts – und daneben
   * „<nav>@odata.nextLink“. Diesem Link wird hier gefolgt (nur auf demselben Host – das Token geht nie an einen anderen),
   * die Zeilen werden mit den mitgelieferten zusammengeführt (doppelte über key entfernt).
   * truncated = bei max abgeschnitten; wirft, wenn eine Folgeseite nicht lesbar ist.
   */
  public async completeNested(row: IRecord, nav: string, key: string, max: number = 5000): Promise<{ rows: IRecord[]; truncated: boolean }> {
    const out: IRecord[] = [];
    const seen: { [k: string]: true } = {};
    const add = (r: IRecord): void => {
      const k = String(r[key] === null || r[key] === undefined ? '' : r[key]).toLowerCase();
      if (k) {
        if (seen[k]) {
          return;
        }
        seen[k] = true;
      }
      out.push(r);
    };
    const inline = row[nav];
    (Array.isArray(inline) ? inline as IRecord[] : []).forEach(add);
    const first = row[`${nav}@odata.nextLink`];
    let link: string | undefined = typeof first === 'string' && first ? first : undefined;
    let pages = 0;
    while (link && out.length < max) {
      if (++pages > 1000) {
        throw new DataverseError('Zu viele Folgeseiten – abgebrochen.', 400);
      }
      const page: { value?: IRecord[]; '@odata.nextLink'?: string } = await this._get(this._sameHostLink(link), Math.max(1, Math.min(5000, max)));
      (page.value || []).forEach(add);
      link = page['@odata.nextLink'] || undefined;
    }
    return { rows: out.slice(0, max), truncated: !!link || out.length > max };
  }

  /**
   * Folgelink aus einer Antwort nur auf diesem Host abrufen: absolute Adressen müssen mit der Environment-URL beginnen;
   * „/api/data/…“ wird an die Environment-URL gehängt, alles andere gilt relativ zur Web API.
   */
  private _sameHostLink(link: string): string {
    if (/^[a-z][a-z0-9+.-]*:/i.test(link) || link.indexOf('//') === 0 || link.indexOf('\\') === 0) {
      if (link.toLowerCase().indexOf(`${this.baseUrl.toLowerCase()}/`) !== 0) {
        throw new DataverseError('Die Folgeseite verweist auf einen anderen Host – abgebrochen.', 400);
      }
      return link;
    }
    return link.charAt(0) === '/' ? this.baseUrl + link : link;
  }

  /** Kurzer Zugriffstest auf diese Umgebung (wirft bei fehlenden Rechten). */
  public async whoAmI(): Promise<{ UserId?: string }> {
    return this._get<{ UserId?: string }>('WhoAmI');
  }

  /**
   * Darf die angemeldete Person das CoE-Inventar lesen? Probe-Abfrage auf die Environments-Tabelle (ein Datensatz).
   * ok = lesbar; denied = 401/403 (kein Mitglied der Umgebung bzw. keine Leserechte, z. B. Rolle „Power Platform Admin SR“ fehlt);
   * missing = Tabelle fehlt (CoE Starter Kit nicht in dieser Umgebung); error = sonstiger Fehler (Text in message).
   */
  public async checkReadAccess(): Promise<{ status: 'ok' | 'denied' | 'missing' | 'error'; message?: string }> {
    try {
      await this._get('admin_environments?$select=admin_environmentid&$top=1');
      return { status: 'ok' };
    } catch (e) {
      const code = e instanceof DataverseError ? e.status : 0;
      const message = e instanceof Error ? e.message : String(e);
      if (code === 401 || code === 403) {
        return { status: 'denied', message };
      }
      if (code === 404) {
        return { status: 'missing', message };
      }
      return { status: 'error', message };
    }
  }

  private _writeAccess: { [logicalName: string]: Promise<'yes' | 'own' | 'no' | 'unknown'> } = {};

  /**
   * Darf die angemeldete Person Datensätze dieser Tabelle ändern? Über das Privileg „prvWrite<Tabelle>“ und dessen Reichweite:
   * yes = Organisation/Geschäftsbereich (auch fremde Datensätze, z. B. die des CoE-Sync-Kontos), own = nur eigene Datensätze,
   * no = kein Schreibrecht, unknown = nicht prüfbar. Ergebnis wird je Tabelle gemerkt.
   */
  public canWrite(logicalName: string): Promise<'yes' | 'own' | 'no' | 'unknown'> {
    const key = logicalName.toLowerCase();
    if (!this._writeAccess[key]) {
      this._writeAccess[key] = (async (): Promise<'yes' | 'own' | 'no' | 'unknown'> => {
        const me = await this.whoAmI();
        if (!me || !me.UserId) {
          return 'unknown';
        }
        const res = await this._get<{ RolePrivileges?: { Depth?: string | number }[] }>(
          `systemusers(${me.UserId})/Microsoft.Dynamics.CRM.RetrieveUserPrivilegeByPrivilegeName(PrivilegeName='prvWrite${key}')`);
        const depths = (res.RolePrivileges || []).map(p => String(p.Depth === undefined ? '' : p.Depth).toLowerCase());
        if (!depths.length) {
          return 'no';
        }
        // Depth: Basic (0) = nur eigene, Local (1) / Deep (2) / Global (3) = auch Datensätze anderer
        return depths.some(d => /global|deep|local|^[123]$/.test(d)) ? 'yes' : 'own';
      })().catch(() => 'unknown' as const);
    }
    return this._writeAccess[key];
  }

  /** Auswahlwerte (OptionSet) einer Spalte: Wert + Bezeichnung. Leer, wenn keine Auswahlspalte. */
  public async getOptions(logicalName: string, attribute: string): Promise<{ value: number; label: string }[]> {
    interface ILabel { UserLocalizedLabel?: { Label?: string }; LocalizedLabels?: { Label?: string }[] }
    const res = await this._get<{ OptionSet?: { Options?: { Value: number; Label?: ILabel }[] } }>(
      `EntityDefinitions(LogicalName='${logicalName.toLowerCase()}')/Attributes(LogicalName='${attribute.toLowerCase()}')/Microsoft.Dynamics.CRM.PicklistAttributeMetadata?$select=LogicalName&$expand=OptionSet($select=Options)`
    ).catch(() => undefined);
    return ((res && res.OptionSet && res.OptionSet.Options) || []).map(o => ({
      value: o.Value,
      label: (o.Label && ((o.Label.UserLocalizedLabel && o.Label.UserLocalizedLabel.Label) || (o.Label.LocalizedLabels && o.Label.LocalizedLabels[0] && o.Label.LocalizedLabels[0].Label))) || String(o.Value)
    }));
  }

  public getCountWithBase(table: ITableConfig, extraFilter?: string): Promise<ICountResult> {
    return this.getCount(table.logicalName, combineFilters(table.filter, extraFilter));
  }

  /** Vollständiger Datensatz mit allen Spalten. */
  public async getRecord(logicalName: string, id: string): Promise<IRecord> {
    const meta = await this.getEntityMeta(logicalName);
    return this._get<IRecord>(`${meta.entitySetName}(${id})`);
  }

  public recordUrl(logicalName: string, id: string): string {
    return `${this.baseUrl}/main.aspx?pagetype=entityrecord&etn=${encodeURIComponent(logicalName)}&id=${encodeURIComponent(id)}`;
  }

  private async _fetchAll(
    entitySet: string,
    fields: string[],
    filter: string | undefined,
    sort: { field: string; desc: boolean } | undefined,
    maxRecords: number,
    onProgress?: (records: IRecord[]) => void
  ): Promise<{ records: IRecord[]; truncated: boolean }> {
    filter = await this._resolveFilter(filter);
    let url: string | undefined = `${entitySet}?$select=${fields.join(',')}`;
    if (filter) {
      url += `&$filter=${encodeURIComponent(filter)}`;
    }
    if (sort) {
      url += `&$orderby=${sort.field}${sort.desc ? ' desc' : ' asc'}`;
    }
    const pageSize = Math.max(1, Math.min(MAX_PAGE, maxRecords));
    let records: IRecord[] = [];
    while (url && records.length < maxRecords) {
      const page: IODataPage = await this._get<IODataPage>(url, pageSize);
      records = records.concat(page.value);
      url = page['@odata.nextLink'];
      if (onProgress && url && records.length < maxRecords) {
        onProgress(records); // Zwischenstand anzeigen, während weitere Seiten geladen werden
      }
    }
    const truncated = !!url || records.length > maxRecords;
    return { records: records.slice(0, maxRecords), truncated };
  }

  private _getClient(): Promise<AadHttpClient> {
    if (!this._client) {
      const p = this._factory.getClient(this.baseUrl);
      this._client = p;
      p.catch(() => { this._client = undefined; });
    }
    return this._client;
  }

  private async _get<T>(pathOrUrl: string, maxPageSize?: number): Promise<T> {
    const url = /^https:\/\//i.test(pathOrUrl) ? pathOrUrl : this.baseUrl + API_PATH + pathOrUrl;
    // Nur formatierte Werte anfordern – bei großen Tabellen deutlich kleinere Antworten als mit "*".
    const prefer = ['odata.include-annotations="OData.Community.Display.V1.FormattedValue"'];
    if (maxPageSize) {
      prefer.push(`odata.maxpagesize=${maxPageSize}`);
    }
    return this._send(url, 'GET', {
      headers: {
        'Accept': 'application/json',
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0',
        'Prefer': prefer.join(',')
      }
    }, async res => {
      if (!res.ok) {
        throw await toError(res);
      }
      return (await res.json()) as T;
    });
  }

  /**
   * Anfrage mit Begrenzung der gleichzeitigen Anfragen je Host und Wiederholung:
   * 429 (Service Protection Limits – Dataverse lehnt vor der Ausführung ab) bei allen Methoden,
   * 502/503/504 nur bei GET, PATCH und DELETE (ein POST könnte sonst doppelt anlegen).
   * handle() wertet die endgültige Antwort aus (noch innerhalb des belegten Platzes).
   */
  private async _send<T>(url: string, method: 'GET' | 'PATCH' | 'POST' | 'DELETE', options: IHttpClientOptions,
    handle: (res: HttpClientResponse) => Promise<T>): Promise<T> {
    const client = await this._getClient();
    const slots = slotsFor(this.baseUrl);
    for (let attempt = 0; ; attempt++) {
      await acquireSlot(slots);
      let wait = 0;
      try {
        const call = method === 'GET'
          ? client.get(url, AadHttpClient.configurations.v1, options)
          : client.fetch(url, AadHttpClient.configurations.v1, { ...options, method });
        const res: HttpClientResponse = this._timeoutMs > 0 ? await withTimeout(call, this._timeoutMs) : await call;
        const retry = res.status === 429 || (method !== 'POST' && RETRY_IDEMPOTENT.indexOf(res.status) >= 0);
        if (!retry || attempt >= this._maxRetries) {
          return await handle(res);
        }
        wait = retryDelay(res, attempt);
      } finally {
        releaseSlot(slots);
      }
      await new Promise(resolve => setTimeout(resolve, wait));
    }
  }

  /**
   * POST auf eine Aktion bzw. ein Entity-Set relativ zur Web API (z. B. „UninstallSolutionAsync“) und Antwort als JSON.
   * 204 (keine Antwort) liefert ein leeres Objekt. Keine Wiederholung bei 502/503/504 (eine Aktion könnte sonst doppelt laufen).
   * Nur relative Pfade – das Token dieses Environments geht nie an einen anderen Host.
   */
  public async post<T>(path: string, body: unknown): Promise<T> {
    const url = this.baseUrl + API_PATH + path.replace(/^\/+/, '');
    return this._send(url, 'POST', {
      headers: {
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0'
      },
      body: JSON.stringify(body === undefined ? {} : body)
    }, async res => {
      if (!res.ok) {
        throw await toError(res);
      }
      if (res.status === 204) {
        return {} as T;
      }
      const text = await res.text().catch(() => '');
      if (!text) {
        return {} as T;
      }
      try {
        return JSON.parse(text) as T;
      } catch {
        return {} as T;
      }
    });
  }
}

function labelOf(label?: ILabel): string {
  return (label && label.UserLocalizedLabel && label.UserLocalizedLabel.Label) || '';
}

/** Standardspalten, die es nur in manchen CoE-Installationen gibt (eigene Erweiterungen) – fehlen sie, ohne Warnung überspringen */
const QUIET_OPTIONAL_FIELDS = ['admin_flowlastrunon', 'admin_flowsuspensionreason', 'admin_environmentlastactivityon', 'admin_pvacreatedon', 'admin_pvamodifiedon', 'admin_botid'];

function collectFields(table: ITableConfig, meta: { primaryId: string; primaryName: string }): string[] {
  const set: { [f: string]: boolean } = {};
  const out: string[] = [];
  const add = (f: string | undefined): void => {
    const v = (f || '').trim();
    if (v && !set[v]) {
      set[v] = true;
      out.push(v);
    }
  };
  add(meta.primaryId);
  add(meta.primaryName);
  table.columns.forEach(c => add(c.field));
  (table.links || []).forEach(l => templateFields(l.url).forEach(add));
  if (table.defaultSort) {
    add(table.defaultSort.field);
  }
  return out;
}

function missingProperty(e: unknown): string | undefined {
  const msg = e instanceof Error ? e.message : String(e);
  const m = /property named '([^']+)'/i.exec(msg) || /Could not find a property named ([A-Za-z0-9_]+)/i.exec(msg);
  return m ? m[1] : undefined;
}

async function toError(res: HttpClientResponse): Promise<DataverseError> {
  let message = `HTTP ${res.status}`;
  try {
    const text = await res.text();
    try {
      const json = JSON.parse(text) as { error?: { message?: string } };
      message = (json.error && json.error.message) || text || message;
    } catch {
      message = text || message;
    }
  } catch {
    // ignore
  }
  return new DataverseError(message, res.status);
}
