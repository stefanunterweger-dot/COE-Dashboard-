import { SPHttpClient } from '@microsoft/sp-http';

/**
 * „Verlauf der Kennzahlen“: einmal täglich eine Momentaufnahme der wichtigsten Kennzahlen in einer SharePoint-Liste auf der
 * Website des Cockpits (Rechte des angemeldeten Benutzers, keine zusätzliche API-Berechtigung). Ein Eintrag je Tag (Titel = Datum);
 * fehlende Werte bleiben leer – nie als 0 gespeichert, sonst sähe ein Messfehler wie ein Erfolg aus.
 */
export const KPI_LIST_TITLE = 'CoE Cockpit Kennzahlen';

/** Gespeicherte Kennzahlen (interner Spaltenname = Schlüssel). */
export const KPI_FIELDS = [
  'Apps', 'Flows', 'Environments', 'Makers', 'Bots', 'Connectors', 'DesktopFlows', 'PowerPages',
  'OrphanApps', 'OrphanFlows', 'SuspendedFlows', 'UnusedApps', 'Guests', 'ConnErrors',
  'DbUsedMb', 'FileUsedMb', 'LogUsedMb', 'DbTotalMb', 'FileTotalMb', 'LogTotalMb'
] as const;
export type KpiField = typeof KPI_FIELDS[number];

export type KpiValues = { [k in KpiField]?: number };

export interface IKpiSnapshot {
  /** Tag (yyyy-mm-dd, lokale Zeit) */
  day: string;
  values: KpiValues;
}

export interface IKpiHistory {
  snapshots: IKpiSnapshot[];
  /** false = Liste (noch) nicht angelegt */
  exists: boolean;
}

const JSON_HEADERS = {
  'Accept': 'application/json;odata=nometadata',
  'Content-Type': 'application/json;odata=nometadata',
  'odata-version': ''
};

const FIELD_XML: string[] = KPI_FIELDS.map(f => `<Field Type="Number" DisplayName="${f}" Name="${f}" StaticName="${f}" Decimals="0" />`)
  .concat(['<Field Type="Text" DisplayName="SnapshotBy" Name="SnapshotBy" StaticName="SnapshotBy" MaxLength="255" />']);

/** Lokales Datum yyyy-mm-dd */
export function dayKey(d: Date = new Date()): string {
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function clean(v: unknown): number | undefined {
  return typeof v === 'number' && isFinite(v) ? v : undefined;
}

export class KpiHistoryError extends Error {
  constructor(message: string, public status: number) {
    super(message);
    Object.setPrototypeOf(this, KpiHistoryError.prototype);
  }
}

interface IItem { Id: number; Title?: string; [field: string]: unknown }

export class KpiHistoryService {
  private _ensured: Promise<void> | undefined;

  constructor(private _client: SPHttpClient, private _webUrl: string) {}

  public get webUrl(): string {
    return this._webUrl;
  }

  private get _list(): string {
    return `${this._webUrl.replace(/\/$/, '')}/_api/web/lists/GetByTitle('${KPI_LIST_TITLE.replace(/'/g, "''")}')`;
  }

  /** Alle Momentaufnahmen, nach Tag sortiert (je Tag zusammengeführt, falls zwei Personen gleichzeitig geschrieben haben). */
  public async load(): Promise<IKpiHistory> {
    let url = `${this._list}/items?$select=Id,Title,${KPI_FIELDS.join(',')}&$top=5000`;
    const items: IItem[] = [];
    for (let page = 0; url && page < 50; page++) {
      const res = await this._client.get(url, SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
      if (res.status === 404 && page === 0) {
        return { snapshots: [], exists: false };
      }
      if (!res.ok) {
        throw new KpiHistoryError(await this._message(res), res.status);
      }
      const body = await res.json() as { value: IItem[]; 'odata.nextLink'?: string };
      items.push(...(body.value || []));
      url = body['odata.nextLink'] || '';
    }
    const byDay: { [day: string]: KpiValues } = {};
    items.forEach(it => {
      const day = String(it.Title || '');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) {
        return;
      }
      const v = byDay[day] = byDay[day] || {};
      KPI_FIELDS.forEach(f => {
        const n = clean(it[f]);
        if (n !== undefined && v[f] === undefined) {
          v[f] = n;
        }
      });
    });
    return { snapshots: Object.keys(byDay).sort().map(day => ({ day, values: byDay[day] })), exists: true };
  }

  /**
   * Werte für heute speichern. Gibt es den Eintrag schon, werden nur leere Felder ergänzt – außer den Feldern in `overwrite`
   * (z. B. fehlerhafte Verbindungen nach einem neuen vollständigen Prüflauf). Liefert false, wenn nichts zu schreiben war.
   */
  public async saveToday(values: KpiValues, by: string, overwrite: KpiField[] = []): Promise<boolean> {
    const vals: KpiValues = {};
    KPI_FIELDS.forEach(f => { const n = clean(values[f]); if (n !== undefined) { vals[f] = Math.round(n); } });
    if (!Object.keys(vals).length) {
      return false;
    }
    await this._ensureList();
    const day = dayKey();
    const found = await this._client.get(`${this._list}/items?$select=Id,Title,${KPI_FIELDS.join(',')}&$filter=Title eq '${day}'&$top=5`,
      SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
    if (!found.ok) {
      throw new KpiHistoryError(await this._message(found), found.status);
    }
    const existing = ((await found.json() as { value: IItem[] }).value || [])[0];
    if (!existing) {
      const res = await this._client.post(`${this._list}/items`, SPHttpClient.configurations.v1, {
        headers: JSON_HEADERS,
        body: JSON.stringify({ Title: day, SnapshotBy: by.slice(0, 255), ...vals })
      });
      if (!res.ok) {
        throw new KpiHistoryError(await this._message(res), res.status);
      }
      return true;
    }
    const patch: KpiValues = {};
    (Object.keys(vals) as KpiField[]).forEach(f => {
      if (clean(existing[f]) === undefined || (overwrite.indexOf(f) >= 0 && existing[f] !== vals[f])) {
        patch[f] = vals[f];
      }
    });
    if (!Object.keys(patch).length) {
      return false;
    }
    const res = await this._client.post(`${this._list}/items(${existing.Id})`, SPHttpClient.configurations.v1, {
      headers: { ...JSON_HEADERS, 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify(patch)
    });
    if (!res.ok) {
      throw new KpiHistoryError(await this._message(res), res.status);
    }
    return true;
  }

  private _ensureList(): Promise<void> {
    if (!this._ensured) {
      const p = this._createIfMissing();
      this._ensured = p;
      p.catch(() => { this._ensured = undefined; });
    }
    return this._ensured;
  }

  private async _createIfMissing(): Promise<void> {
    const check = await this._client.get(`${this._list}?$select=Id`, SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
    if (check.ok) {
      return;
    }
    if (check.status !== 404) {
      throw new KpiHistoryError(await this._message(check), check.status);
    }
    const web = `${this._webUrl.replace(/\/$/, '')}/_api/web`;
    const created = await this._client.post(`${web}/lists`, SPHttpClient.configurations.v1, {
      headers: JSON_HEADERS,
      body: JSON.stringify({
        Title: KPI_LIST_TITLE,
        Description: 'Tägliche Momentaufnahme der Kennzahlen aus dem CoE Cockpit (Verlauf in der Übersicht).',
        BaseTemplate: 100,
        AllowContentTypes: false,
        ContentTypesEnabled: false
      })
    });
    if (!created.ok) {
      const msg = await this._message(created);
      throw new KpiHistoryError(created.status === 403
        ? `Die Liste „${KPI_LIST_TITLE}“ konnte nicht angelegt werden – dafür braucht es Besitzer-Rechte auf dieser Website. ${msg}`
        : msg, created.status);
    }
    for (const xml of FIELD_XML) {
      const f = await this._client.post(`${this._list}/fields/CreateFieldAsXml`, SPHttpClient.configurations.v1, {
        headers: JSON_HEADERS,
        body: JSON.stringify({ parameters: { SchemaXml: xml, Options: 24 } })
      });
      if (!f.ok) {
        throw new KpiHistoryError(await this._message(f), f.status);
      }
    }
  }

  private async _message(res: { status: number; text(): Promise<string> }): Promise<string> {
    const text = await res.text().catch(() => '');
    try {
      const b = JSON.parse(text) as { 'odata.error'?: { message?: { value?: string } }; error?: { message?: string | { value?: string } } };
      const m = b['odata.error'] && b['odata.error'].message ? b['odata.error'].message.value
        : b.error ? (typeof b.error.message === 'string' ? b.error.message : b.error.message && b.error.message.value) : '';
      return m || `HTTP ${res.status}`;
    } catch {
      return text || `HTTP ${res.status}`;
    }
  }
}
