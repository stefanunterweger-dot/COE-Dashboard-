import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

/**
 * Bilder für das Design (Logo, Kopfbild, Hintergrund) in der Bibliothek „Websiteobjekte“ der Website ablegen –
 * Ordner „CoE Cockpit“. Alle, die die Seite lesen dürfen, sehen die Bilder mit ihren normalen Leserechten.
 * Hochladen dürfen Personen mit Bearbeitungsrechten auf der Website (wer das Webpart bearbeitet, hat sie).
 */
export interface IAssetImage {
  name: string;
  /** Server-relativer Pfad (z. B. /sites/cockpit/SiteAssets/CoE Cockpit/logo-….png) */
  url: string;
  modified?: string;
}

export const ASSET_FOLDER = 'CoE Cockpit';
export const MAX_IMAGE_BYTES = 5 * 1024 * 1024;
const IMAGE_TYPES: { [ext: string]: string } = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp' };

const JSON_HEADERS = { Accept: 'application/json;odata=nometadata' };

function esc(path: string): string {
  return encodeURIComponent(path.replace(/'/g, "''"));
}

async function errorText(res: SPHttpClientResponse): Promise<string> {
  const text = await res.text().catch(() => '');
  try {
    const j = JSON.parse(text) as { error?: { message?: string | { value?: string } }; 'odata.error'?: { message?: { value?: string } } };
    const m = j.error && j.error.message;
    const msg = typeof m === 'string' ? m : (m && m.value) || (j['odata.error'] && j['odata.error'].message && j['odata.error'].message.value);
    if (msg) {
      return msg;
    }
  } catch {
    // kein JSON
  }
  return `Fehler ${res.status}`;
}

/** Dateiendung eines Bildes (nur Bildformate) oder '' */
export function imageExtension(fileName: string): string {
  const m = /\.([a-z0-9]+)$/i.exec(fileName || '');
  const ext = m ? m[1].toLowerCase() : '';
  // nur eigene Einträge – sonst gälte z. B. „bild.constructor“ als Bild (geerbt von Object.prototype)
  return Object.prototype.hasOwnProperty.call(IMAGE_TYPES, ext) ? ext : '';
}

/**
 * Server-relativen Pfad je Segment kodieren (Dateinamen mit #, %, Leerzeichen, Klammern oder Apostroph bleiben als Bildadresse
 * gültig). encodeURIComponent lässt ! ' ( ) * stehen – die werden zusätzlich kodiert, z. B. „Logo (1).png“ → „Logo%20%281%29.png“.
 */
export function encodePath(path: string): string {
  return path.split('/').map(seg => encodeURIComponent(decodeSafe(seg))
    .replace(/[!'()*]/g, c => `%${c.charCodeAt(0).toString(16).toUpperCase()}`)).join('/');
}

function decodeSafe(seg: string): string {
  try {
    return decodeURIComponent(seg);
  } catch {
    return seg;
  }
}

export class AssetService {
  private _folder: Promise<string> | undefined;

  constructor(private _sp: SPHttpClient, private _webUrl: string) {
    this._webUrl = _webUrl.replace(/\/+$/, '');
  }

  /** Ordner „Websiteobjekte/CoE Cockpit“ sicherstellen (Bibliothek wird bei Bedarf angelegt) */
  private _ensureFolder(): Promise<string> {
    if (!this._folder) {
      this._folder = (async () => {
        const libRes = await this._sp.post(`${this._webUrl}/_api/web/lists/EnsureSiteAssetsLibrary()`, SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
        if (!libRes.ok) {
          throw new Error(`Bibliothek „Websiteobjekte“ nicht verfügbar: ${await errorText(libRes)}`);
        }
        const lib = await libRes.json() as { Id?: string };
        const rootRes = await this._sp.get(`${this._webUrl}/_api/web/lists(guid'${lib.Id}')/RootFolder?$select=ServerRelativeUrl`, SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
        if (!rootRes.ok) {
          throw new Error(await errorText(rootRes));
        }
        const root = await rootRes.json() as { ServerRelativeUrl?: string };
        const folder = `${String(root.ServerRelativeUrl || '').replace(/\/+$/, '')}/${ASSET_FOLDER}`;
        const exRes = await this._sp.get(`${this._webUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${esc(folder)}')?$select=Exists`, SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
        const exists = exRes.ok && !!((await exRes.json()) as { Exists?: boolean }).Exists;
        if (!exists) {
          const addRes = await this._sp.post(`${this._webUrl}/_api/web/folders/add('${esc(folder)}')`, SPHttpClient.configurations.v1, { headers: JSON_HEADERS });
          if (!addRes.ok) {
            throw new Error(`Ordner „${ASSET_FOLDER}“ konnte nicht angelegt werden: ${await errorText(addRes)}`);
          }
        }
        return folder;
      })();
      this._folder.catch(() => { this._folder = undefined; });
    }
    return this._folder;
  }

  /** Bild hochladen; liefert den Server-relativen Pfad. kind: Teil des Dateinamens (logo, kopf, hintergrund). */
  public async upload(kind: string, file: File): Promise<string> {
    const ext = imageExtension(file.name);
    if (!ext) {
      throw new Error('Nur Bilder (PNG, JPG, GIF, SVG, WebP) können hochgeladen werden.');
    }
    if (file.size > MAX_IMAGE_BYTES) {
      throw new Error('Das Bild ist größer als 5 MB – bitte verkleinern.');
    }
    const folder = await this._ensureFolder();
    const d = new Date();
    const pad = (n: number): string => (n < 10 ? '0' : '') + n;
    const stamp = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
    const safeKind = kind.replace(/[^a-z0-9-]/gi, '') || 'bild';
    const name = `${safeKind}-${stamp}.${ext}`;
    const body = await file.arrayBuffer();
    const res = await this._sp.post(
      `${this._webUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${esc(folder)}')/Files/AddUsingPath(decodedurl='${esc(name)}',overwrite=true)`,
      SPHttpClient.configurations.v1,
      { headers: { ...JSON_HEADERS, 'Content-Type': IMAGE_TYPES[ext] }, body }
    );
    if (!res.ok) {
      throw new Error(res.status === 403 ? 'Keine Berechtigung zum Hochladen in „Websiteobjekte“ (Bearbeitungsrechte auf der Website nötig).' : await errorText(res));
    }
    const created = await res.json() as { ServerRelativeUrl?: string };
    const rel = String(created.ServerRelativeUrl || `${folder}/${name}`);
    return /^blob:/i.test(rel) ? rel : encodePath(rel);
  }

  /** Bereits hochgeladene Bilder (neueste zuerst); ohne Bibliothek bzw. Ordner eine leere Liste. Legt nichts an. */
  public async list(): Promise<IAssetImage[]> {
    let folder = this._folder ? await this._folder.catch(() => undefined) : undefined;
    if (!folder) {
      const libRes = await this._sp.get(
        `${this._webUrl}/_api/web/lists?$select=Id,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=EntityTypeName eq 'SiteAssets'`,
        SPHttpClient.configurations.v1, { headers: JSON_HEADERS }
      ).catch(() => undefined);
      if (!libRes || !libRes.ok) {
        return [];
      }
      const libs = await libRes.json() as { value?: { RootFolder?: { ServerRelativeUrl?: string } }[] };
      const root = libs.value && libs.value[0] && libs.value[0].RootFolder && libs.value[0].RootFolder.ServerRelativeUrl;
      if (!root) {
        return [];
      }
      folder = `${String(root).replace(/\/+$/, '')}/${ASSET_FOLDER}`;
    }
    const res = await this._sp.get(
      `${this._webUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${esc(folder)}')/Files?$select=Name,ServerRelativeUrl,TimeLastModified&$orderby=TimeLastModified desc`,
      SPHttpClient.configurations.v1, { headers: JSON_HEADERS }
    ).catch(() => undefined);
    if (!res || !res.ok) {
      return [];
    }
    const j = await res.json() as { value?: { Name?: string; ServerRelativeUrl?: string; TimeLastModified?: string }[] };
    return (j.value || []).filter(f => !!imageExtension(String(f.Name || ''))).map(f => ({ name: String(f.Name), url: /^blob:/i.test(String(f.ServerRelativeUrl)) ? String(f.ServerRelativeUrl) : encodePath(String(f.ServerRelativeUrl)), modified: f.TimeLastModified }));
  }
}
