/**
 * Design des Cockpits – vollständig über die Webpart-Einstellungen (Bereich „Design“) bearbeitbar.
 *
 * Eine Vorlage setzt alle Werte auf einmal; danach lässt sich jeder Wert einzeln ändern („Angepasst“).
 * Alles wird als CSS-Variablen bzw. Klassen auf das Wurzelelement gelegt – die Komponenten selbst kennen nur Variablen.
 * Bilder (Logo, Kopfbild, Hintergrund) liegen als Adresse vor (z. B. aus „Websiteobjekte“ hochgeladen).
 * Die eingebauten Muster sind SVGs, die in der gewählten Akzentfarbe erzeugt werden.
 */

export type HeaderStyle = 'plain' | 'accent' | 'gradient' | 'pattern' | 'image' | 'transparent';
export type HeaderSize = 'compact' | 'normal' | 'banner';
export type NavStyle = 'light' | 'white' | 'dark' | 'accent' | 'glass';
export type PageBackground = 'none' | 'color' | 'pattern' | 'image';
export type PatternKey = 'aurora' | 'waves' | 'tracks' | 'network' | 'dots' | 'grid';
export type CardStyle = 'flat' | 'raised' | 'glass';
export type Corners = 'square' | 'soft' | 'round';
export type FontKey = 'segoe' | 'segoeVariable' | 'aptos' | 'arial' | 'verdana' | 'georgia';
export type LogoSize = 's' | 'm' | 'l' | 'xl';
export type LogoPlate = 'auto' | 'none' | 'light';

export interface IDesignSettings {
  /** gewählte Vorlage ('custom' = angepasst) */
  preset: string;
  /** Akzentfarbe (Schaltflächen, Markierungen, Diagramm-Kopf); leer = Farbe des SharePoint-Themes */
  accent: string;
  headerStyle: HeaderStyle;
  /** Farben für Kopf (Verlauf von 1 nach 2) und Übersichts-Kachel */
  headerColor1: string;
  headerColor2: string;
  headerPattern: PatternKey;
  headerImage: string;
  /** Abdunkelung über dem Kopfbild bzw. Muster in Prozent (0–80) */
  headerOverlay: number;
  headerSize: HeaderSize;
  /** farbige Linie unter dem Kopf */
  accentLine: boolean;
  logoUrl: string;
  logoSize: LogoSize;
  logoPlate: LogoPlate;
  /** Symbol neben dem Titel zeigen, wenn kein Logo gesetzt ist */
  showMark: boolean;
  navStyle: NavStyle;
  pageBackground: PageBackground;
  pageColor: string;
  pagePattern: PatternKey;
  pageImage: string;
  /** Abdunkelung über dem Seitenhintergrund (0–80) */
  pageOverlay: number;
  cardStyle: CardStyle;
  corners: Corners;
  font: FontKey;
}

export const DEFAULT_DESIGN: IDesignSettings = {
  preset: 'sharepoint',
  accent: '',
  headerStyle: 'plain',
  headerColor1: '#0f3d73',
  headerColor2: '#5b4bd6',
  headerPattern: 'aurora',
  headerImage: '',
  headerOverlay: 35,
  headerSize: 'normal',
  accentLine: false,
  logoUrl: '',
  logoSize: 'm',
  logoPlate: 'auto',
  showMark: true,
  navStyle: 'light',
  pageBackground: 'none',
  pageColor: '#f3f4f6',
  pagePattern: 'aurora',
  pageImage: '',
  pageOverlay: 20,
  cardStyle: 'flat',
  corners: 'soft',
  font: 'segoe'
};

export interface IDesignPreset {
  key: string;
  name: string;
  description: string;
  /** Werte der Vorlage (Logo und eigene Bilder bleiben erhalten) */
  values: Partial<IDesignSettings>;
}

/** Rot der ÖBB (Hausfarbe) – als Farbe auswählbar, das Logo selbst wird hochgeladen */
export const OEBB_RED = '#e2002a';

export const DESIGN_PRESETS: IDesignPreset[] = [
  {
    key: 'sharepoint',
    name: 'SharePoint-Standard',
    description: 'Hell und schlicht, Farben aus dem Theme der Website.',
    values: {
      accent: '', headerStyle: 'plain', headerSize: 'normal', accentLine: false, navStyle: 'light', pageBackground: 'none',
      cardStyle: 'flat', corners: 'soft', font: 'segoe', headerColor1: '#0f3d73', headerColor2: '#5b4bd6', headerOverlay: 35
    }
  },
  {
    key: 'oebb',
    name: 'ÖBB Rot',
    description: 'Roter Kopfbereich, Logo auf weißer Fläche, ruhige helle Arbeitsfläche.',
    values: {
      accent: OEBB_RED, headerStyle: 'accent', headerSize: 'normal', headerColor1: OEBB_RED, headerColor2: '#a8001f', accentLine: false,
      logoPlate: 'light', navStyle: 'white', pageBackground: 'color', pageColor: '#f2f2f2', cardStyle: 'raised', corners: 'soft', font: 'segoe'
    }
  },
  {
    key: 'oebbBanner',
    name: 'ÖBB Banner',
    description: 'Großer Banner mit Schienen-Muster im ÖBB-Rot, dunkle Navigation.',
    values: {
      accent: OEBB_RED, headerStyle: 'pattern', headerPattern: 'tracks', headerSize: 'banner', headerColor1: '#b00020', headerColor2: '#3a0a12',
      headerOverlay: 10, accentLine: false, logoPlate: 'light', navStyle: 'dark', pageBackground: 'color', pageColor: '#eef0f2',
      cardStyle: 'raised', corners: 'soft', font: 'segoeVariable'
    }
  },
  {
    key: 'night',
    name: 'Nachtblau',
    description: 'Dunkelblauer Verlauf mit Netz-Muster, dunkle Navigation, abgerundete Karten.',
    values: {
      accent: '#2f80ed', headerStyle: 'pattern', headerPattern: 'network', headerSize: 'normal', headerColor1: '#0b1f3a', headerColor2: '#1d4ed8',
      headerOverlay: 0, accentLine: false, navStyle: 'dark', pageBackground: 'color', pageColor: '#eef2f7', cardStyle: 'raised', corners: 'round', font: 'segoeVariable'
    }
  },
  {
    key: 'glass',
    name: 'Glas',
    description: 'Farbiger Hintergrund über die ganze Fläche, Inhalte auf mattem Glas.',
    values: {
      accent: '#6d4aff', headerStyle: 'transparent', headerSize: 'normal', headerColor1: '#1e1b4b', headerColor2: '#6d4aff', accentLine: false,
      navStyle: 'glass', pageBackground: 'pattern', pagePattern: 'aurora', pageOverlay: 10, cardStyle: 'glass', corners: 'round', font: 'segoeVariable'
    }
  },
  {
    key: 'graphite',
    name: 'Graphit',
    description: 'Technisch und kontrastreich: dunkler Kopf, eckige Formen, Akzent in Türkis.',
    values: {
      accent: '#00a3a3', headerStyle: 'gradient', headerSize: 'compact', headerColor1: '#16191d', headerColor2: '#2b3138', accentLine: true,
      navStyle: 'dark', pageBackground: 'none', cardStyle: 'flat', corners: 'square', font: 'segoe'
    }
  },
  {
    key: 'petrol',
    name: 'Petrol',
    description: 'Frischer Verlauf mit Wellen, weiße Navigation, weiche Schatten.',
    values: {
      accent: '#00707a', headerStyle: 'pattern', headerPattern: 'waves', headerSize: 'normal', headerColor1: '#004e57', headerColor2: '#00a3a3',
      headerOverlay: 0, accentLine: false, navStyle: 'white', pageBackground: 'pattern', pagePattern: 'dots', pageColor: '#f3f6f7', pageOverlay: 0,
      cardStyle: 'raised', corners: 'round', font: 'segoeVariable'
    }
  }
];

/** Auswahl für Farbfelder (statt Eintippen) */
export const COLOR_SWATCHES: { color: string; name: string }[] = [
  { color: OEBB_RED, name: 'ÖBB-Rot' },
  { color: '#a8001f', name: 'Weinrot' },
  { color: '#ca5010', name: 'Orange' },
  { color: '#b8860b', name: 'Gold' },
  { color: '#107c41', name: 'Grün' },
  { color: '#00707a', name: 'Petrol' },
  { color: '#00a3a3', name: 'Türkis' },
  { color: '#0f6cbd', name: 'Microsoft-Blau' },
  { color: '#2f80ed', name: 'Hellblau' },
  { color: '#1d4ed8', name: 'Königsblau' },
  { color: '#0b1f3a', name: 'Nachtblau' },
  { color: '#5b4bd6', name: 'Violett' },
  { color: '#6d4aff', name: 'Lila' },
  { color: '#3a0a12', name: 'Dunkelrot' },
  { color: '#2b3138', name: 'Graphit' },
  { color: '#16191d', name: 'Fast schwarz' },
  { color: '#6b7280', name: 'Grau' },
  { color: '#f2f2f2', name: 'Hellgrau' },
  { color: '#eef2f7', name: 'Eisblau' },
  { color: '#ffffff', name: 'Weiß' }
];

export const PATTERNS: { key: PatternKey; name: string }[] = [
  { key: 'aurora', name: 'Polarlicht (weiche Farbflächen)' },
  { key: 'waves', name: 'Wellen' },
  { key: 'tracks', name: 'Schienen' },
  { key: 'network', name: 'Netz (Knoten und Linien)' },
  { key: 'dots', name: 'Punkte' },
  { key: 'grid', name: 'Raster' }
];

export const FONTS: { key: FontKey; name: string; stack: string }[] = [
  { key: 'segoe', name: 'Segoe UI (SharePoint)', stack: '"Segoe UI", "Segoe UI Web (West European)", -apple-system, BlinkMacSystemFont, Roboto, "Helvetica Neue", sans-serif' },
  { key: 'segoeVariable', name: 'Segoe UI Variable (modern)', stack: '"Segoe UI Variable Text", "Segoe UI Variable", "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif' },
  { key: 'aptos', name: 'Aptos (Office)', stack: 'Aptos, "Segoe UI Variable Text", "Segoe UI", -apple-system, Roboto, sans-serif' },
  { key: 'arial', name: 'Arial / Helvetica', stack: 'Arial, "Helvetica Neue", Helvetica, sans-serif' },
  { key: 'verdana', name: 'Verdana (gut lesbar)', stack: 'Verdana, "Segoe UI", sans-serif' },
  { key: 'georgia', name: 'Georgia (Serifen)', stack: 'Georgia, "Times New Roman", serif' }
];

/** Eckenradien: das Stylesheet verwendet --coe-r-N (N = Standardwert in px); je nach Form skaliert */
const RADII = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 16];
function radius(corners: Corners, n: number): number {
  return corners === 'square' ? Math.max(1, Math.round(n * 0.25)) : corners === 'round' ? Math.round(n * 1.45) : n;
}

const LOGO_HEIGHT: { [k in LogoSize]: number } = { s: 28, m: 40, l: 56, xl: 72 };

// ---------------------------------------------------------------------------------------------------------------
// Normalisieren (gespeicherte Werte können aus älteren Versionen stammen oder von Hand geändert sein)
// ---------------------------------------------------------------------------------------------------------------
function pick<T extends string>(value: unknown, allowed: T[], fallback: T): T {
  return allowed.indexOf(value as T) >= 0 ? (value as T) : fallback;
}

export function isHexColor(c: unknown): c is string {
  return typeof c === 'string' && /^#[0-9a-f]{6}$/i.test(c.trim());
}

function color(value: unknown, fallback: string): string {
  return isHexColor(value) ? value.trim().toLowerCase() : fallback;
}

/** Nur http(s)-Adressen und Server-relative Pfade sind als Bild erlaubt (keine javascript:/data:-Adressen) */
export function safeImageUrl(value: unknown): string {
  const s = typeof value === 'string' ? value.trim() : '';
  if (/^https:\/\//i.test(s) || /^\/(?!\/)/.test(s) || /^blob:/i.test(s)) {
    return s;
  }
  return '';
}

function percent(value: unknown, fallback: number): number {
  const n = Number(value);
  return isNaN(n) ? fallback : Math.max(0, Math.min(80, Math.round(n)));
}

export function normalizeDesign(raw: Partial<IDesignSettings> | undefined): IDesignSettings {
  const r = (raw || {}) as { [k: string]: unknown };
  const d = DEFAULT_DESIGN;
  return {
    preset: typeof r.preset === 'string' && r.preset ? r.preset : d.preset,
    accent: r.accent === '' || r.accent === undefined ? '' : color(r.accent, ''),
    headerStyle: pick<HeaderStyle>(r.headerStyle, ['plain', 'accent', 'gradient', 'pattern', 'image', 'transparent'], d.headerStyle),
    headerColor1: color(r.headerColor1, d.headerColor1),
    headerColor2: color(r.headerColor2, d.headerColor2),
    headerPattern: pick<PatternKey>(r.headerPattern, ['aurora', 'waves', 'tracks', 'network', 'dots', 'grid'], d.headerPattern),
    headerImage: safeImageUrl(r.headerImage),
    headerOverlay: percent(r.headerOverlay, d.headerOverlay),
    headerSize: pick<HeaderSize>(r.headerSize, ['compact', 'normal', 'banner'], d.headerSize),
    accentLine: r.accentLine === true,
    logoUrl: safeImageUrl(r.logoUrl),
    logoSize: pick<LogoSize>(r.logoSize, ['s', 'm', 'l', 'xl'], d.logoSize),
    logoPlate: pick<LogoPlate>(r.logoPlate, ['auto', 'none', 'light'], d.logoPlate),
    showMark: r.showMark !== false,
    navStyle: pick<NavStyle>(r.navStyle, ['light', 'white', 'dark', 'accent', 'glass'], d.navStyle),
    pageBackground: pick<PageBackground>(r.pageBackground, ['none', 'color', 'pattern', 'image'], d.pageBackground),
    pageColor: color(r.pageColor, d.pageColor),
    pagePattern: pick<PatternKey>(r.pagePattern, ['aurora', 'waves', 'tracks', 'network', 'dots', 'grid'], d.pagePattern),
    pageImage: safeImageUrl(r.pageImage),
    pageOverlay: percent(r.pageOverlay, d.pageOverlay),
    cardStyle: pick<CardStyle>(r.cardStyle, ['flat', 'raised', 'glass'], d.cardStyle),
    corners: pick<Corners>(r.corners, ['square', 'soft', 'round'], d.corners),
    font: pick<FontKey>(r.font, ['segoe', 'segoeVariable', 'aptos', 'arial', 'verdana', 'georgia'], d.font)
  };
}

/** Vorlage anwenden: Logo und eigene Bilder bleiben, alles andere kommt aus der Vorlage. */
export function applyPreset(current: IDesignSettings, key: string): IDesignSettings {
  const p = DESIGN_PRESETS.filter(x => x.key === key)[0];
  if (!p) {
    return current;
  }
  const base = { ...DEFAULT_DESIGN, logoUrl: current.logoUrl, logoSize: current.logoSize, headerImage: current.headerImage, pageImage: current.pageImage };
  return normalizeDesign({ ...base, ...p.values, preset: key });
}

// ---------------------------------------------------------------------------------------------------------------
// Farben
// ---------------------------------------------------------------------------------------------------------------
function rgb(hex: string): [number, number, number] {
  const n = parseInt(hex.replace('#', ''), 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function hex(r: number, g: number, b: number): string {
  const c = (v: number): string => {
    const x = Math.max(0, Math.min(255, Math.round(v)));
    return (x < 16 ? '0' : '') + x.toString(16);
  };
  return `#${c(r)}${c(g)}${c(b)}`;
}

/** Mischt zwei Farben (amount 0 = a, 1 = b) */
export function mix(a: string, b: string, amount: number): string {
  if (!isHexColor(a) || !isHexColor(b)) {
    return a;
  }
  const x = rgb(a);
  const y = rgb(b);
  return hex(x[0] + (y[0] - x[0]) * amount, x[1] + (y[1] - x[1]) * amount, x[2] + (y[2] - x[2]) * amount);
}

export function rgba(c: string, alpha: number): string {
  if (!isHexColor(c)) {
    return c;
  }
  const [r, g, b] = rgb(c);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

/** Relative Helligkeit nach WCAG (0 = schwarz, 1 = weiß) */
export function luminance(c: string): number {
  if (!isHexColor(c)) {
    return 1;
  }
  const lin = (v: number): number => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };
  const [r, g, b] = rgb(c);
  return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
}

/** Dunkle Fläche? (dann weiße Schrift) – Grenze so gewählt, dass weiße Schrift mindestens 4,5 : 1 Kontrast hat */
export function isDarkColor(c: string): boolean {
  return luminance(c) < 0.18;
}

/** Fluent-Theme-Abstufungen zu einer Akzentfarbe (für Schaltflächen, Umschalter, Auswahl in Fluent-Steuerelementen) */
export function accentPalette(accent: string): { [slot: string]: string } {
  return {
    themePrimary: accent,
    themeLighterAlt: mix(accent, '#ffffff', 0.96),
    themeLighter: mix(accent, '#ffffff', 0.84),
    themeLight: mix(accent, '#ffffff', 0.7),
    themeTertiary: mix(accent, '#ffffff', 0.42),
    themeSecondary: mix(accent, '#ffffff', 0.12),
    themeDarkAlt: mix(accent, '#000000', 0.1),
    themeDark: mix(accent, '#000000', 0.24),
    themeDarker: mix(accent, '#000000', 0.44)
  };
}

// ---------------------------------------------------------------------------------------------------------------
// Eingebaute Muster (SVG, in der gewählten Farbe erzeugt)
// ---------------------------------------------------------------------------------------------------------------
function svgUrl(svg: string): string {
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
}

/**
 * Muster als CSS-Hintergrund. tone: Grundfarbe; light: true = für helle Flächen (zarte Linien), sonst für dunkle Flächen.
 */
export function patternBackground(key: PatternKey, tone: string, second: string, light: boolean, fixed: boolean = false): string {
  const ink = light ? rgba(tone, 0.12) : 'rgba(255,255,255,0.16)';
  const ink2 = light ? rgba(second, 0.1) : 'rgba(255,255,255,0.08)';
  switch (key) {
    case 'aurora': {
      const a = light ? rgba(tone, 0.28) : rgba(mix(tone, '#ffffff', 0.35), 0.55);
      const b = light ? rgba(second, 0.26) : rgba(mix(second, '#ffffff', 0.25), 0.55);
      const c = light ? rgba(mix(tone, second, 0.5), 0.18) : 'rgba(255,255,255,0.18)';
      // fixed: am Bildschirm ausgerichtet (Seitenhintergrund) – sonst würden die Farbflächen über die ganze Webpart-Höhe gestreckt
      const f = fixed ? ' fixed' : '';
      return [
        `radial-gradient(60% 80% at 12% 18%, ${a} 0%, transparent 60%)${f}`,
        `radial-gradient(55% 70% at 88% 12%, ${b} 0%, transparent 62%)${f}`,
        `radial-gradient(70% 90% at 70% 100%, ${c} 0%, transparent 65%)${f}`
      ].join(', ');
    }
    case 'waves': {
      const w = (y: number, op: number): string => `<path d="M0 ${y} C 150 ${y - 40}, 300 ${y + 40}, 450 ${y} S 750 ${y - 40}, 900 ${y}" fill="none" stroke="${light ? tone : '#ffffff'}" stroke-opacity="${op}" stroke-width="2"/>`;
      return `${svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="900" height="240" viewBox="0 0 900 240">${w(60, 0.14)}${w(100, 0.1)}${w(140, 0.14)}${w(180, 0.08)}${w(220, 0.12)}</svg>`)} center / 900px 240px repeat`;
    }
    case 'tracks': {
      const s = light ? tone : '#ffffff';
      // Zwei Schienen mit Schwellen, schräg über die Fläche – eigenes, schlichtes Motiv
      const rail = `<g stroke="${s}" fill="none"><path d="M-40 260 L 520 -40" stroke-opacity="0.22" stroke-width="3"/><path d="M-10 280 L 550 -20" stroke-opacity="0.22" stroke-width="3"/>`
        + Array.from({ length: 22 }, (_, i) => {
          const x = -40 + i * 28;
          const y = 260 - i * 15;
          return `<path d="M${x - 6} ${y + 2} L ${x + 36} ${y + 22}" stroke-opacity="0.12" stroke-width="5"/>`;
        }).join('') + '</g>';
      return `${svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="520" height="260" viewBox="0 0 520 260">${rail}</svg>`)} right center / 520px 260px no-repeat, `
        + `linear-gradient(90deg, transparent 0%, ${light ? rgba(tone, 0.04) : 'rgba(255,255,255,0.04)'} 100%)`;
    }
    case 'network': {
      const pts: [number, number][] = [[30, 40], [120, 20], [210, 70], [300, 30], [380, 90], [60, 130], [170, 150], [260, 120], [350, 170], [100, 210], [230, 220], [330, 230]];
      const links: [number, number][] = [[0, 1], [1, 2], [2, 3], [3, 4], [0, 5], [5, 6], [6, 2], [6, 7], [7, 3], [7, 8], [4, 8], [5, 9], [9, 10], [10, 6], [10, 11], [11, 8]];
      const st = light ? tone : '#ffffff';
      const lines = links.map(([a, b]) => `<line x1="${pts[a][0]}" y1="${pts[a][1]}" x2="${pts[b][0]}" y2="${pts[b][1]}" stroke="${st}" stroke-opacity="0.16" stroke-width="1.2"/>`).join('');
      const dots = pts.map(([x, y], i) => `<circle cx="${x}" cy="${y}" r="${i % 3 === 0 ? 3.5 : 2.4}" fill="${st}" fill-opacity="${i % 3 === 0 ? 0.4 : 0.26}"/>`).join('');
      return `${svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="420" height="260" viewBox="0 0 420 260">${lines}${dots}</svg>`)} right top / 420px 260px repeat`;
    }
    case 'dots':
      return `radial-gradient(${ink} 1.2px, transparent 1.6px) 0 0 / 18px 18px`;
    case 'grid':
    default:
      return `linear-gradient(${ink} 1px, transparent 1px) 0 0 / 28px 28px, linear-gradient(90deg, ${ink2} 1px, transparent 1px) 0 0 / 28px 28px`;
  }
}

// ---------------------------------------------------------------------------------------------------------------
// CSS-Variablen und Klassen
// ---------------------------------------------------------------------------------------------------------------
export interface IDesignResult {
  vars: { [name: string]: string };
  /** Kopfbereich dunkel (weiße Schrift) */
  headerDark: boolean;
  /** Hintergrund über die ganze Fläche (Inhalte als Karten darüber) */
  backdrop: boolean;
  /** Logo auf heller Fläche zeigen */
  logoPlate: boolean;
  logoHeight: number;
}

/**
 * Leitet aus den Design-Einstellungen CSS-Variablen ab. accent: die tatsächlich verwendete Akzentfarbe
 * (eigene Farbe oder die des SharePoint-Themes); bg/text: Grundfarben des Themes.
 */
export function designVars(d: IDesignSettings, accent: string, bg: string, darkTheme: boolean): IDesignResult {
  const vars: { [name: string]: string } = {};
  RADII.forEach(n => { vars[`--coe-r-${n}`] = `${radius(d.corners, n)}px`; });
  vars['--coe-font'] = (FONTS.filter(f => f.key === d.font)[0] || FONTS[0]).stack;

  // ---- Seitenhintergrund ----
  const backdrop = d.pageBackground !== 'none';
  const pageBase = d.pageBackground === 'color' || d.pageBackground === 'pattern' ? d.pageColor : bg;
  let pageBg = bg;
  let pageDark = darkTheme;
  if (d.pageBackground === 'color') {
    pageBg = d.pageColor;
    pageDark = isDarkColor(d.pageColor);
  } else if (d.pageBackground === 'pattern') {
    const light = !isDarkColor(pageBase);
    const strong = d.pagePattern === 'aurora';
    // Polarlicht: kräftige Farbflächen auf dunklem Grund wirken am besten – mit hellem Grund zart
    pageBg = strong && d.headerStyle === 'transparent'
      ? `${patternBackground('aurora', accent, d.headerColor2, false, true)}, linear-gradient(135deg, ${d.headerColor1} 0%, ${mix(d.headerColor1, d.headerColor2, 0.55)} 100%) fixed`
      : `${patternBackground(d.pagePattern, accent, d.headerColor2, light, true)}, ${pageBase}`;
    pageDark = strong && d.headerStyle === 'transparent' ? true : !light;
  } else if (d.pageBackground === 'image' && d.pageImage) {
    const o = d.pageOverlay / 100;
    // fixed: Bild am Bildschirm ausgerichtet – beim Scrollen bleibt der Ausschnitt sichtbar (statt über die ganze Höhe gestreckt)
    pageBg = `linear-gradient(rgba(0,0,0,${o}), rgba(0,0,0,${o})), url("${d.pageImage}") center / cover no-repeat fixed, #1f2937`;
    pageDark = true;
  }
  vars['--coe-page-bg'] = pageBg;
  vars['--coe-page-fg'] = pageDark ? '#ffffff' : 'var(--coe-text)';
  vars['--coe-page-fg-2'] = pageDark ? 'rgba(255,255,255,0.82)' : 'var(--coe-text-2)';

  // ---- Kopfbereich ----
  let headerBg = 'transparent';
  let headerDark = false;
  const c1 = d.headerColor1;
  const c2 = d.headerColor2;
  switch (d.headerStyle) {
    case 'accent':
      headerBg = accent;
      headerDark = isDarkColor(accent) || luminance(accent) < 0.3;
      break;
    case 'gradient':
      headerBg = `linear-gradient(120deg, ${c1} 0%, ${c2} 100%)`;
      headerDark = isDarkColor(mix(c1, c2, 0.5)) || luminance(mix(c1, c2, 0.5)) < 0.3;
      break;
    case 'pattern': {
      const o = d.headerOverlay / 100;
      const darkBase = isDarkColor(mix(c1, c2, 0.5)) || luminance(mix(c1, c2, 0.5)) < 0.3;
      headerBg = `${o > 0 ? `linear-gradient(rgba(0,0,0,${o}), rgba(0,0,0,${o})), ` : ''}${patternBackground(d.headerPattern, darkBase ? '#ffffff' : accent, c2, !darkBase)}, linear-gradient(120deg, ${c1} 0%, ${c2} 100%)`;
      headerDark = darkBase || o >= 0.35;
      break;
    }
    case 'image':
      if (d.headerImage) {
        const o = d.headerOverlay / 100;
        headerBg = `linear-gradient(90deg, rgba(0,0,0,${Math.min(0.9, o + 0.25)}) 0%, rgba(0,0,0,${o}) 60%, rgba(0,0,0,${Math.max(0, o - 0.1)}) 100%), url("${d.headerImage}") center / cover no-repeat, ${c1}`;
        headerDark = true;
      } else {
        headerBg = `linear-gradient(120deg, ${c1} 0%, ${c2} 100%)`;
        headerDark = isDarkColor(mix(c1, c2, 0.5));
      }
      break;
    case 'transparent':
      headerBg = 'transparent';
      headerDark = backdrop ? pageDark : darkTheme;
      break;
    case 'plain':
    default:
      headerBg = backdrop ? 'transparent' : 'var(--coe-bg)';
      headerDark = backdrop ? pageDark : darkTheme;
  }
  vars['--coe-header-bg'] = headerBg;
  vars['--coe-header-fg'] = headerDark ? '#ffffff' : 'var(--coe-text)';
  vars['--coe-header-fg-2'] = headerDark ? 'rgba(255,255,255,0.8)' : 'var(--coe-text-2)';
  vars['--coe-header-chip-bg'] = headerDark ? 'rgba(255,255,255,0.14)' : 'var(--coe-surface)';
  vars['--coe-header-chip-border'] = headerDark ? 'rgba(255,255,255,0.28)' : 'var(--coe-border)';
  vars['--coe-header-line'] = d.accentLine ? accent : 'transparent';
  const pad = d.headerSize === 'compact' ? '12px 20px 10px' : d.headerSize === 'banner' ? '34px 28px 30px' : '20px 24px 16px';
  vars['--coe-header-pad'] = pad;
  vars['--coe-title-size'] = d.headerSize === 'banner' ? '28px' : d.headerSize === 'compact' ? '18px' : '20px';
  vars['--coe-title-line'] = d.headerSize === 'banner' ? '34px' : d.headerSize === 'compact' ? '24px' : '26px';

  // Übersichts-Kachel (Hero) in den Farben des Kopfes, wenn er farbig ist
  if (d.headerStyle !== 'plain' && d.headerStyle !== 'transparent') {
    vars['--coe-hero-start'] = d.headerStyle === 'accent' ? mix(accent, '#000000', 0.25) : c1;
    vars['--coe-hero-mid'] = d.headerStyle === 'accent' ? accent : mix(c1, c2, 0.5);
    vars['--coe-hero-end'] = d.headerStyle === 'accent' ? mix(accent, '#000000', 0.45) : c2;
  } else if (d.headerStyle === 'transparent') {
    vars['--coe-hero-start'] = mix(c1, '#000000', 0.1);
    vars['--coe-hero-mid'] = mix(c1, c2, 0.5);
    vars['--coe-hero-end'] = c2;
  }

  // ---- Navigation ----
  let nav: { bg: string; fg: string; fg2: string; hover: string; activeBg: string; activeFg: string; border: string; mark: string };
  switch (d.navStyle) {
    case 'white':
      nav = { bg: 'var(--coe-bg)', fg: 'var(--coe-text)', fg2: 'var(--coe-text-2)', hover: 'var(--coe-hover)', activeBg: 'var(--coe-accent-soft)', activeFg: 'var(--coe-accent-dark)', border: 'var(--coe-border)', mark: accent };
      break;
    case 'dark': {
      const base = d.headerStyle === 'gradient' || d.headerStyle === 'pattern' ? mix(c1, '#000000', 0.15) : '#1b1f24';
      const navBg = isDarkColor(base) ? base : '#1b1f24';
      nav = { bg: navBg, fg: '#f3f4f6', fg2: 'rgba(243,244,246,0.72)', hover: 'rgba(255,255,255,0.08)', activeBg: 'rgba(255,255,255,0.13)', activeFg: '#ffffff', border: 'rgba(255,255,255,0.08)', mark: isDarkColor(accent) ? mix(accent, '#ffffff', 0.35) : accent };
      break;
    }
    case 'accent': {
      const navBg = mix(accent, '#000000', 0.3);
      nav = { bg: navBg, fg: '#ffffff', fg2: 'rgba(255,255,255,0.78)', hover: 'rgba(255,255,255,0.1)', activeBg: 'rgba(255,255,255,0.18)', activeFg: '#ffffff', border: 'rgba(255,255,255,0.1)', mark: '#ffffff' };
      break;
    }
    case 'glass':
      // Die Navigation liegt in der Inhaltskarte – leicht getönt, dunkle Schrift
      nav = {
        bg: darkTheme ? 'rgba(255,255,255,0.05)' : rgba(mix(accent, '#ffffff', 0.9), 0.55), fg: 'var(--coe-text)', fg2: 'var(--coe-text-2)',
        hover: darkTheme ? 'rgba(255,255,255,0.08)' : 'rgba(255,255,255,0.7)', activeBg: 'var(--coe-bg)', activeFg: 'var(--coe-text)',
        border: darkTheme ? 'rgba(255,255,255,0.1)' : rgba(accent, 0.12), mark: accent
      };
      break;
    case 'light':
    default:
      nav = { bg: 'var(--coe-surface)', fg: 'var(--coe-text)', fg2: 'var(--coe-text-2)', hover: 'var(--coe-hover)', activeBg: 'var(--coe-bg)', activeFg: 'var(--coe-text)', border: 'var(--coe-border)', mark: accent };
  }
  vars['--coe-nav-bg'] = nav.bg;
  vars['--coe-nav-fg'] = nav.fg;
  vars['--coe-nav-fg-2'] = nav.fg2;
  vars['--coe-nav-hover'] = nav.hover;
  vars['--coe-nav-active-bg'] = nav.activeBg;
  vars['--coe-nav-active-fg'] = nav.activeFg;
  vars['--coe-nav-border'] = nav.border;
  vars['--coe-nav-mark'] = nav.mark;

  // ---- Karten ----
  if (d.cardStyle === 'glass') {
    vars['--coe-card-bg'] = rgba(bg, darkTheme ? 0.72 : 0.78);
    vars['--coe-card-border'] = darkTheme ? 'rgba(255,255,255,0.12)' : 'rgba(255,255,255,0.65)';
    vars['--coe-card-elev'] = '0 8px 32px rgba(15, 23, 42, 0.16)';
    vars['--coe-card-blur'] = 'blur(14px) saturate(140%)';
  } else if (d.cardStyle === 'raised') {
    vars['--coe-card-bg'] = 'var(--coe-bg)';
    vars['--coe-card-border'] = 'transparent';
    vars['--coe-card-elev'] = '0 1px 2px rgba(15, 23, 42, 0.06), 0 6px 20px rgba(15, 23, 42, 0.08)';
    vars['--coe-card-blur'] = 'none';
  } else {
    vars['--coe-card-bg'] = 'var(--coe-bg)';
    vars['--coe-card-border'] = 'var(--coe-border)';
    vars['--coe-card-elev'] = 'none';
    vars['--coe-card-blur'] = 'none';
  }
  // Arbeitsfläche (Tabellen) über einem Hintergrund
  vars['--coe-panel-bg'] = d.cardStyle === 'glass' ? rgba(bg, darkTheme ? 0.8 : 0.86) : 'var(--coe-bg)';

  const plate = d.logoPlate === 'light' || (d.logoPlate === 'auto' && headerDark);
  return { vars, headerDark, backdrop, logoPlate: plate, logoHeight: LOGO_HEIGHT[d.logoSize] };
}
