/**
 * Design des Cockpits – vollständig über die Webpart-Einstellungen (Bereich „Design“) bearbeitbar.
 *
 * Grundidee „ÖBB Leitstand“ (Standard): ein L-förmiger Rahmen in Nachtblau (Kopf + Seitenleiste), eine ruhige, kühle
 * Arbeitsfläche und klare Farbrollen, die sich nie mischen:
 *  - Markenfarbe (ÖBB-Rot) nur als Signal/Marke: Wortmarke, aktive Stelle, Signallinie – nie Schaltfläche, nie Status;
 *  - Bedienfarbe (Blau) für Links, Auswahl, Fokus und die Hauptschaltfläche;
 *  - Statusfarben mit eigener Form (Kreis, Dreieck, Raute, Achteck) und Text.
 * Eine Vorlage setzt alle Werte auf einmal; danach lässt sich jeder Wert einzeln ändern („angepasst“).
 * Arbeitsfläche „Hell“/„Nacht“: alle Neutral-, Rahmen- und Statusfarben werden aus Marke, Bedienfarbe und Rahmenfarbe
 * abgeleitet und gegen WCAG 2.1 AA abgesichert. Arbeitsfläche „Wie SharePoint“: Farben aus dem Theme der Website.
 */
import {
  approachContrast, BLACK, contrast, ensureAll, ensureContrast, isDarkColor, isHexColor, luminance, mix, readableOn, rgba, WHITE, worstContrast
} from './color';

export { isHexColor, mix, rgba, luminance, isDarkColor, contrast, ensureContrast, readableOn, worstContrast } from './color';

export type HeaderStyle = 'chrome' | 'plain' | 'accent' | 'gradient' | 'pattern' | 'image' | 'transparent';
export type HeaderSize = 'compact' | 'normal' | 'banner';
export type NavStyle = 'chrome' | 'light' | 'white' | 'dark' | 'accent' | 'glass';
export type PageBackground = 'none' | 'color' | 'pattern' | 'image';
export type PatternKey = 'trackplan' | 'network' | 'dots' | 'none' | 'aurora' | 'waves' | 'tracks' | 'grid';
export type CardStyle = 'flat' | 'raised' | 'glass';
export type Corners = 'square' | 'tight' | 'soft' | 'round';
export type FontKey = 'frutiger' | 'inherit' | 'segoe' | 'segoeVariable' | 'aptos' | 'arial' | 'verdana' | 'georgia';
export type LogoSize = 's' | 'm' | 'l' | 'xl';
export type LogoPlate = 'auto' | 'none' | 'light';
export type LogoMode = 'oebb' | 'custom' | 'symbol' | 'none';
export type AccentLine = 'none' | 'nav' | 'full';
export type Workspace = 'theme' | 'auto' | 'dark';
export type StatusStyle = 'exceptions' | 'all';
export type KpiLayout = 'bar' | 'tiles';
export type OverviewHero = 'lagebild' | 'banner';
export type Density = 'compact' | 'standard' | 'comfortable';

export interface IDesignSettings {
  /** gewählte Vorlage ('custom' = angepasst) */
  preset: string;
  /** Markenfarbe = Signal (aktive Stelle, Signallinie); nie Status, nie Schaltfläche */
  brand: string;
  /** Bedienfarbe (Links, Auswahl, Fokus, Hauptschaltfläche); leer = Farbe des SharePoint-Themes */
  accent: string;
  headerStyle: HeaderStyle;
  /** Rahmenfarbe (Kopf und Seitenleiste); bei Verläufen die linke Farbe */
  headerColor1: string;
  headerColor2: string;
  headerPattern: PatternKey;
  /** Deckkraft des Motivs im Kopf in Prozent (0–30) */
  motifStrength: number;
  headerImage: string;
  /** Abdunkelung über dem Kopfbild bzw. Muster in Prozent (0–80) */
  headerOverlay: number;
  headerSize: HeaderSize;
  /** Signallinie in Markenfarbe unter dem Kopf: aus, über der Navigation, volle Breite */
  accentLine: AccentLine;
  logo: LogoMode;
  logoUrl: string;
  logoSize: LogoSize;
  logoPlate: LogoPlate;
  /** @deprecated nur noch für die Übernahme alter Einstellungen in „logo“ */
  showMark?: boolean;
  /** Begrüßung im Kopf; {vorname} wird ersetzt, leer = keine */
  greeting: string;
  navStyle: NavStyle;
  /** Arbeitsfläche: wie SharePoint-Theme, hell (dunkle Abschnitte automatisch Nacht) oder Nacht */
  workspace: Workspace;
  /** Statusfarben: nur Abweichungen farbig oder alle Werte */
  statusStyle: StatusStyle;
  zebra: boolean;
  kpiLayout: KpiLayout;
  overviewHero: OverviewHero;
  /** Hinweis-Punkte in der Navigation bei Handlungsbedarf */
  navHints: boolean;
  navCollapsible: boolean;
  /** Akkordeon: nur die Gruppe der aktiven Seite ist offen (andere per Klick aufklappbar) */
  navAccordion: boolean;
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

/** ÖBB-Hausfarben */
export const OEBB_RED = '#e2002a';
export const OEBB_NAVY = '#111b42';
export const LEIT_BLUE = '#1f57c9';
/** dunkle Schrift auf hellen Flächen (Kopf, Rahmen) */
const DARK_TEXT = '#161b2c';

/** Neutrales Aussehen ohne Marke (Grundlage für alle Vorlagen) */
const BASE_DESIGN: IDesignSettings = {
  preset: 'sharepoint',
  brand: OEBB_RED,
  accent: '',
  headerStyle: 'plain',
  headerColor1: OEBB_NAVY,
  headerColor2: '#1b2a5c',
  headerPattern: 'none',
  motifStrength: 16,
  headerImage: '',
  headerOverlay: 35,
  headerSize: 'normal',
  accentLine: 'none',
  logo: 'symbol',
  logoUrl: '',
  logoSize: 'm',
  logoPlate: 'auto',
  greeting: '',
  navStyle: 'light',
  workspace: 'theme',
  statusStyle: 'all',
  zebra: false,
  kpiLayout: 'tiles',
  overviewHero: 'banner',
  navHints: false,
  navCollapsible: true,
  navAccordion: true,
  pageBackground: 'none',
  pageColor: '#f3f4f6',
  pagePattern: 'dots',
  pageImage: '',
  pageOverlay: 20,
  cardStyle: 'flat',
  corners: 'soft',
  font: 'inherit'
};

export interface IDesignPreset {
  key: string;
  name: string;
  description: string;
  /** Werte der Vorlage (Logo-Datei, eigene Bilder und Begrüßung bleiben erhalten) */
  values: Partial<IDesignSettings>;
  /** Zeilenhöhe, die mit der Vorlage gesetzt wird (Webpart-Eigenschaft „density“) */
  density?: Density;
  /** ältere Vorlage (unter „Weitere Vorlagen“) */
  legacy?: boolean;
  badge?: string;
}

const LEITSTAND: Partial<IDesignSettings> = {
  brand: OEBB_RED, accent: LEIT_BLUE, headerStyle: 'chrome', headerColor1: OEBB_NAVY, headerColor2: '#1b2a5c', headerPattern: 'trackplan',
  motifStrength: 16, headerOverlay: 0, headerSize: 'normal', accentLine: 'nav', logo: 'oebb', navStyle: 'chrome', workspace: 'auto',
  statusStyle: 'exceptions', zebra: false, kpiLayout: 'bar', overviewHero: 'lagebild', navHints: false, navCollapsible: true,
  pageBackground: 'none', cardStyle: 'flat', corners: 'tight', font: 'frutiger'
};

export const DESIGN_PRESETS: IDesignPreset[] = [
  {
    key: 'oebbLeitstand', name: 'ÖBB Leitstand', badge: 'Standard', density: 'compact',
    description: 'Nachtblauer Rahmen, dichte Tabellen, Rot nur als Signal – für die tägliche Arbeit.',
    values: LEITSTAND
  },
  {
    key: 'oebbNacht', name: 'ÖBB Leitstand Nacht', density: 'compact',
    description: 'Dunkle Arbeitsfläche für lange Sitzungen, gleiche Farbrollen.',
    values: { ...LEITSTAND, workspace: 'dark', motifStrength: 12 }
  },
  {
    key: 'oebbCorporate', name: 'ÖBB Corporate', density: 'standard',
    description: 'Ruhig und hell: Rahmen im Kopf, helle Navigation, Kacheln mit Schatten, Begrüßung.',
    values: {
      ...LEITSTAND, headerPattern: 'network', motifStrength: 14, accentLine: 'full', navStyle: 'light', kpiLayout: 'tiles',
      cardStyle: 'raised', corners: 'soft', greeting: 'Servus, {vorname}!'
    }
  },
  {
    key: 'oebbAnalytics', name: 'ÖBB Analytics', density: 'standard',
    description: 'Starke Übersicht mit Kennzahl-Banner und Kacheln, Tabellen weiterhin kompakt im Rahmen.',
    values: {
      ...LEITSTAND, headerPattern: 'network', motifStrength: 18, kpiLayout: 'tiles', overviewHero: 'banner', cardStyle: 'raised', corners: 'soft',
      navHints: true
    }
  },
  {
    key: 'sharepoint', name: 'SharePoint-Standard',
    description: 'Farben und Schrift aus dem Theme der Website, ohne Marke.',
    values: {
      accent: '', headerStyle: 'plain', headerPattern: 'none', accentLine: 'none', logo: 'symbol', navStyle: 'light', workspace: 'theme',
      statusStyle: 'all', zebra: false, kpiLayout: 'tiles', overviewHero: 'banner', cardStyle: 'flat', corners: 'soft', font: 'inherit',
      headerSize: 'normal', pageBackground: 'none', navHints: false
    }
  },
  // ---- ältere Vorlagen (bleiben für bestehende Seiten erhalten) ----
  {
    key: 'oebb', name: 'ÖBB Rot', legacy: true, description: 'Roter Kopfbereich, helle Arbeitsfläche.',
    values: {
      accent: OEBB_RED, headerStyle: 'accent', headerColor1: OEBB_RED, headerColor2: '#a8001f', logo: 'oebb', navStyle: 'white',
      pageBackground: 'color', pageColor: '#f2f2f2', cardStyle: 'raised', corners: 'soft', font: 'frutiger'
    }
  },
  {
    key: 'oebbBanner', name: 'ÖBB Banner', legacy: true, description: 'Großer Banner mit Gleisbild im ÖBB-Rot, dunkle Navigation.',
    values: {
      accent: OEBB_RED, headerStyle: 'pattern', headerPattern: 'trackplan', headerSize: 'banner', headerColor1: '#b00020', headerColor2: '#3a0a12',
      headerOverlay: 10, logo: 'oebb', navStyle: 'dark', pageBackground: 'color', pageColor: '#eef0f2', cardStyle: 'raised', corners: 'soft',
      font: 'frutiger'
    }
  },
  {
    key: 'night', name: 'Nachtblau', legacy: true, description: 'Dunkelblauer Verlauf mit Netz-Muster, dunkle Navigation.',
    values: {
      accent: '#2f80ed', headerStyle: 'pattern', headerPattern: 'network', headerColor1: '#0b1f3a', headerColor2: '#1d4ed8', headerOverlay: 0,
      navStyle: 'dark', pageBackground: 'color', pageColor: '#eef2f7', cardStyle: 'raised', corners: 'round', font: 'segoeVariable'
    }
  },
  {
    key: 'glass', name: 'Glas', legacy: true, description: 'Farbiger Hintergrund über die ganze Fläche, Inhalte auf mattem Glas.',
    values: {
      accent: '#6d4aff', headerStyle: 'transparent', headerColor1: '#1e1b4b', headerColor2: '#6d4aff', navStyle: 'glass',
      pageBackground: 'pattern', pagePattern: 'aurora', pageOverlay: 10, cardStyle: 'glass', corners: 'round', font: 'segoeVariable'
    }
  },
  {
    key: 'graphite', name: 'Graphit', legacy: true, description: 'Dunkler Kopf, eckige Formen, Akzent in Türkis.',
    values: {
      accent: '#00a3a3', headerStyle: 'gradient', headerSize: 'compact', headerColor1: '#16191d', headerColor2: '#2b3138', accentLine: 'full',
      navStyle: 'dark', pageBackground: 'none', cardStyle: 'flat', corners: 'square', font: 'segoe'
    }
  },
  {
    key: 'petrol', name: 'Petrol', legacy: true, description: 'Frischer Verlauf mit Wellen, weiße Navigation.',
    values: {
      accent: '#00707a', headerStyle: 'pattern', headerPattern: 'waves', headerColor1: '#004e57', headerColor2: '#00a3a3', headerOverlay: 0,
      navStyle: 'white', pageBackground: 'pattern', pagePattern: 'dots', pageColor: '#f3f6f7', pageOverlay: 0, cardStyle: 'raised', corners: 'round',
      font: 'segoeVariable'
    }
  }
];

/** Standard für neue und bisher nicht gestaltete Webparts */
export const DEFAULT_PRESET = 'oebbLeitstand';

/** Auswahl für Farbfelder (statt Eintippen) */
export const COLOR_SWATCHES: { color: string; name: string }[] = [
  { color: OEBB_RED, name: 'ÖBB-Rot' },
  { color: OEBB_NAVY, name: 'ÖBB-Nachtblau' },
  { color: LEIT_BLUE, name: 'Leitblau' },
  { color: '#0f6cbd', name: 'Microsoft-Blau' },
  { color: '#1b2a5c', name: 'Mitternachtsblau' },
  { color: '#0b1230', name: 'Tiefblau' },
  { color: '#a8001f', name: 'Weinrot' },
  { color: '#ca5010', name: 'Orange' },
  { color: '#107c41', name: 'Grün' },
  { color: '#00707a', name: 'Petrol' },
  { color: '#00a3a3', name: 'Türkis' },
  { color: '#5b4bd6', name: 'Violett' },
  { color: '#2b3138', name: 'Graphit' },
  { color: '#16191d', name: 'Fast schwarz' },
  { color: '#6b7280', name: 'Grau' },
  { color: '#f2f2f2', name: 'Hellgrau' },
  { color: '#eef2f7', name: 'Eisblau' },
  { color: '#ffffff', name: 'Weiß' }
];

export const PATTERNS: { key: PatternKey; name: string; legacy?: boolean }[] = [
  { key: 'none', name: 'Ohne' },
  { key: 'trackplan', name: 'Gleisbild' },
  { key: 'network', name: 'Streckennetz' },
  { key: 'dots', name: 'Punkte' },
  { key: 'aurora', name: 'Polarlicht (ältere Vorlagen)', legacy: true },
  { key: 'waves', name: 'Wellen (ältere Vorlagen)', legacy: true },
  { key: 'tracks', name: 'Schienen (ältere Vorlagen)', legacy: true },
  { key: 'grid', name: 'Raster (ältere Vorlagen)', legacy: true }
];

/** Hausschrift: Frutiger Next ist lizenzpflichtig und wird nicht mitgeliefert – ist sie installiert, wird sie verwendet. */
export const FONTS: { key: FontKey; name: string; stack: string }[] = [
  { key: 'frutiger', name: 'ÖBB-Hausschrift (Frutiger Next, sonst Segoe UI)', stack: '"Frutiger Next", "FrutigerNext", "Frutiger Next LT W1G", "Frutiger Next LT W06", "Segoe UI", "Segoe UI Web (West European)", -apple-system, BlinkMacSystemFont, Roboto, Arial, sans-serif' },
  { key: 'inherit', name: 'Wie SharePoint (Schrift der Website)', stack: '' },
  { key: 'segoe', name: 'Segoe UI', stack: '"Segoe UI", "Segoe UI Web (West European)", -apple-system, BlinkMacSystemFont, Roboto, "Helvetica Neue", sans-serif' },
  { key: 'segoeVariable', name: 'Segoe UI Variable (modern)', stack: '"Segoe UI Variable Text", "Segoe UI Variable", "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif' },
  { key: 'aptos', name: 'Aptos (Office)', stack: 'Aptos, "Segoe UI Variable Text", "Segoe UI", -apple-system, Roboto, sans-serif' },
  { key: 'arial', name: 'Arial / Helvetica', stack: 'Arial, "Helvetica Neue", Helvetica, sans-serif' },
  { key: 'verdana', name: 'Verdana (gut lesbar)', stack: 'Verdana, "Segoe UI", sans-serif' },
  { key: 'georgia', name: 'Georgia (Serifen)', stack: 'Georgia, "Times New Roman", serif' }
];

/** Eckenradien: das Stylesheet verwendet --coe-r-N (N = Standardwert in px); je nach Form skaliert */
const RADII = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 16];
export function radius(corners: Corners, n: number): number {
  switch (corners) {
    case 'square':
      return Math.max(1, Math.round(n * 0.25));
    case 'tight':
      return n <= 6 ? Math.max(2, Math.round(n * 0.6)) : Math.min(6, Math.round(n * 0.5));
    case 'round':
      return Math.round(n * 1.45);
    default:
      return n;
  }
}

const LOGO_HEIGHT: { [k in LogoSize]: number } = { s: 24, m: 32, l: 44, xl: 56 };
const HEADER_H: { [k in HeaderSize]: number } = { compact: 44, normal: 56, banner: 80 };
const WORDMARK_H: { [k in HeaderSize]: number } = { compact: 16, normal: 20, banner: 26 };

// ---------------------------------------------------------------------------------------------------------------
// Normalisieren (gespeicherte Werte können aus älteren Versionen stammen oder von Hand geändert sein)
// ---------------------------------------------------------------------------------------------------------------
function pick<T extends string>(value: unknown, allowed: T[], fallback: T): T {
  return allowed.indexOf(value as T) >= 0 ? (value as T) : fallback;
}

function color(value: unknown, fallback: string): string {
  return isHexColor(value) ? value.trim().toLowerCase() : fallback;
}

/**
 * Nur https-Adressen und Pfade der Website (/sites/…) sind als Bild erlaubt – keine Steuerzeichen, doppelten Anführungszeichen,
 * spitzen Klammern oder Backslashes (die Adresse landet in CSS url("…")). Leerzeichen, runde Klammern und Apostrophe
 * (z. B. „Logo (1).png“) werden kodiert statt abgelehnt. In der Vorschau zusätzlich blob:-Adressen.
 */
export function safeImageUrl(value: unknown): string {
  const s = (typeof value === 'string' ? value.trim() : '')
    .replace(/ /g, '%20').replace(/\(/g, '%28').replace(/\)/g, '%29').replace(/'/g, '%27');
  if (!s || s.length > 2000 || /["<>\\\s]/.test(s) || /[\u0000-\u001f\u007f]/.test(s)) {
    return '';
  }
  if (/^https:\/\/[^/]/i.test(s) || /^\/[^/\\]/.test(s) || /^blob:/i.test(s)) {
    return s;
  }
  return '';
}

/** Geprüfte Adresse für CSS url("…") (zusätzlich maskiert) */
export function cssUrl(value: string): string {
  return `url("${value.replace(/"/g, '%22').replace(/'/g, '%27').replace(/\(/g, '%28').replace(/\)/g, '%29')}")`;
}

function percent(value: unknown, fallback: number, max: number = 80): number {
  const n = Number(value);
  return isNaN(n) ? fallback : Math.max(0, Math.min(max, Math.round(n)));
}

/** Begrüßung: kurz, ohne spitze Klammern */
function greetingText(value: unknown, fallback: string): string {
  if (typeof value !== 'string') {
    return fallback;
  }
  return value.replace(/[<>]/g, '').trim().substr(0, 60);
}

function presetByKey(key: unknown): IDesignPreset | undefined {
  return DESIGN_PRESETS.filter(p => p.key === key)[0];
}

/**
 * Gespeicherte Werte einlesen: Grundlage ist die gespeicherte Vorlage (bzw. „ÖBB Leitstand“, wenn nichts gespeichert ist),
 * darüber jeder gültige gespeicherte Einzelwert. Unbekannte oder ungültige Werte fallen auf die Vorlage zurück.
 */
export function normalizeDesign(raw: Partial<IDesignSettings> | undefined): IDesignSettings {
  const r = (raw || {}) as { [k: string]: unknown };
  // Zwischenstand von 1.23 (nur lokal gebaut): speicherte accentLine/showMark als Wahrheitswert, kannte „workspace“ noch nicht und
  // setzte bei jeder Änderung preset 'custom'. Grundlage sind dann die damaligen Standardwerte (BASE_DESIGN: Theme-Arbeitsfläche,
  // Symbol, alle Statusfarben, Kacheln, Banner) – nicht „ÖBB Leitstand“, sonst sähe die Seite nach dem Update völlig anders aus.
  const interim = r.workspace === undefined && (typeof r.accentLine === 'boolean' || typeof r.showMark === 'boolean');
  const preset = presetByKey(r.preset) || (r.preset === 'custom' ? undefined : presetByKey(DEFAULT_PRESET));
  const baseValues: Partial<IDesignSettings> = preset ? preset.values : interim ? {} : presetByKey(DEFAULT_PRESET)!.values;
  const d: IDesignSettings = { ...BASE_DESIGN, ...baseValues };
  const accentLine: unknown = r.accentLine === true ? 'full' : r.accentLine === false ? 'none' : r.accentLine;
  const logo: unknown = r.logo !== undefined ? r.logo
    : r.logoUrl ? 'custom' : r.showMark === false ? 'none' : r.showMark === true ? 'symbol' : undefined;
  return {
    preset: typeof r.preset === 'string' && r.preset ? r.preset : (preset ? preset.key : DEFAULT_PRESET),
    brand: color(r.brand, d.brand),
    accent: r.accent === '' ? '' : color(r.accent, d.accent),
    headerStyle: pick<HeaderStyle>(r.headerStyle, ['chrome', 'plain', 'accent', 'gradient', 'pattern', 'image', 'transparent'], d.headerStyle),
    headerColor1: color(r.headerColor1, d.headerColor1),
    headerColor2: color(r.headerColor2, d.headerColor2),
    headerPattern: pick<PatternKey>(r.headerPattern, ['trackplan', 'network', 'dots', 'none', 'aurora', 'waves', 'tracks', 'grid'], d.headerPattern),
    motifStrength: percent(r.motifStrength, d.motifStrength, 30),
    headerImage: safeImageUrl(r.headerImage),
    headerOverlay: percent(r.headerOverlay, d.headerOverlay),
    headerSize: pick<HeaderSize>(r.headerSize, ['compact', 'normal', 'banner'], d.headerSize),
    accentLine: pick<AccentLine>(accentLine, ['none', 'nav', 'full'], d.accentLine),
    logo: pick<LogoMode>(logo, ['oebb', 'custom', 'symbol', 'none'], d.logo),
    logoUrl: safeImageUrl(r.logoUrl),
    logoSize: pick<LogoSize>(r.logoSize, ['s', 'm', 'l', 'xl'], d.logoSize),
    logoPlate: pick<LogoPlate>(r.logoPlate, ['auto', 'none', 'light'], d.logoPlate),
    greeting: greetingText(r.greeting, d.greeting),
    navStyle: pick<NavStyle>(r.navStyle, ['chrome', 'light', 'white', 'dark', 'accent', 'glass'], d.navStyle),
    workspace: pick<Workspace>(r.workspace, ['theme', 'auto', 'dark'], d.workspace),
    statusStyle: pick<StatusStyle>(r.statusStyle, ['exceptions', 'all'], d.statusStyle),
    zebra: typeof r.zebra === 'boolean' ? r.zebra : d.zebra,
    kpiLayout: pick<KpiLayout>(r.kpiLayout, ['bar', 'tiles'], d.kpiLayout),
    overviewHero: pick<OverviewHero>(r.overviewHero, ['lagebild', 'banner'], d.overviewHero),
    navHints: typeof r.navHints === 'boolean' ? r.navHints : d.navHints,
    navCollapsible: typeof r.navCollapsible === 'boolean' ? r.navCollapsible : d.navCollapsible,
    navAccordion: typeof r.navAccordion === 'boolean' ? r.navAccordion : d.navAccordion,
    pageBackground: pick<PageBackground>(r.pageBackground, ['none', 'color', 'pattern', 'image'], d.pageBackground),
    pageColor: color(r.pageColor, d.pageColor),
    pagePattern: pick<PatternKey>(r.pagePattern, ['trackplan', 'network', 'dots', 'none', 'aurora', 'waves', 'tracks', 'grid'], d.pagePattern),
    pageImage: safeImageUrl(r.pageImage),
    pageOverlay: percent(r.pageOverlay, d.pageOverlay),
    cardStyle: pick<CardStyle>(r.cardStyle, ['flat', 'raised', 'glass'], d.cardStyle),
    corners: pick<Corners>(r.corners, ['square', 'tight', 'soft', 'round'], d.corners),
    font: pick<FontKey>(r.font, ['frutiger', 'inherit', 'segoe', 'segoeVariable', 'aptos', 'arial', 'verdana', 'georgia'], d.font)
  };
}

/** Standard-Design (für „Auf Standard zurücksetzen“) */
export const DEFAULT_DESIGN: IDesignSettings = normalizeDesign({ preset: DEFAULT_PRESET });

/** Vorlage anwenden: eigenes Logo (mit Größe und Fläche dahinter), eigene Bilder und Begrüßung bleiben, alles andere kommt aus der Vorlage. */
export function applyPreset(current: IDesignSettings, key: string): IDesignSettings {
  const p = presetByKey(key);
  if (!p) {
    return current;
  }
  // logoPlate gehört zum Logo (keine Vorlage setzt es) – sonst bekäme ein weißes Logo nach dem Wechsel wieder eine weiße Fläche
  const keep: Partial<IDesignSettings> = {
    logoUrl: current.logoUrl, logoSize: current.logoSize, logoPlate: current.logoPlate, headerImage: current.headerImage, pageImage: current.pageImage
  };
  // Begrüßung nur behalten, wenn sie selbst gesetzt wurde (nicht die der bisherigen Vorlage)
  const prev = presetByKey(current.preset);
  if (current.greeting && (!prev || prev.values.greeting !== current.greeting)) {
    keep.greeting = current.greeting;
  }
  if (current.logo === 'custom' && current.logoUrl) {
    keep.logo = 'custom';
  }
  return normalizeDesign({ ...BASE_DESIGN, ...p.values, ...keep, preset: key });
}

export function presetDensity(key: string): Density | undefined {
  const p = presetByKey(key);
  return p ? p.density : undefined;
}

// ---------------------------------------------------------------------------------------------------------------
// Fluent-Abstufungen zur Bedienfarbe
// ---------------------------------------------------------------------------------------------------------------
export function accentPalette(accent: string): { [slot: string]: string } {
  return {
    themePrimary: accent,
    themeLighterAlt: mix(accent, WHITE, 0.96),
    themeLighter: mix(accent, WHITE, 0.84),
    themeLight: mix(accent, WHITE, 0.7),
    themeTertiary: mix(accent, WHITE, 0.42),
    themeSecondary: mix(accent, WHITE, 0.12),
    themeDarkAlt: mix(accent, BLACK, 0.1),
    themeDark: mix(accent, BLACK, 0.24),
    themeDarker: mix(accent, BLACK, 0.44)
  };
}

/** Abstufungen für dunkle Flächen (Nacht, dunkle SharePoint-Abschnitte): „heller“ Richtung Hintergrund, „dunkler“ Richtung Weiß */
export function accentPaletteDark(accent: string, bg: string): { [slot: string]: string } {
  const a = luminance(accent) < 0.2 ? mix(accent, WHITE, 0.45) : accent;
  const b = isHexColor(bg) ? bg : '#1f1f1f';
  return {
    themePrimary: a,
    themeLighterAlt: mix(a, b, 0.94),
    themeLighter: mix(a, b, 0.84),
    themeLight: mix(a, b, 0.7),
    themeTertiary: mix(a, b, 0.42),
    themeSecondary: mix(a, b, 0.12),
    themeDarkAlt: mix(a, WHITE, 0.1),
    themeDark: mix(a, WHITE, 0.24),
    themeDarker: mix(a, WHITE, 0.44)
  };
}

/** Deckkraft der Auswahlfarbe (ausgewählte Zeile, Sammel-Leiste) auf der Arbeitsfläche „Wie SharePoint“ */
export function themeSelectedAlpha(inverted: boolean): number {
  return inverted ? 0.22 : 0.12;
}

/**
 * Bedienfarbe als Schrift auf der Arbeitsfläche „Wie SharePoint“ (Links, aktive Einträge, Auswahl): mindestens 4,5 : 1 auf
 * Hintergrund, Flächen und der Auswahlfläche (Tönung mit der Bedienfarbe selbst); in dunklen Abschnitten zusätzlich hell genug
 * für dunkle Schrift auf der Hauptschaltfläche. Gilt für eigene Bedienfarben und für die Farbe des SharePoint-Themes.
 * Kräftige SharePoint-Abschnitte („Strong“: Hintergrund = Themefarbe, Bedienfarbe Weiß, Flächen als hellere Tönungen) lassen nicht alle
 * Bedingungen zugleich zu: dann zählen nur Hintergrund und Auswahlfläche, und es bleibt die beste Farbe – nie eine, die auf dem
 * Hintergrund schlechter ist als die Eingabe (sonst würde aus Weiß ein unlesbares Grau). Ergebnis ist stabil (zweimal angewendet gleich).
 */
export function themeAccentFor(accent: string, bg: string, surfaces: string[], inverted: boolean): string {
  if (!isHexColor(accent) || !isHexColor(bg)) {
    return accent;
  }
  const alpha = themeSelectedAlpha(inverted);
  // Auswahlfläche (ausgewählte Zeile, Sammel-Leiste) = Bedienfarbe halbtransparent über dem Hintergrund – ändert sich mit der Farbe selbst
  const sel = (c: string): string => mix(bg, c, alpha);
  // dunkle Schrift auf der Hauptschaltfläche nur auf wirklich dunklem Hintergrund (nicht in kräftigen, ebenfalls invertierten Abschnitten)
  const darkText = inverted && luminance(bg) < 0.05 ? [DARK_TEXT] : [];
  const all = (c: string): string[] => [bg].concat(surfaces, [sel(c)], darkText);
  const required = (c: string): string[] => [bg, sel(c)];
  let a = accent;
  for (let round = 0; round < 4; round++) {
    const next = ensureAll(a, all(a), 4.5);
    if (next === a) {
      break;
    }
    a = next;
  }
  // Kandidaten: Ergebnis der Absicherung, Eingabe, Eingabe nur gegen die Pflichtflächen abgesichert, Weiß, Schwarz
  const floor = Math.min(contrast(accent, bg), 4.5);
  const candidates = [a, accent, ensureAll(accent, required(accent), 4.5), WHITE, BLACK].filter(c => contrast(c, bg) >= floor);
  const meets = (c: string, list: string[]): boolean => worstContrast(c, list) >= 4.5;
  return candidates.filter(c => meets(c, all(c)))[0]
    || candidates.filter(c => meets(c, required(c)))[0]
    || candidates.reduce((best, c) => (worstContrast(c, required(c)) > worstContrast(best, required(best)) ? c : best));
}

/**
 * Farbe für den Verlauf des Übersichts-Banners: so weit abdunkeln, dass die Schrift auch auf den hellsten Stellen 4,5 : 1 erreicht –
 * unabhängig davon, aus welcher (z. B. in dunklen Abschnitten aufgehellten) Farbe er stammt:
 *  - Weiß auf Kennzahl-Chips mit Lichtschein (zusammen bis zu etwa 22 % Weiß über dem Verlauf),
 *  - Zeile „Stand …“ (Weiß mit 85 % Deckkraft) auf ihrem Chip (16 % Weiß) – auf kräftigem Rot strenger als die erste Bedingung.
 */
export function heroTone(c: string): string {
  const readable = (h: string): boolean => {
    const stamp = mix(h, WHITE, 0.16);
    return contrast(WHITE, mix(h, WHITE, 0.22)) >= 4.5 && contrast(mix(stamp, WHITE, 0.85), stamp) >= 4.5;
  };
  let h = c;
  for (let i = 0; i < 40 && isHexColor(h) && !readable(h); i++) {
    h = mix(h, BLACK, 0.05);
  }
  return h;
}

// ---------------------------------------------------------------------------------------------------------------
// Motive (SVG, als data-URI – keine externen Bilder)
// ---------------------------------------------------------------------------------------------------------------
function svgUrl(svg: string): string {
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
}

/** „Gleisbild“: schematischer Stellwerks-Gleisplan (drei Gleise, Weichen, Bahnsteige, Signale) – Kachel 900 × h */
function trackplanSvg(h: number, ink: string): string {
  const w = 900;
  const ys = [Math.round(h * 0.25), Math.round(h * 0.5), Math.round(h * 0.75)];
  const d = ys[1] - ys[0];
  let s = '';
  ys.forEach(y => { s += `<path d="M0 ${y}H${w}" stroke="${ink}" stroke-width="1.3"/>`; });
  [[40, 0], [150, 1], [250, 0], [380, 1], [470, 0], [600, 1], [700, 0], [820, 1]].forEach(([x, k], i) => {
    const y1 = ys[k];
    const y2 = ys[k + 1];
    const down = i % 2 === 0;
    s += `<path d="M${x} ${down ? y1 : y2}L${x + d} ${down ? y2 : y1}" stroke="${ink}" stroke-width="1.3"/>`;
  });
  [[100, ys[0] - 6], [520, ys[2] + 3], [740, ys[0] - 6]].forEach(([x, y]) => { s += `<rect x="${x}" y="${y}" width="64" height="3" rx="1" fill="${ink}"/>`; });
  [[205, ys[1], -1], [320, ys[0], 1], [430, ys[2], -1], [560, ys[1], 1], [660, ys[2], -1], [870, ys[1], -1]].forEach(([x, y, up]) => {
    const yy = y + up * 6;
    s += `<path d="M${x} ${y}V${yy}" stroke="${ink}" stroke-width="1.1"/><circle cx="${x}" cy="${yy + up * 2.2}" r="2.2" fill="${ink}"/>`;
  });
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" fill="none">${s}</svg>`;
}

/** „Streckennetz“: Knoten und Linien */
function networkSvg(h: number, ink: string): string {
  const w = 420;
  const k = h / 260;
  const pts: [number, number][] = [[30, 40], [120, 20], [210, 70], [300, 30], [380, 90], [60, 130], [170, 150], [260, 120], [350, 170], [100, 210], [230, 220], [330, 230]];
  const links: [number, number][] = [[0, 1], [1, 2], [2, 3], [3, 4], [0, 5], [5, 6], [6, 2], [6, 7], [7, 3], [7, 8], [4, 8], [5, 9], [9, 10], [10, 6], [10, 11], [11, 8]];
  const p = pts.map(([x, y]) => [x, Math.round(y * k * 10) / 10]);
  const lines = links.map(([a, b]) => `<line x1="${p[a][0]}" y1="${p[a][1]}" x2="${p[b][0]}" y2="${p[b][1]}" stroke="${ink}" stroke-width="1.2"/>`).join('');
  const dots = p.map(([x, y], i) => `<circle cx="${x}" cy="${y}" r="${i % 3 === 0 ? 3 : 2.2}" fill="${ink}"/>`).join('');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${Math.round(h)}" viewBox="0 0 ${w} ${Math.round(h)}">${lines}${dots}</svg>`;
}

function dotsSvg(ink: string): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16"><circle cx="2" cy="2" r="1.2" fill="${ink}"/></svg>`;
}

/** Motiv als CSS-Bild (für die eigene Motiv-Zelle im Kopf; Deckkraft über --coe-motif-opacity) */
export function motifImage(key: PatternKey, h: number, ink: string): string {
  switch (key) {
    case 'trackplan':
      return svgUrl(trackplanSvg(h, ink));
    case 'network':
      return svgUrl(networkSvg(h, ink));
    case 'dots':
      return svgUrl(dotsSvg(ink));
    default:
      return 'none';
  }
}

/**
 * Muster als CSS-Hintergrund (Kopf-Stil „Verlauf mit Muster“ und Seitenhintergrund).
 * tone: Grundfarbe; light: true = für helle Flächen (zarte Linien), sonst für dunkle Flächen.
 */
export function patternBackground(key: PatternKey, tone: string, second: string, light: boolean, fixed: boolean = false): string {
  const ink = light ? rgba(tone, 0.12) : 'rgba(255,255,255,0.16)';
  const ink2 = light ? rgba(second, 0.1) : 'rgba(255,255,255,0.08)';
  const lineInk = light ? rgba(tone, 0.18) : 'rgba(255,255,255,0.22)';
  switch (key) {
    case 'none':
      return 'none';
    case 'trackplan':
      return `${svgUrl(trackplanSvg(120, lineInk))} right center / auto 100% repeat-x`;
    case 'network':
      return `${svgUrl(networkSvg(260, lineInk))} right top / 420px 260px repeat`;
    case 'aurora': {
      const a = light ? rgba(tone, 0.28) : rgba(mix(tone, WHITE, 0.35), 0.55);
      const b = light ? rgba(second, 0.26) : rgba(mix(second, WHITE, 0.25), 0.55);
      const c = light ? rgba(mix(tone, second, 0.5), 0.18) : 'rgba(255,255,255,0.18)';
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
      const rail = `<g stroke="${s}" fill="none"><path d="M-40 260 L 520 -40" stroke-opacity="0.22" stroke-width="3"/><path d="M-10 280 L 550 -20" stroke-opacity="0.22" stroke-width="3"/>`
        + Array.from({ length: 22 }, (_, i) => {
          const x = -40 + i * 28;
          const y = 260 - i * 15;
          return `<path d="M${x - 6} ${y + 2} L ${x + 36} ${y + 22}" stroke-opacity="0.12" stroke-width="5"/>`;
        }).join('') + '</g>';
      return `${svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="520" height="260" viewBox="0 0 520 260">${rail}</svg>`)} right center / 520px 260px no-repeat`;
    }
    case 'dots':
      return `radial-gradient(${ink} 1.2px, transparent 1.6px) 0 0 / 18px 18px`;
    case 'grid':
    default:
      return `linear-gradient(${ink} 1px, transparent 1px) 0 0 / 28px 28px, linear-gradient(90deg, ${ink2} 1px, transparent 1px) 0 0 / 28px 28px`;
  }
}

// ---------------------------------------------------------------------------------------------------------------
// Statusfarben (fest, nicht aus der Marke abgeleitet): Text / Fläche / Form
// ---------------------------------------------------------------------------------------------------------------
interface IStatusTone { fg: string; bg: string; sig: string }
const STATUS_LIGHT: { [k: string]: IStatusTone } = {
  success: { fg: '#0b7a3b', bg: '#e7f5ec', sig: '#0f9147' },
  warning: { fg: '#7a4f00', bg: '#fff3d1', sig: '#a87400' },
  serious: { fg: '#a03f00', bg: '#fdebdd', sig: '#d2601a' },
  danger: { fg: '#b3261e', bg: '#fce8e6', sig: '#d42c2c' },
  info: { fg: '#1d58a6', bg: '#e6f0fb', sig: '#3b7bd4' }
};
const STATUS_NIGHT: { [k: string]: IStatusTone } = {
  success: { fg: '#5fd08a', bg: '#18373c', sig: '#5fd08a' },
  warning: { fg: '#f5c451', bg: '#3f3a37', sig: '#f5c451' },
  serious: { fg: '#ffa268', bg: '#3d292c', sig: '#ffa268' },
  danger: { fg: '#ff8a80', bg: '#3c2236', sig: '#ff8a80' },
  info: { fg: '#8cb8ff', bg: '#1a2c51', sig: '#8cb8ff' }
};
const AVATARS_LIGHT: [string, string][] = [
  ['#2b3768', '#e6e9f3'], ['#0f5e5a', '#dcf1ed'], ['#6b2f6b', '#f3e6f3'], ['#7a4a00', '#fcefd3'],
  ['#2f5d1e', '#e5f1dd'], ['#3d4a5c', '#e7ebf0'], ['#8a2335', '#fbe6ea'], ['#1d4f91', '#e3edf9']
];

// ---------------------------------------------------------------------------------------------------------------
// CSS-Variablen
// ---------------------------------------------------------------------------------------------------------------
export interface IContrastCheck {
  label: string;
  ratio: number;
  min: number;
  ok: boolean;
  /** Eingabefarbe wurde automatisch angepasst */
  note?: string;
}

export interface IDesignResult {
  vars: { [name: string]: string };
  /** tatsächliche Arbeitsfläche */
  workspace: 'theme' | 'light' | 'dark';
  /** Kopfbereich dunkel (weiße Schrift) */
  headerDark: boolean;
  /** heller Kopf in dunklem Abschnitt (dunkle Schrift erzwingen) */
  headerLight: boolean;
  /** Seitenhintergrund über die ganze Fläche (Inhalte als Karte darüber) */
  backdrop: boolean;
  /** ÖBB-Wortmarke: Farbe (immer Weiß oder ÖBB-Rot) und ggf. weiße Fläche dahinter */
  wordmark: { color: string; plate: boolean; height: number };
  /** eigenes Logo auf heller Fläche */
  logoPlate: boolean;
  logoHeight: number;
  /** Kontrollwerte für die Anzeige in den Einstellungen */
  contrast: IContrastCheck[];
  /** Fluent-Theme-Werte für Arbeitsfläche Hell/Nacht */
  fluent?: { palette: { [k: string]: string }; semanticColors: { [k: string]: string }; isInverted: boolean };
}

export interface IDesignContextInput {
  /** Akzentfarbe des SharePoint-Themes */
  themeAccent: string;
  /** Grundwerte aus dem SharePoint-Theme (buildThemeVars) */
  themeVars: { [k: string]: string };
  /** SharePoint-Abschnitt ist dunkel */
  inverted: boolean;
  /**
   * Arbeitsfläche „Wie SharePoint“: bereits abgesicherte Bedienfarbe, die auch im Fluent-Theme steht (buildDesignTheme) –
   * wird unverändert übernommen, damit Fluent-Steuerelemente und CSS dieselbe Farbe zeigen. Fehlt sie, wird hier abgesichert.
   */
  resolvedAccent?: string;
}

/**
 * Leitet aus den Design-Einstellungen alle CSS-Variablen ab.
 * Arbeitsfläche Hell/Nacht: eigene Neutral-, Rahmen- und Statusfarben (gegen WCAG AA abgesichert);
 * Arbeitsfläche „Wie SharePoint“: Grundwerte aus dem Theme der Website, nur Kopf/Navigation/Form aus dem Design.
 */
export function designVars(d: IDesignSettings, ctx: IDesignContextInput): IDesignResult {
  const vars: { [name: string]: string } = {};
  const tv = ctx.themeVars;
  const workspace: 'theme' | 'light' | 'dark' = d.workspace === 'dark' ? 'dark' : d.workspace === 'auto' ? (ctx.inverted ? 'dark' : 'light') : 'theme';
  const night = workspace === 'dark' || (workspace === 'theme' && ctx.inverted);
  const status = night ? STATUS_NIGHT : STATUS_LIGHT;
  const checks: IContrastCheck[] = [];
  const check = (label: string, fg: string, bg: string | string[], min: number, note?: string): void => {
    pushCheck(checks, label, fg, typeof bg === 'string' ? [bg] : bg, min, note);
  };

  // ---- Form, Schrift, Maße ----
  RADII.forEach(n => { vars[`--coe-r-${n}`] = `${radius(d.corners, n)}px`; });
  const font = (FONTS.filter(f => f.key === d.font)[0] || FONTS[0]).stack;
  if (font) {
    vars['--coe-font'] = font;
  }
  vars['--coe-nav-w'] = '236px';

  // ---- Rahmen (Kopf + Seitenleiste) ----
  const ink = d.headerColor1;
  const inkN = luminance(ink) < 0.18 ? ink : mix(ink, BLACK, 0.75);
  const nInk = mix('#23262f', inkN, 0.4);
  const userAccent = isHexColor(d.accent) ? d.accent : (isHexColor(ctx.themeAccent) ? ctx.themeAccent : LEIT_BLUE);
  const chromeDark = isDarkColor(ink);
  const chrome = ink;
  // Schrift im Rahmen: Weiß auf dunklen, Dunkel auf hellen Rahmenfarben; Zweit- und Drittfarbe als feste, geprüfte Farben
  // (keine Transparenz – sonst hinge der Kontrast von der Fläche darunter ab und wäre auf mittleren Farben zu schwach)
  const cfg = chromeDark ? WHITE : DARK_TEXT;
  const hoverOf = (n: string): string => mix(n, chromeDark ? WHITE : BLACK, chromeDark ? 0.07 : 0.05);
  const activeOf = (n: string): string => mix(n, chromeDark ? WHITE : BLACK, chromeDark ? 0.11 : 0.08);
  let chromeNav = night ? mix(ink, WHITE, 0.035) : chromeDark ? mix(ink, BLACK, 0.2) : mix(ink, WHITE, 0.4);
  // mittlere Rahmenfarben: Seitenleiste so weit abdunkeln (bzw. aufhellen), dass die Schrift auch auf der aktiven Zeile 4,5 : 1 erreicht
  for (let i = 0; i < 20 && contrast(cfg, activeOf(chromeNav)) < 4.5; i++) {
    chromeNav = mix(chromeNav, chromeDark ? BLACK : WHITE, 0.05);
  }
  const navSurfaces = [chromeNav, hoverOf(chromeNav)];
  let chromeField = mix(ink, WHITE, night ? 0.08 : 0.06);
  // Suchfeld im dunklen Rahmen: die weiße Eingabe muss lesbar bleiben
  for (let i = 0; i < 20 && chromeDark && contrast(WHITE, chromeField) < 4.5; i++) {
    chromeField = mix(chromeField, BLACK, 0.05);
  }
  vars['--coe-chrome'] = chrome;
  vars['--coe-chrome-nav'] = chromeNav;
  vars['--coe-chrome-fg'] = cfg;
  vars['--coe-chrome-fg-2'] = approachContrast(mix(cfg, chromeNav, 0.26), cfg, navSurfaces, 4.5);
  vars['--coe-chrome-fg-3'] = approachContrast(mix(cfg, chromeNav, 0.38), cfg, navSurfaces, 4.5);
  vars['--coe-chrome-line'] = chromeDark ? 'rgba(255,255,255,0.10)' : 'rgba(0,0,0,0.10)';
  vars['--coe-chrome-hover'] = chromeDark ? 'rgba(255,255,255,0.07)' : 'rgba(0,0,0,0.05)';
  vars['--coe-chrome-active'] = chromeDark ? 'rgba(255,255,255,0.11)' : 'rgba(0,0,0,0.08)';
  vars['--coe-chrome-field'] = chromeField;
  vars['--coe-chrome-field-border'] = chromeDark ? 'rgba(255,255,255,0.18)' : 'rgba(0,0,0,0.18)';
  vars['--coe-brand'] = d.brand;
  const signal = ensureContrast(night ? mix(d.brand, WHITE, 0.3) : d.brand, chromeNav, 3);
  vars['--coe-signal'] = signal;
  check('Signal auf Rahmen (Grafik)', signal, chromeNav, 3, signal !== d.brand && !night ? `Markenfarbe angepasst auf ${signal}` : undefined);
  // Seitenleiste im Rahmen: geprüft werden die tatsächlich gemalten Farben (Gruppentitel und Zähler = Drittfarbe, Fokusrahmen = Schriftfarbe)
  check('Gruppentitel Navigation', vars['--coe-chrome-fg-3'], navSurfaces, 4.5);
  check('Fokus in Navigation (Grafik)', cfg, navSurfaces, 3);

  // ---- Arbeitsfläche ----
  let bg = tv['--coe-bg'] || WHITE;
  if (workspace === 'light' || workspace === 'dark') {
    const tint = mix(nInk, userAccent, 0.5);
    const w: { [k: string]: string } = {};
    if (workspace === 'light') {
      w.pageBg = mix(tint, WHITE, 0.955);
      w.bg = WHITE;
      w.surface = mix(tint, WHITE, 0.972);
      w.zebra = mix(tint, WHITE, 0.984);
      w.hover = mix(userAccent, WHITE, 0.93);
      w.selected = mix(userAccent, WHITE, 0.9);
      w.border = mix(tint, WHITE, 0.86);
      w.borderSoft = mix(tint, WHITE, 0.915);
      w.rootBorder = mix(tint, WHITE, 0.8);
      w.text = mix(nInk, BLACK, 0.2);
      w.text2 = mix(nInk, WHITE, 0.25);
      w.text3 = mix(nInk, WHITE, 0.36);
      w.inputBorder = mix(nInk, WHITE, 0.5);
      w.checkBorder = mix(nInk, WHITE, 0.42);
      w.neutralBg = mix(nInk, WHITE, 0.92);
      w.accent = userAccent;
    } else {
      const nb = mix(nInk, inkN, 0.5);
      w.pageBg = mix(nb, BLACK, 0.5);
      w.bg = mix(nb, BLACK, 0.22);
      w.surface = mix(nb, BLACK, 0.1);
      w.zebra = mix(nb, BLACK, 0.17);
      w.hover = mix(nb, WHITE, 0.06);
      w.selected = mix(mix(userAccent, WHITE, 0.45), w.bg, 0.78);
      w.border = mix(nb, WHITE, 0.17);
      w.borderSoft = mix(nb, WHITE, 0.09);
      w.rootBorder = 'rgba(255,255,255,0.10)';
      w.text = mix(nb, WHITE, 0.9);
      w.text2 = mix(nb, WHITE, 0.67);
      w.text3 = mix(nb, WHITE, 0.56);
      w.inputBorder = mix(nb, WHITE, 0.38);
      w.checkBorder = mix(nb, WHITE, 0.44);
      w.neutralBg = mix(nb, WHITE, 0.1);
      w.accent = mix(userAccent, WHITE, 0.45);
    }
    const surfaces = [w.bg, w.pageBg, w.surface, w.zebra, w.hover, w.selected];
    w.text = ensureAll(w.text, surfaces, 4.5);
    w.text2 = ensureAll(w.text2, surfaces, 4.5);
    w.text3 = ensureAll(w.text3, surfaces, 4.5);
    const accentIn = w.accent;
    w.accent = ensureAll(w.accent, surfaces, 4.5);
    w.inputBorder = ensureAll(w.inputBorder, [w.bg, w.surface, w.selected], 3);
    w.checkBorder = ensureAll(w.checkBorder, [w.bg, w.surface, w.selected], 3);
    const accentHover = workspace === 'light' ? mix(w.accent, BLACK, 0.1) : mix(w.accent, WHITE, 0.2);
    const accentDark = workspace === 'light' ? mix(w.accent, BLACK, 0.28) : mix(w.accent, WHITE, 0.35);
    const onAccent = workspace === 'light' ? (contrast(WHITE, w.accent) >= 4.5 ? WHITE : w.text) : w.pageBg;
    bg = w.bg;
    Object.assign(vars, {
      '--coe-page-bg': w.pageBg,
      '--coe-bg': w.bg,
      '--coe-surface': w.surface,
      '--coe-zebra': w.zebra,
      '--coe-hover': w.hover,
      '--coe-selected': w.selected,
      '--coe-border': w.border,
      '--coe-border-soft': w.borderSoft,
      '--coe-root-border': w.rootBorder,
      '--coe-input-border': w.inputBorder,
      '--coe-check-border': w.checkBorder,
      '--coe-text': w.text,
      '--coe-text-2': w.text2,
      '--coe-text-3': w.text3,
      '--coe-neutral-bg': w.neutralBg,
      '--coe-accent': w.accent,
      '--coe-accent-hover': accentHover,
      '--coe-accent-dark': accentDark,
      '--coe-on-accent': onAccent,
      '--coe-accent-soft': rgba(w.accent, night ? 0.18 : 0.08),
      '--coe-accent-border': rgba(w.accent, night ? 0.55 : 0.45),
      '--coe-signal-ws': ensureContrast(night ? mix(d.brand, WHITE, 0.3) : d.brand, w.bg, 3),
      '--coe-grid': night ? mix(nightBase(nInk, inkN), WHITE, 0.17) : mix(tint, WHITE, 0.9),
      '--coe-axis': night ? mix(nightBase(nInk, inkN), WHITE, 0.25) : mix(tint, WHITE, 0.78),
      '--coe-spark': night ? mix(w.text2, w.bg, 0.2) : mix(nInk, WHITE, 0.55),
      '--coe-bar': night ? mix(w.text2, w.bg, 0.25) : mix(nInk, WHITE, 0.45),
      '--coe-bar-track': w.neutralBg,
      '--coe-tooltip-bg': night ? mix(w.bg, WHITE, 0.08) : '#141a2e',
      '--coe-tooltip-fg': night ? w.text : WHITE,
      '--coe-card-shadow': night ? 'rgba(0, 0, 0, 0.45)' : 'rgba(17, 27, 66, 0.08)'
    });
    check('Text', w.text, surfaces, 4.5);
    check('Links und Auswahl', w.accent, surfaces, 4.5, accentIn !== w.accent ? `Bedienfarbe automatisch angepasst auf ${w.accent}` : undefined);
    check('Schwächster Text', w.text3, surfaces, 4.5);
    check('Hauptschaltfläche', onAccent, w.accent, 4.5);
    // Fluent: Steuerelemente (Panel, Dropdown, Dialog …) in denselben Neutralfarben
    const palette = {
      ...(night ? accentPaletteDark(w.accent, w.bg) : accentPalette(w.accent)),
      white: w.bg,
      neutralLighterAlt: w.surface,
      neutralLighter: night ? w.hover : mix(nInk, WHITE, 0.94),
      neutralLight: w.border,
      neutralQuaternaryAlt: night ? mix(nightBase(nInk, inkN), WHITE, 0.2) : mix(nInk, WHITE, 0.86),
      neutralQuaternary: night ? mix(nightBase(nInk, inkN), WHITE, 0.25) : mix(nInk, WHITE, 0.8),
      neutralTertiaryAlt: night ? mix(nightBase(nInk, inkN), WHITE, 0.35) : mix(nInk, WHITE, 0.7),
      neutralTertiary: w.text3,
      neutralSecondaryAlt: w.inputBorder,
      neutralSecondary: w.text2,
      neutralPrimaryAlt: mix(w.text, w.text2, 0.5),
      neutralPrimary: w.text,
      neutralDark: night ? mix(w.text, WHITE, 0.5) : mix(w.text, BLACK, 0.3),
      black: night ? WHITE : mix(w.text, BLACK, 0.5),
      themePrimary: w.accent
    };
    const semanticColors = {
      bodyBackground: w.bg,
      bodyText: w.text,
      bodySubtext: w.text2,
      inputBorder: w.inputBorder,
      inputBorderHovered: w.text2,
      smallInputBorder: w.checkBorder,
      focusBorder: w.accent,
      menuItemBackgroundHovered: w.hover,
      primaryButtonText: onAccent,
      primaryButtonTextHovered: onAccent,
      primaryButtonTextPressed: onAccent,
      disabledText: mix(nInk, WHITE, 0.5),
      link: w.accent,
      linkHovered: accentDark
    };
    vars['--coe-focus'] = '0 0 0 2px var(--coe-bg), 0 0 0 4px var(--coe-accent)';
    // ---- Status, Diagramme, Avatare ----
    statusVars(vars, status);
    avatarVars(vars, night, w.bg, w.text);
    // Übersichts-Banner (Vorlage mit Banner): Rahmenfarbe – auf hellen Rahmenfarben so weit abgedunkelt, dass die weiße Schrift lesbar bleibt
    vars['--coe-hero-start'] = heroTone(mix(chrome, BLACK, 0.08));
    vars['--coe-hero-mid'] = heroTone(mix(chrome, userAccent, 0.18));
    vars['--coe-hero-end'] = heroTone(mix(chrome, userAccent, 0.42));
    vars['--coe-hero-shadow'] = rgba(chrome, 0.25);
    return finish(d, ctx, vars, workspace, bg, night, userAccent, chrome, checks, { palette, semanticColors, isInverted: night });
  }

  // ---- Arbeitsfläche „Wie SharePoint“: Grundwerte bleiben, Ergänzungen ----
  const tBg = tv['--coe-bg'] || (ctx.inverted ? '#1f1f1f' : WHITE);
  const tSurface = tv['--coe-surface'] || tBg;
  const tHover = tv['--coe-hover'] || tSurface;
  // Bedienfarbe (eigene oder die des Themes) gegen Hintergrund, Flächen und Auswahlfläche absichern – wie bei Hell/Nacht.
  // Schon im Fluent-Theme abgesichert: genau diese Farbe übernehmen (ein zweites Absichern könnte sie nochmals verschieben)
  const tAccentIn = tv['--coe-accent'] || userAccent;
  const tAccent = isHexColor(ctx.resolvedAccent) ? ctx.resolvedAccent : themeAccentFor(tAccentIn, tBg, [tSurface, tHover], ctx.inverted);
  const selAlpha = themeSelectedAlpha(ctx.inverted);
  const selFlat = isHexColor(tAccent) && isHexColor(tBg) ? mix(tBg, tAccent, selAlpha) : tBg;
  const tSurfaces = [tBg, tSurface, tHover, selFlat];
  const onAccentT = isHexColor(tAccent) ? (contrast(WHITE, tAccent) >= 4.5 ? WHITE : readableOn(tAccent)) : readableOn(LEIT_BLUE);
  const tText = tv['--coe-text'];
  // Zweit- und Drittschrift bleiben auf der Seite der Hauptschrift: landet die Absicherung auf der anderen Seite (kräftige Abschnitte:
  // schwarz unter weißer Hauptschrift), rücken sie stattdessen höchstens bis zur Hauptschrift selbst
  const lighterThanBg = (c: string): boolean => luminance(c) > luminance(tBg);
  const secondary = (c: string): string => {
    const e = ensureAll(c, tSurfaces, 4.5);
    return isHexColor(tText) && lighterThanBg(e) !== lighterThanBg(tText) ? approachContrast(c, tText, tSurfaces, 4.5) : e;
  };
  const tText2 = isHexColor(tv['--coe-text-2']) ? secondary(tv['--coe-text-2']) : '';
  const tText3 = secondary(isHexColor(tv['--coe-text-3']) ? tv['--coe-text-3'] : (ctx.inverted ? '#a0a0a0' : '#707070'));
  vars['--coe-page-bg'] = tBg;
  vars['--coe-zebra'] = tSurface;
  vars['--coe-accent'] = tAccent;
  vars['--coe-selected'] = rgba(tAccent, selAlpha);
  vars['--coe-root-border'] = tv['--coe-border'] || '#e1dfdd';
  vars['--coe-input-border'] = ctx.inverted ? '#8a8a8a' : '#8a8886';
  vars['--coe-check-border'] = ctx.inverted ? '#a0a0a0' : '#605e5c';
  vars['--coe-neutral-bg'] = tHover;
  vars['--coe-on-accent'] = onAccentT;
  if (tText2) {
    vars['--coe-text-2'] = tText2;
  }
  vars['--coe-text-3'] = tText3;
  vars['--coe-signal-ws'] = isHexColor(tAccent) ? tAccent : LEIT_BLUE;
  // Signal (Linie, Marke der aktiven Seite) ist hier die Bedienfarbe – auf einem Rahmen gegen diesen geprüft, Kontrollwert ersetzen
  const chromeUsed = d.navStyle === 'chrome' || d.headerStyle === 'chrome';
  vars['--coe-signal'] = chromeUsed ? ensureContrast(vars['--coe-signal-ws'], chromeNav, 3) : vars['--coe-signal-ws'];
  for (let i = checks.length - 1; i >= 0; i--) {
    if (checks[i].label === 'Signal auf Rahmen (Grafik)') {
      checks.splice(i, 1);
    }
  }
  if (chromeUsed) {
    check('Signal auf Rahmen (Grafik)', vars['--coe-signal'], chromeNav, 3,
      vars['--coe-signal'] !== vars['--coe-signal-ws'] ? `Bedienfarbe auf dem Rahmen angepasst auf ${vars['--coe-signal']}` : undefined);
  }
  vars['--coe-spark'] = ctx.inverted ? '#8a8a8a' : '#8a8886';
  vars['--coe-bar'] = ctx.inverted ? '#8a8a8a' : '#8a8886';
  vars['--coe-bar-track'] = tHover;
  vars['--coe-tooltip-bg'] = ctx.inverted ? '#3b3b3b' : '#242424';
  vars['--coe-tooltip-fg'] = WHITE;
  vars['--coe-focus'] = '0 0 0 2px var(--coe-bg), 0 0 0 4px var(--coe-accent)';
  statusVars(vars, status);
  avatarVars(vars, !!ctx.inverted, tBg, tText || (ctx.inverted ? '#f5f5f5' : '#242424'));
  const ownAccent = isHexColor(d.accent) ? d.accent : ctx.themeAccent;
  check('Text', tText, tSurfaces, 4.5);
  check('Links und Auswahl', tAccent, tSurfaces, 4.5,
    isHexColor(ownAccent) && isHexColor(tAccent) && ownAccent.toLowerCase() !== tAccent.toLowerCase() ? `Bedienfarbe automatisch angepasst auf ${tAccent}` : undefined);
  check('Schwächster Text', tText3, tSurfaces, 4.5);
  check('Hauptschaltfläche', onAccentT, tAccent, 4.5);
  return finish(d, ctx, vars, workspace, tBg, night, userAccent, chrome, checks, undefined);
}

/** Kontrollwert gegen die schwächste von mehreren Flächen: ungerundet verglichen, abgerundet angezeigt (4,48 : 1 ist nicht 4,5 : 1) */
function pushCheck(checks: IContrastCheck[], label: string, fg: string, bgs: string[], min: number, note?: string): void {
  const valid = bgs.filter(b => isHexColor(b));
  if (!isHexColor(fg) || !valid.length) {
    return;
  }
  const raw = worstContrast(fg, valid);
  checks.push({ label, ratio: Math.floor(raw * 10) / 10, min, ok: raw >= min, note });
}

function nightBase(nInk: string, inkN: string): string {
  return mix(nInk, inkN, 0.5);
}

function statusVars(vars: { [k: string]: string }, s: { [k: string]: IStatusTone }): void {
  vars['--coe-success'] = s.success.fg;
  vars['--coe-success-bg'] = s.success.bg;
  vars['--coe-warning'] = s.warning.fg;
  vars['--coe-warning-bg'] = s.warning.bg;
  vars['--coe-serious'] = s.serious.fg;
  vars['--coe-serious-bg'] = s.serious.bg;
  vars['--coe-danger'] = s.danger.fg;
  vars['--coe-danger-bg'] = s.danger.bg;
  vars['--coe-info'] = s.info.fg;
  vars['--coe-info-bg'] = s.info.bg;
  vars['--coe-sig-ok'] = s.success.sig;
  vars['--coe-sig-warn'] = s.warning.sig;
  vars['--coe-sig-serious'] = s.serious.sig;
  vars['--coe-sig-crit'] = s.danger.sig;
  vars['--coe-sig-info'] = s.info.sig;
}

function avatarVars(vars: { [k: string]: string }, night: boolean, bg: string, text: string): void {
  AVATARS_LIGHT.forEach(([fg, b], i) => {
    vars[`--coe-av-${i + 1}-fg`] = night ? text : fg;
    vars[`--coe-av-${i + 1}-bg`] = night ? mix(fg, bg, 0.45) : b;
  });
}

/** Verlauf c1 → c2 alle 5 % (Verläufe zwischen Gegenfarben sind nicht an den Enden oder in der Mitte am hellsten bzw. dunkelsten) */
function gradientSamples(c1: string, c2: string): string[] {
  const out: string[] = [];
  for (let i = 0; i <= 20; i++) {
    out.push(mix(c1, c2, i / 20));
  }
  return out;
}

/**
 * Deckkraft des Musters im Kopf-Stil „Verlauf mit Muster“ (wie patternBackground): [dunkler Kopf – Motiv in Weiß, heller Kopf – Motiv in
 * der Bedienfarbe]. Unter Linien, Punkten und Lichtflecken ist die Fläche um diesen Anteil heller bzw. getönt – die Schrift muss auch dort reichen.
 */
const MOTIF_INK: { [k in PatternKey]: [number, number] } = {
  none: [0, 0], dots: [0.16, 0.12], grid: [0.16, 0.12], waves: [0.14, 0.14], tracks: [0.22, 0.22], trackplan: [0.22, 0.18], network: [0.22, 0.18],
  aurora: [0.55, 0.28]
};

/**
 * Verlauf c1 → c2 (mit Abdunkelung „overlay“ 0…1): dunkle Schrift nur, wenn sie an jeder Stelle des Verlaufs 4,5 : 1 erreicht – sonst
 * weiße Schrift und so viel zusätzliche Abdunkelung, dass Weiß überall 4,5 : 1 erreicht (höchstens 90 %).
 * motif: Anteil des Musters [weißes Motiv, Motiv in „motifInk“] – die Abdunkelung liegt über dem Muster und dunkelt es mit ab.
 * stops: die gemalten Flächen nach der Abdunkelung (für Kontrollwerte, Zweitschrift, Symbole und Fokusrahmen).
 */
function gradientText(
  c1: string, c2: string, overlay: number, forceWhite: boolean, motif: [number, number] = [0, 0], motifInk: string = WHITE
): { dark: boolean; overlay: number; stops: string[] } {
  const base = gradientSamples(c1, c2);
  const at = (o: number, lift: number, ink: string): string[] =>
    (lift > 0 ? base.concat(base.map(c => mix(c, ink, lift))) : base).map(c => mix(c, BLACK, o));
  if (!forceWhite && worstContrast(DARK_TEXT, at(overlay, motif[1], motifInk)) >= 4.5) {
    return { dark: false, overlay, stops: at(overlay, motif[1], motifInk) };
  }
  let o = overlay;
  while (o < 0.9 && worstContrast(WHITE, at(o, motif[0], WHITE)) < 4.5) {
    o = Math.min(0.9, Math.round((o + 0.05) * 100) / 100);
  }
  return { dark: true, overlay: o, stops: at(o, motif[0], WHITE) };
}

/** Dunkle Seitenleiste so weit abdunkeln, dass die helle Schrift auch auf der aktiven Zeile (Weiß mit „activeAlpha“ darüber) 4,5 : 1 erreicht */
function darkNavBg(navBg: string, fg: string, activeAlpha: number): string {
  let n = navBg;
  for (let i = 0; i < 20 && isHexColor(n) && contrast(fg, mix(n, WHITE, activeAlpha)) < 4.5; i++) {
    n = mix(n, BLACK, 0.05);
  }
  return n;
}

/** Kopf, Navigation, Hintergrund und Karten – für alle Arbeitsflächen */
function finish(
  d: IDesignSettings, ctx: IDesignContextInput, vars: { [k: string]: string }, workspace: 'theme' | 'light' | 'dark', bg: string, night: boolean,
  accent: string, chrome: string, checks: IContrastCheck[], fluent: IDesignResult['fluent']
): IDesignResult {
  const check = (label: string, fg: string, bgs: string[], min: number, note?: string): void => pushCheck(checks, label, fg, bgs, min, note);
  const textVar = 'var(--coe-text)';
  // Farbe der Arbeitsfläche (Seitenbereich hinter Karten und Tabellen) – bleibt, auch wenn ein Seitenhintergrund (Farbe, Muster, Bild)
  // --coe-page-bg übernimmt: der Hintergrund liegt nur um die Inhaltskarte, nicht in ihr (sonst dunkle Schrift auf dunklem Bild)
  vars['--coe-ws-bg'] = vars['--coe-page-bg'] || bg;
  // ---- Seitenhintergrund ----
  const backdrop = d.pageBackground !== 'none';
  const pageBase = d.pageBackground === 'color' || d.pageBackground === 'pattern' ? d.pageColor : bg;
  let pageDark = night;
  // Flächen des Seitenhintergrunds unter einem Kopf ohne eigene Fläche (Hex; leer bei Bild) und eine stellvertretende Farbe
  let pageStops: string[] = [pageBase];
  let pageSurface = pageBase;
  if (d.pageBackground === 'color') {
    vars['--coe-page-bg'] = d.pageColor;
    pageDark = isDarkColor(d.pageColor);
  } else if (d.pageBackground === 'pattern') {
    const light = !isDarkColor(pageBase);
    const strong = d.pagePattern === 'aurora' && d.headerStyle === 'transparent';
    const strongEnd = mix(d.headerColor1, d.headerColor2, 0.55);
    vars['--coe-page-bg'] = strong
      ? `${patternBackground('aurora', accent, d.headerColor2, false, true)}, linear-gradient(135deg, ${d.headerColor1} 0%, ${strongEnd} 100%) fixed`
      : `${patternBackground(d.pagePattern, accent, d.headerColor2, light, true)}, ${pageBase}`;
    pageDark = strong ? true : !light;
    if (strong) {
      // Verlauf und darüber die Lichtflecken (wie patternBackground 'aurora' auf dunklem Grund: Bedienfarbe bzw. zweite Rahmenfarbe
      // aufgehellt zu 55 %, Weiß zu 18 %) – ein Kopf ohne eigene Fläche liegt auf jeder dieser Stellen (Hintergrund fest im Fenster)
      const ground = gradientSamples(d.headerColor1, strongEnd);
      const spotA = mix(accent, WHITE, 0.35);
      const spotB = mix(d.headerColor2, WHITE, 0.25);
      pageStops = ground.concat(ground.map(s => mix(s, spotA, 0.55)), ground.map(s => mix(s, spotB, 0.55)), ground.map(s => mix(s, WHITE, 0.18)));
      pageSurface = mix(d.headerColor1, strongEnd, 0.5);
    }
  } else if (d.pageBackground === 'image' && d.pageImage) {
    const o = d.pageOverlay / 100;
    vars['--coe-page-bg'] = `linear-gradient(rgba(0,0,0,${o}), rgba(0,0,0,${o})), ${cssUrl(d.pageImage)} center / cover no-repeat fixed, #1f2937`;
    pageDark = true;
    // Bild: Farben unbekannt – Ersatzfarbe des Hintergrunds als Fläche, keine Kontrollwerte
    pageStops = [];
    pageSurface = '#1f2937';
  }

  // ---- Kopfbereich ----
  const c1 = d.headerColor1;
  const c2 = d.headerColor2;
  let headerSurface = bg;
  let headerDark = false;
  // tatsächlich gemalte Flächen hinter Titel, Unterzeile und Datenstand (Hex) – leer, wenn unbekannt (Bild) oder Arbeitsfläche
  let stops: string[] = [];
  let scrimNote = '';
  switch (d.headerStyle) {
    case 'chrome':
      vars['--coe-header-bg'] = 'var(--coe-chrome)';
      headerSurface = chrome;
      headerDark = isDarkColor(chrome);
      stops = [chrome];
      break;
    case 'accent':
      vars['--coe-header-bg'] = accent;
      headerSurface = accent;
      headerDark = isDarkColor(accent);
      stops = [accent];
      break;
    case 'gradient':
    case 'pattern': {
      // Schrift nach der ungünstigsten Stelle des Verlaufs wählen; weiße Schrift bekommt bei Bedarf eine Abdunkelung,
      // bis sie überall 4,5 : 1 erreicht (z. B. Petrol: Türkis rechts ist für Weiß zu hell)
      const user = d.headerStyle === 'pattern' ? d.headerOverlay / 100 : 0;
      const g = gradientText(c1, c2, user, user >= 0.45, d.headerStyle === 'pattern' ? MOTIF_INK[d.headerPattern] : [0, 0], accent);
      const o = g.overlay;
      if (o > user + 0.001) {
        scrimNote = `Kopf automatisch ${Math.round(o * 100)} % abgedunkelt`;
      }
      const scrim = o > 0 ? `linear-gradient(rgba(0,0,0,${o}), rgba(0,0,0,${o})), ` : '';
      const motif = d.headerStyle === 'pattern' ? `${patternBackground(d.headerPattern, g.dark ? WHITE : accent, c2, !g.dark)}, ` : '';
      vars['--coe-header-bg'] = `${scrim}${motif}linear-gradient(120deg, ${c1} 0%, ${c2} 100%)`;
      headerSurface = mix(mix(c1, c2, 0.5), BLACK, o);
      headerDark = g.dark;
      stops = g.stops;
      break;
    }
    case 'image':
      if (d.headerImage) {
        const o = d.headerOverlay / 100;
        vars['--coe-header-bg'] = `linear-gradient(90deg, rgba(0,0,0,${Math.min(0.9, o + 0.3)}) 0%, rgba(0,0,0,${o + 0.05}) 60%, rgba(0,0,0,${Math.max(0, o - 0.05)}) 100%), ${cssUrl(d.headerImage)} center / cover no-repeat, ${c1}`;
        headerSurface = '#1f2937';
        headerDark = true;
      } else {
        // ohne Bild: Verlauf wie Stil „Farbverlauf“
        const g = gradientText(c1, c2, 0, false);
        const o = g.overlay;
        vars['--coe-header-bg'] = `${o > 0 ? `linear-gradient(rgba(0,0,0,${o}), rgba(0,0,0,${o})), ` : ''}linear-gradient(120deg, ${c1} 0%, ${c2} 100%)`;
        headerSurface = mix(mix(c1, c2, 0.5), BLACK, o);
        headerDark = g.dark;
        stops = g.stops;
      }
      break;
    case 'transparent':
    case 'plain':
    default:
      // ohne eigene Fläche: über einem Seitenhintergrund dessen Farben (Bild: Ersatzfarbe), sonst die Arbeitsfläche
      vars['--coe-header-bg'] = d.headerStyle === 'transparent' || backdrop ? 'transparent' : 'var(--coe-bg)';
      headerSurface = backdrop && isHexColor(pageSurface) ? pageSurface : bg;
      headerDark = backdrop ? pageDark : false;
      stops = backdrop ? pageStops.filter(x => isHexColor(x)) : [];
  }
  // heller Kopf mit eigener Fläche in einem dunklen Abschnitt: dunkle Schrift erzwingen
  const ownSurface = d.headerStyle !== 'plain' && d.headerStyle !== 'transparent';
  const headerLight = !headerDark && night && (ownSurface || backdrop);
  // Schrift im Kopf als feste Farben, gegen alle gemalten Flächen geprüft (Kopf, Datenstand-Chip, Suchfeld)
  const resolve = (name: string): string => {
    const v = vars[name] || ctx.themeVars[name];
    return isHexColor(v) ? v : '';
  };
  let fgHex = '';
  let fg2Hex = '';
  let chipSurfaces: string[] = [];
  if (headerDark) {
    // Datenstand-Chip und Suchfeld: Rahmen-Feld; auf farbigen Köpfen abgedunkelt (heller Chip ließe selbst Weiß unter 4,5 : 1 fallen)
    const field = d.headerStyle === 'chrome' ? resolve('--coe-chrome-field') : mix(headerSurface, BLACK, 0.16);
    if (d.headerStyle !== 'chrome') {
      vars['--coe-chrome-field'] = field;
    }
    // (das Rollen-Abzeichen „wird geprüft“ verwendet dieselbe Fläche)
    chipSurfaces = (d.headerStyle === 'chrome' ? [] : stops.map(x => mix(x, BLACK, 0.16))).concat(field ? [field] : []);
    fgHex = WHITE;
    fg2Hex = approachContrast(mix(WHITE, headerSurface, 0.26), WHITE, stops.concat(chipSurfaces), 4.5);
    vars['--coe-header-fg'] = WHITE;
    vars['--coe-header-fg-2'] = fg2Hex;
    vars['--coe-header-chip-bg'] = d.headerStyle === 'chrome' ? 'var(--coe-chrome-field)' : 'rgba(0,0,0,0.16)';
    vars['--coe-header-chip-border'] = d.headerStyle === 'chrome' ? 'rgba(255,255,255,0.18)' : 'rgba(255,255,255,0.28)';
  } else if (headerLight) {
    chipSurfaces = stops.map(x => mix(x, WHITE, 0.75));
    fgHex = approachContrast(DARK_TEXT, BLACK, stops, 4.5);
    fg2Hex = approachContrast('#4f5466', fgHex, stops.concat(chipSurfaces), 4.5);
    vars['--coe-header-fg'] = fgHex;
    vars['--coe-header-fg-2'] = fg2Hex;
    vars['--coe-header-chip-bg'] = 'rgba(255,255,255,0.75)';
    vars['--coe-header-chip-border'] = 'rgba(0,0,0,0.14)';
    // Symbole: Leitblau, wo es reicht (3 : 1), sonst in der Kopfschrift
    const blueOk = worstContrast(LEIT_BLUE, stops.length ? stops : [isHexColor(headerSurface) ? headerSurface : WHITE]) >= 3;
    vars['--coe-header-icon'] = blueOk ? LEIT_BLUE : fgHex;
    vars['--coe-header-icon-hover'] = blueOk ? '#163f91' : fgHex;
  } else {
    vars['--coe-header-fg'] = textVar;
    vars['--coe-header-fg-2'] = 'var(--coe-text-2)';
    vars['--coe-header-chip-bg'] = 'var(--coe-surface)';
    vars['--coe-header-chip-border'] = 'var(--coe-input-border, var(--coe-border))';
    const t1 = resolve('--coe-text');
    const t2 = resolve('--coe-text-2');
    const chip = resolve('--coe-surface');
    if (stops.length && t1 && t2) {
      // eigene helle Kopffläche (z. B. heller Rahmen, heller Verlauf): Arbeitsflächen-Schrift, bei Bedarf kräftiger
      chipSurfaces = chip ? [chip] : [];
      fgHex = approachContrast(t1, BLACK, stops, 4.5);
      fg2Hex = approachContrast(t2, fgHex, stops.concat(chipSurfaces), 4.5);
      if (fgHex !== t1) {
        vars['--coe-header-fg'] = fgHex;
      }
      if (fg2Hex !== t2) {
        vars['--coe-header-fg-2'] = fg2Hex;
      }
      // Symbole: Bedienfarbe, wo sie auf der Kopffläche reicht (3 : 1), sonst in der Kopfschrift (z. B. Türkis-Kopf)
      const acc = resolve('--coe-accent');
      vars['--coe-header-icon'] = acc && worstContrast(acc, stops) >= 3 ? 'var(--coe-accent)' : fgHex;
    }
  }
  if (stops.length && fgHex) {
    check('Schrift im Kopf', fgHex, stops, 4.5, scrimNote || undefined);
    check('Unterzeile im Kopf', fg2Hex, stops.concat(chipSurfaces), 4.5);
  }
  // Fokusrahmen von Rollen-Abzeichen und Datenstand-Chip: liegt außen auf der Kopffläche – mindestens 3 : 1 auf allen gemalten Flächen.
  // Bevorzugt Weiß (dunkler Kopf), die dunkle Kopfschrift (heller Kopf in dunklem Abschnitt) bzw. die Bedienfarbe; reicht diese nicht
  // (z. B. Bedienfarbe auf Türkis- oder gleichfarbigem Kopf, Weiß auf hellem Kopf), die Kopfschrift oder Weiß bzw. Dunkel
  const focusOn = stops.length ? stops : isHexColor(headerSurface) ? [headerSurface] : [];
  const focusCandidates = [headerDark ? WHITE : headerLight ? fgHex : resolve('--coe-accent'), fgHex, WHITE, DARK_TEXT].filter(c => isHexColor(c));
  vars['--coe-header-focus'] = focusOn.length
    ? focusCandidates.filter(c => worstContrast(c, focusOn) >= 3)[0]
      || focusCandidates.reduce((best, c) => (worstContrast(c, focusOn) > worstContrast(best, focusOn) ? c : best))
    : focusCandidates[0];
  const fixedHeight = workspace !== 'theme' || d.headerStyle === 'chrome';
  vars['--coe-header-h'] = fixedHeight ? `${HEADER_H[d.headerSize]}px` : 'auto';
  vars['--coe-header-pad'] = fixedHeight ? '0 12px 0 20px' : d.headerSize === 'compact' ? '10px 16px' : d.headerSize === 'banner' ? '26px 24px' : '16px 20px';
  vars['--coe-title-size'] = d.headerSize === 'banner' ? '20px' : d.headerSize === 'compact' ? '14px' : '15px';
  vars['--coe-title-line'] = d.headerSize === 'banner' ? '26px' : '18px';
  // Motiv in eigener Kopf-Zelle (nur Stil „Rahmen“; „Verlauf mit Muster“ zeichnet es in den Hintergrund)
  if (d.headerStyle === 'chrome' && d.headerPattern !== 'none' && ['trackplan', 'network', 'dots'].indexOf(d.headerPattern) >= 0) {
    vars['--coe-header-motif'] = motifImage(d.headerPattern, HEADER_H[d.headerSize], headerDark ? WHITE : mix('#23262f', luminance(chrome) < 0.18 ? chrome : mix(chrome, BLACK, 0.75), 0.4));
    vars['--coe-motif-opacity'] = String(d.motifStrength / 100);
    vars['--coe-motif-size'] = d.headerPattern === 'dots' ? '16px 16px' : 'auto 100%';
  } else {
    vars['--coe-header-motif'] = 'none';
    vars['--coe-motif-opacity'] = '0';
  }

  // Übersichts-Banner (alte Optik) bei farbigem Kopf in Kopffarben – mit lesbarer weißer Schrift
  if (workspace === 'theme' && d.headerStyle !== 'plain' && d.headerStyle !== 'transparent') {
    const start = d.headerStyle === 'accent' ? mix(accent, BLACK, 0.25) : c1;
    const mid = d.headerStyle === 'accent' ? accent : mix(c1, c2, 0.5);
    const end = d.headerStyle === 'accent' ? mix(accent, BLACK, 0.45) : c2;
    // (geprüft auf der hellsten Stelle: Verlauf mit Lichtschein und Chips)
    vars['--coe-hero-start'] = heroTone(start);
    vars['--coe-hero-mid'] = heroTone(mid);
    vars['--coe-hero-end'] = heroTone(end);
  }

  // ---- Navigation ----
  let nav: { bg: string; fg: string; fg2: string; hover: string; activeBg: string; activeFg: string; border: string; mark: string; focus: string };
  switch (d.navStyle) {
    case 'chrome':
      nav = {
        bg: 'var(--coe-chrome-nav)', fg: 'var(--coe-chrome-fg-2)', fg2: 'var(--coe-chrome-fg-3)', hover: 'var(--coe-chrome-hover)',
        activeBg: 'var(--coe-chrome-active)', activeFg: 'var(--coe-chrome-fg)', border: night ? 'rgba(255,255,255,0.08)' : 'rgba(0,0,0,0.2)',
        mark: 'var(--coe-signal)', focus: 'var(--coe-chrome-fg)'
      };
      break;
    case 'white':
      nav = {
        bg: 'var(--coe-bg)', fg: textVar, fg2: 'var(--coe-text-2)', hover: 'var(--coe-hover)', activeBg: 'var(--coe-selected)',
        activeFg: 'var(--coe-text)', border: 'var(--coe-border)', mark: 'var(--coe-signal-ws, var(--coe-accent))', focus: 'var(--coe-accent)'
      };
      break;
    case 'dark': {
      const base = d.headerStyle === 'gradient' || d.headerStyle === 'pattern' ? mix(c1, BLACK, 0.15) : '#1b1f24';
      const navBg = darkNavBg(isDarkColor(base) ? base : '#1b1f24', '#f3f4f6', 0.13);
      nav = {
        bg: navBg, fg: '#f3f4f6', fg2: approachContrast(mix('#f3f4f6', navBg, 0.28), '#f3f4f6', [navBg, mix(navBg, WHITE, 0.08)], 4.5),
        hover: 'rgba(255,255,255,0.08)', activeBg: 'rgba(255,255,255,0.13)', activeFg: '#ffffff', border: 'rgba(255,255,255,0.08)',
        mark: ensureContrast(night ? mix(d.brand, WHITE, 0.3) : d.brand, navBg, 3), focus: '#ffffff'
      };
      break;
    }
    case 'accent': {
      const navBg = darkNavBg(ensureContrast(mix(accent, BLACK, 0.3), WHITE, 4.5), WHITE, 0.18);
      nav = {
        bg: navBg, fg: '#ffffff', fg2: approachContrast(mix(WHITE, navBg, 0.22), WHITE, [navBg, mix(navBg, WHITE, 0.1)], 4.5),
        hover: 'rgba(255,255,255,0.1)', activeBg: 'rgba(255,255,255,0.18)', activeFg: '#ffffff', border: 'rgba(255,255,255,0.1)',
        mark: '#ffffff', focus: '#ffffff'
      };
      break;
    }
    case 'glass':
      nav = {
        bg: night ? 'rgba(255,255,255,0.05)' : rgba(mix(accent, WHITE, 0.9), 0.55), fg: textVar, fg2: 'var(--coe-text-2)',
        hover: night ? 'rgba(255,255,255,0.08)' : 'rgba(255,255,255,0.7)', activeBg: 'var(--coe-bg)', activeFg: textVar,
        border: night ? 'rgba(255,255,255,0.1)' : rgba(accent, 0.12), mark: 'var(--coe-accent)', focus: 'var(--coe-accent)'
      };
      break;
    case 'light':
    default:
      nav = {
        bg: 'var(--coe-surface)', fg: 'var(--coe-text-2)', fg2: 'var(--coe-text-3)', hover: 'var(--coe-hover)', activeBg: 'var(--coe-bg)',
        activeFg: textVar, border: 'var(--coe-border)', mark: workspace === 'theme' ? 'var(--coe-accent)' : 'var(--coe-signal-ws)', focus: 'var(--coe-accent)'
      };
  }
  vars['--coe-nav-bg'] = nav.bg;
  vars['--coe-nav-fg'] = nav.fg;
  vars['--coe-nav-fg-2'] = nav.fg2;
  vars['--coe-nav-hover'] = nav.hover;
  vars['--coe-nav-active-bg'] = nav.activeBg;
  vars['--coe-nav-active-fg'] = nav.activeFg;
  vars['--coe-nav-border'] = nav.border;
  vars['--coe-nav-mark'] = nav.mark;
  vars['--coe-nav-focus'] = nav.focus;

  // ---- Karten ----
  if (d.cardStyle === 'glass') {
    vars['--coe-card-bg'] = rgba(isHexColor(bg) ? bg : WHITE, night ? 0.72 : 0.78);
    vars['--coe-card-border'] = night ? 'rgba(255,255,255,0.12)' : 'rgba(255,255,255,0.65)';
    vars['--coe-card-elev'] = '0 8px 32px rgba(15, 23, 42, 0.16)';
    vars['--coe-card-blur'] = 'blur(14px) saturate(140%)';
  } else if (d.cardStyle === 'raised') {
    vars['--coe-card-bg'] = 'var(--coe-bg)';
    vars['--coe-card-border'] = night ? 'var(--coe-border-soft)' : 'transparent';
    vars['--coe-card-elev'] = night ? 'none' : '0 1px 2px rgba(17, 27, 66, 0.06), 0 6px 20px rgba(17, 27, 66, 0.08)';
    vars['--coe-card-blur'] = 'none';
  } else {
    vars['--coe-card-bg'] = 'var(--coe-bg)';
    vars['--coe-card-border'] = 'var(--coe-border)';
    vars['--coe-card-elev'] = night ? 'none' : '0 1px 2px rgba(17, 27, 66, 0.05)';
    vars['--coe-card-blur'] = 'none';
  }
  vars['--coe-panel-bg'] = d.cardStyle === 'glass' ? rgba(isHexColor(bg) ? bg : WHITE, night ? 0.8 : 0.86) : 'var(--coe-bg)';

  // ---- Logo ----
  // ÖBB-Wortmarke nur in Weiß oder ÖBB-Rot – nie in einer frei gewählten Farbe
  const surface = isHexColor(headerSurface) ? headerSurface : (headerDark ? '#1f2937' : WHITE);
  let wordColor = WHITE;
  let wordPlate = false;
  if (contrast(WHITE, surface) >= 3 && (headerDark || d.headerStyle === 'chrome' || d.headerStyle === 'accent')) {
    wordColor = WHITE;
  } else if (contrast(OEBB_RED, surface) >= 3) {
    wordColor = OEBB_RED;
  } else {
    wordColor = OEBB_RED;
    wordPlate = true;
  }
  // eigenes Logo: weiße Fläche auf Wunsch oder automatisch auf dunklem Kopf
  const plate = d.logoPlate === 'light' || (d.logoPlate === 'auto' && headerDark);
  return {
    vars,
    workspace,
    headerDark,
    headerLight,
    backdrop,
    wordmark: { color: wordColor, plate: wordPlate, height: WORDMARK_H[d.headerSize] },
    logoPlate: plate,
    logoHeight: Math.min(LOGO_HEIGHT[d.logoSize], fixedHeight ? HEADER_H[d.headerSize] - 16 : LOGO_HEIGHT[d.logoSize]),
    contrast: checks,
    fluent
  };
}

/** Akademische Grade und Anreden, die nie Vornamen sind (ohne Punkt, Groß-/Kleinschreibung egal) – in österreichischen Anzeigenamen häufig */
const NAME_TITLES = [
  'dr', 'ddr', 'mag', 'mmag', 'dipl', 'prof', 'univ', 'dkfm', 'bakk', 'msc', 'bsc', 'mba', 'phd', 'llm', 'llb', 'meng', 'beng',
  'hr', 'kr', 'ökr', 'oekr', 'herr', 'frau'
];
/** Grade, die zugleich Vornamen sind („Di“, „Ing“, „Mas“): ohne Punkt nur in Großschreibung („DI“) oder an Titelstelle (siehe nameTokens) */
const NAME_DEGREES = ['di', 'ddi', 'ing', 'mas'];
/** Fakultäts-Zusätze, die zugleich Vornamen sind („Phil“, „Nat“, „Med“): ohne Punkt nur direkt nach einem anderen Titel („Dr phil“) */
const NAME_FACULTIES = ['med', 'vet', 'rer', 'nat', 'phil', 'techn', 'jur'];

/** Titel aus mehreren Teilen ohne Punkt („Dipl-Ing“): alle Teile Titel, mindestens einer eindeutig */
function compoundTitle(lower: string): boolean {
  const parts = lower.split('-');
  return parts.length > 1 && parts.every(x => NAME_TITLES.indexOf(x) >= 0 || NAME_DEGREES.indexOf(x) >= 0 || NAME_FACULTIES.indexOf(x) >= 0)
    && parts.some(x => NAME_TITLES.indexOf(x) >= 0);
}

/**
 * Wörter eines Namensteils ohne Titel und Zusätze: Abkürzungen mit Punkt („Dr.“, „Dipl.-Ing.“, „Mag.a“), eindeutige Titel ohne Punkt
 * („MSc“, „Herr“) und Klammern („(extern)“) fallen weg. Kurzformen, die auch Vornamen sind, nur an Titelstelle (vor dem ersten Namen):
 * Grade („Di“, „Ing“, „Mas“) in Großschreibung („DI“), nach einem anderen Titel oder vor mindestens zwei weiteren Namen
 * („Ing Max Mustermann“); Fakultäts-Zusätze („Phil“, „Nat“, „Med“) nur nach einem anderen Titel („Dr phil Eva Berger“) – so bleiben
 * „Phil Meyer“, „Di Wang“, „Nat Schwarz“ Vornamen. givenOnly: der Teil enthält nur Vornamen (nach dem Komma in „Nachname, Vorname“) –
 * dann genügt ein weiterer Name („Huber, Ing Anna“ → „Anna“). titled: vor dem ersten Namen stand ein Titel.
 * Steht ein Initial („J.“) vor dem ersten Namen, ist der Vorname unsicher – dann leer.
 */
function nameTokens(part: string, givenOnly?: boolean): { names: string[]; titled: boolean } {
  const words = part.replace(/\([^)]*\)|\[[^\]]*\]/g, ' ').split(/[\s,;]+/).filter(w => !!w);
  const fixed = (w: string): boolean => w.indexOf('.') >= 0 || NAME_TITLES.indexOf(w.toLowerCase()) >= 0 || compoundTitle(w.toLowerCase());
  const names: string[] = [];
  let initialFirst = false;
  let titled = false;
  let prevTitle = false;
  words.forEach((w, i) => {
    const lower = w.toLowerCase();
    const initial = /^[^.]\.$/.test(w);
    if (initial && !names.length) {
      initialFirst = true;
    }
    const titlePos = !names.length;
    const namesAfter = words.slice(i + 1).filter(x => !fixed(x)).length;
    const degree = NAME_DEGREES.indexOf(lower) >= 0
      && ((w.length > 1 && w === w.toUpperCase()) || (titlePos && (prevTitle || namesAfter >= (givenOnly ? 1 : 2))));
    const faculty = NAME_FACULTIES.indexOf(lower) >= 0 && titlePos && prevTitle;
    if (initial || fixed(w) || degree || faculty) {
      titled = titled || titlePos;
      prevTitle = true;
      return;
    }
    prevTitle = false;
    names.push(w);
  });
  return { names: initialFirst ? [] : names, titled };
}

/** Sieht wie ein Vorname aus: nur Buchstaben (jede Schrift mit Groß-/Kleinschreibung: é, Ș, Ж …), Bindestrich, Apostroph, Akzentzeichen */
function plausibleName(t: string): boolean {
  let letter = false;
  for (let i = 0; i < t.length; i++) {
    const ch = t.charAt(i);
    const code = t.charCodeAt(i);
    if (ch.toLowerCase() !== ch.toUpperCase()) {
      letter = true;
    } else if ("'’-".indexOf(ch) < 0 && !(code >= 0x300 && code <= 0x36f)) {
      return false;
    }
  }
  return letter;
}

/**
 * Erster Name in normaler Schreibweise, der wie ein Vorname aussieht (Buchstaben inkl. Umlaute und Akzente, Bindestrich, Apostroph);
 * Wörter in Großbuchstaben gelten als Nachname („HUBER Anna“ → „Anna“). Sonst ''.
 */
function givenName(tokens: string[]): string {
  const caps = (t: string): boolean => t.length > 1 && t === t.toUpperCase() && t !== t.toLowerCase();
  const t = tokens.filter(x => !caps(x))[0];
  return t && plausibleName(t) ? t : '';
}

/** Nachgestellter Grad nach dem Komma („BA“, „MA“, „BEd“, „MEd“): kurz und ganz in Großbuchstaben oder mit Großbuchstaben im Wort */
function postNominal(t: string): boolean {
  return t.length > 1 && t !== t.toLowerCase() && ((t.length <= 4 && t === t.toUpperCase()) || (t.length <= 5 && t.substr(1) !== t.substr(1).toLowerCase()));
}

/**
 * Vorname aus dem Anzeigenamen („Vorname Nachname“, „Nachname, Vorname“, mit Titeln wie „Dr.“, „Mag.“, „DI“, „Ing.“, „Prof.“).
 * Ohne sicheren Vornamen '' – die Begrüßung lautet dann ohne Namen („Servus!“) statt „Servus, Dr.!“ oder mit dem Nachnamen.
 * „Nachname Vorname“ ohne Komma und ohne Großschreibung ist ohne weitere Abfrage nicht erkennbar – dann das erste Namenswort.
 */
export function firstNameOf(displayName: string | undefined): string {
  const raw = (displayName || '').trim();
  // einheitlich zusammengesetzte Zeichen („é“ als ein Zeichen statt „e“ + Akzent)
  const n = typeof raw.normalize === 'function' ? raw.normalize('NFC') : raw;
  if (!n) {
    return '';
  }
  const comma = n.indexOf(',');
  if (comma < 0) {
    const t = nameTokens(n);
    // nach einem Titel nur ein Wort („Dr. Müller“, „Herr Meyer“): das ist der Nachname – Begrüßung ohne Namen
    return t.titled && t.names.length < 2 ? '' : givenName(t.names);
  }
  // „Nachname, Vorname“ – oder „Vorname Nachname, Grad“ (nach dem Komma nur Titel und Grade wie „BSc“, „BEd“, „MA“: nie der Vorname).
  // Grade nach dem Komma nur, wenn davor Vor- und Nachname stehen – sonst ist „Smith, JoAnn“ ein Vorname.
  const before = nameTokens(n.substr(0, comma)).names;
  const after = nameTokens(n.substr(comma + 1), true).names;
  if (after.length && !(before.length >= 2 && after.every(postNominal))) {
    return givenName(after);
  }
  return before.length >= 2 ? givenName(before) : '';
}

/** Begrüßung mit Vorname; ohne Vorname wird der Platzhalter samt Komma entfernt („Servus!“) */
export function greetingFor(template: string, firstName: string): string {
  return template
    .replace(/\{vorname\}/gi, firstName)
    .replace(/,\s*([!.?])/g, '$1')
    .replace(/\s+([!.?,])/g, '$1')
    .replace(/\s{2,}/g, ' ')
    .trim();
}
