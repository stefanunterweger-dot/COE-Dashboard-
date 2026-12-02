/**
 * Farb-Hilfen für das Design: Mischen, Helligkeit und Kontrast nach WCAG 2.x.
 * Alle Farben aus den Webpart-Einstellungen laufen hier durch – Text auf Farbe wird automatisch lesbar gewählt.
 */

export const WHITE = '#ffffff';
export const BLACK = '#000000';

export function isHexColor(c: unknown): c is string {
  return typeof c === 'string' && /^#[0-9a-f]{6}$/i.test(c.trim());
}

function rgb(hex: string): [number, number, number] {
  const n = parseInt(hex.replace('#', ''), 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function toHex(r: number, g: number, b: number): string {
  const c = (v: number): string => {
    const x = Math.max(0, Math.min(255, Math.round(v)));
    return (x < 16 ? '0' : '') + x.toString(16);
  };
  return `#${c(r)}${c(g)}${c(b)}`;
}

/** Mischt zwei Farben (amount 0 = a, 1 = b); ungültige Eingaben liefern a unverändert */
export function mix(a: string, b: string, amount: number): string {
  if (!isHexColor(a) || !isHexColor(b)) {
    return a;
  }
  const t = Math.max(0, Math.min(1, amount));
  const x = rgb(a);
  const y = rgb(b);
  return toHex(x[0] + (y[0] - x[0]) * t, x[1] + (y[1] - x[1]) * t, x[2] + (y[2] - x[2]) * t);
}

export function rgba(c: string, alpha: number): string {
  if (!isHexColor(c)) {
    return c;
  }
  const [r, g, b] = rgb(c);
  return `rgba(${r}, ${g}, ${b}, ${Math.max(0, Math.min(1, alpha))})`;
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

/** Kontrastverhältnis (1 … 21) */
export function contrast(a: string, b: string): number {
  const la = luminance(a);
  const lb = luminance(b);
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}

/** Weiß oder dunkler Text – je nachdem, was auf der Fläche den besseren Kontrast hat */
export function readableOn(background: string, dark: string = '#161b2c', light: string = WHITE): string {
  return contrast(background, light) >= contrast(background, dark) ? light : dark;
}

/** Dunkle Fläche? (weiße Schrift lesbarer als dunkle) */
export function isDarkColor(c: string): boolean {
  return readableOn(c) === WHITE;
}

/**
 * Dunkelt (bzw. hellt) eine Farbe schrittweise ab, bis sie auf dem Hintergrund das Mindestverhältnis erreicht –
 * z. B. eine helle Wunschfarbe als Linkfarbe auf Weiß.
 */
export function ensureContrast(fg: string, bg: string, min: number = 4.5): string {
  if (!isHexColor(fg) || !isHexColor(bg)) {
    return fg;
  }
  let c = fg;
  const towards = luminance(bg) > 0.4 ? BLACK : WHITE;
  for (let i = 0; i < 30 && contrast(c, bg) < min; i++) {
    c = mix(c, towards, 0.08);
  }
  return c;
}

/** Eine Farbe gegen mehrere Hintergründe absichern (nacheinander) */
export function ensureAll(fg: string, backgrounds: string[], min: number): string {
  let c = fg;
  for (let round = 0; round < 3; round++) {
    backgrounds.forEach(b => { c = ensureContrast(c, b, min); });
  }
  return c;
}
