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
 * Dunkelt bzw. hellt eine Farbe schrittweise, bis sie auf dem Hintergrund das Mindestverhältnis erreicht –
 * z. B. eine helle Wunschfarbe als Linkfarbe auf Weiß.
 * Richtung: auf der Seite des Hintergrunds bleiben, auf der die Farbe schon liegt (hellere Farbe wird heller, dunklere dunkler);
 * reicht dort selbst Weiß bzw. Schwarz nicht (mittlere Hintergründe), geht es zur anderen Seite, wenn diese mehr Kontrast erlaubt.
 */
export function ensureContrast(fg: string, bg: string, min: number = 4.5): string {
  if (!isHexColor(fg) || !isHexColor(bg) || contrast(fg, bg) >= min) {
    return fg;
  }
  const lighter = luminance(fg) >= luminance(bg);
  const same = lighter ? WHITE : BLACK;
  const other = lighter ? BLACK : WHITE;
  const towards = contrast(same, bg) >= min || contrast(same, bg) >= contrast(other, bg) ? same : other;
  let c = fg;
  for (let i = 0; i < 40 && contrast(c, bg) < min; i++) {
    c = mix(c, towards, 0.08);
  }
  // nicht erreicht: das Äußerste in dieser Richtung (reines Weiß bzw. Schwarz)
  return contrast(c, bg) >= min ? c : towards;
}

/** Kleinstes Kontrastverhältnis einer Farbe auf mehreren Flächen (ungültige Flächen zählen nicht) */
export function worstContrast(fg: string, backgrounds: string[]): number {
  const bgs = backgrounds.filter(b => isHexColor(b));
  return isHexColor(fg) ? bgs.reduce((m, b) => Math.min(m, contrast(fg, b)), 21) : 21;
}

/**
 * Gedämpfte Schrift (z. B. Unterzeile, Gruppentitel): startet bei „fg“ und rückt schrittweise zur Hauptschrift „target“,
 * bis sie auf allen Flächen das Mindestverhältnis erreicht – höchstens bis zur Hauptschrift selbst.
 * Bleibt so immer auf derselben Seite wie die Hauptschrift (nie dunkle Unterzeile unter weißem Titel).
 */
export function approachContrast(fg: string, target: string, backgrounds: string[], min: number = 4.5): string {
  if (!isHexColor(fg) || !isHexColor(target)) {
    return fg;
  }
  let c = fg;
  for (let i = 0; i < 40 && worstContrast(c, backgrounds) < min; i++) {
    c = mix(c, target, 0.1);
  }
  return worstContrast(c, backgrounds) >= min ? c : target;
}

/** Eine Farbe gegen mehrere Hintergründe absichern (nacheinander) */
export function ensureAll(fg: string, backgrounds: string[], min: number): string {
  let c = fg;
  for (let round = 0; round < 3; round++) {
    backgrounds.forEach(b => { c = ensureContrast(c, b, min); });
  }
  return c;
}
