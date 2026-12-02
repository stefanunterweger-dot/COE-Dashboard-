import * as React from 'react';

/**
 * Avatar-Farben aus der Design-Palette (--coe-av-1..8-fg/-bg, in jeder Arbeitsfläche gesetzt, Kontrast ≥ 4,5 : 1).
 * Ersetzt hashColor() (weiße Schrift auf wechselnden Farben war teils unter 3 : 1).
 * Die Rückfallwerte sind die hellen Paare – falls die Variablen in einer Ebene außerhalb des Cockpits fehlen.
 */
const FALLBACK: [string, string][] = [
  ['#2B3768', '#E6E9F3'], ['#0F5E5A', '#DCF1ED'], ['#6B2F6B', '#F3E6F3'], ['#7A4A00', '#FCEFD3'],
  ['#2F5D1E', '#E5F1DD'], ['#3D4A5C', '#E7EBF0'], ['#8A2335', '#FBE6EA'], ['#1D4F91', '#E3EDF9']
];

/** Stabile Palettenstelle 1..8 für einen Namen (gleicher Name = gleiche Farbe, auch im Detailbereich). */
export function avatarTone(name: string): number {
  const text = (name || '').trim().toLowerCase();
  let h = 0;
  for (let i = 0; i < text.length; i++) {
    h = (h * 31 + text.charCodeAt(i)) | 0;
  }
  return (Math.abs(h) % FALLBACK.length) + 1;
}

/** Inline-Stil für Avatar-Kreise und -Kacheln: Schrift- und Flächenfarbe aus der Palette. */
export function avatarStyle(name: string): React.CSSProperties {
  const n = avatarTone(name);
  const [fg, bg] = FALLBACK[n - 1];
  return { color: `var(--coe-av-${n}-fg, ${fg})`, background: `var(--coe-av-${n}-bg, ${bg})` };
}
