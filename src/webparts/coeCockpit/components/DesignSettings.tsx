import * as React from 'react';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { Toggle } from '@fluentui/react/lib/Toggle';
import { Slider } from '@fluentui/react/lib/Slider';
import { ActionButton, DefaultButton, IconButton } from '@fluentui/react/lib/Button';
import { Callout, DirectionalHint } from '@fluentui/react/lib/Callout';
import { ColorPicker } from '@fluentui/react/lib/ColorPicker';
import { TextField } from '@fluentui/react/lib/TextField';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { Icon } from '@fluentui/react/lib/Icon';
import { getId } from '@fluentui/react/lib/Utilities';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import styles from './CoeCockpit.module.scss';
import {
  applyPreset, COLOR_SWATCHES, Corners, Density, DESIGN_PRESETS, FONTS, greetingFor, IContrastCheck, IDesignPreset, IDesignSettings,
  isHexColor, luminance, motifImage, normalizeDesign, PatternKey, PATTERNS, presetDensity, radius, safeImageUrl
} from '../models/design';
import { buildDesignTheme, IDesignTheme } from './themeVars';
import { OebbLogo } from './OebbLogo';
import { StatusShape } from './StatusShape';
import { IAssetImage, MAX_IMAGE_BYTES } from '../services/AssetService';

/**
 * Bereich „Design“ der Webpart-Einstellungen.
 * Aufbau: Vorlage → Farben & Kontrast → Kopfbereich → Navigation & Tabellen → Form & Schrift → Erweitert (eingeklappt).
 * Jede Änderung ist sofort im Cockpit hinter dem Bereich sichtbar. „Angepasst“ wird nicht gespeichert, sondern berechnet:
 * das Design wird mit seiner Vorlage verglichen – derselbe Wert erneut gewählt (oder zurückgestellt) zählt nicht als Änderung.
 */

/** Änderung aus dem Bereich „Design“: Design und die Webpart-Eigenschaften Zeilenhöhe und Kennzahlen */
export interface IDesignChange {
  design?: IDesignSettings;
  density?: Density;
  showKpis?: boolean;
}

export interface IDesignSettingsProps {
  design: IDesignSettings;
  /** Zeilenhöhe der Tabellen (Webpart-Eigenschaft, gilt für alle Besucher) */
  density: Density;
  /** Kennzahlen über den Tabellen anzeigen (Webpart-Eigenschaft) */
  showKpis: boolean;
  /** Akzentfarbe des SharePoint-Themes (wenn keine eigene Bedienfarbe gewählt ist) */
  themeAccent: string;
  /** SharePoint-Theme der Seite (genaue Vorschau der Vorlagen); ohne Angabe wird es aus den Cockpit-Farben abgeleitet */
  siteTheme?: IReadonlyTheme;
  /** CSS-Variablen des Cockpits (aktueller Stand, für die Ableitung ohne siteTheme) */
  liveVars?: React.CSSProperties;
  /** Titel und Untertitel des Cockpits (Vorschau des Kopfbereichs) */
  title?: string;
  subtitle?: string;
  onChange: (change: IDesignChange) => void;
  onUploadImage?: (kind: string, file: File) => Promise<string>;
  onListImages?: () => Promise<IAssetImage[]>;
}

const HEADER_H: { [k: string]: number } = { compact: 44, normal: 56, banner: 80 };
/** Alle Design-Werte außer der Vorlage (Vergleich „angepasst“) */
const DESIGN_KEYS = Object.keys(normalizeDesign(undefined)).filter(k => k !== 'preset') as (keyof IDesignSettings)[];
const MAIN_PRESETS = DESIGN_PRESETS.filter(p => !p.legacy);
const LEGACY_PRESETS = DESIGN_PRESETS.filter(p => !!p.legacy);

function presetOf(key: string): IDesignPreset | undefined {
  return DESIGN_PRESETS.filter(p => p.key === key)[0];
}

/** Bezeichnungen der Design-Werte (Anzeige „angepasst: …“) */
const FIELD_LABELS: { [k: string]: string } = {
  brand: 'Markenfarbe', accent: 'Bedienfarbe', headerStyle: 'Kopf-Stil', headerColor1: 'Rahmenfarbe', headerColor2: 'Farbe rechts',
  headerPattern: 'Motiv', motifStrength: 'Motiv-Stärke', headerImage: 'Kopfbild', headerOverlay: 'Abdunkeln', headerSize: 'Kopfhöhe',
  accentLine: 'Signallinie', logo: 'Logo', logoUrl: 'Logo', logoSize: 'Logogröße', logoPlate: 'Logo-Fläche', greeting: 'Begrüßung',
  navStyle: 'Seitenleiste', workspace: 'Arbeitsfläche', statusStyle: 'Statusfarben', zebra: 'Zebrastreifen', kpiLayout: 'Kennzahlen',
  overviewHero: 'Übersicht', navHints: 'Hinweis-Punkte', navCollapsible: 'Einklappbare Seitenleiste', navAccordion: 'Akkordeon-Navigation', pageBackground: 'Seitenhintergrund',
  pageColor: 'Grundfarbe', pagePattern: 'Muster', pageImage: 'Hintergrundbild', pageOverlay: 'Abdunkeln', cardStyle: 'Karten', corners: 'Ecken',
  font: 'Schrift'
};

function diffKeys(d: IDesignSettings, key: string): (keyof IDesignSettings)[] {
  const ref = applyPreset(d, key);
  return DESIGN_KEYS.filter(k => ref[k] !== d[k]);
}

function sameDesign(a: IDesignSettings, b: IDesignSettings): boolean {
  return a.preset === b.preset && DESIGN_KEYS.every(k => a[k] === b[k]);
}

export interface IDesignStatus {
  /** Vorlage, auf der das Design beruht (bei älteren „angepasst“-Einstellungen die ähnlichste) */
  preset?: IDesignPreset;
  customized: boolean;
  /** geänderte Bereiche (z. B. „Zeilenhöhe“, „Schrift“) */
  changes: string[];
  /** z. B. „ÖBB Leitstand · angepasst“ */
  label: string;
}

/** Vorlage und Stand „angepasst“ – berechnet durch Vergleich mit der Vorlage (inkl. Zeilenhöhe der Vorlage) */
export function designStatus(d: IDesignSettings, density?: Density): IDesignStatus {
  let preset = presetOf(d.preset);
  let keys: (keyof IDesignSettings)[] = [];
  if (preset) {
    keys = diffKeys(d, preset.key);
  } else {
    // ältere Einstellung „angepasst“ ohne gemerkte Vorlage: die ähnlichste Vorlage
    let best = Number.MAX_VALUE;
    DESIGN_PRESETS.forEach(p => {
      const k = diffKeys(d, p.key);
      if (k.length < best) {
        best = k.length;
        keys = k;
        preset = p;
      }
    });
  }
  const changes: string[] = [];
  keys.forEach(k => {
    const l = FIELD_LABELS[k] || String(k);
    if (changes.indexOf(l) < 0) {
      changes.push(l);
    }
  });
  if (preset && preset.density && density && preset.density !== density) {
    changes.push('Zeilenhöhe');
  }
  const customized = changes.length > 0 || !presetOf(d.preset);
  return { preset, customized, changes, label: `${preset ? preset.name : 'Eigenes Design'}${customized ? ' · angepasst' : ''}` };
}

/** Ersatz-Theme, wenn das SharePoint-Theme nicht übergeben wurde (Standardfarben mit der Akzentfarbe der Website) */
function fallbackTheme(accent: string, inverted: boolean): IReadonlyTheme {
  return { palette: { themePrimary: accent }, semanticColors: {}, isInverted: inverted } as unknown as IReadonlyTheme;
}

/** Dunkler SharePoint-Abschnitt? Aus den aktuellen Cockpit-Farben abgeleitet (bei „Nacht“ ohne Bedeutung) */
function inferInverted(d: IDesignSettings, vars: { [k: string]: string }): boolean {
  const bg = vars['--coe-bg'];
  return d.workspace !== 'dark' && isHexColor(bg) && luminance(bg) < 0.2;
}

function fmtRatio(n: number): string {
  return `${n.toFixed(1).replace('.', ',')} : 1`;
}

function normHex(v: string): string {
  let s = (v || '').trim().toLowerCase();
  if (s && s.charAt(0) !== '#') {
    s = `#${s}`;
  }
  if (/^#[0-9a-f]{3}$/.test(s)) {
    s = `#${s.charAt(1)}${s.charAt(1)}${s.charAt(2)}${s.charAt(2)}${s.charAt(3)}${s.charAt(3)}`;
  }
  return s;
}

function useStableId(prefix: string): string {
  return React.useState(() => getId(prefix))[0];
}

// ---------------------------------------------------------------------------------------------------------------
// Radiogruppen mit Pfeiltasten (roving tabindex): nur die gewählte Option ist per Tab erreichbar,
// Pfeil links/rechts/oben/unten, Pos1 und Ende wechseln Fokus und Auswahl.
// ---------------------------------------------------------------------------------------------------------------
interface IRovingItem {
  ref: (el: HTMLElement | null) => void;
  tabIndex: number;
  onKeyDown: (e: React.KeyboardEvent<HTMLElement>) => void;
}

function useRoving<T>(keys: T[], selected: T, onSelect: (k: T) => void): (i: number) => IRovingItem {
  const refs = React.useRef<(HTMLElement | null)[]>([]);
  const sel = keys.indexOf(selected);
  const tabIdx = sel >= 0 ? sel : 0;
  return (i: number): IRovingItem => ({
    ref: el => { refs.current[i] = el; },
    tabIndex: i === tabIdx ? 0 : -1,
    onKeyDown: e => {
      const n = keys.length;
      let j = -1;
      switch (e.key) {
        case 'ArrowRight':
        case 'ArrowDown':
          j = (i + 1) % n;
          break;
        case 'ArrowLeft':
        case 'ArrowUp':
          j = (i - 1 + n) % n;
          break;
        case 'Home':
          j = 0;
          break;
        case 'End':
          j = n - 1;
          break;
        default:
          return;
      }
      e.preventDefault();
      const el = refs.current[j];
      if (el) {
        el.focus();
      }
      onSelect(keys[j]);
    }
  });
}

interface ISegOption<T extends string> {
  key: T;
  text: string;
  /** kleiner Wert neben dem Text (z. B. „44“) */
  sub?: string;
  icon?: string;
  /** eigenes Symbol vor dem Text */
  glyph?: React.ReactNode;
  /** nur zeigen, wenn gewählt (ältere Werte) */
  hidden?: boolean;
}

/** Segment-Auswahl (Radiogruppe) – „Label“ plus kleiner Wert; wrap = einzelne Schaltflächen mit Umbruch */
function Seg<T extends string>(p: {
  label: string; value: T; options: ISegOption<T>[]; onChange: (v: T) => void; hint?: React.ReactNode; wrap?: boolean; className?: string;
}): JSX.Element {
  const id = useStableId('dsseg');
  const visible = p.options.filter(o => !o.hidden || o.key === p.value);
  const item = useRoving(visible.map(o => o.key), p.value, p.onChange);
  return (
    <div className={`${styles.dsField} ${p.className || ''}`}>
      <div className={styles.dsLabel} id={id}>{p.label}</div>
      <div role="radiogroup" aria-labelledby={id} className={p.wrap ? styles.dsSegWrap : styles.dsSeg}>
        {visible.map((o, i) => {
          const on = o.key === p.value;
          return (
            <button
              key={o.key}
              type="button"
              role="radio"
              aria-checked={on}
              className={`${styles.dsSegOpt} ${on ? styles.dsSegOn : ''}`}
              onClick={() => p.onChange(o.key)}
              {...item(i)}
            >
              {o.glyph}
              {o.icon && <Icon iconName={o.icon} />}
              <span>{o.text}</span>
              {o.sub && <span className={styles.dsSegSub}>{o.sub}</span>}
            </button>
          );
        })}
      </div>
      {p.hint && <div className={styles.dsHint}>{p.hint}</div>}
    </div>
  );
}

/** Zeile mit Text links und Schalter rechts */
const ToggleRow: React.FC<{ label: string; description?: React.ReactNode; checked: boolean; onChange: (v: boolean) => void }> = p => {
  const id = useStableId('dstg');
  return (
    <div className={styles.setRow}>
      <div className={styles.setRowText}>
        <div className={styles.setRowLabel}>{p.label}</div>
        {p.description && <div className={styles.setRowDesc} id={id}>{p.description}</div>}
      </div>
      <div className={styles.setRowControl}>
        <Toggle checked={p.checked} ariaLabel={p.label} aria-describedby={p.description ? id : undefined} onChange={(_e, c) => p.onChange(!!c)} />
      </div>
    </div>
  );
};

/** Schieberegler, der erst beim Loslassen übernimmt (das Cockpit dahinter wird nicht bei jedem Schritt neu gezeichnet) */
const LazySlider: React.FC<{ label: string; min: number; max: number; step: number; value: number; onLive?: (v: number | undefined) => void; onCommit: (v: number) => void; className?: string }> = p => {
  const [draft, setDraft] = React.useState<number | undefined>(undefined);
  const commit = (v: number): void => {
    setDraft(undefined);
    if (p.onLive) {
      p.onLive(undefined);
    }
    if (v !== p.value) {
      p.onCommit(v);
    }
  };
  return (
    <Slider
      className={p.className}
      label={p.label}
      min={p.min}
      max={p.max}
      step={p.step}
      value={draft !== undefined ? draft : p.value}
      valueFormat={x => `${x} %`}
      onChange={x => { setDraft(x); if (p.onLive) { p.onLive(x); } }}
      onChanged={(_e, x) => commit(x)}
    />
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Farbe: großes Farbfeld + Hex-Wert + Vorschläge + „Eigene …“ (Farbfelder und Farbwähler)
// ---------------------------------------------------------------------------------------------------------------
const ColorRow: React.FC<{
  label: string; hint?: React.ReactNode; value: string; onChange: (c: string) => void; suggestions: { color: string; name: string }[];
  /** Option „Farbe des SharePoint-Themes“ (Wert '') */
  themeOption?: { label: string; color: string };
}> = p => {
  const id = useStableId('dscol');
  const [open, setOpen] = React.useState(false);
  const [draft, setDraft] = React.useState(p.value || '#1f57c9');
  const [hex, setHex] = React.useState(p.value);
  React.useEffect(() => setHex(p.value), [p.value]);
  const bigRef = React.useRef<HTMLButtonElement>(null);
  const effective = p.value || (p.themeOption ? p.themeOption.color : '');
  const keys = (p.themeOption ? [''] : []).concat(p.suggestions.map(s => s.color));
  const item = useRoving(keys, p.value, c => p.onChange(c));
  const hexNorm = normHex(hex);
  const hexError = hex && !isHexColor(hexNorm) ? 'Bitte eine Farbe im Format #RRGGBB eintragen.' : '';
  const commitHex = (): void => {
    if (!hex.trim()) {
      if (p.themeOption && p.value) {
        p.onChange('');
      } else {
        setHex(p.value);
      }
      return;
    }
    if (isHexColor(hexNorm) && hexNorm !== p.value) {
      p.onChange(hexNorm);
    }
  };
  const openPicker = (): void => {
    setDraft(isHexColor(effective) ? effective : '#1f57c9');
    setOpen(true);
  };
  return (
    <div className={styles.dsColor}>
      <div className={styles.dsColorHead}>
        <span className={styles.dsLabel} id={id}>{p.label}</span>
        {p.hint && <span className={styles.dsColorHint}>{p.hint}</span>}
      </div>
      <div className={styles.dsColorCtl}>
        <button
          ref={bigRef}
          type="button"
          className={styles.dsColorBig}
          style={{ background: effective || 'transparent' }}
          aria-label={`${p.label}: ${p.value ? p.value : p.themeOption ? p.themeOption.label : 'keine'} – andere Farbe wählen`}
          aria-haspopup="dialog"
          aria-expanded={open}
          title="Andere Farbe wählen"
          onClick={openPicker}
        />
        <TextField
          className={styles.dsHex}
          value={hex}
          placeholder={p.themeOption ? p.themeOption.color : '#rrggbb'}
          ariaLabel={`${p.label} als Hex-Wert`}
          invalid={!!hexError}
          aria-describedby={hexError ? `${id}-err` : undefined}
          spellCheck={false}
          maxLength={7}
          styles={hexError ? { fieldGroup: { borderColor: 'var(--coe-danger)' } } : undefined}
          onChange={(_e, v) => setHex(v || '')}
          onBlur={commitHex}
          onKeyDown={e => { if (e.key === 'Enter') { commitHex(); } }}
        />
        <div className={styles.dsSugg} role="radiogroup" aria-label={`${p.label}: Vorschläge`}>
          {keys.map((k, i) => {
            const s = p.suggestions.filter(x => x.color === k)[0];
            const name = k === '' && p.themeOption ? p.themeOption.label : s ? s.name : k;
            const on = p.value === k;
            return (
              <button
                key={k || 'theme'}
                type="button"
                role="radio"
                aria-checked={on}
                aria-label={name}
                title={k ? `${name} (${k})` : name}
                className={`${styles.dsSwatchSm} ${on ? styles.dsSwatchSmOn : ''} ${k === '' ? styles.dsSwatchSmTheme : ''}`}
                style={{ background: k || (p.themeOption ? p.themeOption.color : undefined) }}
                onClick={() => p.onChange(k)}
                {...item(i)}
              >
                {k === '' && <Icon iconName="Home" />}
              </button>
            );
          })}
        </div>
        <button
          type="button"
          className={`${styles.dsSwatchSm} ${styles.dsSwatchMore} ${p.value && keys.indexOf(p.value) < 0 ? styles.dsSwatchSmOn : ''}`}
          title="Eigene Farbe …"
          aria-label={`${p.label}: eigene Farbe wählen`}
          aria-haspopup="dialog"
          onClick={openPicker}
        >
          <Icon iconName="Add" />
        </button>
      </div>
      {hexError && <div id={`${id}-err`} className={styles.dsError} role="alert">{hexError}</div>}
      {open && (
        <Callout
          target={bigRef.current}
          role="dialog"
          ariaLabel={`${p.label} wählen`}
          onDismiss={() => setOpen(false)}
          directionalHint={DirectionalHint.bottomLeftEdge}
          setInitialFocus={true}
        >
          <div className={`${styles.dsPicker} ${styles.dsPickerX}`}>
            <div className={styles.dsPickerSwatches} role="group" aria-label="Farbfelder">
              {COLOR_SWATCHES.map(s => (
                <button
                  key={s.color}
                  type="button"
                  aria-label={s.name}
                  aria-pressed={draft === s.color}
                  title={`${s.name} (${s.color})`}
                  className={`${styles.dsSwatchSm} ${draft === s.color ? styles.dsSwatchSmOn : ''}`}
                  style={{ background: s.color }}
                  onClick={() => setDraft(s.color)}
                />
              ))}
            </div>
            <ColorPicker color={draft} alphaType="none" showPreview={true} onChange={(_e, c) => setDraft(`#${c.hex}`.toLowerCase())} />
            <div className={styles.dsPickerFoot}>
              <DefaultButton text="Abbrechen" onClick={() => setOpen(false)} />
              <DefaultButton
                primary={true}
                text="Übernehmen"
                disabled={!isHexColor(draft)}
                onClick={() => { p.onChange(draft.toLowerCase()); setOpen(false); }}
              />
            </div>
          </div>
        </Callout>
      )}
    </div>
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Bildauswahl: hochladen (Websiteobjekte), aus bereits hochgeladenen wählen oder Adresse eintragen
// ---------------------------------------------------------------------------------------------------------------
const ImagePicker: React.FC<{
  label: string; kind: string; value: string; hint: string; images: IAssetImage[] | undefined; onLoadImages: () => void;
  onUpload?: (kind: string, file: File) => Promise<string>; onChange: (url: string) => void; contain?: boolean;
}> = p => {
  const labelId = useStableId('dsimg');
  const fileRef = React.useRef<HTMLInputElement>(null);
  const alive = React.useRef(true);
  React.useEffect(() => () => { alive.current = false; }, []);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [manual, setManual] = React.useState(false);
  const [draft, setDraft] = React.useState(p.value);
  React.useEffect(() => setDraft(p.value), [p.value]);
  const pick = (f: File | undefined): void => {
    if (!f || !p.onUpload) {
      return;
    }
    if (f.size > MAX_IMAGE_BYTES) {
      setError('Das Bild ist größer als 5 MB – bitte verkleinern.');
      return;
    }
    setBusy(true);
    setError('');
    p.onUpload(p.kind, f).then(
      url => {
        // onChange arbeitet mit dem aktuellen Design (nicht mit dem Stand beim Start des Hochladens)
        p.onChange(url);
        p.onLoadImages();
        if (alive.current) {
          setBusy(false);
        }
      },
      (e: Error) => {
        if (alive.current) {
          setBusy(false);
          setError(e && e.message ? e.message : String(e));
        }
      }
    );
  };
  const options: IDropdownOption[] = (p.images || []).map(i => ({ key: i.url, text: i.name }));
  const urlError = draft && !safeImageUrl(draft) ? 'Bitte eine https-Adresse oder einen Pfad der Website (/sites/…) eintragen.' : '';
  const commitUrl = (): void => {
    if (!urlError && draft !== p.value) {
      p.onChange(safeImageUrl(draft));
    }
  };
  return (
    <div className={styles.dsField} role="group" aria-labelledby={labelId}>
      <div className={styles.dsLabel} id={labelId}>{p.label}</div>
      <div className={styles.dsImage}>
        <div className={`${styles.dsThumb} ${p.contain ? styles.dsThumbContain : ''}`}>
          {p.value ? <img src={p.value} alt={`${p.label} (aktuell)`} /> : <Icon iconName="Photo2" aria-hidden="true" />}
        </div>
        <div className={styles.dsImageBody}>
          <div className={styles.dsImageButtons}>
            <input
              ref={fileRef}
              type="file"
              accept="image/png,image/jpeg,image/gif,image/svg+xml,image/webp"
              hidden={true}
              aria-hidden="true"
              tabIndex={-1}
              onChange={e => { pick(e.target.files ? e.target.files[0] : undefined); e.target.value = ''; }}
            />
            {p.onUpload && (
              <DefaultButton
                iconProps={{ iconName: 'Upload' }}
                text="Hochladen"
                ariaLabel={`${p.label} hochladen`}
                disabled={busy}
                onClick={() => fileRef.current && fileRef.current.click()}
              />
            )}
            <Dropdown
              placeholder="Hochgeladene Bilder"
              ariaLabel={`${p.label}: hochgeladene Bilder`}
              options={options.length ? options : [{ key: '', text: p.images ? 'Noch keine Bilder hochgeladen' : 'Wird geladen …', disabled: true }]}
              selectedKey={options.some(o => o.key === p.value) ? p.value : null}
              onClick={p.onLoadImages}
              onFocus={p.onLoadImages}
              onChange={(_e, o) => {
                if (!o || !o.key) {
                  return;
                }
                // nur geprüfte Adressen übernehmen – eine unbrauchbare darf das aktuelle Bild nicht stillschweigend leeren
                const u = safeImageUrl(String(o.key));
                if (u) {
                  setError('');
                  p.onChange(u);
                } else {
                  setError('Dieses Bild kann nicht verwendet werden (Sonderzeichen im Dateinamen) – bitte über „Hochladen“ neu ablegen.');
                }
              }}
              className={styles.dsImageDrop}
            />
            <IconButton
              iconProps={{ iconName: 'Link' }}
              title="Adresse eintragen"
              ariaLabel={`${p.label}: Adresse eintragen`}
              toggle={true}
              checked={manual}
              aria-pressed={manual}
              onClick={() => setManual(!manual)}
            />
            {p.value && <IconButton iconProps={{ iconName: 'Delete' }} title="Bild entfernen" ariaLabel={`${p.label} entfernen`} onClick={() => p.onChange('')} />}
            {busy && <Spinner size={SpinnerSize.small} label="Wird hochgeladen …" labelPosition="right" ariaLive="polite" />}
          </div>
          {manual && (
            <TextField
              value={draft}
              ariaLabel={`${p.label}: Adresse (https oder Pfad der Website)`}
              placeholder="https://… oder /sites/…/SiteAssets/…"
              errorMessage={urlError || undefined}
              onChange={(_e, x) => setDraft(x || '')}
              onBlur={commitUrl}
              onKeyDown={e => { if (e.key === 'Enter') { commitUrl(); } }}
            />
          )}
          {error && <div className={styles.dsError} role="alert">{error}</div>}
          <div className={styles.dsHint}>{p.hint}</div>
        </div>
      </div>
    </div>
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Mini-Vorschau einer Vorlage: L-Rahmen (Kopf + Navigation), Signal, Arbeitsfläche mit Kennzahlen und Tabellenzeilen
// – mit denselben Variablen wie das Cockpit (designVars).
// ---------------------------------------------------------------------------------------------------------------
export const DesignMini: React.FC<{ theme: IDesignTheme; density?: Density; showKpis?: boolean }> = ({ theme, density, showKpis }) => {
  const d = theme.design;
  const look = theme.look;
  const rows = density === 'compact' ? 7 : density === 'standard' ? 6 : 5;
  const all = d.statusStyle === 'all';
  return (
    <div
      className={`${styles.mini} ${look.backdrop ? styles.miniBackdrop : ''} ${d.cardStyle === 'raised' ? styles.miniRaised : ''} ${d.zebra ? styles.miniZebra : ''}`}
      style={theme.vars}
      aria-hidden="true"
    >
      <div className={styles.miniHead}>
        {d.logo === 'oebb' && (
          <span className={`${styles.miniWord} ${look.wordmark.plate ? styles.miniPlate : ''}`}><OebbLogo color={look.wordmark.color} height={6} /></span>
        )}
        {d.logo === 'custom' && d.logoUrl && <span className={`${styles.miniLogo} ${look.logoPlate ? styles.miniPlate : ''}`}><img src={d.logoUrl} alt="" /></span>}
        {(d.logo === 'symbol' || (d.logo === 'custom' && !d.logoUrl)) && <span className={styles.miniMark} />}
        {d.logo !== 'none' && <span className={styles.miniDivider} />}
        <span className={styles.miniTitle} />
        <span className={styles.miniMotif} />
        <span className={styles.miniSearch} />
        {d.accentLine !== 'none' && <span className={`${styles.miniSignal} ${d.accentLine === 'nav' ? styles.miniSignalNav : ''}`} />}
      </div>
      <div className={styles.miniBody}>
        <div className={styles.miniNav}>
          <span className={styles.miniNavHead} />
          {[0, 1, 2, 3, 4].map(i => <span key={i} className={`${styles.miniNavItem} ${i === 1 ? styles.miniNavOn : ''}`}><i /></span>)}
        </div>
        <div className={styles.miniMain}>
          {showKpis !== false && (d.kpiLayout === 'bar'
            ? <div className={styles.miniKpiBar}>{[0, 1, 2].map(i => <span key={i} className={i === 0 ? styles.miniKpiOn : ''}><i /><b /></span>)}</div>
            : <div className={styles.miniTiles}>{[0, 1, 2].map(i => <span key={i}><i /><b /></span>)}</div>)}
          <div className={styles.miniTable}>
            <div className={styles.miniTh}><i /><i /><i /></div>
            {Array.from({ length: rows }, (_x, i) => (
              <div key={i} className={`${styles.miniTr} ${i === 1 ? styles.miniSel : ''}`} style={{ height: density === 'compact' ? 6 : density === 'standard' ? 7 : 8 }}>
                <s />
                <i />
                <u />
                {i === 3
                  ? <em className={styles.miniChip} />
                  : all ? <em className={styles.miniChipOk} /> : <em className={styles.miniQuiet} />}
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Vorschau des Kopfbereichs (1:1-Höhe, Signal und Motiv) – Farben aus den Variablen des Cockpits
// ---------------------------------------------------------------------------------------------------------------
const HeaderPreview: React.FC<{ theme: IDesignTheme; title: string; subtitle: string; greeting: string; motif?: number }> = p => {
  const d = p.theme.design;
  const look = p.theme.look;
  const greet = p.greeting ? greetingFor(p.greeting, 'Vorname') : '';
  const style = (p.motif !== undefined ? { '--coe-motif-opacity': String(p.motif / 100) } : {}) as React.CSSProperties;
  return (
    <figure className={styles.dsHpWrap}>
      <figcaption className={styles.dsHpCaption}>Vorschau Kopfbereich</figcaption>
      <div className={`${styles.dsHp} ${d.headerStyle === 'chrome' || look.headerDark ? styles.dsHpChrome : ''}`} style={style} aria-hidden="true">
        {d.accentLine !== 'none' && <span className={`${styles.dsHpSignal} ${d.accentLine === 'nav' ? styles.dsHpSignalNav : ''}`} />}
        <div className={styles.dsHpBrand}>
          {d.logo === 'oebb' && (
            <span className={`${styles.dsHpWord} ${look.wordmark.plate ? styles.dsHpPlate : ''}`}><OebbLogo color={look.wordmark.color} height={look.wordmark.height} /></span>
          )}
          {d.logo === 'custom' && d.logoUrl && (
            <span className={`${styles.dsHpLogo} ${look.logoPlate ? styles.dsHpPlate : ''}`}><img src={d.logoUrl} alt="" style={{ height: look.logoHeight }} /></span>
          )}
          {(d.logo === 'symbol' || (d.logo === 'custom' && !d.logoUrl)) && <span className={styles.dsHpMark}><Icon iconName="Org" /></span>}
          {d.logo !== 'none' && <span className={styles.dsHpDivider} />}
          <span className={styles.dsHpText}>
            <span className={styles.dsHpTitle}>{p.title || 'CoE Cockpit'}</span>
            {d.headerSize !== 'compact' && (greet || p.subtitle) && (
              <span className={styles.dsHpSub}>{greet && <b>{greet}</b>}{greet && p.subtitle ? ' · ' : ''}{p.subtitle}</span>
            )}
          </span>
        </div>
        <span className={styles.dsHpMotif} />
        <span className={styles.dsHpSearch}><Icon iconName="Search" />Alles durchsuchen</span>
        <span className={styles.dsHpPill}><i />Stand <b>08:15</b></span>
      </div>
    </figure>
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Kontrastprüfung (tatsächlich berechnete Werte)
// ---------------------------------------------------------------------------------------------------------------
const CONTRAST_ORDER = [
  'Schrift im Kopf', 'Unterzeile im Kopf', 'Gruppentitel Navigation', 'Fokus in Navigation (Grafik)', 'Text', 'Links und Auswahl',
  'Signal auf Rahmen (Grafik)', 'Schwächster Text', 'Hauptschaltfläche'
];

/**
 * Zeilen der Kontrastprüfung: alle Werte kommen aus designVars (tatsächlich gemalte Farben, gegen die schwächste Fläche);
 * hier nur die Auswahl, was in diesem Design sichtbar ist – Zeilen zur Seitenleiste nur bei Seitenleiste in Rahmenfarbe.
 */
function contrastRows(t: IDesignTheme): IContrastCheck[] {
  const d = t.design;
  const chromeNav = d.navStyle === 'chrome';
  const relevant = (c: IContrastCheck): boolean => (c.label === 'Gruppentitel Navigation' || c.label === 'Fokus in Navigation (Grafik)' ? chromeNav
    : c.label === 'Signal auf Rahmen (Grafik)' ? chromeNav || d.headerStyle === 'chrome' : true);
  const rows = t.look.contrast.filter(relevant);
  return CONTRAST_ORDER.map(l => rows.filter(c => c.label === l)[0]).filter((c): c is IContrastCheck => !!c)
    .concat(rows.filter(c => CONTRAST_ORDER.indexOf(c.label) < 0));
}

const ContrastBox: React.FC<{ theme: IDesignTheme }> = ({ theme }) => {
  const rows = contrastRows(theme);
  const allOk = rows.every(r => r.ok);
  return (
    <div className={styles.dsContrast} role="group" aria-label="Kontrastprüfung">
      <div className={styles.dsContrastHead}>
        <StatusShape kind={allOk ? 'ok' : 'warn'} size={10} />
        <span>{allOk ? 'Kontrast geprüft' : 'Kontrast prüfen'}</span>
      </div>
      <div className={styles.dsContrastStd}>WCAG 2.1 AA · berechnete Werte</div>
      <ul className={styles.dsContrastList}>
        {rows.map(r => (
          <li key={r.label}>
            <span className={styles.dsContrastLabel}>
              {r.label.replace(' (Grafik)', '')}
              <small>{r.min < 4.5 ? 'Grafik' : 'Text'} ≥ {String(r.min).replace('.', ',')}</small>
            </span>
            <span className={`${styles.dsContrastVal} ${r.ok ? styles.dsContrastOk : styles.dsContrastBad}`}>
              {r.ok ? '✓' : '✕'} {fmtRatio(r.ratio)}
            </span>
            {r.note && <span className={styles.dsContrastNote}><StatusShape kind="warn" size={9} /> {r.note}</span>}
          </li>
        ))}
      </ul>
      <div className={styles.dsContrastFoot}>Die ÖBB-Wortmarke bleibt immer Rot oder Weiß – das Design wählt die lesbare Variante.</div>
    </div>
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Bausteine
// ---------------------------------------------------------------------------------------------------------------
const Section: React.FC<{ id: string; title: string; icon: string; aside?: React.ReactNode }> = p => (
  <section className={`${styles.setCard} ${styles.dsCard}`} id={p.id} aria-labelledby={`${p.id}-t`}>
    <div className={styles.dsCardHead}>
      {/* tabIndex -1: Ziel der Sprungleiste (Fokus landet auf der Überschrift, nicht nur die Ansicht springt) */}
      <h3 className={styles.dsCardTitle} id={`${p.id}-t`} tabIndex={-1}><Icon iconName={p.icon} aria-hidden="true" />{p.title}</h3>
      {p.aside}
    </div>
    {p.children}
  </section>
);

const Expander: React.FC<{ title: string; open: boolean; onToggle: () => void; hint?: string; className?: string }> = p => {
  const id = useStableId('dsexp');
  return (
    <div className={`${styles.dsExp} ${p.className || ''}`}>
      <button type="button" className={styles.dsExpButton} aria-expanded={p.open} aria-controls={id} onClick={p.onToggle}>
        <Icon iconName="ChevronRightSmall" className={`${styles.dsExpChevron} ${p.open ? styles.dsExpChevronOpen : ''}`} aria-hidden="true" />
        <span>{p.title}</span>
      </button>
      {p.hint && <span className={styles.dsExpHint}>{p.hint}</span>}
      <div id={id} className={styles.dsExpBody} hidden={!p.open}>{p.open && p.children}</div>
    </div>
  );
};

/** Kleines Eck-Symbol mit dem tatsächlichen Radius der Option */
const CornerGlyph: React.FC<{ corners: Corners }> = ({ corners }) => (
  <span className={styles.dsCorner} style={{ borderTopLeftRadius: Math.min(12, radius(corners, 8)) }} aria-hidden="true" />
);

const MOTIFS: { key: PatternKey; name: string }[] = PATTERNS.filter(x => !x.legacy).map(x => ({ key: x.key, name: x.name }));

const BRAND_SUGGEST = [{ color: '#e2002a', name: 'ÖBB-Rot' }, { color: '#a8001f', name: 'Weinrot' }, { color: '#ca5010', name: 'Orange' }];
const ACCENT_SUGGEST = [{ color: '#1f57c9', name: 'Leitblau' }, { color: '#0f6cbd', name: 'Microsoft-Blau' }, { color: '#00707a', name: 'Petrol' }];
const FRAME_SUGGEST = [{ color: '#111b42', name: 'ÖBB-Nachtblau' }, { color: '#0b1230', name: 'Tiefblau' }, { color: '#2b3138', name: 'Graphit' }];
const PAGE_SUGGEST = [{ color: '#f2f2f2', name: 'Hellgrau' }, { color: '#eef2f7', name: 'Eisblau' }, { color: '#111b42', name: 'ÖBB-Nachtblau' }];

const JUMPS: { id: string; text: string }[] = [
  { id: 'vorlage', text: 'Vorlage' }, { id: 'farben', text: 'Farben' }, { id: 'kopf', text: 'Kopfbereich' },
  { id: 'navigation', text: 'Navigation & Tabellen' }, { id: 'form', text: 'Form & Schrift' }, { id: 'erweitert', text: 'Erweitert' }
];

// ---------------------------------------------------------------------------------------------------------------
// Bereich „Design“
// ---------------------------------------------------------------------------------------------------------------
export const DesignSettings: React.FC<IDesignSettingsProps> = props => {
  const d = props.design;
  const uid = useStableId('ds');
  const sid = (s: string): string => `${uid}-${s}`;
  // immer mit dem neuesten Stand arbeiten (auch wenn ein Hochladen erst später fertig wird): eigene Änderungen gelten sofort,
  // neue Werte von außen übernehmen, sobald sie ankommen
  const latest = React.useRef({ design: d, density: props.density, showKpis: props.showKpis });
  const seen = React.useRef({ design: d, density: props.density, showKpis: props.showKpis });
  if (seen.current.design !== d || seen.current.density !== props.density || seen.current.showKpis !== props.showKpis) {
    seen.current = { design: d, density: props.density, showKpis: props.showKpis };
    latest.current = seen.current;
  }

  const [images, setImages] = React.useState<IAssetImage[] | undefined>(undefined);
  const loading = React.useRef(false);
  const loadImages = (): void => {
    if (!props.onListImages || loading.current) {
      return;
    }
    loading.current = true;
    props.onListImages().then(list => { loading.current = false; setImages(list); }, () => { loading.current = false; setImages([]); });
  };
  const [moreOpen, setMoreOpen] = React.useState(false);
  const [advOpen, setAdvOpen] = React.useState(false);
  const [greetDraft, setGreetDraft] = React.useState<string | undefined>(undefined);
  const [motifDraft, setMotifDraft] = React.useState<number | undefined>(undefined);

  // ---- Farben/Vorschau: dieselbe Ableitung wie im Cockpit ----
  const live = (props.liveVars || {}) as unknown as { [k: string]: string };
  const inverted = props.siteTheme ? !!props.siteTheme.isInverted : inferInverted(d, live);
  const site = React.useMemo(() => props.siteTheme || fallbackTheme(props.themeAccent, inverted), [props.siteTheme, props.themeAccent, inverted]);
  const cur = React.useMemo(() => buildDesignTheme(site, d), [site, d]);
  const minis = React.useMemo(() => {
    const m: { [k: string]: IDesignTheme } = {};
    MAIN_PRESETS.forEach(p => { m[p.key] = buildDesignTheme(site, applyPreset(d, p.key)); });
    return m;
  }, [site, d]);
  const legacyMinis = React.useMemo(() => {
    const m: { [k: string]: IDesignTheme } = {};
    if (moreOpen) {
      LEGACY_PRESETS.forEach(p => { m[p.key] = buildDesignTheme(site, applyPreset(d, p.key)); });
    }
    return m;
  }, [site, d, moreOpen]);
  const status = designStatus(d, props.density);
  const ws = cur.look.workspace;

  /** Änderung übernehmen – nur, wenn sich wirklich etwas ändert (gleiche Option erneut gewählt = keine Änderung) */
  const change = (patch: Partial<IDesignSettings>, extra?: { density?: Density; showKpis?: boolean }): void => {
    const l = latest.current;
    const next = normalizeDesign({ ...l.design, ...patch });
    const out: IDesignChange = {};
    if (!sameDesign(l.design, next)) {
      out.design = next;
    }
    if (extra && extra.density !== undefined && extra.density !== l.density) {
      out.density = extra.density;
    }
    if (extra && extra.showKpis !== undefined && extra.showKpis !== l.showKpis) {
      out.showKpis = extra.showKpis;
    }
    if (!out.design && out.density === undefined && out.showKpis === undefined) {
      return;
    }
    latest.current = {
      design: out.design || l.design,
      density: out.density !== undefined ? out.density : l.density,
      showKpis: out.showKpis !== undefined ? out.showKpis : l.showKpis
    };
    props.onChange(out);
  };
  const set = (patch: Partial<IDesignSettings>): void => change(patch);

  /**
   * Vorlage anwenden (setzt auch die Zeilenhöhe der Vorlage). Die aktive Vorlage erneut anklicken ändert nichts –
   * Anpassungen verwirft nur „Auf Vorlage zurücksetzen“ (reset).
   */
  const pickPreset = (key: string, reset?: boolean): void => {
    const l = latest.current;
    if (key === l.design.preset && !reset) {
      return;
    }
    // Begrüßung der bisherigen Vorlage (z. B. „Servus, {vorname}!“) nicht in die neue Vorlage mitnehmen – nur eigene Texte bleiben
    const from = presetOf(l.design.preset);
    const fromGreeting = from && from.values.greeting && l.design.greeting === from.values.greeting;
    const next = applyPreset(fromGreeting ? { ...l.design, greeting: '' } : l.design, key);
    const dens = presetDensity(key) || l.density;
    const out: IDesignChange = {};
    if (!sameDesign(l.design, next)) {
      out.design = next;
    }
    if (dens !== l.density) {
      out.density = dens;
    }
    if (!out.design && out.density === undefined) {
      return;
    }
    latest.current = { ...l, design: out.design || l.design, density: dens };
    props.onChange(out);
  };

  // Sprungleiste unter der (ebenfalls haftenden) Kopfzeile des Panels halten
  const jumpRef = React.useRef<HTMLElement>(null);
  const [jumpTop, setJumpTop] = React.useState(0);
  React.useEffect(() => {
    const el = jumpRef.current;
    const sc = el && el.closest ? el.closest('.ms-Panel-scrollableContent') : null;
    const cm = sc ? sc.querySelector('.ms-Panel-commands') : null;
    if (cm && getComputedStyle(cm).position === 'sticky') {
      setJumpTop(Math.round(cm.getBoundingClientRect().height));
    }
  }, []);

  const jump = (id: string): void => {
    if (id === 'erweitert' && !advOpen) {
      setAdvOpen(true);
    }
    // nach dem Aufklappen scrollen (sonst stimmt die Position nicht) und den Fokus mitnehmen: Überschrift des Abschnitts
    // (bei „Erweitert“ dessen Schaltfläche) – sonst ginge es mit Tab in der Sprungleiste weiter und die Ansicht spränge zurück
    window.setTimeout(() => {
      const el = document.getElementById(sid(id));
      if (el) {
        el.scrollIntoView({ block: 'start', behavior: 'smooth' });
        const target = (document.getElementById(`${sid(id)}-t`) || el.querySelector('button')) as HTMLElement | null;
        if (target) {
          target.focus({ preventScroll: true });
        }
      }
    }, 0);
  };

  const fixedHeader = ws !== 'theme' || d.headerStyle === 'chrome';
  const chromeUsed = d.headerStyle === 'chrome' || d.navStyle === 'chrome';
  const greetValue = greetDraft !== undefined ? greetDraft : d.greeting;
  const commitGreeting = (): void => {
    if (greetDraft !== undefined) {
      const v = greetDraft;
      setGreetDraft(undefined);
      set({ greeting: v });
    }
  };
  const kpiValue: 'bar' | 'tiles' | 'off' = props.showKpis ? d.kpiLayout : 'off';
  const motifItem = useRoving(MOTIFS.map(m => m.key), d.headerPattern, k => set({ headerPattern: k }));
  const statusItem = useRoving<'exceptions' | 'all'>(['exceptions', 'all'], d.statusStyle, k => set({ statusStyle: k }));
  const motifInk = cur.look.headerDark ? '#ffffff' : '#23262f';

  const card = (p: IDesignPreset, mini: IDesignTheme | undefined): JSX.Element => {
    const active = d.preset === p.key;
    const recommended = p.key === 'oebbLeitstand' && d.preset === 'sharepoint' && !status.customized;
    return (
      <button
        key={p.key}
        type="button"
        className={`${styles.dsPresetCard} ${active ? styles.dsPresetCardOn : ''}`}
        aria-pressed={active}
        title={p.description}
        onClick={() => pickPreset(p.key)}
      >
        {p.badge && <span className={styles.dsCornerBadge}>{p.badge}</span>}
        {active && <span className={`${styles.dsStateBadge} ${styles.dsActiveBadge}`}><Icon iconName="CheckMark" aria-hidden="true" />Aktiv</span>}
        {!active && recommended && <span className={`${styles.dsStateBadge} ${styles.dsRecBadge}`}>Empfohlen</span>}
        {mini && <DesignMini theme={mini} density={presetDensity(p.key) || props.density} showKpis={props.showKpis} />}
        <span className={styles.dsPresetHead}>
          <span className={styles.dsPresetTitle}>{p.name}</span>
        </span>
        <span className={styles.dsPresetText}>{p.description}</span>
      </button>
    );
  };

  return (
    <div className={`${styles.ds} ${ws === 'theme' ? styles.dsWsTheme : ws === 'dark' ? styles.dsWsDark : styles.dsWsLight}`}>
      {/* data-sticky-top: SettingsPanel rechnet die Höhe in den oberen Scroll-Abstand ein (Sprungziel und Tastaturfokus bleiben sichtbar) */}
      <nav ref={jumpRef} className={styles.dsJump} style={{ top: jumpTop }} aria-label="Abschnitte des Designs" data-sticky-top="1">
        {JUMPS.map(j => <button key={j.id} type="button" className={styles.dsJumpItem} onClick={() => jump(j.id)}>{j.text}</button>)}
      </nav>

      {/* 1. Vorlage */}
      <Section id={sid('vorlage')} title="Vorlage" icon="Color">
        <div className={styles.dsPresetGrid} role="group" aria-label="Vorlagen">
          {MAIN_PRESETS.map(p => card(p, minis[p.key]))}
        </div>
        <div className={styles.dsStatusLine}>
          <span aria-live="polite">
            Vorlage: <b>{status.preset ? status.preset.name : 'Eigenes Design'}</b>
            {status.customized && <>{' '}<span className={styles.dsTagX}>angepasst</span></>}
            {status.changes.length > 0 && (
              <>
                {' '}
                <span className={styles.dsChanges}>
                  {status.changes.slice(0, 4).join(', ')}{status.changes.length > 4 ? ` und ${status.changes.length - 4} weitere` : ''}
                </span>
              </>
            )}
          </span>
          <span className={styles.dsGrow} />
          {status.customized && status.preset && (
            <ActionButton
              className={styles.dsLinkBtn}
              iconProps={{ iconName: 'Undo' }}
              text="Auf Vorlage zurücksetzen"
              onClick={() => { const k = status.preset ? status.preset.key : ''; if (k) { pickPreset(k, true); } }}
            />
          )}
          <span className={styles.dsStatusNote}>Logo, eigene Bilder und Begrüßung bleiben beim Wechsel der Vorlage erhalten.</span>
        </div>
        <Expander
          title={`Weitere Vorlagen (${LEGACY_PRESETS.length})`}
          hint="Ältere Vorlagen – bleiben für bestehende Seiten erhalten."
          open={moreOpen}
          onToggle={() => setMoreOpen(!moreOpen)}
        >
          <div className={`${styles.dsPresetGrid} ${styles.dsPresetGridSm}`} role="group" aria-label="Weitere Vorlagen">
            {LEGACY_PRESETS.map(p => card(p, legacyMinis[p.key]))}
          </div>
        </Expander>
      </Section>

      {/* 2. Farben & Kontrast */}
      <Section id={sid('farben')} title="Farben & Kontrast" icon="Contrast">
        <div className={styles.dsColumns}>
          <div className={styles.dsColLeft}>
            <ColorRow
              label="Markenfarbe"
              hint={ws === 'theme' ? 'Signal: aktive Stelle, Signallinie. In „Wie SharePoint“ übernimmt die Bedienfarbe das Signal.' : 'Signal: aktive Stelle, Signallinie. Nie für Status.'}
              value={d.brand}
              suggestions={BRAND_SUGGEST}
              onChange={c => set({ brand: c || d.brand })}
            />
            <ColorRow
              label="Bedienfarbe"
              hint="Links, Auswahl, Fokus, Hauptschaltfläche"
              value={d.accent}
              suggestions={ACCENT_SUGGEST}
              themeOption={{ label: 'Farbe des SharePoint-Themes', color: props.themeAccent }}
              onChange={c => set({ accent: c })}
            />
            <ColorRow
              label="Kopf & Navigation"
              hint={chromeUsed ? 'Rahmenfarbe' : 'Rahmenfarbe – wirkt mit Kopf oder Seitenleiste in Rahmenfarbe'}
              value={d.headerColor1}
              suggestions={FRAME_SUGGEST}
              onChange={c => set({ headerColor1: c || d.headerColor1 })}
            />
            <Seg
              label="Arbeitsfläche"
              value={d.workspace}
              onChange={x => set({ workspace: x })}
              options={[{ key: 'auto', text: 'Hell' }, { key: 'dark', text: 'Nacht' }, { key: 'theme', text: 'Wie SharePoint-Theme' }]}
              hint={d.workspace === 'auto' ? 'Hell – in dunklen SharePoint-Abschnitten automatisch Nacht.'
                : d.workspace === 'dark' ? 'Dunkle Arbeitsfläche für lange Sitzungen, auch auf hellen Seiten.'
                  : 'Flächen, Schrift und Schaltflächen aus dem Theme der Website.'}
            />
          </div>
          <div className={styles.dsColRight}>
            <ContrastBox theme={cur} />
          </div>
        </div>
      </Section>

      {/* 3. Kopfbereich */}
      <Section id={sid('kopf')} title="Kopfbereich" icon="Header">
        <HeaderPreview theme={cur} title={props.title || ''} subtitle={props.subtitle || ''} greeting={greetValue} motif={motifDraft} />
        <Seg<'oebb' | 'custom' | 'symbol' | 'none'>
          label="Logo"
          value={d.logo}
          onChange={x => set({ logo: x })}
          options={[{ key: 'oebb', text: 'ÖBB-Wortmarke' }, { key: 'custom', text: 'Eigenes Logo' }, { key: 'symbol', text: 'Symbol' }, { key: 'none', text: 'Kein Logo' }]}
        />
        {d.logo === 'oebb' && (
          <div className={styles.dsLogoChips}>
            <span className={`${styles.dsLogoChip} ${styles.dsLogoChipDark} ${cur.look.wordmark.color === '#ffffff' ? styles.dsLogoChipOn : ''}`}>
              <OebbLogo color="#ffffff" height={16} />
              <span>auf dunklem Kopf</span>
            </span>
            <span className={`${styles.dsLogoChip} ${styles.dsLogoChipLight} ${cur.look.wordmark.color !== '#ffffff' ? styles.dsLogoChipOn : ''}`}>
              <OebbLogo color="#e2002a" height={16} />
              <span>auf hellem Kopf</span>
            </span>
            <span className={styles.dsHint}>Farbe wählt das Design automatisch – Weiß oder ÖBB-Rot, nie eine andere Farbe.</span>
          </div>
        )}
        {d.logo === 'custom' && (
          <div className={styles.dsSub}>
            <ImagePicker
              label="Eigenes Logo"
              kind="logo"
              value={d.logoUrl}
              contain={true}
              hint="Am besten SVG oder PNG mit transparentem Hintergrund (max. 5 MB). Ablage: „Websiteobjekte/CoE Cockpit“."
              images={images}
              onLoadImages={loadImages}
              onUpload={props.onUploadImage}
              onChange={url => set(url ? { logoUrl: url, logo: 'custom' } : { logoUrl: '' })}
            />
            <div className={styles.dsRowWrap}>
              <Seg label="Größe" value={d.logoSize} onChange={x => set({ logoSize: x })}
                options={[{ key: 's', text: 'Klein' }, { key: 'm', text: 'Mittel' }, { key: 'l', text: 'Groß' }, { key: 'xl', text: 'Sehr groß' }]} />
              <Seg label="Fläche hinter dem Logo" value={d.logoPlate} onChange={x => set({ logoPlate: x })}
                options={[{ key: 'auto', text: 'Automatisch' }, { key: 'light', text: 'Weiß' }, { key: 'none', text: 'Keine' }]} />
            </div>
          </div>
        )}
        {d.logo === 'none' && <div className={styles.dsHint}>Ohne Logo und ohne Trennlinie – nur der Titel.</div>}

        <div className={styles.dsRowWrap}>
          <Seg
            label="Höhe"
            value={d.headerSize}
            onChange={x => set({ headerSize: x })}
            options={[
              { key: 'compact', text: 'Kompakt', sub: fixedHeader ? String(HEADER_H.compact) : undefined },
              { key: 'normal', text: 'Normal', sub: fixedHeader ? String(HEADER_H.normal) : undefined },
              { key: 'banner', text: 'Groß', sub: fixedHeader ? String(HEADER_H.banner) : undefined }
            ]}
          />
          <Seg
            label="Signallinie"
            value={d.accentLine}
            onChange={x => set({ accentLine: x })}
            options={[{ key: 'none', text: 'Aus' }, { key: 'nav', text: 'Über der Navigation' }, { key: 'full', text: 'Volle Breite' }]}
            hint="In Reiter-Ansicht und schmaler Darstellung trägt die aktive Markierung das Signal."
            className={styles.dsFieldNarrow}
          />
        </div>

        {d.headerStyle === 'chrome' ? (
          <div className={styles.dsField}>
            <div className={styles.dsLabel} id={sid('motif')}>Motiv</div>
            <div className={styles.dsMotifRow}>
              <div className={styles.dsMotifs} role="radiogroup" aria-labelledby={sid('motif')}>
                {MOTIFS.map((m, i) => {
                  const on = d.headerPattern === m.key;
                  return (
                    <button
                      key={m.key}
                      type="button"
                      role="radio"
                      aria-checked={on}
                      className={`${styles.dsMotif} ${on ? styles.dsMotifOn : ''}`}
                      onClick={() => set({ headerPattern: m.key })}
                      {...motifItem(i)}
                    >
                      <span className={styles.dsMotifTile}>
                        <span
                          className={styles.dsMotifInk}
                          style={{ backgroundImage: motifImage(m.key, 34, motifInk), backgroundSize: m.key === 'dots' ? '16px 16px' : 'auto 100%' }}
                        />
                      </span>
                      <span className={styles.dsMotifName}>{m.name}</span>
                    </button>
                  );
                })}
              </div>
              <LazySlider
                className={styles.dsMotifSlider}
                label="Stärke"
                min={0}
                max={30}
                step={1}
                value={d.motifStrength}
                onLive={setMotifDraft}
                onCommit={x => set({ motifStrength: x })}
              />
            </div>
          </div>
        ) : (
          <div className={styles.dsInfo}>
            <Icon iconName="Info" aria-hidden="true" />
            <span>Ein Motiv (Gleisbild, Streckennetz, Punkte) gibt es im Kopf-Stil „Rahmenfarbe“.</span>
            <ActionButton className={styles.dsLinkBtn} text="Kopf in Rahmenfarbe" onClick={() => set({ headerStyle: 'chrome' })} />
          </div>
        )}

        <TextField
          label="Begrüßung (optional)"
          value={greetValue}
          placeholder="z. B. Servus, {vorname}!"
          description="{vorname} = Vorname der angemeldeten Person. Leer lassen für Arbeitsseiten (empfohlen)."
          maxLength={60}
          onChange={(_e, v) => setGreetDraft(v || '')}
          onBlur={commitGreeting}
          onKeyDown={e => { if (e.key === 'Enter') { commitGreeting(); } }}
        />
      </Section>

      {/* 4. Navigation & Tabellen */}
      <Section id={sid('navigation')} title="Navigation & Tabellen" icon="Table">
        <Seg
          label="Seitenleiste"
          value={d.navStyle}
          onChange={x => set({ navStyle: x })}
          options={[
            { key: 'chrome', text: 'Rahmenfarbe' }, { key: 'light', text: 'Hell' }, { key: 'white', text: 'Weiß' },
            { key: 'dark', text: 'Dunkel (ältere Vorlage)', hidden: true }, { key: 'accent', text: 'Bedienfarbe (ältere Vorlage)', hidden: true },
            { key: 'glass', text: 'Glas (ältere Vorlage)', hidden: true }
          ]}
        />
        <div className={styles.dsToggles}>
          <ToggleRow label="Seitenleiste einklappbar" description="Jede Person kann die Navigation auf Symbole verkleinern." checked={d.navCollapsible}
            onChange={c => set({ navCollapsible: c })} />
          <ToggleRow label="Nur aktive Gruppe offen (Akkordeon)" description="Beim Seitenwechsel schließen sich die anderen Gruppen; per Klick auf eine Gruppe lässt sie sich zum Durchsehen öffnen." checked={d.navAccordion}
            onChange={c => set({ navAccordion: c })} />
          <ToggleRow label="Hinweis-Punkte bei Handlungsbedarf" description="Kleine Statusformen neben den Zahlen in der Navigation." checked={d.navHints}
            onChange={c => set({ navHints: c })} />
        </div>
        <Seg
          label="Zeilenhöhe"
          value={props.density}
          onChange={x => change({}, { density: x })}
          options={[{ key: 'compact', text: 'Kompakt', sub: '32' }, { key: 'standard', text: 'Standard', sub: '40' }, { key: 'comfortable', text: 'Komfortabel', sub: '44' }]}
          hint="Gilt für alle Besucher – jede Person kann es in der Tabelle für sich umstellen."
        />
        <div className={styles.dsField}>
          <div className={styles.dsLabel} id={sid('status')}>Statusfarben</div>
          <div className={styles.dsRadioCards} role="radiogroup" aria-labelledby={sid('status')}>
            {(['exceptions', 'all'] as ('exceptions' | 'all')[]).map((k, i) => {
              const on = d.statusStyle === k;
              const all = k === 'all';
              return (
                <button
                  key={k}
                  type="button"
                  role="radio"
                  aria-checked={on}
                  className={`${styles.dsRadioCard} ${on ? styles.dsRadioCardOn : ''}`}
                  onClick={() => set({ statusStyle: k })}
                  {...statusItem(i)}
                >
                  <span className={styles.dsRadioDot} aria-hidden="true" />
                  <span className={styles.dsRadioBody}>
                    <span className={styles.dsRadioTitle}>{all ? 'Alle Werte farbig' : 'Nur Abweichungen farbig'}{!all && <span className={styles.dsRecText}> (empfohlen)</span>}</span>
                    <span className={styles.dsExample} aria-hidden="true">
                      <span className={all ? `${styles.dsExChip} ${styles.dsExOk}` : styles.dsExQuiet}><StatusShape kind="ok" size={8} />Aktiv</span>
                      <span className={all ? `${styles.dsExChip} ${styles.dsExNeutral}` : styles.dsExQuiet}>Nein</span>
                      <span className={`${styles.dsExChip} ${styles.dsExSerious}`}><StatusShape kind="serious" size={8} />Verwaist</span>
                    </span>
                  </span>
                </button>
              );
            })}
          </div>
        </div>
        <div className={styles.dsToggles}>
          <ToggleRow label="Zebrastreifen" description="Jede zweite Tabellenzeile leicht getönt." checked={d.zebra} onChange={c => set({ zebra: c })} />
        </div>
        <div className={styles.dsRowWrap}>
          <Seg<'bar' | 'tiles' | 'off'>
            label="Kennzahlen über Tabellen"
            value={kpiValue}
            onChange={x => (x === 'off' ? change({}, { showKpis: false }) : change({ kpiLayout: x }, { showKpis: true }))}
            options={[{ key: 'bar', text: 'Leiste' }, { key: 'tiles', text: 'Kacheln' }, { key: 'off', text: 'Aus' }]}
          />
          <Seg
            label="Übersicht"
            value={d.overviewHero}
            onChange={x => set({ overviewHero: x })}
            options={[{ key: 'lagebild', text: 'Lagebild' }, { key: 'banner', text: 'Farbbanner' }]}
          />
        </div>
      </Section>

      {/* 5. Form & Schrift */}
      <Section id={sid('form')} title="Form & Schrift" icon="Font">
        <div className={styles.dsRowWrap}>
          <Seg
            label="Ecken"
            value={d.corners}
            onChange={x => set({ corners: x })}
            options={([['square', 'Eckig'], ['tight', 'Knapp'], ['soft', 'Weich'], ['round', 'Rund']] as [Corners, string][])
              .map(([k, t]) => ({ key: k, text: t, glyph: <CornerGlyph corners={k} /> }))}
          />
          <Seg
            label="Karten"
            value={d.cardStyle}
            onChange={x => set({ cardStyle: x })}
            options={[{ key: 'flat', text: 'Rahmen' }, { key: 'raised', text: 'Schatten' }, { key: 'glass', text: 'Glas', hidden: true }]}
          />
        </div>
        <Dropdown
          label="Schrift"
          className={styles.dsFont}
          options={FONTS.map(f => ({ key: f.key, text: f.name }))}
          selectedKey={d.font}
          onRenderOption={o => <span style={{ fontFamily: (FONTS.filter(f => f.key === (o && o.key))[0] || FONTS[0]).stack || 'inherit' }}>{o ? o.text : ''}</span>}
          onChange={(_e, o) => o && set({ font: o.key as IDesignSettings['font'] })}
        />
      </Section>

      {/* 6. Erweitert */}
      <section className={`${styles.setCard} ${styles.dsCard} ${styles.dsAdv}`} id={sid('erweitert')} aria-label="Erweitert">
        <Expander title="Erweitert" hint="Für ältere Vorlagen und Sonderseiten." open={advOpen} onToggle={() => setAdvOpen(!advOpen)} className={styles.dsExpLarge}>
          <Seg
            label="Kopf-Stil"
            wrap={true}
            value={d.headerStyle}
            onChange={x => set({ headerStyle: x })}
            options={[
              { key: 'chrome', text: 'Rahmenfarbe', icon: 'GlobalNavButton' },
              { key: 'plain', text: 'Hell', icon: 'CircleRing' },
              { key: 'accent', text: 'Bedienfarbe', icon: 'CircleFill' },
              { key: 'gradient', text: 'Farbverlauf', icon: 'Color' },
              { key: 'pattern', text: 'Verlauf mit Muster', icon: 'GridViewSmall' },
              { key: 'image', text: 'Bild', icon: 'Photo2' },
              { key: 'transparent', text: 'Auf Hintergrund', icon: 'Mirrored' }
            ]}
          />
          {(d.headerStyle === 'gradient' || d.headerStyle === 'pattern' || d.headerStyle === 'image') && (
            <ColorRow
              label="Farbe rechts"
              hint="Verlauf von „Kopf & Navigation“ zu dieser Farbe"
              value={d.headerColor2}
              suggestions={[{ color: '#1b2a5c', name: 'Mitternachtsblau' }, { color: '#1d4ed8', name: 'Blau' }, { color: '#00a3a3', name: 'Türkis' }]}
              onChange={c => set({ headerColor2: c || d.headerColor2 })}
            />
          )}
          {d.headerStyle === 'pattern' && (
            <Dropdown label="Muster" options={PATTERNS.map(x => ({ key: x.key, text: x.name }))} selectedKey={d.headerPattern} className={styles.dsFont}
              onChange={(_e, o) => o && set({ headerPattern: o.key as PatternKey })} />
          )}
          {d.headerStyle === 'image' && (
            <ImagePicker
              label="Kopfbild"
              kind="kopf"
              value={d.headerImage}
              hint="Querformat, mindestens 1600 × 300 Pixel. Ohne Bild wird der Farbverlauf gezeigt."
              images={images}
              onLoadImages={loadImages}
              onUpload={props.onUploadImage}
              onChange={url => set({ headerImage: url })}
            />
          )}
          {(d.headerStyle === 'pattern' || d.headerStyle === 'image') && (
            <LazySlider label="Abdunkeln (für gut lesbare Schrift)" min={0} max={80} step={5} value={d.headerOverlay} className={styles.dsSlider}
              onCommit={x => set({ headerOverlay: x })} />
          )}
          {d.headerStyle === 'transparent' && d.pageBackground === 'none' && (
            <div className={styles.dsInfo}><Icon iconName="Info" aria-hidden="true" /><span>„Auf Hintergrund“ wirkt erst mit einem Seitenhintergrund (unten).</span></div>
          )}
          <Seg
            label="Seitenleiste (ältere Vorlagen)"
            value={d.navStyle}
            onChange={x => set({ navStyle: x })}
            options={[{ key: 'dark', text: 'Dunkel' }, { key: 'accent', text: 'Bedienfarbe' }, { key: 'glass', text: 'Glas' }]}
          />
          <Seg
            label="Seitenhintergrund"
            value={d.pageBackground}
            onChange={x => set({ pageBackground: x })}
            options={[{ key: 'none', text: 'Keiner' }, { key: 'color', text: 'Farbe' }, { key: 'pattern', text: 'Muster' }, { key: 'image', text: 'Bild' }]}
          />
          {(d.pageBackground === 'color' || d.pageBackground === 'pattern') && (
            <ColorRow label="Grundfarbe" value={d.pageColor} suggestions={PAGE_SUGGEST} onChange={c => set({ pageColor: c || d.pageColor })} />
          )}
          {d.pageBackground === 'pattern' && (
            <Dropdown label="Muster" options={PATTERNS.map(x => ({ key: x.key, text: x.name }))} selectedKey={d.pagePattern} className={styles.dsFont}
              onChange={(_e, o) => o && set({ pagePattern: o.key as PatternKey })} />
          )}
          {d.pageBackground === 'image' && (
            <>
              <ImagePicker
                label="Hintergrundbild"
                kind="hintergrund"
                value={d.pageImage}
                hint="Großes Bild (mindestens 1920 × 1080 Pixel). Die Inhalte liegen als Karte darüber."
                images={images}
                onLoadImages={loadImages}
                onUpload={props.onUploadImage}
                onChange={url => set({ pageImage: url })}
              />
              <LazySlider label="Abdunkeln" min={0} max={80} step={5} value={d.pageOverlay} className={styles.dsSlider} onCommit={x => set({ pageOverlay: x })} />
            </>
          )}
          <div className={styles.dsToggles}>
            <ToggleRow
              label="Glas-Karten"
              description="Inhalte auf mattem Glas – wirkt nur über einem Seitenhintergrund."
              checked={d.cardStyle === 'glass'}
              onChange={c => set({ cardStyle: c ? 'glass' : 'flat' })}
            />
          </div>
        </Expander>
      </section>
    </div>
  );
};
