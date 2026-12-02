import * as React from 'react';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { Toggle } from '@fluentui/react/lib/Toggle';
import { Slider } from '@fluentui/react/lib/Slider';
import { DefaultButton, IconButton } from '@fluentui/react/lib/Button';
import { Callout, DirectionalHint } from '@fluentui/react/lib/Callout';
import { ColorPicker } from '@fluentui/react/lib/ColorPicker';
import { TextField } from '@fluentui/react/lib/TextField';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './CoeCockpit.module.scss';
import {
  applyPreset, COLOR_SWATCHES, DEFAULT_DESIGN, DESIGN_PRESETS, designVars, FONTS, IDesignSettings, isHexColor, normalizeDesign, PATTERNS,
  safeImageUrl
} from '../models/design';
import { IAssetImage, MAX_IMAGE_BYTES } from '../services/AssetService';

export interface IDesignSettingsProps {
  design: IDesignSettings;
  /** Akzentfarbe des SharePoint-Themes (wenn keine eigene gewählt ist) */
  themeAccent: string;
  onChange: (design: IDesignSettings) => void;
  onUploadImage?: (kind: string, file: File) => Promise<string>;
  onListImages?: () => Promise<IAssetImage[]>;
}

// ---------------------------------------------------------------------------------------------------------------
// Mini-Vorschau eines Designs (Kopf, Navigation, Karten) – mit denselben Variablen wie das Cockpit
// ---------------------------------------------------------------------------------------------------------------
export const DesignMini: React.FC<{ design: IDesignSettings; themeAccent: string; large?: boolean }> = p => {
  const accent = p.design.accent || p.themeAccent;
  const look = designVars(p.design, { themeAccent: accent, themeVars: {}, inverted: false });
  const vars = {
    ...look.vars,
    '--coe-accent': accent,
    '--coe-bg': '#ffffff',
    '--coe-surface': '#faf9f8',
    '--coe-hover': '#f3f2f1',
    '--coe-border': '#e1dfdd',
    '--coe-text': '#242424',
    '--coe-text-2': '#616161',
    '--coe-accent-soft': `${accent}1f`,
    '--coe-accent-dark': accent
  } as unknown as React.CSSProperties;
  const logo = p.design.logoUrl;
  return (
    <div className={`${styles.dmRoot} ${look.backdrop ? styles.dmBackdrop : ''} ${p.large ? styles.dmLarge : ''}`} style={vars} aria-hidden="true">
      <div className={styles.dmHeader}>
        {logo
          ? <span className={`${styles.dmLogo} ${look.logoPlate ? styles.dmLogoPlate : ''}`}><img src={logo} alt="" /></span>
          : <span className={styles.dmMark} />}
        <span className={styles.dmTitle} style={{ background: look.headerDark ? 'rgba(255,255,255,0.9)' : '#242424' }} />
        <span className={styles.dmSearch} />
      </div>
      <div className={styles.dmStage}>
        <div className={styles.dmNav}>
          <span className={styles.dmNavItem} />
          <span className={`${styles.dmNavItem} ${styles.dmNavActive}`} />
          <span className={styles.dmNavItem} />
          <span className={styles.dmNavItem} />
        </div>
        <div className={styles.dmMain}>
          <div className={styles.dmHero} />
          <div className={styles.dmCards}>
            <span className={styles.dmCard}><i style={{ background: accent }} /></span>
            <span className={styles.dmCard}><i style={{ background: accent }} /></span>
            <span className={styles.dmCard}><i style={{ background: accent }} /></span>
          </div>
        </div>
      </div>
    </div>
  );
};

// ---------------------------------------------------------------------------------------------------------------
// Farbauswahl: Farbfelder (Liste) + „Eigene Farbe …“
// ---------------------------------------------------------------------------------------------------------------
const Swatches: React.FC<{ label: string; value: string; onChange: (c: string) => void; themeOption?: string; themeColor?: string; exclude?: string[] }> = p => {
  const [open, setOpen] = React.useState(false);
  const [draft, setDraft] = React.useState(p.value || '#0f6cbd');
  const btnRef = React.useRef<HTMLButtonElement>(null);
  const id = React.useRef(`sw${Math.random().toString(36).slice(2, 8)}`).current;
  const list = COLOR_SWATCHES.filter(s => !p.exclude || p.exclude.indexOf(s.color) < 0);
  const known = !p.value || list.some(s => s.color === p.value);
  return (
    <div className={styles.dsField}>
      <div className={styles.dsLabel} id={id}>{p.label}</div>
      <div className={styles.dsSwatches} role="radiogroup" aria-labelledby={id}>
        {p.themeOption !== undefined && (
          <button
            type="button"
            role="radio"
            aria-checked={!p.value}
            className={`${styles.dsSwatch} ${styles.dsSwatchTheme} ${!p.value ? styles.dsSwatchOn : ''}`}
            style={{ background: p.themeColor || '#0f6cbd' }}
            title={p.themeOption}
            aria-label={p.themeOption}
            onClick={() => p.onChange('')}
          >
            <Icon iconName="Home" />
          </button>
        )}
        {list.map(s => (
          <button
            key={s.color}
            type="button"
            role="radio"
            aria-checked={p.value === s.color}
            aria-label={s.name}
            title={`${s.name} (${s.color})`}
            className={`${styles.dsSwatch} ${p.value === s.color ? styles.dsSwatchOn : ''}`}
            style={{ background: s.color }}
            onClick={() => p.onChange(s.color)}
          />
        ))}
        <button
          ref={btnRef}
          type="button"
          role="radio"
          aria-checked={!known}
          className={`${styles.dsSwatch} ${styles.dsSwatchCustom} ${!known ? styles.dsSwatchOn : ''}`}
          style={!known ? { background: p.value } : undefined}
          title="Eigene Farbe …"
          onClick={() => { setDraft(p.value || '#0f6cbd'); setOpen(true); }}
        >
          {known && <Icon iconName="Add" />}
        </button>
      </div>
      {open && (
        <Callout target={btnRef.current} onDismiss={() => setOpen(false)} directionalHint={DirectionalHint.bottomLeftEdge} setInitialFocus={true}>
          <div className={styles.dsPicker}>
            <ColorPicker color={draft} alphaType="none" showPreview={true} onChange={(_e, c) => setDraft(`#${c.hex}`)} />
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
  const fileRef = React.useRef<HTMLInputElement>(null);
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
    p.onUpload(p.kind, f).then(url => { setBusy(false); p.onChange(url); p.onLoadImages(); }, (e: Error) => { setBusy(false); setError(e.message || String(e)); });
  };
  const options: IDropdownOption[] = (p.images || []).map(i => ({ key: i.url, text: i.name }));
  const urlError = draft && !safeImageUrl(draft) ? 'Bitte eine https-Adresse oder einen Pfad der Website (/sites/…) eintragen.' : '';
  return (
    <div className={styles.dsField}>
      <div className={styles.dsLabel}>{p.label}</div>
      <div className={styles.dsImage}>
        <div className={`${styles.dsThumb} ${p.contain ? styles.dsThumbContain : ''}`}>
          {p.value ? <img src={p.value} alt="" /> : <Icon iconName="Photo2" />}
        </div>
        <div className={styles.dsImageBody}>
          <div className={styles.dsImageButtons}>
            <input ref={fileRef} type="file" accept="image/png,image/jpeg,image/gif,image/svg+xml,image/webp" hidden={true}
              onChange={e => { pick(e.target.files ? e.target.files[0] : undefined); e.target.value = ''; }} />
            {p.onUpload && <DefaultButton iconProps={{ iconName: 'Upload' }} text="Hochladen" disabled={busy} onClick={() => fileRef.current && fileRef.current.click()} />}
            <Dropdown
              placeholder="Hochgeladene Bilder"
              ariaLabel="Hochgeladene Bilder"
              options={options.length ? options : [{ key: '', text: p.images ? 'Noch keine Bilder hochgeladen' : 'Wird geladen …', disabled: true }]}
              selectedKey={options.some(o => o.key === p.value) ? p.value : null}
              onClick={p.onLoadImages}
              onFocus={p.onLoadImages}
              onChange={(_e, o) => { if (o && o.key) { p.onChange(String(o.key)); } }}
              className={styles.dsImageDrop}
            />
            <IconButton iconProps={{ iconName: 'Link' }} title="Adresse eintragen" ariaLabel="Adresse eintragen" checked={manual} onClick={() => setManual(!manual)} />
            {p.value && <IconButton iconProps={{ iconName: 'Delete' }} title="Bild entfernen" ariaLabel="Bild entfernen" onClick={() => p.onChange('')} />}
            {busy && <Spinner size={SpinnerSize.small} label="Wird hochgeladen …" labelPosition="right" />}
          </div>
          {manual && (
            <TextField
              value={draft}
              placeholder="https://… oder /sites/…/SiteAssets/…"
              errorMessage={urlError || undefined}
              onChange={(_e, x) => setDraft(x || '')}
              onBlur={() => { if (!urlError && draft !== p.value) { p.onChange(safeImageUrl(draft)); } }}
              onKeyDown={e => { if (e.key === 'Enter' && !urlError) { p.onChange(safeImageUrl(draft)); } }}
            />
          )}
          <div className={error ? styles.dsError : styles.dsHint}>{error || p.hint}</div>
        </div>
      </div>
    </div>
  );
};

/** Auswahl als Schaltflächen-Gruppe (Liste statt Eintippen) */
function Choice<T extends string>(p: { label: string; value: T; options: { key: T; text: string; icon?: string }[]; onChange: (v: T) => void }): JSX.Element {
  return (
    <div className={styles.dsField}>
      <div className={styles.dsLabel}>{p.label}</div>
      <div className={styles.dsChoices} role="radiogroup" aria-label={p.label}>
        {p.options.map(o => (
          <button
            key={o.key}
            type="button"
            role="radio"
            aria-checked={p.value === o.key}
            className={`${styles.dsChoice} ${p.value === o.key ? styles.dsChoiceOn : ''}`}
            onClick={() => p.onChange(o.key)}
          >
            {o.icon && <Icon iconName={o.icon} />}
            <span>{o.text}</span>
          </button>
        ))}
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------------------------------------------
// Bereich „Design“
// ---------------------------------------------------------------------------------------------------------------
export const DesignSettings: React.FC<IDesignSettingsProps> = props => {
  const d = props.design;
  const [images, setImages] = React.useState<IAssetImage[] | undefined>(undefined);
  const loading = React.useRef(false);
  const loadImages = (): void => {
    if (!props.onListImages || loading.current) {
      return;
    }
    loading.current = true;
    props.onListImages().then(list => { loading.current = false; setImages(list); }, () => { loading.current = false; setImages([]); });
  };
  /** Einzelwert ändern – danach gilt das Design als „angepasst“ */
  const set = (patch: Partial<IDesignSettings>): void => props.onChange(normalizeDesign({ ...d, ...patch, preset: 'custom' }));
  const presetName = (DESIGN_PRESETS.filter(x => x.key === d.preset)[0] || { name: 'Angepasst' }).name;
  const colorful = d.headerStyle === 'gradient' || d.headerStyle === 'pattern' || d.headerStyle === 'image' || d.headerStyle === 'transparent';

  return (
    <>
      <div className={`${styles.setCard} ${styles.dsCurrent}`}>
        <DesignMini design={d} themeAccent={props.themeAccent} large={true} />
        <div className={styles.dsCurrentText}>
          <div className={styles.dsCurrentName}>{presetName}{d.preset === 'custom' && <span className={styles.dsTag}>angepasst</span>}</div>
          <div className={styles.dsHint}>
            Änderungen sind sofort im Cockpit sichtbar. Eine Vorlage setzt Farben, Kopf, Navigation, Hintergrund und Form –
            Logo und eigene Bilder bleiben erhalten.
          </div>
          <DefaultButton text="Auf Standard zurücksetzen" iconProps={{ iconName: 'Undo' }} onClick={() => props.onChange({ ...DEFAULT_DESIGN, logoUrl: d.logoUrl })} />
        </div>
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Vorlagen</div>
        <div className={styles.dsPresets}>
          {DESIGN_PRESETS.map(p => {
            const preview = applyPreset(d, p.key);
            return (
              <button
                key={p.key}
                type="button"
                className={`${styles.dsPreset} ${d.preset === p.key ? styles.dsPresetOn : ''}`}
                aria-pressed={d.preset === p.key}
                onClick={() => props.onChange(applyPreset(d, p.key))}
              >
                <DesignMini design={preview} themeAccent={props.themeAccent} />
                <span className={styles.dsPresetName}>{p.name}</span>
                <span className={styles.dsPresetDesc}>{p.description}</span>
              </button>
            );
          })}
        </div>
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Logo</div>
        <ImagePicker
          label="Logo"
          kind="logo"
          value={d.logoUrl}
          contain={true}
          hint="Am besten das offizielle Logo als SVG oder PNG mit transparentem Hintergrund (max. 5 MB). Es wird in „Websiteobjekte/CoE Cockpit“ abgelegt."
          images={images}
          onLoadImages={loadImages}
          onUpload={props.onUploadImage}
          onChange={url => set({ logoUrl: url })}
        />
        <div className={styles.setGrid2}>
          <Choice label="Größe" value={d.logoSize} onChange={x => set({ logoSize: x })}
            options={[{ key: 's', text: 'Klein' }, { key: 'm', text: 'Mittel' }, { key: 'l', text: 'Groß' }, { key: 'xl', text: 'Sehr groß' }]} />
          <Choice label="Fläche hinter dem Logo" value={d.logoPlate} onChange={x => set({ logoPlate: x })}
            options={[{ key: 'auto', text: 'Automatisch' }, { key: 'light', text: 'Weiß' }, { key: 'none', text: 'Keine' }]} />
        </div>
        <Toggle label="Symbol neben dem Titel zeigen, wenn kein Logo gesetzt ist" checked={d.showMark} onChange={(_e, c) => set({ showMark: !!c })} />
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Farbe</div>
        <Swatches label="Akzentfarbe (Schaltflächen, Markierungen, Auswahl)" value={d.accent} themeOption="Farbe des SharePoint-Themes der Website" themeColor={props.themeAccent} onChange={c => set({ accent: c })}
          exclude={['#ffffff', '#f2f2f2', '#eef2f7']} />
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Kopfbereich</div>
        <Choice label="Stil" value={d.headerStyle} onChange={x => set({ headerStyle: x })} options={[
          { key: 'plain', text: 'Hell', icon: 'CircleRing' },
          { key: 'accent', text: 'Akzentfarbe', icon: 'CircleFill' },
          { key: 'gradient', text: 'Farbverlauf', icon: 'Color' },
          { key: 'pattern', text: 'Verlauf mit Muster', icon: 'GridViewSmall' },
          { key: 'image', text: 'Bild', icon: 'Photo2' },
          { key: 'transparent', text: 'Auf Hintergrund', icon: 'Mirrored' }
        ]} />
        {(d.headerStyle === 'gradient' || d.headerStyle === 'pattern' || d.headerStyle === 'image') && (
          <div className={styles.setGrid2}>
            <Swatches label="Farbe links" value={d.headerColor1} onChange={c => set({ headerColor1: c })} />
            <Swatches label="Farbe rechts" value={d.headerColor2} onChange={c => set({ headerColor2: c })} />
          </div>
        )}
        {d.headerStyle === 'pattern' && (
          <Dropdown label="Muster" options={PATTERNS.map(x => ({ key: x.key, text: x.name }))} selectedKey={d.headerPattern}
            onChange={(_e, o) => o && set({ headerPattern: o.key as IDesignSettings['headerPattern'] })} />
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
          <Slider label="Abdunkeln (für gut lesbare Schrift)" min={0} max={80} step={5} value={d.headerOverlay} valueFormat={x => `${x} %`}
            onChange={x => set({ headerOverlay: x })} />
        )}
        {d.headerStyle === 'transparent' && d.pageBackground === 'none' && (
          <div className={styles.dsHint}><Icon iconName="Info" /> „Auf Hintergrund“ wirkt erst mit einem Seitenhintergrund (unten).</div>
        )}
        <div className={styles.setGrid2}>
          <Choice label="Höhe" value={d.headerSize} onChange={x => set({ headerSize: x })}
            options={[{ key: 'compact', text: 'Kompakt' }, { key: 'normal', text: 'Normal' }, { key: 'banner', text: 'Banner' }]} />
          <Toggle label="Signallinie unter dem Kopf" checked={d.accentLine !== 'none'} onChange={(_e, c) => set({ accentLine: c ? 'full' : 'none' })} />
        </div>
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Navigation</div>
        <Choice label="Seitenleiste" value={d.navStyle} onChange={x => set({ navStyle: x })} options={[
          { key: 'light', text: 'Hellgrau' },
          { key: 'white', text: 'Weiß' },
          { key: 'dark', text: 'Dunkel' },
          { key: 'accent', text: 'Akzentfarbe' },
          { key: 'glass', text: 'Glas' }
        ]} />
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Hintergrund</div>
        <Choice label="Seitenhintergrund" value={d.pageBackground} onChange={x => set({ pageBackground: x })} options={[
          { key: 'none', text: 'Keiner' },
          { key: 'color', text: 'Farbe' },
          { key: 'pattern', text: 'Muster' },
          { key: 'image', text: 'Bild' }
        ]} />
        {(d.pageBackground === 'color' || d.pageBackground === 'pattern') && (
          <Swatches label="Grundfarbe" value={d.pageColor} onChange={c => set({ pageColor: c })} />
        )}
        {d.pageBackground === 'pattern' && (
          <Dropdown label="Muster" options={PATTERNS.map(x => ({ key: x.key, text: x.name }))} selectedKey={d.pagePattern}
            onChange={(_e, o) => o && set({ pagePattern: o.key as IDesignSettings['pagePattern'] })} />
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
            <Slider label="Abdunkeln" min={0} max={80} step={5} value={d.pageOverlay} valueFormat={x => `${x} %`} onChange={x => set({ pageOverlay: x })} />
          </>
        )}
        {d.pageBackground !== 'none' && !colorful && d.headerStyle === 'plain' && (
          <div className={styles.dsHint}><Icon iconName="Info" /> Tipp: Mit Kopf-Stil „Auf Hintergrund“ liegt auch der Kopf direkt auf dem Hintergrund.</div>
        )}
      </div>

      <div className={styles.setCard}>
        <div className={styles.dsSectionTitle}>Form und Schrift</div>
        <Choice label="Karten" value={d.cardStyle} onChange={x => set({ cardStyle: x })}
          options={[{ key: 'flat', text: 'Flach mit Rahmen' }, { key: 'raised', text: 'Mit Schatten' }, { key: 'glass', text: 'Glas (über Hintergrund)' }]} />
        <Choice label="Ecken" value={d.corners} onChange={x => set({ corners: x })}
          options={[{ key: 'square', text: 'Eckig' }, { key: 'soft', text: 'Leicht abgerundet' }, { key: 'round', text: 'Rund' }]} />
        <Dropdown label="Schrift" options={FONTS.map(f => ({ key: f.key, text: f.name }))} selectedKey={d.font}
          onRenderOption={o => <span style={{ fontFamily: (FONTS.filter(f => f.key === (o && o.key))[0] || FONTS[0]).stack }}>{o ? o.text : ''}</span>}
          onChange={(_e, o) => o && set({ font: o.key as IDesignSettings['font'] })} />
      </div>
    </>
  );
};
