import * as React from 'react';

/**
 * Status-Form: Farbe ist nie das einzige Merkmal – jede Stufe hat eine eigene Form (WCAG 1.4.1).
 * ok = Kreis, warn = Dreieck, serious = Raute, crit = Achteck, info = Kreis mit i, neutral = Ring.
 * Farbe aus den Design-Variablen --coe-sig-* (bzw. currentColor bei 'neutral').
 */
export type StatusKind = 'ok' | 'warn' | 'serious' | 'crit' | 'info' | 'neutral';

const COLOR: { [k in StatusKind]: string } = {
  ok: 'var(--coe-sig-ok, #0f9147)',
  warn: 'var(--coe-sig-warn, #a87400)',
  serious: 'var(--coe-sig-serious, #d2601a)',
  crit: 'var(--coe-sig-crit, #d42c2c)',
  info: 'var(--coe-sig-info, #3b7bd4)',
  neutral: 'currentColor'
};

/** Ton (Tone aus den Tabellen-Einstellungen) → Form */
export function shapeForTone(tone: string | undefined): StatusKind {
  switch (tone) {
    case 'success':
      return 'ok';
    case 'warning':
      return 'warn';
    case 'serious':
      return 'serious';
    case 'danger':
      return 'crit';
    case 'info':
    case 'accent':
      return 'info';
    default:
      return 'neutral';
  }
}

export const StatusShape: React.FC<{ kind: StatusKind; size?: number; title?: string; className?: string }> = ({ kind, size = 10, title, className }) => {
  const c = COLOR[kind];
  const s = size;
  let shape: JSX.Element;
  switch (kind) {
    case 'warn':
      shape = <path d={`M${s / 2} 0.6 L${s - 0.4} ${s - 0.8} L0.4 ${s - 0.8} Z`} fill={c} />;
      break;
    case 'serious':
      shape = <path d={`M${s / 2} 0 L${s} ${s / 2} L${s / 2} ${s} L0 ${s / 2} Z`} fill={c} />;
      break;
    case 'crit': {
      const a = s * 0.29;
      shape = <path d={`M${a} 0 H${s - a} L${s} ${a} V${s - a} L${s - a} ${s} H${a} L0 ${s - a} V${a} Z`} fill={c} />;
      break;
    }
    case 'info':
      shape = (
        <g>
          <circle cx={s / 2} cy={s / 2} r={s / 2} fill={c} />
          <rect x={s / 2 - s * 0.07} y={s * 0.42} width={s * 0.14} height={s * 0.34} fill="var(--coe-bg, #fff)" />
          <circle cx={s / 2} cy={s * 0.27} r={s * 0.08} fill="var(--coe-bg, #fff)" />
        </g>
      );
      break;
    case 'neutral':
      shape = <circle cx={s / 2} cy={s / 2} r={s / 2 - 1} fill="none" stroke={c} strokeWidth={1.4} />;
      break;
    case 'ok':
    default:
      shape = <circle cx={s / 2} cy={s / 2} r={s / 2} fill={c} />;
  }
  return (
    <svg className={className} width={s} height={s} viewBox={`0 0 ${s} ${s}`} aria-hidden={title ? undefined : true} role={title ? 'img' : undefined}
      aria-label={title} focusable="false" style={{ flex: 'none', display: 'inline-block', verticalAlign: 'middle' }}>
      {shape}
    </svg>
  );
};
