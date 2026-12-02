import * as React from 'react';

/**
 * Design-Werte, die Komponenten innerhalb des Cockpits zum Rendern brauchen (Tabellen, Zellen, Kennzahlen, Übersicht).
 * Gesetzt in CoeCockpit.tsx aus den Webpart-Einstellungen; Farben kommen weiterhin nur über CSS-Variablen.
 */
export type DesignDensity = 'compact' | 'standard' | 'comfortable';

export interface IDesignContext {
  /** 'exceptions' = nur Abweichungen farbig (normale Werte als ruhiger Text), 'all' = alle Werte als farbige Chips */
  statusStyle: 'exceptions' | 'all';
  zebra: boolean;
  /** Zeilenhöhe: 32 / 40 / 44 px */
  density: DesignDensity;
  /** Kennzahlen über Tabellen: Leiste oder Kacheln */
  kpiLayout: 'bar' | 'tiles';
  /** Übersicht: helles „Lagebild“ oder farbiger Banner */
  overviewHero: 'lagebild' | 'banner';
  /** tatsächliche Arbeitsfläche */
  workspace: 'theme' | 'light' | 'dark';
}

export const DEFAULT_DESIGN_CONTEXT: IDesignContext = {
  statusStyle: 'all', zebra: false, density: 'comfortable', kpiLayout: 'tiles', overviewHero: 'banner', workspace: 'theme'
};

export const DesignContext = React.createContext<IDesignContext>(DEFAULT_DESIGN_CONTEXT);

export function useDesign(): IDesignContext {
  return React.useContext(DesignContext);
}

/** Zeilenhöhe in Pixel */
export const ROW_HEIGHT: { [k in DesignDensity]: number } = { compact: 32, standard: 40, comfortable: 44 };
