import type { IReadonlyTheme } from '@microsoft/sp-component-base';

/**
 * Überträgt die Farben des aktuellen SharePoint-Themes (inkl. Abschnittsvarianten)
 * als CSS-Variablen auf das Webpart-Element. Alle Webparts färben sich damit
 * automatisch passend zum Site-Theme ein – ohne fest codierte Markenfarben.
 */
export function applyThemeVariables(element: HTMLElement, theme: IReadonlyTheme | undefined): void {
  if (!theme) {
    return;
  }
  const s = theme.semanticColors || {};
  const p = theme.palette || {};
  const set = (name: string, value: string | undefined): void => {
    element.style.setProperty(name, value || null);
  };

  set('--hx-text', s.bodyText);
  set('--hx-subtext', s.bodySubtext);
  set('--hx-bg', s.bodyBackground);
  set('--hx-card', s.cardStandoutBackground || s.bodyStandoutBackground);
  set('--hx-divider', s.bodyDivider);
  set('--hx-link', s.link);
  set('--hx-link-hover', s.linkHovered);
  set('--hx-accent', p.themePrimary);
  set('--hx-accent-dark', p.themeDarker);
  set('--hx-accent-soft', p.themeLighter);
  set('--hx-on-accent', s.primaryButtonText);
  set('--hx-soft', p.neutralLighter);
  set('--hx-border', p.neutralQuaternaryAlt);
  set('--hx-error', s.errorText);
}
