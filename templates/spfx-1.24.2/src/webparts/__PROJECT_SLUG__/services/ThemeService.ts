import { type IReadonlyTheme } from "@microsoft/sp-component-base";

export interface IThemeState {
  isDarkTheme: boolean;
  bodyText?: string;
  link?: string;
  linkHovered?: string;
}

/**
 * Applies SharePoint semantic theme colors as CSS custom properties on the web part root element.
 */
export function applySharePointTheme(
  rootElement: HTMLElement,
  theme: IReadonlyTheme | undefined
): IThemeState {
  if (!theme) {
    return { isDarkTheme: false };
  }

  const semanticColors = theme.semanticColors;
  if (semanticColors) {
    rootElement.style.setProperty("--bodyText", semanticColors.bodyText || null);
    rootElement.style.setProperty("--link", semanticColors.link || null);
    rootElement.style.setProperty("--linkHovered", semanticColors.linkHovered || null);
  }

  return {
    isDarkTheme: !!theme.isInverted,
    bodyText: semanticColors?.bodyText,
    link: semanticColors?.link,
    linkHovered: semanticColors?.linkHovered
  };
}
