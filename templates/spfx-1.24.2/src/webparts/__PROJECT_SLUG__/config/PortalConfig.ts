export interface IPortalConfig {
  /** Human-readable application title shown in document.title and AppLayout header. */
  appTitle: string;
  /** Unique CSS scope root class for Tailwind utility isolation. */
  cssRootClass: string;
  /** Enable full-width Enterprise Portal layout behavior. */
  portalMode: boolean;
  /** Hide native SharePoint header, suite bar, left nav, comments, and footer. */
  hideChrome: boolean;
  /** Remove SharePoint canvas width constraints, margins, and padding. */
  fullscreen: boolean;
  /** Override document.title while mounted (restored on dispose). */
  setDocumentTitle: boolean;
}

export const DEFAULT_PORTAL_CONFIG: IPortalConfig = {
  appTitle: "__PROJECT_TITLE__",
  cssRootClass: "__CSS_ROOT_CLASS__",
  portalMode: false,
  hideChrome: false,
  fullscreen: false,
  setDocumentTitle: false
};
