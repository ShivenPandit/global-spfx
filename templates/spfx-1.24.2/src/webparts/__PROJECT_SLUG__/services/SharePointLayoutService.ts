import { DisplayMode } from "@microsoft/sp-core-library";
import { type IPortalConfig } from "../config/PortalConfig";

export interface ILayoutHandle {
  dispose: () => void;
}

interface IActiveLayoutState {
  refCount: number;
  originalTitle: string | undefined;
  styleEl: HTMLStyleElement | undefined;
  observer: MutationObserver | undefined;
  debounceTimer: number | undefined;
  modifiedNodes: Map<HTMLElement, string | null>;
}

const activeLayouts = new Map<string, IActiveLayoutState>();

/**
 * Stable semantic selectors for optional SharePoint chrome hiding.
 * Deliberately avoids hashed/generated SharePoint CSS class names.
 */
const CHROME_SELECTORS = [
  "#SuiteNavWrapper",
  "#suiteBarTop",
  "#suiteBarDelta",
  "#suiteBarWrapper",
  "#O365_NavHeader",
  "#spSiteHeader",
  "#spTopPlaceholder",
  "#spTopContentPlaceholder",
  "#spCommandBar",
  "#spLeftNav",
  "#CommentsWrapper",
  "#sp-appBar",
  'div[data-automation-id="SiteHeader"]',
  'div[data-automation-id="pageHeader"]',
  'div[data-automation-id="SiteHeaderOverlay"]',
  'div[data-automation-id="MegaFooter"]',
  'div[data-automation-id="SimpleFooter"]',
  'div[data-automation-id="PageFooter"]',
  'div[data-automation-id="gradientBox"]',
  'div[data-automation-id="LeftNavGroups"]',
  'footer[role="contentinfo"]'
];

const CANVAS_SELECTORS = [
  "#spPageCanvasContent",
  ".SPCanvas",
  ".SPCanvas-canvas",
  ".CanvasZone",
  ".CanvasZoneContainer",
  ".CanvasZoneSectionContainer",
  ".CanvasSection",
  ".ControlZone",
  ".ControlZoneEmphasisBackground",
  ".sp-pageLayout-content",
  'div[data-automation-id="Canvas"]',
  'div[data-automation-id="CanvasLayout"]',
  'div[data-automation-id="CanvasZone"]',
  'div[data-automation-id="CanvasSection"]',
  'div[data-automation-id="CanvasControl"]',
  'div[data-automation-id="page-content"]'
];

function buildLayoutCss(config: IPortalConfig): string {
  const blocks: string[] = [];

  if (config.hideChrome) {
    blocks.push(`
${CHROME_SELECTORS.join(",\n")} {
  display: none !important;
  height: 0 !important;
  min-height: 0 !important;
  margin: 0 !important;
  padding: 0 !important;
  overflow: hidden !important;
}`);
  }

  if (config.fullscreen || config.portalMode) {
    const portalPinBlock = config.portalMode
      ? `
body[data-spfx-portal-active="${config.cssRootClass}"] .${config.cssRootClass} {
  position: fixed;
  top: 0;
  right: 0;
  bottom: 0;
  left: 0;
  overflow-x: hidden;
  overflow-y: auto;
}`
      : "";

    blocks.push(`
html,
body {
  overflow: hidden !important;
  margin: 0 !important;
  padding: 0 !important;
  height: 100% !important;
  width: 100% !important;
}

div[data-automation-id="contentScrollRegion"],
#workbenchPageContent,
#spPageChromeAppDiv,
.sp-appRoot,
.sp-pageLayout {
  overflow-x: hidden !important;
  overflow-y: auto !important;
  margin: 0 !important;
  padding: 0 !important;
  top: 0 !important;
  max-width: 100% !important;
  width: 100% !important;
  min-height: 0 !important;
  border: 0 !important;
}

${CANVAS_SELECTORS.join(",\n")} {
  max-width: 100% !important;
  width: 100% !important;
  margin: 0 !important;
  padding: 0 !important;
  min-height: 0 !important;
  border: 0 !important;
  box-sizing: border-box !important;
}
${portalPinBlock}

/* Keep Fluent UI dialogs, dropdowns, callouts, and People Picker portals cleanly rendered */
.ms-Layer,
.ms-Layer--fixed,
.ms-Layer-content,
.ms-Callout-container,
.ms-Callout {
  background: transparent !important;
}
.ms-Callout-main {
  background-color: #ffffff !important;
}`);
  }

  return blocks.join("\n");
}

function recordAndSetStyle(
  state: IActiveLayoutState,
  el: HTMLElement,
  cssText: string
): void {
  if (!state.modifiedNodes.has(el)) {
    state.modifiedNodes.set(el, el.getAttribute("style"));
  }
  el.style.cssText = cssText;
}

/**
 * Applies optional SharePoint layout customizations (chrome hiding, fullscreen canvas,
 * document title) safely with:
 * - Page edit-mode preservation (no chrome hiding while DisplayMode.Edit)
 * - Multi-instance reference counting
 * - Debounced MutationObserver that ignores mutations inside the app root
 * - Complete restoration of modified styles, DOM visibility, and document.title on dispose
 */
export function applySharePointLayout(
  rootElement: HTMLElement,
  config: IPortalConfig,
  displayMode: DisplayMode
): ILayoutHandle {
  const isEditing = displayMode === DisplayMode.Edit;
  const shouldModifyLayout =
    !isEditing && (config.portalMode || config.hideChrome || config.fullscreen || config.setDocumentTitle);

  if (!shouldModifyLayout) {
    return { dispose: () => undefined };
  }

  const key = config.cssRootClass;
  let state = activeLayouts.get(key);

  if (!state) {
    state = {
      refCount: 0,
      originalTitle: undefined,
      styleEl: undefined,
      observer: undefined,
      debounceTimer: undefined,
      modifiedNodes: new Map<HTMLElement, string | null>()
    };
    activeLayouts.set(key, state);
  }

  state.refCount += 1;

  if (state.refCount === 1) {
    if (config.setDocumentTitle && config.appTitle) {
      state.originalTitle = document.title;
      document.title = config.appTitle;
    }

    const css = buildLayoutCss(config);
    if (css.trim().length > 0) {
      const styleEl = document.createElement("style");
      styleEl.setAttribute("data-spfx-layout", key);
      styleEl.textContent = css;
      document.head.appendChild(styleEl);
      state.styleEl = styleEl;
    }

    if (config.fullscreen || config.portalMode) {
      document.body.setAttribute("data-spfx-portal-active", key);
      recordAndSetStyle(
        state,
        rootElement,
        `${rootElement.getAttribute("style") || ""}; width: 100%; max-width: 100%; margin: 0; padding: 0; box-sizing: border-box;`
      );
    }

    if (config.hideChrome) {
      const hideDynamicChrome = (): void => {
        for (const selector of CHROME_SELECTORS) {
          const nodes = document.querySelectorAll(selector);
          nodes.forEach((node) => {
            if (node instanceof HTMLElement && !rootElement.contains(node)) {
              if (!state!.modifiedNodes.has(node)) {
                state!.modifiedNodes.set(node, node.getAttribute("style"));
              }
              node.style.setProperty("display", "none", "important");
            }
          });
        }
      };

      hideDynamicChrome();

      state.observer = new MutationObserver((mutations) => {
        const hasExternalAddition = mutations.some(
          (m) => m.addedNodes.length > 0 && !rootElement.contains(m.target)
        );
        if (!hasExternalAddition || !state) {
          return;
        }
        if (state.debounceTimer !== undefined) {
          window.clearTimeout(state.debounceTimer);
        }
        state.debounceTimer = window.setTimeout(() => {
          hideDynamicChrome();
        }, 120);
      });

      state.observer.observe(document.body, {
        childList: true,
        subtree: true
      });
    }
  }

  let disposed = false;

  return {
    dispose: () => {
      if (disposed) {
        return;
      }
      disposed = true;

      const current = activeLayouts.get(key);
      if (!current) {
        return;
      }

      current.refCount -= 1;
      if (current.refCount > 0) {
        return;
      }

      if (current.debounceTimer !== undefined) {
        window.clearTimeout(current.debounceTimer);
        current.debounceTimer = undefined;
      }
      if (current.observer) {
        current.observer.disconnect();
        current.observer = undefined;
      }
      if (current.styleEl && current.styleEl.parentNode) {
        current.styleEl.parentNode.removeChild(current.styleEl);
        current.styleEl = undefined;
      }
      current.modifiedNodes.forEach((originalStyle, el) => {
        if (originalStyle === null) {
          el.removeAttribute("style");
        } else {
          el.setAttribute("style", originalStyle);
        }
      });
      current.modifiedNodes.clear();

      if (current.originalTitle !== undefined) {
        document.title = current.originalTitle;
        current.originalTitle = undefined;
      }

      if (document.body.getAttribute("data-spfx-portal-active") === key) {
        document.body.removeAttribute("data-spfx-portal-active");
      }
      activeLayouts.delete(key);
    }
  };
}
