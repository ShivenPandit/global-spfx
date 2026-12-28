export type AppEnvironment = "development" | "uat" | "production";

export interface IEnvironmentConfig {
  name: AppEnvironment;
  label: string;
  isLocalWorkbench: boolean;
  /** Current SharePoint site absolute URL derived dynamically at runtime. */
  siteUrl: string;
  /** Optional API base URL if configured per environment (never hardcode secrets here). */
  apiBaseUrl?: string;
}

/**
 * Resolves the active environment dynamically from the current SharePoint site URL
 * without requiring rebuilds or hardcoded tenant URLs.
 */
export function resolveEnvironment(siteUrl: string): IEnvironmentConfig {
  const normalized = (siteUrl || "").toLowerCase();
  const hostname = typeof window !== "undefined" ? window.location.hostname.toLowerCase() : "";
  const isLocalWorkbench =
    hostname === "localhost" || hostname === "127.0.0.1" || normalized.indexOf("workbench") !== -1;

  if (
    isLocalWorkbench ||
    normalized.includes("-dev") ||
    normalized.includes("/dev") ||
    normalized.includes("dev.")
  ) {
    return {
      name: "development",
      label: "DEV",
      isLocalWorkbench,
      siteUrl
    };
  }

  if (
    normalized.includes("-uat") ||
    normalized.includes("/uat") ||
    normalized.includes("uat.") ||
    normalized.includes("staging") ||
    normalized.includes("-qa") ||
    normalized.includes("/qa")
  ) {
    return {
      name: "uat",
      label: "UAT",
      isLocalWorkbench: false,
      siteUrl
    };
  }

  return {
    name: "production",
    label: "PROD",
    isLocalWorkbench: false,
    siteUrl
  };
}
