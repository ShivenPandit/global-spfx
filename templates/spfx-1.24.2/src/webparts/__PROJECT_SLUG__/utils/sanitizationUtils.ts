/**
 * Identity normalization and safe string helpers.
 */

const CLAIMS_PREFIX_REGEX = /^i:0#\.f\|membership\|/i;
const SIMPLE_MEMBERSHIP_REGEX = /^membership\|/i;

/**
 * Strips SharePoint claims prefixes, trims whitespace, and lowercases a user logon/email
 * so cache keys remain consistent across REST and directory sources.
 */
export function normalizeUserLogon(identifier?: string): string {
  if (!identifier || typeof identifier !== "string") {
    return "";
  }
  return identifier
    .trim()
    .replace(CLAIMS_PREFIX_REGEX, "")
    .replace(SIMPLE_MEMBERSHIP_REGEX, "")
    .toLowerCase();
}

/**
 * Attempts to derive an email address from a SharePoint LoginName (including `#ext#` guest UPNs).
 */
export function extractEmailFromLoginName(loginName?: string): string {
  if (!loginName || typeof loginName !== "string") {
    return "";
  }
  const stripped = loginName
    .trim()
    .replace(CLAIMS_PREFIX_REGEX, "")
    .replace(SIMPLE_MEMBERSHIP_REGEX, "");

  if (stripped.indexOf("#ext#") !== -1) {
    const upnPart = stripped.split("#ext#")[0];
    const lastUnderscore = upnPart.lastIndexOf("_");
    if (lastUnderscore > 0) {
      return `${upnPart.substring(0, lastUnderscore)}@${upnPart.substring(lastUnderscore + 1)}`;
    }
  }

  return stripped.indexOf("@") !== -1 ? stripped : "";
}

/**
 * Trims trailing slashes from a SharePoint site URL.
 */
export function normalizeSiteUrl(siteUrl: string): string {
  return (siteUrl || "").trim().replace(/\/+$/, "");
}

/**
 * Validates that a SharePoint numeric ID (item ID or site user ID) is a positive integer.
 */
export function isValidPositiveInteger(value: unknown): value is number {
  return typeof value === "number" && !isNaN(value) && isFinite(value) && Math.floor(value) === value && value > 0;
}

/**
 * Encodes a file name safely for SharePoint REST `add(url='...')` endpoints.
 */
export function sanitizeFileName(fileName: string): string {
  const base = (fileName || "").trim();
  if (!base) {
    throw new Error("File name must not be empty.");
  }
  // Remove SharePoint-disallowed characters
  return base.replace(/[#%*:<>?/\\|]/g, "_");
}
