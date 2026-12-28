import { type IListQueryOptions } from "../models/SharePointModels";
import { normalizeSiteUrl } from "./sanitizationUtils";

/**
 * Escapes single quotes for safe interpolation inside OData string literals.
 */
export function escapeODataString(value: string): string {
  return String(value ?? "").replace(/'/g, "''");
}

/**
 * Builds a SharePoint REST query string from strongly typed query options.
 * Safely omits empty clauses and avoids malformed `&$top=` URLs.
 */
export function buildODataQueryString(options?: IListQueryOptions): string {
  if (!options) {
    return "";
  }

  const parts: string[] = [];

  if (options.select && options.select.length > 0) {
    parts.push(`$select=${options.select.join(",")}`);
  }
  if (options.expand && options.expand.length > 0) {
    parts.push(`$expand=${options.expand.join(",")}`);
  }
  if (options.filter && options.filter.trim().length > 0) {
    parts.push(`$filter=${options.filter.trim()}`);
  }
  if (options.orderBy && options.orderBy.trim().length > 0) {
    parts.push(`$orderby=${options.orderBy.trim()}`);
  }
  if (typeof options.top === "number" && options.top > 0) {
    parts.push(`$top=${Math.floor(options.top)}`);
  }

  return parts.length > 0 ? `?${parts.join("&")}` : "";
}

/**
 * Appends `$top=<pageSize>` safely to an existing raw query string (e.g. from legacy callers).
 */
export function appendQueryParam(rawQuery: string, key: string, value: string | number): string {
  const trimmed = (rawQuery || "").trim();
  const safeKey = key.startsWith("$") ? `$${encodeURIComponent(key.slice(1))}` : encodeURIComponent(key);
  const encoded = `${safeKey}=${encodeURIComponent(String(value))}`;

  if (!trimmed) {
    return `?${encoded}`;
  }
  const normalized = trimmed.startsWith("?") ? trimmed : `?${trimmed}`;
  const lower = normalized.toLowerCase();
  const lowerKey = key.toLowerCase();
  if (lower.includes(`?${lowerKey}=`) || lower.includes(`&${lowerKey}=`)) {
    return normalized;
  }
  return `${normalized}&${encoded}`;
}

/**
 * Builds a SharePoint list items endpoint URL with escaped list title.
 */
export function buildListItemsUrl(
  siteUrl: string,
  listTitle: string,
  queryString?: string
): string {
  const base = normalizeSiteUrl(siteUrl);
  const safeTitle = escapeODataString(listTitle);
  const qs = queryString ? (queryString.startsWith("?") ? queryString : `?${queryString}`) : "";
  return `${base}/_api/web/lists/getbytitle('${safeTitle}')/items${qs}`;
}
