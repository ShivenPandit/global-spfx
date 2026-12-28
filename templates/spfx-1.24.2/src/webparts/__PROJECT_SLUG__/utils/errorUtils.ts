/**
 * Consistent HTTP error and response parsing helpers for SharePoint REST calls.
 * Avoids logging sensitive response bodies or user information unnecessarily.
 */

export class SharePointApiError extends Error {
  public readonly status: number;
  public readonly statusText: string;
  public readonly endpoint: string;

  public constructor(message: string, status: number, statusText: string, endpoint: string) {
    super(message);
    Object.setPrototypeOf(this, SharePointApiError.prototype);
    this.name = "SharePointApiError";
    this.status = status;
    this.statusText = statusText;
    this.endpoint = endpoint;
  }
}

export interface IHttpResponseLike {
  ok: boolean;
  status: number;
  statusText: string;
  headers?: {
    get: (name: string) => string | null;
  };
  text: () => Promise<string>;
}

/**
 * Reads an error message cleanly from a failed SharePoint REST response without dumping huge HTML bodies.
 */
export async function extractSharePointErrorMessage(response: IHttpResponseLike): Promise<string> {
  try {
    const raw = await response.text();
    if (!raw) {
      return response.statusText || `HTTP ${response.status}`;
    }
    try {
      const parsed = JSON.parse(raw) as {
        error?: { message?: { value?: string } | string };
        "odata.error"?: { message?: { value?: string } };
      };
      const odataMsg = parsed["odata.error"]?.message?.value;
      if (odataMsg) {
        return odataMsg;
      }
      const errMsg = parsed.error?.message;
      if (typeof errMsg === "string") {
        return errMsg;
      }
      if (errMsg && typeof errMsg === "object" && errMsg.value) {
        return errMsg.value;
      }
    } catch {
      // Non-JSON response; truncate for safe logging
    }
    return raw.length > 240 ? `${raw.slice(0, 240)}...` : raw;
  } catch {
    return response.statusText || `HTTP ${response.status}`;
  }
}

/**
 * Validates HTTP response status and throws a typed SharePointApiError on failure.
 */
export async function ensureOkResponse(
  response: IHttpResponseLike,
  endpoint: string,
  operation: string
): Promise<void> {
  if (response.ok) {
    return;
  }
  const message = await extractSharePointErrorMessage(response);
  throw new SharePointApiError(
    `[SharePoint] ${operation} failed (${response.status}): ${message}`,
    response.status,
    response.statusText,
    endpoint
  );
}

/**
 * Safely parses JSON from a SharePoint REST response, returning `undefined` for HTTP 204 or empty bodies.
 */
export async function parseJsonOrEmpty<T>(response: IHttpResponseLike): Promise<T | undefined> {
  if (response.status === 204) {
    return undefined;
  }
  const text = await response.text();
  if (!text || text.trim().length === 0) {
    return undefined;
  }
  return JSON.parse(text) as T;
}

/**
 * Returns `true` for retryable SharePoint throttling or transient gateway statuses.
 */
export function isThrottledStatus(status: number): boolean {
  return status === 429 || status === 503;
}

/**
 * Computes delay in ms for HTTP 429 / 503 retry using `Retry-After` header if present.
 */
export function getRetryDelayMs(response: IHttpResponseLike, attempt: number): number {
  const retryAfter = response.headers?.get("Retry-After");
  if (retryAfter) {
    const seconds = Number(retryAfter);
    if (!isNaN(seconds) && seconds > 0) {
      return Math.min(seconds * 1000, 10000);
    }
  }
  return Math.min(500 * Math.pow(2, attempt), 5000);
}
