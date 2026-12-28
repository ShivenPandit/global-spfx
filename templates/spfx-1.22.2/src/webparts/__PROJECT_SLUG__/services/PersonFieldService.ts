import { SPHttpClient, type SPHttpClientResponse } from "@microsoft/sp-http";
import {
  type IDirectoryUser,
  type INormalizedPersonValue,
  type ISharePointUser,
  resolveDirectoryUserEmail
} from "../models/UserModel";
import { ensureOkResponse, parseJsonOrEmpty } from "../utils/errorUtils";
import {
  extractEmailFromLoginName,
  isValidPositiveInteger,
  normalizeSiteUrl,
  normalizeUserLogon
} from "../utils/sanitizationUtils";

interface ICacheEntry {
  user: ISharePointUser;
  timestamp: number;
}

interface IRawPersonObject {
  Id?: number;
  id?: number;
  Title?: string;
  title?: string;
  LookupValue?: string;
  EMail?: string;
  Email?: string;
  email?: string;
  Mail?: string;
  LoginName?: string;
  loginName?: string;
  Name?: string;
  name?: string;
  UserName?: string;
  IsSiteAdmin?: boolean;
  d?: IRawPersonObject;
}

/**
 * Reusable SharePoint Person or Group (`SPFieldUser`) service.
 * Features site-aware caching, concurrent in-flight request deduplication,
 * strict numeric ID validation, and generic OData payload/extraction helpers.
 */
export class PersonFieldService {
  private static _userCache: Map<string, ICacheEntry> = new Map<string, ICacheEntry>();
  private static _inFlight: Map<string, Promise<ISharePointUser | undefined>> = new Map<
    string,
    Promise<ISharePointUser | undefined>
  >();
  private static readonly CACHE_TTL_MS: number = 10 * 60 * 1000; // 10 minutes

  public static normalizeLogon(identifier?: string): string {
    return normalizeUserLogon(identifier);
  }

  public static clearCache(siteUrl?: string): void {
    if (siteUrl) {
      const prefix = `${normalizeSiteUrl(siteUrl).toLowerCase()}::`;
      this._userCache.forEach((_val, key) => {
        if (key.startsWith(prefix)) {
          this._userCache.delete(key);
        }
      });
      this._inFlight.forEach((_val, key) => {
        if (key.startsWith(prefix)) {
          this._inFlight.delete(key);
        }
      });
      return;
    }
    this._userCache.clear();
    this._inFlight.clear();
  }

  /**
   * Resolves an email, UPN, claims login, or directory user object to a valid
   * numeric SharePoint Site User ID via `_api/web/ensureUser`.
   */
  public static async resolveUser(
    client: SPHttpClient,
    siteUrl: string,
    identity: string | Partial<IDirectoryUser>
  ): Promise<ISharePointUser> {
    if (!client) {
      throw new Error("[PersonFieldService] SPHttpClient instance is required.");
    }
    const cleanSiteUrl = normalizeSiteUrl(siteUrl);
    if (!cleanSiteUrl) {
      throw new Error("[PersonFieldService] SharePoint siteUrl is required.");
    }

    let rawLogon = "";
    if (typeof identity === "string") {
      rawLogon = identity.trim();
    } else if (identity && typeof identity === "object") {
      rawLogon = resolveDirectoryUserEmail(identity);
    }

    if (!rawLogon) {
      throw new Error("[PersonFieldService] No valid email or userPrincipalName provided.");
    }

    const siteKey = cleanSiteUrl.toLowerCase();
    const normLogon = this.normalizeLogon(rawLogon);
    const cacheKey = `${siteKey}::${normLogon}`;
    const now = Date.now();

    const cached = this._userCache.get(cacheKey);
    if (cached && now - cached.timestamp < this.CACHE_TTL_MS) {
      return cached.user;
    }

    const existingPromise = this._inFlight.get(cacheKey);
    if (existingPromise) {
      const result = await existingPromise;
      if (result) {
        return result;
      }
      throw new Error(`[PersonFieldService] Unable to resolve user '${rawLogon}'.`);
    }

    const promise = (async (): Promise<ISharePointUser | undefined> => {
      try {
        const endpoint = `${cleanSiteUrl}/_api/web/ensureUser`;
        const response: SPHttpClientResponse = await client.post(
          endpoint,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: "application/json;odata=nometadata",
              "Content-Type": "application/json;odata=verbose"
            },
            body: JSON.stringify({ logonName: rawLogon })
          }
        );

        await ensureOkResponse(response, endpoint, "ensureUser");
        const raw = await parseJsonOrEmpty<IRawPersonObject>(response);
        const data = raw?.d || raw;
        const id = Number(data?.Id ?? data?.id);

        if (!isValidPositiveInteger(id)) {
          throw new Error(
            `[PersonFieldService] ensureUser returned an invalid User ID for '${rawLogon}'.`
          );
        }

        const loginName = String(data?.LoginName || data?.loginName || rawLogon).trim();
        const email =
          String(
            data?.Email ||
              data?.email ||
              data?.EMail ||
              (typeof identity === "object" ? identity.mail : "") ||
              ""
          ).trim() || extractEmailFromLoginName(loginName);

        const resolved: ISharePointUser = {
          Id: id,
          Title: String(
            data?.Title ||
              data?.title ||
              (typeof identity === "object" ? identity.displayName : "") ||
              rawLogon
          ).trim(),
          Email: email,
          LoginName: loginName,
          IsSiteAdmin: !!data?.IsSiteAdmin
        };

        const ts = Date.now();
        this._userCache.set(cacheKey, { user: resolved, timestamp: ts });
        this._userCache.set(`${siteKey}::id::${id}`, { user: resolved, timestamp: ts });
        if (resolved.Email) {
          this._userCache.set(`${siteKey}::${this.normalizeLogon(resolved.Email)}`, {
            user: resolved,
            timestamp: ts
          });
        }

        return resolved;
      } finally {
        this._inFlight.delete(cacheKey);
      }
    })();

    this._inFlight.set(cacheKey, promise);
    const user = await promise;
    if (!user) {
      throw new Error(`[PersonFieldService] Unable to resolve user '${rawLogon}'.`);
    }
    return user;
  }

  /**
   * Resolves a SharePoint numeric Site User ID via `_api/web/getUserById`.
   * Includes both site-aware caching and concurrent in-flight deduplication.
   */
  public static async resolveUserById(
    client: SPHttpClient,
    siteUrl: string,
    userId: number
  ): Promise<ISharePointUser | undefined> {
    if (!client || !siteUrl || !isValidPositiveInteger(userId)) {
      return undefined;
    }

    const cleanSiteUrl = normalizeSiteUrl(siteUrl);
    const siteKey = cleanSiteUrl.toLowerCase();
    const cacheKey = `${siteKey}::id::${userId}`;
    const now = Date.now();

    const cached = this._userCache.get(cacheKey);
    if (cached && now - cached.timestamp < this.CACHE_TTL_MS) {
      return cached.user;
    }

    const existingPromise = this._inFlight.get(cacheKey);
    if (existingPromise) {
      return existingPromise;
    }

    const promise = (async (): Promise<ISharePointUser | undefined> => {
      try {
        const endpoint = `${cleanSiteUrl}/_api/web/getUserById(${userId})?$select=Id,Title,Email,LoginName,IsSiteAdmin`;
        const response: SPHttpClientResponse = await client.get(
          endpoint,
          SPHttpClient.configurations.v1,
          { headers: { Accept: "application/json;odata=nometadata" } }
        );
        if (!response.ok) {
          return undefined;
        }
        const raw = await parseJsonOrEmpty<IRawPersonObject>(response);
        const data = raw?.d || raw;
        if (!data) {
          return undefined;
        }

        const loginName = String(data.LoginName || data.loginName || "").trim();
        const email =
          String(data.Email || data.email || data.EMail || "").trim() ||
          extractEmailFromLoginName(loginName);

        const resolved: ISharePointUser = {
          Id: Number(data.Id ?? data.id ?? userId),
          Title: String(data.Title || data.title || "").trim(),
          Email: email,
          LoginName: loginName,
          IsSiteAdmin: !!data.IsSiteAdmin
        };

        this._userCache.set(cacheKey, { user: resolved, timestamp: Date.now() });
        return resolved;
      } catch {
        return undefined;
      } finally {
        this._inFlight.delete(cacheKey);
      }
    })();

    this._inFlight.set(cacheKey, promise);
    return promise;
  }

  /**
   * Builds a SharePoint REST payload property for a single-person field (`FieldNameId: number | null`).
   */
  public static formatPersonFieldPayload(
    internalFieldName: string,
    user: ISharePointUser | number | null | undefined
  ): Record<string, number | null> {
    const cleanName = (internalFieldName || "").trim();
    if (!cleanName) {
      throw new Error("[PersonFieldService] Internal field name must be specified.");
    }
    const targetKey = cleanName.endsWith("Id") ? cleanName : `${cleanName}Id`;

    if (user === null || user === undefined) {
      return { [targetKey]: null };
    }

    const userId = typeof user === "number" ? user : user.Id;
    if (!isValidPositiveInteger(userId)) {
      throw new Error(
        `[PersonFieldService] Invalid user ID for column '${cleanName}': ${String(userId)}`
      );
    }

    return { [targetKey]: userId };
  }

  /**
   * Builds a SharePoint REST payload property for a multi-person field.
   * Defaults to `{ results: number[] }` which works with both `odata=verbose` and `odata=nometadata`.
   */
  public static formatMultiPersonFieldPayload(
    internalFieldName: string,
    users: Array<ISharePointUser | number> | null | undefined,
    format: "results" | "flat" = "results"
  ): Record<string, number[] | { results: number[] }> {
    const cleanName = (internalFieldName || "").trim();
    if (!cleanName) {
      throw new Error("[PersonFieldService] Internal field name must be specified.");
    }
    const targetKey = cleanName.endsWith("Id") ? cleanName : `${cleanName}Id`;

    const validIds: number[] = [];
    if (Array.isArray(users)) {
      for (const entry of users) {
        const id = typeof entry === "number" ? entry : entry?.Id;
        if (isValidPositiveInteger(id) && validIds.indexOf(id) === -1) {
          validIds.push(id);
        }
      }
    }

    return format === "flat" ? { [targetKey]: validIds } : { [targetKey]: { results: validIds } };
  }

  /**
   * Extracts a normalized single Person field value from expanded objects or flat `<Field>Id`.
   */
  public static extractPersonField(
    rawItem: Record<string, unknown> | undefined,
    internalFieldName: string
  ): INormalizedPersonValue | undefined {
    if (!rawItem || typeof rawItem !== "object") {
      return undefined;
    }

    const personRaw = rawItem[internalFieldName];
    const idKey = internalFieldName.endsWith("Id") ? internalFieldName : `${internalFieldName}Id`;
    const flatId = rawItem[idKey];

    if (personRaw && typeof personRaw === "object") {
      const target = (Array.isArray(personRaw) ? personRaw[0] : personRaw) as
        | IRawPersonObject
        | undefined;
      if (!target) {
        return undefined;
      }

      const id = Number(target.Id !== undefined ? target.Id : target.id);
      const loginName = String(
        target.LoginName || target.loginName || target.Name || target.name || target.UserName || ""
      ).trim();
      const email =
        String(target.EMail || target.Email || target.email || target.Mail || "").trim() ||
        extractEmailFromLoginName(loginName);
      const name = String(target.Title || target.title || target.LookupValue || "").trim();

      return {
        id: isValidPositiveInteger(id) ? id : undefined,
        name,
        email,
        loginName: loginName || email
      };
    }

    if (flatId !== undefined && flatId !== null) {
      const numericId = Number(flatId);
      if (isValidPositiveInteger(numericId)) {
        return {
          id: numericId,
          name: "",
          email: "",
          loginName: ""
        };
      }
    }

    return undefined;
  }

  /**
   * Extracts an array of normalized Person field values from multi-person columns.
   * Supports both `odata=nometadata` arrays and `odata=verbose` `{ results: [...] }` envelopes.
   */
  public static extractMultiPersonField(
    rawItem: Record<string, unknown> | undefined,
    internalFieldName: string
  ): INormalizedPersonValue[] {
    if (!rawItem || typeof rawItem !== "object") {
      return [];
    }

    const rawField = rawItem[internalFieldName];
    const candidates: unknown[] | undefined = Array.isArray(rawField)
      ? rawField
      : rawField &&
          typeof rawField === "object" &&
          Array.isArray((rawField as { results?: unknown[] }).results)
        ? (rawField as { results: unknown[] }).results
        : undefined;

    if (candidates) {
      const results: INormalizedPersonValue[] = [];
      for (const entry of candidates) {
        if (!entry || typeof entry !== "object") {
          continue;
        }
        const u = entry as IRawPersonObject;
        const id = Number(u.Id !== undefined ? u.Id : u.id);
        const validId = isValidPositiveInteger(id) ? id : undefined;
        const name = String(u.Title || u.title || u.LookupValue || "").trim();
        const loginName = String(u.Name || u.name || u.LoginName || u.loginName || "").trim();
        const email =
          String(u.EMail || u.Email || u.email || "").trim() ||
          extractEmailFromLoginName(loginName);

        if (!validId && !name && !email && !loginName) {
          continue;
        }

        results.push({ id: validId, name, email, loginName });
      }
      return results;
    }

    const single = this.extractPersonField(rawItem, internalFieldName);
    return single ? [single] : [];
  }
}
