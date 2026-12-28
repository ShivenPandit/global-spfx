import { SPHttpClient, type SPHttpClientResponse } from "@microsoft/sp-http";
import { type WebPartContext } from "@microsoft/sp-webpart-base";
import {
  type ICurrentUser,
  type IGraphUserProfile,
  type ISharePointUser,
  type ISharePointUserGroup
} from "../models/UserModel";
import { ensureOkResponse, parseJsonOrEmpty } from "../utils/errorUtils";
import { escapeODataString } from "../utils/odataUtils";
import { normalizeSiteUrl } from "../utils/sanitizationUtils";

export type { ICurrentUser, ISharePointUserGroup, IGraphUserProfile };

interface ILegacyPageContextLike {
  isSiteAdmin?: boolean;
}

interface ICurrentUserRestResponse {
  Id?: number;
  Title?: string;
  Email?: string;
  LoginName?: string;
  IsSiteAdmin?: boolean;
  Groups?: ISharePointUserGroup[];
  d?: {
    Id?: number;
    Title?: string;
    Email?: string;
    LoginName?: string;
    IsSiteAdmin?: boolean;
    Groups?: { results?: ISharePointUserGroup[] };
  };
}

/**
 * Fetches and caches the current SharePoint user (REST-only by default).
 * Provides an optional opt-in `getGraphProfile` helper that never mixes
 * Entra ID / Graph GUIDs with numeric SharePoint Site User IDs.
 */
export class CurrentUserService {
  private _cache: ICurrentUser | undefined;
  private _inFlight: Promise<ICurrentUser> | undefined;

  public async getCurrentUser(context: WebPartContext): Promise<ICurrentUser> {
    if (this._cache) {
      return this._cache;
    }
    if (this._inFlight) {
      return this._inFlight;
    }

    this._inFlight = this._fetchCurrentUser(context);
    try {
      const user = await this._inFlight;
      this._cache = user;
      return user;
    } finally {
      this._inFlight = undefined;
    }
  }

  public clearCache(): void {
    this._cache = undefined;
    this._inFlight = undefined;
  }

  /**
   * Finds SharePoint site user IDs matching an email address via escaped OData `$filter`.
   */
  public async getUserIdByEmail(
    client: SPHttpClient,
    siteUrl: string,
    email: string
  ): Promise<ISharePointUser[]> {
    const safeEmail = escapeODataString((email || "").trim());
    if (!safeEmail) {
      return [];
    }
    const endpoint = `${normalizeSiteUrl(siteUrl)}/_api/web/siteusers?$select=Id,Title,Email,LoginName,IsSiteAdmin&$filter=Email eq '${safeEmail}'`;
    const response: SPHttpClientResponse = await client.get(endpoint, SPHttpClient.configurations.v1, {
      headers: { Accept: "application/json;odata=nometadata" }
    });
    await ensureOkResponse(response, endpoint, "getUserIdByEmail");
    const data = await parseJsonOrEmpty<{ value?: ISharePointUser[] }>(response);
    return data?.value ?? [];
  }

  /**
   * Retrieves members of a SharePoint site group by name.
   */
  public async getGroupUsers(
    client: SPHttpClient,
    siteUrl: string,
    groupName: string
  ): Promise<ISharePointUser[]> {
    const safeGroup = escapeODataString((groupName || "").trim());
    if (!safeGroup) {
      return [];
    }
    const endpoint = `${normalizeSiteUrl(siteUrl)}/_api/web/sitegroups/getbyname('${safeGroup}')/users?$select=Id,Title,Email,LoginName,IsSiteAdmin`;
    const response: SPHttpClientResponse = await client.get(endpoint, SPHttpClient.configurations.v1, {
      headers: { Accept: "application/json;odata=nometadata" }
    });
    await ensureOkResponse(response, endpoint, "getGroupUsers");
    const data = await parseJsonOrEmpty<{ value?: ISharePointUser[] }>(response);
    return data?.value ?? [];
  }

  /**
   * Opt-in Microsoft Graph `/me` profile lookup.
   * Requires `User.Read` API permission only when explicitly called by the app.
   * Returns `graphId` (Entra ID GUID) separately so it is never confused with numeric SP User IDs.
   */
  public async getGraphProfile(context: WebPartContext): Promise<IGraphUserProfile> {
    const client = await context.msGraphClientFactory.getClient("3");
    const response = (await client
      .api("/me")
      .select("id,displayName,mail,userPrincipalName,jobTitle,employeeId,mobilePhone,department")
      .get()) as {
      id?: string;
      displayName?: string;
      mail?: string;
      userPrincipalName?: string;
      department?: string;
      employeeId?: string;
      mobilePhone?: string;
      jobTitle?: string;
    };

    return {
      graphId: response.id || "",
      displayName: response.displayName || "",
      email: response.mail || response.userPrincipalName || "",
      userPrincipalName: response.userPrincipalName || "",
      department: response.department,
      employeeId: response.employeeId,
      mobilePhone: response.mobilePhone,
      jobTitle: response.jobTitle
    };
  }

  private async _fetchCurrentUser(context: WebPartContext): Promise<ICurrentUser> {
    const legacyCtx = context.pageContext.legacyPageContext as ILegacyPageContextLike | undefined;
    const fallback: ICurrentUser = {
      id: -1,
      displayName: context.pageContext.user.displayName || "",
      email: context.pageContext.user.email || "",
      loginName: context.pageContext.user.loginName || "",
      isSiteAdmin: !!legacyCtx?.isSiteAdmin,
      groups: []
    };

    try {
      const siteUrl = normalizeSiteUrl(context.pageContext.web.absoluteUrl);
      const endpoint = `${siteUrl}/_api/web/currentuser?$select=Id,Title,Email,LoginName,IsSiteAdmin&$expand=Groups`;
      const response: SPHttpClientResponse = await context.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        { headers: { Accept: "application/json;odata=nometadata" } }
      );

      if (!response.ok) {
        return fallback;
      }

      const raw = await parseJsonOrEmpty<ICurrentUserRestResponse>(response);
      if (!raw) {
        return fallback;
      }

      const groups = Array.isArray(raw.Groups)
        ? raw.Groups
        : Array.isArray(raw.d?.Groups?.results)
          ? raw.d.Groups.results
          : [];
      const userId = raw.Id ?? raw.d?.Id ?? -1;

      return {
        id: typeof userId === "number" && userId > 0 ? userId : -1,
        displayName: raw.Title || raw.d?.Title || fallback.displayName,
        email: fallback.email || raw.Email || raw.d?.Email || "",
        loginName: raw.LoginName || raw.d?.LoginName || fallback.loginName,
        isSiteAdmin: !!(raw.IsSiteAdmin ?? raw.d?.IsSiteAdmin) || fallback.isSiteAdmin,
        groups
      };
    } catch {
      return fallback;
    }
  }
}
