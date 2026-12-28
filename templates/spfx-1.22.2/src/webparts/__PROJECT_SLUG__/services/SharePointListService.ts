import { SPHttpClient, type SPHttpClientResponse } from "@microsoft/sp-http";
import {
  type IAttachmentItem,
  type IListQueryOptions,
  type IPagedResult
} from "../models/SharePointModels";
import {
  ensureOkResponse,
  getRetryDelayMs,
  isThrottledStatus,
  parseJsonOrEmpty
} from "../utils/errorUtils";
import { buildListItemsUrl, buildODataQueryString, escapeODataString } from "../utils/odataUtils";
import { isValidPositiveInteger, normalizeSiteUrl } from "../utils/sanitizationUtils";

const JSON_NOMETADATA = "application/json;odata=nometadata";

async function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => {
    setTimeout(resolve, ms);
  });
}

interface IRestListEnvelope<T> {
  value?: T[];
  "@odata.nextLink"?: string;
  "odata.nextLink"?: string;
  d?: {
    results?: T[];
    __next?: string;
  };
}

/**
 * Reusable SharePoint List CRUD, query, pagination, lookup, and attachment service.
 * Uses `odata=nometadata` by default, validates HTTP responses consistently, handles
 * empty/204 responses, and retries transient HTTP 429/503 throttling responses.
 */
export class SharePointListService {
  private async _getWithRetry(
    client: SPHttpClient,
    url: string,
    operation: string,
    maxRetries: number = 2
  ): Promise<SPHttpClientResponse> {
    let attempt = 0;
    while (true) {
      const response = await client.get(url, SPHttpClient.configurations.v1, {
        headers: { Accept: JSON_NOMETADATA }
      });

      if (response.ok) {
        return response;
      }

      if (isThrottledStatus(response.status) && attempt < maxRetries) {
        await sleep(getRetryDelayMs(response, attempt));
        attempt += 1;
        continue;
      }

      await ensureOkResponse(response, url, operation);
      return response;
    }
  }

  /**
   * Fetches a single page of items from a SharePoint list.
   */
  public async getItems<T = Record<string, unknown>>(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    options?: IListQueryOptions
  ): Promise<IPagedResult<T>> {
    const query = buildODataQueryString(options);
    const endpoint = buildListItemsUrl(siteUrl, listTitle, query);
    const response = await this._getWithRetry(
      client,
      endpoint,
      `getItems(${listTitle})`,
      options?.maxRetries ?? 2
    );

    const data = await parseJsonOrEmpty<IRestListEnvelope<T>>(response);
    const items = Array.isArray(data?.value)
      ? data.value
      : Array.isArray(data?.d?.results)
        ? data.d.results
        : [];
    const nextLink =
      data?.["@odata.nextLink"] || data?.["odata.nextLink"] || data?.d?.__next || undefined;

    return {
      items,
      nextLink,
      hasMore: !!nextLink
    };
  }

  /**
   * Fetches all items from a list by following OData continuation links (`nextLink`).
   */
  public async getAllItems<T = Record<string, unknown>>(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    options?: IListQueryOptions,
    maxPages: number = 50
  ): Promise<T[]> {
    const pageSize = options?.top ?? 500;
    const allItems: T[] = [];
    let nextUrl: string | undefined = buildListItemsUrl(
      siteUrl,
      listTitle,
      buildODataQueryString({ ...options, top: pageSize })
    );
    let pageCount = 0;

    while (nextUrl && pageCount < maxPages) {
      const response = await this._getWithRetry(
        client,
        nextUrl,
        `getAllItems(${listTitle})`,
        options?.maxRetries ?? 2
      );
      const data = await parseJsonOrEmpty<IRestListEnvelope<T>>(response);
      const items = Array.isArray(data?.value)
        ? data.value
        : Array.isArray(data?.d?.results)
          ? data.d.results
          : [];
      allItems.push(...items);

      nextUrl =
        data?.["@odata.nextLink"] || data?.["odata.nextLink"] || data?.d?.__next || undefined;
      pageCount += 1;
    }

    return allItems;
  }

  /**
   * Convenience helper for dropdown/lookup lists (selects `Id,Title` by default).
   */
  public async getLookupItems<T = { Id: number; Title: string }>(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    options?: IListQueryOptions
  ): Promise<T[]> {
    const merged: IListQueryOptions = {
      select: options?.select ?? ["Id", "Title"],
      orderBy: options?.orderBy ?? "Title asc",
      top: options?.top ?? 500,
      filter: options?.filter,
      expand: options?.expand,
      maxRetries: options?.maxRetries
    };
    const result = await this.getItems<T>(client, siteUrl, listTitle, merged);
    return result.items;
  }

  /**
   * Creates a new list item and returns the parsed JSON item.
   */
  public async createItem<T = Record<string, unknown>>(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    payload: Record<string, unknown>
  ): Promise<T> {
    const endpoint = buildListItemsUrl(siteUrl, listTitle);
    const response = await client.post(endpoint, SPHttpClient.configurations.v1, {
      headers: {
        Accept: JSON_NOMETADATA,
        "Content-Type": JSON_NOMETADATA
      },
      body: JSON.stringify(payload)
    });

    await ensureOkResponse(response, endpoint, `createItem(${listTitle})`);
    const created = await parseJsonOrEmpty<T>(response);
    return (created ?? ({} as T));
  }

  /**
   * Updates an existing list item using `MERGE`.
   * Properly validates HTTP status and handles HTTP 204 No Content responses.
   */
  public async updateItem(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    itemId: number,
    payload: Record<string, unknown>,
    etag: string = "*"
  ): Promise<boolean> {
    if (!isValidPositiveInteger(itemId)) {
      throw new Error(`[SharePointListService] Invalid item ID: ${String(itemId)}`);
    }
    const base = normalizeSiteUrl(siteUrl);
    const safeTitle = escapeODataString(listTitle);
    const endpoint = `${base}/_api/web/lists/getbytitle('${safeTitle}')/items(${itemId})`;

    const response = await client.post(endpoint, SPHttpClient.configurations.v1, {
      headers: {
        Accept: JSON_NOMETADATA,
        "Content-Type": JSON_NOMETADATA,
        "IF-MATCH": etag || "*",
        "X-HTTP-Method": "MERGE"
      },
      body: JSON.stringify(payload)
    });

    await ensureOkResponse(response, endpoint, `updateItem(${listTitle}, ${itemId})`);
    return true;
  }

  /**
   * Deletes a list item by numeric ID (treats HTTP 204, 200, and 404 as deleted).
   */
  public async deleteItem(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    itemId: number
  ): Promise<boolean> {
    if (!isValidPositiveInteger(itemId)) {
      throw new Error(`[SharePointListService] Invalid item ID: ${String(itemId)}`);
    }
    const base = normalizeSiteUrl(siteUrl);
    const safeTitle = escapeODataString(listTitle);
    const endpoint = `${base}/_api/web/lists/getbytitle('${safeTitle}')/items(${itemId})`;

    const response = await client.post(endpoint, SPHttpClient.configurations.v1, {
      headers: {
        Accept: JSON_NOMETADATA,
        "IF-MATCH": "*",
        "X-HTTP-Method": "DELETE"
      }
    });

    if (response.status === 204 || response.status === 200 || response.status === 404) {
      return true;
    }

    await ensureOkResponse(response, endpoint, `deleteItem(${listTitle}, ${itemId})`);
    return true;
  }

  /**
   * Lists attachment files attached to a specific list item.
   */
  public async getItemAttachments(
    client: SPHttpClient,
    siteUrl: string,
    listTitle: string,
    itemId: number
  ): Promise<IAttachmentItem[]> {
    if (!isValidPositiveInteger(itemId)) {
      return [];
    }
    const base = normalizeSiteUrl(siteUrl);
    const safeTitle = escapeODataString(listTitle);
    const endpoint = `${base}/_api/web/lists/getbytitle('${safeTitle}')/items(${itemId})/AttachmentFiles`;

    const response = await this._getWithRetry(
      client,
      endpoint,
      `getItemAttachments(${listTitle}, ${itemId})`
    );
    const data = await parseJsonOrEmpty<{
      value?: Array<{ FileName?: string; ServerRelativeUrl?: string }>;
    }>(response);

    return (data?.value ?? []).map((f) => ({
      name: f.FileName || "",
      serverRelativeUrl: f.ServerRelativeUrl || ""
    }));
  }
}
