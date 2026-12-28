import { SPHttpClient } from "@microsoft/sp-http";
import { type WebPartContext } from "@microsoft/sp-webpart-base";
import { useCallback, useMemo } from "react";
import {
  type IAttachmentItem,
  type ILegacyVerboseItemResponse,
  type ILegacyVerboseListResponse
} from "../models/SharePointModels";
import { CurrentUserService } from "../services/CurrentUserService";
import { DocumentLibraryService } from "../services/DocumentLibraryService";
import { SharePointListService } from "../services/SharePointListService";
import { ensureOkResponse, parseJsonOrEmpty } from "../utils/errorUtils";
import { buildListItemsUrl } from "../utils/odataUtils";

/**
 * Backward-compatible React hooks wrapping the improved reusable SharePoint services.
 * Preserves familiar function names from legacy `fetchHooks.tsx` while eliminating
 * duplicate code, silent error swallowing, and unsafe OData concatenation.
 */

export function useUIOperations(): {
  cancel: (siteUrl: string) => void;
  loadCss: (id: string, url: string) => void;
} {
  const cancel = useCallback((siteUrl: string): void => {
    window.location.href = siteUrl;
  }, []);

  const loadCss = useCallback((id: string, url: string): void => {
    if (document.getElementById(id)) {
      return;
    }
    const link = document.createElement("link");
    link.id = id;
    link.rel = "stylesheet";
    link.type = "text/css";
    link.href = url;
    document.head.appendChild(link);
  }, []);

  return { cancel, loadCss };
}

export function useUserOperations(): {
  getCurrentUserGroups: (
    requester: SPHttpClient,
    siteUrl: string
  ) => Promise<ILegacyVerboseItemResponse<Record<string, unknown>>>;
  getUserId: (
    requester: SPHttpClient,
    siteUrl: string,
    email: string
  ) => Promise<ILegacyVerboseListResponse<Record<string, unknown>>>;
  getSPGroupUsers: (
    requester: SPHttpClient,
    siteUrl: string,
    groupName: string
  ) => Promise<ILegacyVerboseListResponse<Record<string, unknown>>>;
} {
  const userService = useMemo(() => new CurrentUserService(), []);

  const getCurrentUserGroups = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string
    ): Promise<ILegacyVerboseItemResponse<Record<string, unknown>>> => {
      const endpoint = `${siteUrl.replace(/\/+$/, "")}/_api/web/currentuser?$select=Title,Email,LoginName,Id,IsSiteAdmin&$expand=Groups`;
      const response = await requester.get(endpoint, SPHttpClient.configurations.v1, {
        headers: { Accept: "application/json;odata=nometadata" }
      });
      await ensureOkResponse(response, endpoint, "getCurrentUserGroups");
      const data = await parseJsonOrEmpty<Record<string, unknown>>(response);
      return { d: data ?? {} };
    },
    []
  );

  const getUserId = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      email: string
    ): Promise<ILegacyVerboseListResponse<Record<string, unknown>>> => {
      const users = await userService.getUserIdByEmail(requester, siteUrl, email);
      return { d: { results: users as unknown as Record<string, unknown>[] } };
    },
    [userService]
  );

  const getSPGroupUsers = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      groupName: string
    ): Promise<ILegacyVerboseListResponse<Record<string, unknown>>> => {
      const users = await userService.getGroupUsers(requester, siteUrl, groupName);
      return { d: { results: users as unknown as Record<string, unknown>[] } };
    },
    [userService]
  );

  return { getCurrentUserGroups, getUserId, getSPGroupUsers };
}

export function useListOperations(): {
  createRequest: (
    requester: SPHttpClient,
    siteUrl: string,
    data: string | Record<string, unknown>,
    listName: string
  ) => Promise<ILegacyVerboseItemResponse<Record<string, unknown>>>;
  updateItems: (
    requester: SPHttpClient,
    siteUrl: string,
    listName: string,
    itemId: string | number,
    body: string | Record<string, unknown>
  ) => Promise<boolean>;
  deleteItem: (
    spHttpClient: SPHttpClient,
    siteUrl: string,
    listName: string,
    itemId: string | number,
    _context?: WebPartContext
  ) => Promise<boolean>;
  getLookUpItems: (
    requester: SPHttpClient,
    siteUrl: string,
    listName: string
  ) => Promise<ILegacyVerboseListResponse<Record<string, unknown>>>;
  getDropDownListItems: (
    requester: SPHttpClient,
    siteUrl: string,
    listName: string
  ) => Promise<ILegacyVerboseListResponse<Record<string, unknown>>>;
  getListItems: (
    requester: SPHttpClient,
    siteUrl: string,
    listName: string,
    query: string
  ) => Promise<ILegacyVerboseListResponse<Record<string, unknown>>>;
  getListItemsWithFilter: (
    requester: SPHttpClient,
    siteUrl: string,
    listName: string,
    select: string,
    filter: string
  ) => Promise<ILegacyVerboseListResponse<Record<string, unknown>>>;
  getAllListItems: (
    requester: SPHttpClient,
    siteUrl: string,
    listName: string,
    select: string
  ) => Promise<Record<string, unknown>[]>;
  getAttachments: (
    requester: SPHttpClient,
    siteUrl: string,
    query: string,
    documentName: string
  ) => Promise<IAttachmentItem[]>;
  uploadFileToDocumentLibrary: (
    file: File,
    libraryName: string,
    spHttpClient: SPHttpClient,
    siteUrl: string,
    metadata?: Record<string, unknown>,
    overwrite?: boolean
  ) => Promise<number>;
  deleteFileFromLibrary: (
    spHttpClient: SPHttpClient,
    siteUrl: string,
    serverRelativeUrl: string
  ) => Promise<boolean>;
} {
  const listService = useMemo(() => new SharePointListService(), []);
  const libraryService = useMemo(() => new DocumentLibraryService(), []);

  const createRequest = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      data: string | Record<string, unknown>,
      listName: string
    ): Promise<ILegacyVerboseItemResponse<Record<string, unknown>>> => {
      const payload =
        typeof data === "string" ? (JSON.parse(data) as Record<string, unknown>) : data;
      const created = await listService.createItem(requester, siteUrl, listName, payload);
      return { d: created };
    },
    [listService]
  );

  const updateItems = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      listName: string,
      itemId: string | number,
      body: string | Record<string, unknown>
    ): Promise<boolean> => {
      const payload =
        typeof body === "string" ? (JSON.parse(body) as Record<string, unknown>) : body;
      return listService.updateItem(requester, siteUrl, listName, Number(itemId), payload);
    },
    [listService]
  );

  const deleteItem = useCallback(
    async (
      spHttpClient: SPHttpClient,
      siteUrl: string,
      listName: string,
      itemId: string | number
    ): Promise<boolean> => {
      return listService.deleteItem(spHttpClient, siteUrl, listName, Number(itemId));
    },
    [listService]
  );

  const getLookUpItems = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      listName: string
    ): Promise<ILegacyVerboseListResponse<Record<string, unknown>>> => {
      const items = await listService.getLookupItems<Record<string, unknown>>(
        requester,
        siteUrl,
        listName
      );
      return { d: { results: items } };
    },
    [listService]
  );

  const getDropDownListItems = getLookUpItems;

  const getListItems = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      listName: string,
      query: string
    ): Promise<ILegacyVerboseListResponse<Record<string, unknown>>> => {
      const endpoint = buildListItemsUrl(siteUrl, listName, query);
      const response = await requester.get(endpoint, SPHttpClient.configurations.v1, {
        headers: { Accept: "application/json;odata=nometadata" }
      });
      await ensureOkResponse(response, endpoint, `getListItems(${listName})`);
      const data = await parseJsonOrEmpty<{ value?: Record<string, unknown>[] }>(response);
      return { d: { results: data?.value ?? [] } };
    },
    []
  );

  const getListItemsWithFilter = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      listName: string,
      select: string,
      filter: string
    ): Promise<ILegacyVerboseListResponse<Record<string, unknown>>> => {
      return getListItems(requester, siteUrl, listName, `${select}${filter}`);
    },
    [getListItems]
  );

  const getAllListItems = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      listName: string,
      select: string
    ): Promise<Record<string, unknown>[]> => {
      const filterMatch = select.match(/\$filter=([^&]+)/i);
      const selectMatch = select.match(/\$select=([^&]+)/i);
      const expandMatch = select.match(/\$expand=([^&]+)/i);
      return listService.getAllItems(requester, siteUrl, listName, {
        select: selectMatch ? selectMatch[1].split(",") : undefined,
        expand: expandMatch ? expandMatch[1].split(",") : undefined,
        filter: filterMatch ? filterMatch[1] : undefined
      });
    },
    [listService]
  );

  const getAttachments = useCallback(
    async (
      requester: SPHttpClient,
      siteUrl: string,
      _query: string,
      documentName: string
    ): Promise<IAttachmentItem[]> => {
      return libraryService.getFiles(requester, siteUrl, documentName);
    },
    [libraryService]
  );

  const uploadFileToDocumentLibrary = useCallback(
    async (
      file: File,
      libraryName: string,
      spHttpClient: SPHttpClient,
      siteUrl: string,
      metadata?: Record<string, unknown>,
      overwrite: boolean = false
    ): Promise<number> => {
      const result = await libraryService.uploadFile(spHttpClient, siteUrl, libraryName, file, {
        metadata,
        overwrite
      });
      return result.itemId;
    },
    [libraryService]
  );

  const deleteFileFromLibrary = useCallback(
    async (
      spHttpClient: SPHttpClient,
      siteUrl: string,
      serverRelativeUrl: string
    ): Promise<boolean> => {
      return libraryService.recycleFile(spHttpClient, siteUrl, serverRelativeUrl);
    },
    [libraryService]
  );

  return {
    createRequest,
    updateItems,
    deleteItem,
    getLookUpItems,
    getDropDownListItems,
    getListItems,
    getListItemsWithFilter,
    getAllListItems,
    getAttachments,
    uploadFileToDocumentLibrary,
    deleteFileFromLibrary
  };
}
