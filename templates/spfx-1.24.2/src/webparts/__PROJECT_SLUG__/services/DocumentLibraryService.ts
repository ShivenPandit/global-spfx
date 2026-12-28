import { SPHttpClient } from "@microsoft/sp-http";
import {
  type IAttachmentItem,
  type IUploadFileOptions,
  type IUploadFileResult
} from "../models/SharePointModels";
import { ensureOkResponse, parseJsonOrEmpty, SharePointApiError } from "../utils/errorUtils";
import { escapeODataString } from "../utils/odataUtils";
import { normalizeSiteUrl, sanitizeFileName } from "../utils/sanitizationUtils";

const JSON_NOMETADATA = "application/json;odata=nometadata";

/**
 * Reusable SharePoint Document Library service.
 * Prevents accidental overwrites by default (`overwrite: false`), verifies upload
 * and metadata update responses independently, and validates recycle responses.
 */
export class DocumentLibraryService {
  /**
   * Lists files in a document library with optional OData query string.
   */
  public async getFiles(
    client: SPHttpClient,
    siteUrl: string,
    libraryTitle: string,
    filter?: string
  ): Promise<IAttachmentItem[]> {
    const base = normalizeSiteUrl(siteUrl);
    const safeTitle = escapeODataString(libraryTitle);
    const filterClause = filter && filter.trim() ? `&$filter=${filter.trim()}` : "";
    const endpoint = `${base}/_api/web/lists/getbytitle('${safeTitle}')/items?$select=FileLeafRef,FileRef,File/Length&$expand=File${filterClause}`;

    const response = await client.get(endpoint, SPHttpClient.configurations.v1, {
      headers: { Accept: JSON_NOMETADATA }
    });
    await ensureOkResponse(response, endpoint, `getFiles(${libraryTitle})`);

    const data = await parseJsonOrEmpty<{
      value?: Array<{ FileLeafRef?: string; FileRef?: string; File?: { Length?: string | number } }>;
    }>(response);

    return (data?.value ?? []).map((item) => ({
      name: item.FileLeafRef || "",
      serverRelativeUrl: item.FileRef || "",
      size: item.File?.Length !== undefined ? Number(item.File.Length) : undefined
    }));
  }

  /**
   * Uploads a file to a SharePoint document library and optionally updates its metadata.
   * Defaults to `overwrite: false` so existing files are never silently replaced.
   */
  public async uploadFile(
    client: SPHttpClient,
    siteUrl: string,
    libraryTitle: string,
    file: File,
    options?: IUploadFileOptions
  ): Promise<IUploadFileResult> {
    if (!file || !file.name) {
      throw new Error("[DocumentLibraryService] A valid File object is required.");
    }

    const base = normalizeSiteUrl(siteUrl);
    const safeLibrary = escapeODataString(libraryTitle);
    const safeFileName = sanitizeFileName(file.name);
    const escapedFileName = escapeODataString(safeFileName);
    const overwrite = options?.overwrite === true;

    const uploadUrl = `${base}/_api/web/lists/getbytitle('${safeLibrary}')/rootfolder/files/add(url='${escapedFileName}',overwrite=${overwrite ? "true" : "false"})`;

    // 1. Upload file binary
    const uploadResponse = await client.post(uploadUrl, SPHttpClient.configurations.v1, {
      headers: {
        Accept: JSON_NOMETADATA
      },
      body: file
    });

    if (!overwrite && uploadResponse.status === 409) {
      throw new SharePointApiError(
        `[DocumentLibraryService] File '${safeFileName}' already exists in '${libraryTitle}'. Pass overwrite: true to replace it.`,
        409,
        uploadResponse.statusText,
        uploadUrl
      );
    }

    await ensureOkResponse(uploadResponse, uploadUrl, `uploadFile(${safeFileName})`);
    const uploadResult = await parseJsonOrEmpty<{ ServerRelativeUrl?: string }>(uploadResponse);

    const serverRelativeUrl = uploadResult?.ServerRelativeUrl;
    if (!serverRelativeUrl) {
      throw new Error(
        `[DocumentLibraryService] Upload succeeded for '${safeFileName}', but ServerRelativeUrl was missing.`
      );
    }

    // 2. Fetch uploaded file's list item ID and ETag
    const safeRelUrl = escapeODataString(serverRelativeUrl);
    const itemInfoUrl = `${base}/_api/web/GetFileByServerRelativeUrl('${safeRelUrl}')/ListItemAllFields?$select=Id`;
    const itemInfoResponse = await client.get(itemInfoUrl, SPHttpClient.configurations.v1, {
      headers: { Accept: JSON_NOMETADATA }
    });
    await ensureOkResponse(itemInfoResponse, itemInfoUrl, `getUploadedFileItem(${safeFileName})`);

    const itemInfo = await parseJsonOrEmpty<{ Id?: number; "@odata.etag"?: string }>(
      itemInfoResponse
    );
    const itemId = Number(itemInfo?.Id);
    if (!itemId || isNaN(itemId) || itemId <= 0) {
      throw new Error(
        `[DocumentLibraryService] Could not resolve list item ID for uploaded file '${safeFileName}'.`
      );
    }

    // 3. Apply optional metadata update and verify response independently
    let metadataUpdated = false;
    if (options?.metadata && Object.keys(options.metadata).length > 0) {
      const updateUrl = `${base}/_api/web/lists/getbytitle('${safeLibrary}')/items(${itemId})`;
      const updateResponse = await client.post(updateUrl, SPHttpClient.configurations.v1, {
        headers: {
          Accept: JSON_NOMETADATA,
          "Content-Type": JSON_NOMETADATA,
          "X-HTTP-Method": "MERGE",
          "IF-MATCH": itemInfo?.["@odata.etag"] || "*"
        },
        body: JSON.stringify(options.metadata)
      });
      await ensureOkResponse(updateResponse, updateUrl, `updateFileMetadata(${safeFileName})`);
      metadataUpdated = true;
    }

    return {
      itemId,
      fileName: safeFileName,
      serverRelativeUrl,
      metadataUpdated
    };
  }

  /**
   * Moves a file to the SharePoint Recycle Bin and validates the HTTP response.
   */
  public async recycleFile(
    client: SPHttpClient,
    siteUrl: string,
    serverRelativeUrl: string
  ): Promise<boolean> {
    if (!serverRelativeUrl || !serverRelativeUrl.trim()) {
      throw new Error("[DocumentLibraryService] serverRelativeUrl is required.");
    }

    const base = normalizeSiteUrl(siteUrl);
    const safeRelUrl = escapeODataString(serverRelativeUrl.trim());
    const endpoint = `${base}/_api/web/GetFileByServerRelativeUrl('${safeRelUrl}')/recycle`;

    const response = await client.post(endpoint, SPHttpClient.configurations.v1, {
      headers: { Accept: JSON_NOMETADATA }
    });

    if (response.status === 404) {
      return true;
    }

    await ensureOkResponse(response, endpoint, `recycleFile(${safeRelUrl})`);
    return true;
  }
}
