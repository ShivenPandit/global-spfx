/**
 * Shared SharePoint REST & API generic models.
 */

export interface IListQueryOptions {
  /** Columns to return in `$select`. */
  select?: string[];
  /** Lookup or Person columns to expand in `$expand`. */
  expand?: string[];
  /** Raw OData `$filter` expression (use `escapeODataString` for user values). */
  filter?: string;
  /** OData `$orderby` expression (e.g. `"Created desc"`). */
  orderBy?: string;
  /** Page size (`$top`). Defaults to 100 for single-page reads and 500 for paged reads. */
  top?: number;
  /** Number of retries for HTTP 429 / 503 throttling responses. Defaults to 2. */
  maxRetries?: number;
}

export interface IPagedResult<T> {
  items: T[];
  nextLink?: string;
  hasMore: boolean;
}

export interface IAttachmentItem {
  name: string;
  serverRelativeUrl: string;
  size?: number;
}

export interface IUploadFileOptions {
  /**
   * Whether to overwrite an existing file with the same name.
   * Defaults to `false` to prevent accidental data loss.
   */
  overwrite?: boolean;
  /** Optional SharePoint list item metadata to apply after upload. */
  metadata?: Record<string, unknown>;
  /** Optional subfolder path relative to the library root folder. */
  folderRelativePath?: string;
}

export interface IUploadFileResult {
  itemId: number;
  fileName: string;
  serverRelativeUrl: string;
  metadataUpdated: boolean;
}

export interface IApiResult<T> {
  ok: boolean;
  status: number;
  data?: T;
  error?: string;
}

export interface ILegacyVerboseListResponse<T> {
  d: {
    results: T[];
    __next?: string;
  };
}

export interface ILegacyVerboseItemResponse<T> {
  d: T;
}
