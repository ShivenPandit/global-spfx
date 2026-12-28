import { useMemo } from "react";
import { CurrentUserService } from "../services/CurrentUserService";
import { DocumentLibraryService } from "../services/DocumentLibraryService";
import { SharePointListService } from "../services/SharePointListService";

export interface ISharePointServices {
  listService: SharePointListService;
  libraryService: DocumentLibraryService;
  userService: CurrentUserService;
}

/**
 * Memoized React hook exposing strongly typed reusable SharePoint services.
 */
export function useSharePoint(): ISharePointServices {
  return useMemo(
    () => ({
      listService: new SharePointListService(),
      libraryService: new DocumentLibraryService(),
      userService: new CurrentUserService()
    }),
    []
  );
}
