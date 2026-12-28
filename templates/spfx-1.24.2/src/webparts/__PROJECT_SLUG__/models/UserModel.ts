/**
 * Shared user and directory identity models.
 * Note: Always keep Entra ID / Microsoft Graph GUIDs (`graphId`) strictly separate
 * from numeric SharePoint Site User Information List IDs (`Id` / `id`).
 */

export interface ISharePointUserGroup {
  Id: number;
  Title: string;
}

export interface ISharePointUser {
  Id: number;
  Title: string;
  Email: string;
  LoginName: string;
  IsSiteAdmin?: boolean;
}

export interface ICurrentUser {
  /** Numeric SharePoint Site User Information List ID (-1 if unavailable). */
  id: number;
  displayName: string;
  email: string;
  loginName: string;
  isSiteAdmin: boolean;
  groups: ISharePointUserGroup[];
}

export interface INormalizedPersonValue {
  id?: number;
  name: string;
  email: string;
  loginName: string;
}

/** Optional Entra ID / Microsoft Graph `/me` profile (never confused with SP numeric ID). */
export interface IGraphUserProfile {
  graphId: string;
  displayName: string;
  email: string;
  userPrincipalName: string;
  department?: string;
  employeeId?: string;
  mobilePhone?: string;
  jobTitle?: string;
}

export interface IDirectoryUser {
  id?: string;
  displayName?: string;
  mail?: string;
  userPrincipalName?: string;
}

/**
 * Extracts the best available email / UPN string from a directory user object.
 */
export function resolveDirectoryUserEmail(user?: Partial<IDirectoryUser>): string {
  if (!user || typeof user !== "object") {
    return "";
  }
  const mail = typeof user.mail === "string" ? user.mail.trim() : "";
  if (mail) {
    return mail;
  }
  const upn = typeof user.userPrincipalName === "string" ? user.userPrincipalName.trim() : "";
  return upn;
}
