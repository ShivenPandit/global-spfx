import { type WebPartContext } from "@microsoft/sp-webpart-base";
import { type SPHttpClient } from "@microsoft/sp-http";

export interface ISharePointUserGroup {
  Id: number;
  Title: string;
}

export interface IUserData {
  id: number;
  title: string;
  email: string;
  groups: ISharePointUserGroup[];
}

export interface I__PROJECT_NAME__Props {
  description: string;
  isDarkTheme: boolean;
  context: WebPartContext;
  siteUrl: string;
  relativeUrl: string;
  spHttpClient: SPHttpClient;
  userData: IUserData;
}
