import { type IPortalConfig } from "../config/PortalConfig";
import { type ICurrentUser } from "../services/CurrentUserService";
import { type ISharePointAppContext } from "../services/SharePointContextService";

export interface I__PROJECT_NAME__Props {
  description: string;
  isDarkTheme: boolean;
  appContext: ISharePointAppContext;
  currentUser: ICurrentUser;
  portalConfig: IPortalConfig;
}
