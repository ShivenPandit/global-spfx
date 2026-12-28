import * as React from "react";
import { createRoot, type Root } from "react-dom/client";
import { Version } from "@microsoft/sp-core-library";
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import { type IReadonlyTheme } from "@microsoft/sp-component-base";
import "../../tailwind.generated.css";
import * as strings from "__STRINGS_MODULE__";
import __PROJECT_NAME__ from "./components/__PROJECT_NAME__";
import { type I__PROJECT_NAME__Props } from "./components/I__PROJECT_NAME__Props";
import { DEFAULT_PORTAL_CONFIG } from "./config/PortalConfig";
import { CurrentUserService, type ICurrentUser } from "./services/CurrentUserService";
import { createSharePointContext, type ISharePointAppContext } from "./services/SharePointContextService";
import { applySharePointLayout, type ILayoutHandle } from "./services/SharePointLayoutService";
import { applySharePointTheme } from "./services/ThemeService";
// __OPTIONAL_IMPORTS__

export interface I__PROJECT_NAME__WebPartProps {
  description: string;
}

export default class __PROJECT_NAME__WebPart extends BaseClientSideWebPart<I__PROJECT_NAME__WebPartProps> {
  private _isDarkTheme: boolean = false;
  private _root: Root | undefined;
  private _layoutHandle: ILayoutHandle | undefined;
  private _userService: CurrentUserService = new CurrentUserService();
  private _appContext: ISharePointAppContext | undefined;
  private _currentUser: ICurrentUser = {
    id: -1,
    displayName: "",
    email: "",
    loginName: "",
    isSiteAdmin: false,
    groups: []
  };

  protected async onInit(): Promise<void> {
    await super.onInit();

    this._appContext = createSharePointContext(this.context);
    this._layoutHandle = applySharePointLayout(
      this.domElement,
      DEFAULT_PORTAL_CONFIG,
      this.displayMode
    );
    // __OPTIONAL_ON_INIT__

    this._currentUser = await this._userService.getCurrentUser(this.context);
  }

  public render(): void {
    const appContext = this._appContext ?? createSharePointContext(this.context);

    const element: React.ReactElement<I__PROJECT_NAME__Props> = React.createElement(
      __PROJECT_NAME__,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        appContext,
        currentUser: this._currentUser,
        portalConfig: DEFAULT_PORTAL_CONFIG
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    const state = applySharePointTheme(this.domElement, currentTheme);
    this._isDarkTheme = state.isDarkTheme;
  }

  protected onDispose(): void {
    if (this._layoutHandle) {
      this._layoutHandle.dispose();
      this._layoutHandle = undefined;
    }
    if (this._root) {
      this._root.unmount();
      this._root = undefined;
    }
    this._userService.clearCache();
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField("description", {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
