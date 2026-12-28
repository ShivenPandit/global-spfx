import * as React from "react";
import * as ReactDom from "react-dom";
import { Version } from "@microsoft/sp-core-library";
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import { type IReadonlyTheme } from "@microsoft/sp-component-base";
import { SPHttpClient, type SPHttpClientResponse } from "@microsoft/sp-http";
import "../../tailwind.generated.css";
import * as strings from "__STRINGS_MODULE__";
import __PROJECT_NAME__ from "./components/__PROJECT_NAME__";
import { type I__PROJECT_NAME__Props, type IUserData } from "./components/I__PROJECT_NAME__Props";
// __OPTIONAL_IMPORTS__

export interface I__PROJECT_NAME__WebPartProps {
  description: string;
}

export default class __PROJECT_NAME__WebPart extends BaseClientSideWebPart<I__PROJECT_NAME__WebPartProps> {
  private _isDarkTheme: boolean = false;
  private _userData: IUserData = {
    id: -1,
    title: "",
    email: "",
    groups: []
  };
  // __OPTIONAL_FIELDS__

  private async _getCurrentUserData(
    spHttpClient: SPHttpClient,
    siteUrl: string
  ): Promise<IUserData> {
    try {
      const response: SPHttpClientResponse = await spHttpClient.get(
        `${siteUrl}/_api/web/currentuser/?$select=Title,Email,LoginName,Id&$expand=groups`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            Accept: "application/json;odata=verbose",
            "odata-version": ""
          }
        }
      );

      if (!response.ok) {
        throw new Error(`HTTP ${response.status} - ${response.statusText}`);
      }

      const json = (await response.json()) as {
        d?: {
          Id?: number;
          Title?: string;
          Email?: string;
          Groups?: { results?: Array<{ Id: number; Title: string }> };
        };
      };
      const user = json?.d;

      return {
        id: user?.Id ?? -1,
        title: user?.Title ?? this.context.pageContext.user.displayName ?? "",
        email: this.context.pageContext.user.email || user?.Email || "",
        groups: user?.Groups?.results ?? []
      };
    } catch (error: unknown) {
      console.error(
        "[__PROJECT_NAME__] Error fetching current user data:",
        error instanceof Error ? error.message : error
      );
      return {
        id: -1,
        title: this.context.pageContext.user.displayName || "",
        email: this.context.pageContext.user.email || "",
        groups: []
      };
    }
  }

  protected async onInit(): Promise<void> {
    await super.onInit();

    this._userData = await this._getCurrentUserData(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl
    );
    // __OPTIONAL_ON_INIT__
  }

  public render(): void {
    const element: React.ReactElement<I__PROJECT_NAME__Props> = React.createElement(
      __PROJECT_NAME__,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        context: this.context,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        relativeUrl: this.context.pageContext.web.serverRelativeUrl,
        spHttpClient: this.context.spHttpClient,
        userData: this._userData
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty("--bodyText", semanticColors.bodyText || null);
      this.domElement.style.setProperty("--link", semanticColors.link || null);
      this.domElement.style.setProperty("--linkHovered", semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    // __OPTIONAL_ON_DISPOSE__
    ReactDom.unmountComponentAtNode(this.domElement);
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
