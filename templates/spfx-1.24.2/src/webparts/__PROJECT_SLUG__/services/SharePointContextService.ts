import { type WebPartContext } from "@microsoft/sp-webpart-base";
import { type SPHttpClient } from "@microsoft/sp-http";
import { type IEnvironmentConfig, resolveEnvironment } from "../config/environment";

export interface ISharePointAppContext {
  webPartContext: WebPartContext;
  siteUrl: string;
  relativeUrl: string;
  spHttpClient: SPHttpClient;
  environment: IEnvironmentConfig;
}

/**
 * Builds a strongly typed application context wrapper from the SPFx WebPartContext.
 * Keeps SharePoint context wiring out of individual React components.
 */
export function createSharePointContext(context: WebPartContext): ISharePointAppContext {
  const siteUrl = context.pageContext.web.absoluteUrl;
  const relativeUrl = context.pageContext.web.serverRelativeUrl;

  return {
    webPartContext: context,
    siteUrl,
    relativeUrl,
    spHttpClient: context.spHttpClient,
    environment: resolveEnvironment(siteUrl)
  };
}
