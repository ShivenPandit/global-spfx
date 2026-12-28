import * as React from "react";
import { AppLayout } from "./AppLayout";
import { type I__PROJECT_NAME__Props } from "./I__PROJECT_NAME__Props";

const __PROJECT_NAME__: React.FC<I__PROJECT_NAME__Props> = ({
  description,
  isDarkTheme,
  appContext,
  currentUser,
  portalConfig
}) => {
  return (
    <AppLayout
      title={portalConfig.appTitle}
      cssRootClass={portalConfig.cssRootClass}
      isDarkTheme={isDarkTheme}
      portalMode={portalConfig.portalMode}
      environment={appContext.environment}
      currentUser={currentUser}
    >
      <div
        className={`rounded-lg border p-5 shadow-sm ${
          isDarkTheme ? "border-slate-700 bg-slate-800" : "border-slate-200 bg-white"
        }`}
      >
        <div className="flex flex-col gap-2">
          <span className="inline-flex w-fit items-center rounded-full bg-indigo-100 px-2.5 py-0.5 text-xs font-medium text-indigo-800">
            SPFx 1.24.2 &middot; React 18 &middot; {portalConfig.portalMode ? "Enterprise Portal" : "Web Part"}
          </span>
          <h2 className="text-lg font-semibold tracking-tight">__PROJECT_TITLE__</h2>
          <p className="text-sm opacity-80">
            {description || "Enterprise foundation ready for business modules."}
          </p>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-3 border-t border-slate-200/60 pt-4 text-xs sm:grid-cols-2 lg:grid-cols-4">
          <div>
            <span className="block font-medium opacity-70">Environment</span>
            <span>{appContext.environment.label} ({appContext.environment.name})</span>
          </div>
          <div>
            <span className="block font-medium opacity-70">Current User</span>
            <span>{currentUser.displayName || "Local Workbench User"}</span>
          </div>
          <div>
            <span className="block font-medium opacity-70">Groups</span>
            <span>{currentUser.groups.length} group(s)</span>
          </div>
          <div>
            <span className="block font-medium opacity-70">Site URL</span>
            <span className="break-all">{appContext.siteUrl}</span>
          </div>
        </div>
      </div>
    </AppLayout>
  );
};

export default __PROJECT_NAME__;
