import * as React from "react";
import { type I__PROJECT_NAME__Props } from "./I__PROJECT_NAME__Props";

const __PROJECT_NAME__: React.FC<I__PROJECT_NAME__Props> = ({
  description,
  isDarkTheme,
  siteUrl,
  userData
}) => {
  return (
    <div
      className={`__CSS_ROOT_CLASS__ rounded-lg border p-6 shadow-sm transition-colors ${
        isDarkTheme
          ? "border-slate-700 bg-slate-900 text-slate-100"
          : "border-slate-200 bg-white text-slate-900"
      }`}
    >
      <div className="flex flex-col gap-2">
        <span className="inline-flex w-fit items-center rounded-full bg-blue-100 px-2.5 py-0.5 text-xs font-medium text-blue-800">
          SPFx 1.22.2 &middot; Tailwind CSS
        </span>
        <h2 className="text-xl font-semibold tracking-tight">__PROJECT_TITLE__</h2>
        <p className="text-sm opacity-80">{description || "Ready for SharePoint development."}</p>
        <div className="mt-4 grid grid-cols-1 gap-3 border-t border-slate-200/60 pt-4 text-xs sm:grid-cols-2">
          <div>
            <span className="block font-medium opacity-70">Signed in user</span>
            <span>{userData.title || "Local Workbench User"}</span>
          </div>
          <div>
            <span className="block font-medium opacity-70">Site URL</span>
            <span className="break-all">{siteUrl}</span>
          </div>
        </div>
      </div>
    </div>
  );
};

export default __PROJECT_NAME__;
