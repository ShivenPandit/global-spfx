import * as React from "react";
import { type IEnvironmentConfig } from "../config/environment";
import { type ICurrentUser } from "../services/CurrentUserService";

export interface IAppLayoutProps {
  title: string;
  cssRootClass: string;
  isDarkTheme: boolean;
  portalMode: boolean;
  environment: IEnvironmentConfig;
  currentUser: ICurrentUser;
  headerActions?: React.ReactNode;
  sidebar?: React.ReactNode;
  children: React.ReactNode;
}

function getInitials(name: string): string {
  const cleaned = (name || "U").replace(/\([^)]*\)/g, " ").trim();
  const parts = cleaned
    .split(/\s+/)
    .map((part) => part.replace(/^[^a-zA-Z0-9]+|[^a-zA-Z0-9]+$/g, ""))
    .filter(Boolean);
  if (parts.length === 0) {
    return "U";
  }
  if (parts.length === 1) {
    return parts[0].slice(0, 2).toUpperCase();
  }
  return `${parts[0][0]}${parts[parts.length - 1][0]}`.toUpperCase();
}

export const AppLayout: React.FC<IAppLayoutProps> = ({
  title,
  cssRootClass,
  isDarkTheme,
  portalMode,
  environment,
  currentUser,
  headerActions,
  sidebar,
  children
}) => {
  const displayName = currentUser.displayName || "Local User";
  const envBadgeClass =
    environment.name === "production"
      ? "bg-emerald-100 text-emerald-800"
      : environment.name === "uat"
        ? "bg-amber-100 text-amber-800"
        : "bg-blue-100 text-blue-800";

  return (
    <div
      className={`${cssRootClass} flex w-full flex-col overflow-x-hidden ${
        portalMode ? "min-h-screen" : "rounded-lg border"
      } ${
        isDarkTheme
          ? "border-slate-700 bg-slate-900 text-slate-100"
          : "border-slate-200 bg-slate-50 text-slate-900"
      }`}
    >
      <header
        className={`sticky top-0 z-20 flex w-full items-center justify-between border-b px-4 py-3 sm:px-6 ${
          isDarkTheme
            ? "border-slate-700 bg-slate-900/95"
            : "border-slate-200 bg-white/95"
        }`}
      >
        <div className="flex min-w-0 items-center gap-3">
          <h1 className="truncate text-base font-semibold tracking-tight sm:text-lg">
            {title}
          </h1>
          <span
            className={`inline-flex shrink-0 items-center rounded-full px-2 py-0.5 text-[11px] font-medium ${envBadgeClass}`}
          >
            {environment.label}
          </span>
        </div>

        <div className="flex items-center gap-3">
          {headerActions}
          <div className="flex items-center gap-2">
            <div className="hidden text-right sm:block">
              <div className="text-xs font-medium leading-tight">{displayName}</div>
              {currentUser.isSiteAdmin && (
                <div className="text-[10px] opacity-70">Site Admin</div>
              )}
            </div>
            <div
              className="flex h-8 w-8 items-center justify-center rounded-full bg-slate-800 text-xs font-semibold text-white"
              title={currentUser.email || displayName}
            >
              {getInitials(displayName)}
            </div>
          </div>
        </div>
      </header>

      <div className="flex w-full flex-1 overflow-x-hidden">
        {sidebar && (
          <aside
            className={`hidden w-64 shrink-0 border-r p-4 md:block ${
              isDarkTheme ? "border-slate-700 bg-slate-900" : "border-slate-200 bg-white"
            }`}
          >
            {sidebar}
          </aside>
        )}
        <main className="w-full min-w-0 flex-1 p-4 sm:p-6">{children}</main>
      </div>
    </div>
  );
};
