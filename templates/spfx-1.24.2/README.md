# __PROJECT_TITLE__

SharePoint Framework (SPFx `1.24.2`) web part scaffolded with **Global SPFx** using React `18.3.1`, TypeScript `5.8.3`, Heft `1.3.2`, ESLint `9`, and scoped Tailwind CSS `3` (`.__CSS_ROOT_CLASS__`).

## Prerequisites

- **Node.js** `>= 22.14.0`
- **pnpm** (`npm install -g pnpm`)

## Commands

```powershell
# Install dependencies (portable, works with or without global-spfx)
pnpm install --frozen-lockfile

# Local development (single terminal via Global SPFx)
global-spfx dev

# Or portable two-terminal workflow
pnpm run start           # Terminal 1: Heft dev server
pnpm run watch:tailwind  # Terminal 2: Tailwind CSS watcher

# Run unit tests
pnpm test

# Production build & .sppkg package
pnpm run build
```

Output package: `sharepoint/solution/__PROJECT_SLUG__.sppkg`.

## Project Structure

- `src/webparts/__PROJECT_SLUG__/components/` — Root component and optional `AppLayout`
- `src/webparts/__PROJECT_SLUG__/config/` — `PortalConfig.ts` and environment settings
- `src/webparts/__PROJECT_SLUG__/services/` — Typed SharePoint REST services (`CurrentUserService`, `PersonFieldService`, `SharePointListService`, `DocumentLibraryService`, `SharePointLayoutService`, `ThemeService`)
- `src/webparts/__PROJECT_SLUG__/models/` — Shared TypeScript interfaces
- `src/webparts/__PROJECT_SLUG__/utils/` — OData escaping, sanitization, and error/retry helpers
- `src/webparts/__PROJECT_SLUG__/hooks/` — `useSharePoint` and legacy fetch helpers
- `src/webparts/__PROJECT_SLUG__/__tests__/` — Jest 30 unit tests (14 tests)

## Tailwind CSS Scoping

Tailwind Preflight is disabled and utility classes are scoped to `.__CSS_ROOT_CLASS__` so styles do not leak into SharePoint's native UI. Generated CSS (`src/tailwind.generated.css`) is rebuilt automatically on every dev/build run.

## Deployment

Upload `sharepoint/solution/__PROJECT_SLUG__.sppkg` to your SharePoint Tenant App Catalog and verify runtime behavior on a live SharePoint Modern Page.
