# Global SPFx

Lightweight, zero-dependency Node.js (ESM) CLI and shared `pnpm` dependency toolkit for **SharePoint Framework (SPFx)** projects with scoped **Tailwind CSS**, **Enterprise Portal** templates, and **reusable SharePoint services**.

Inspired by [`create-spfx-tailwind-app`](https://github.com/deependrasingh002/create-spfx-tailwind-app) (MIT License) and redesigned for storage efficiency, portability, and production SPFx workflows.

## Why Global SPFx?

| Area | Standard `yo @microsoft/sharepoint` | Global SPFx |
| :--- | :--- | :--- |
| **Disk Usage** | Full `node_modules` copy per project (~650 MB–1 GB each) | Shared content-addressable `pnpm-store` via NTFS hard links |
| **Tailwind CSS** | Manual setup, global Preflight can break SharePoint UI | Pre-configured, Preflight disabled, scoped to `.spfx-<slug>-root`, regenerated on every build |
| **Enterprise Portal** | Manual chrome hiding, canvas padding, header & theme wiring | Built-in `--portal` mode with lifecycle-safe `SharePointLayoutService` and `AppLayout` |
| **SharePoint APIs** | Copy-paste REST & Person field code per project | Built-in typed services (`SharePointListService`, `DocumentLibraryService`, `PersonFieldService`, `CurrentUserService`) + Jest unit tests |
| **Dev Workflow** | Multiple terminals | Single `global-spfx dev` command running Heft + Tailwind watcher together |
| **CLI Footprint** | Large global generator `node_modules` | Zero-dependency ESM `.mjs` CLI |

## System Requirements

- **Windows 10/11** (for `install.ps1` and `.cmd` shim)
- **Node.js** `>= 22.14.0`
- **pnpm** (`npm install -g pnpm`)
- Recommended: create projects on the **same NTFS drive** as your `pnpm-store` so hard links deduplicate physical disk blocks.

## Installation

Clone this repository and run the portable installer:

```powershell
git clone https://github.com/ShivenPandit/global-spfx.git
cd global-spfx
.\install.ps1
```

Or specify a custom directory (paths with spaces are supported):

```powershell
.\install.ps1 -InstallDir "D:\Tools\Global SPFx"
```

Open a new terminal and verify:

```powershell
global-spfx doctor
```

> **Note:** A future npm package (`npx create-global-spfx MyProject`) is configured in `package.json`, but is **not yet published to npm**.

## Supported Templates

| Template | Status | Stack |
| :--- | :--- | :--- |
| `spfx-1.24.2` | **Default** | SPFx `1.24.2`, React `18.3.1` (`createRoot`), TypeScript `5.8.3`, Heft `1.3.2`, ESLint `9.37.0` (flat config), Tailwind CSS `3` |
| `spfx-1.22.2` | Compatibility | SPFx `1.22.2`, React `17.0.1` (`ReactDom.render`), TypeScript `5.8.3`, Heft `1.1.2`, ESLint `8.57.1`, Tailwind CSS `3` |

## Creating Projects

```powershell
# Interactive prompts (all optional features default to No)
global-spfx create MyApp

# Default SPFx 1.24.2 standard web part
global-spfx create MyWebPart --yes

# Enterprise Portal mode (full-width, hide SharePoint chrome, sticky header, document title)
global-spfx create MyPortal --portal --yes

# Enterprise Portal + PnPjs + Microsoft Teams support
global-spfx create MyPortal --portal --pnp --teams --yes

# Legacy SPFx 1.22.2 compatibility template
global-spfx create LegacyApp --template spfx-1.22.2 --yes

# 100% Offline creation from cached pnpm-store (never downloads)
global-spfx create OfflineApp --portal --offline --yes
```

### `create` Flags

| Flag | Default | Description |
| :--- | :--- | :--- |
| `--template <id>` | `spfx-1.24.2` | Template ID (`spfx-1.24.2` or `spfx-1.22.2`) |
| `--portal` | `false` | Enables `portalMode`, `hideChrome`, `fullscreen`, and `setDocumentTitle` |
| `--pnp` | `false` | Adds `@pnp/sp`, `@pnp/logging`, `@pnp/queryable` and `pnpConfig.ts` |
| `--hide-chrome` | `false` | Hides native SharePoint header, suite bar, nav, comments, and footer |
| `--fullscreen` | `false` | Removes SharePoint canvas width constraints, margins, and padding |
| `--teams` | `false` | Includes `TeamsPersonalApp` / `TeamsTab` hosts and Teams icons |
| `--offline` | `false` | Runs `pnpm install --offline` strictly from the shared `pnpm-store` |
| `--yes`, `-y` | `false` | Skips interactive prompts |
| `--no-install` | `false` | Skips `pnpm install` after scaffolding |

Every project gets unique `crypto.randomUUID()` GUIDs for `solution.id`, `feature.id`, `webpart.id`, and `libraryId`, plus a unique `.spfx-<slug>-root` Tailwind CSS scope.

## Reusable SharePoint Services (Included by Default)

No PnPjs required; all files live inside each generated project's `src/webparts/<slug>/`:

- `models/SharePointModels.ts`, `models/UserModel.ts` — generic API results, pagination, user/directory models (keeps Entra ID `graphId` separate from numeric SharePoint Site User IDs)
- `utils/odataUtils.ts`, `utils/sanitizationUtils.ts`, `utils/errorUtils.ts` — OData single-quote escaping, safe `$top`/`$select` handling, `SharePointApiError`, HTTP 204/empty handling, throttling retry helpers
- `services/CurrentUserService.ts` — cached REST-only current user loader + separate opt-in `getGraphProfile`
- `services/PersonFieldService.ts` — site-aware cache & in-flight deduplication for `resolveUser` / `resolveUserById`, single & multi Person field payload formatting and extraction
- `services/SharePointListService.ts` — CRUD, `odata=nometadata`, HTTP 429/503 retry, continuation-link pagination, lookup items, attachments
- `services/DocumentLibraryService.ts` — safe upload (`overwrite: false` default, HTTP 409 conflict check), independent metadata `MERGE` verification, validated `recycleFile`
- `hooks/useSharePoint.ts`, `hooks/fetchHooks.ts` — typed hook & legacy `{ d }` / `{ d: { results } }` compatibility wrappers
- `__tests__/commonServices.test.ts` — 14 Jest unit tests executed automatically via `pnpm test` and `pnpm run build`

## Available Commands

| Command | Description |
| :--- | :--- |
| `global-spfx create <ProjectName>` | Scaffold a new SPFx project in the current directory |
| `global-spfx add common-services` | Safely add reusable SharePoint services to an existing project (`--dry-run`, `--force`) |
| `global-spfx migrate` | Safely migrate an existing npm SPFx project to pnpm (`--dry-run`, `--no-install`, `--skip-build`) |
| `global-spfx dev` | Start Tailwind CSS watcher and Heft dev server together (single terminal) |
| `global-spfx build` | Regenerate Tailwind CSS, run TypeScript + ESLint + Jest + Heft build, print `.sppkg` path & size |
| `global-spfx install` | Run `pnpm install` using the shared `pnpm-store` |
| `global-spfx clean` | Remove `node_modules`, `temp`, `lib`, `dist`, `release`, `sharepoint`, `solution`, `.heft`, and generated CSS |
| `global-spfx doctor` | Check Node.js, pnpm, store-dir, same-drive alignment, PATH, and templates |
| `global-spfx --help` | Show CLI usage |
| `global-spfx --version` | Show CLI version (`2.0.0`) |

## Shared Storage & Hard-Link Behavior

Every project keeps its own `package.json`, `pnpm-lock.yaml`, `.npmrc`, and `pnpm-workspace.yaml` (portable to any developer without installing `global-spfx`).

- On the **same NTFS drive** as `pnpm-store`, packages are **hard-linked** from `<InstallDir>\pnpm-store\v11\files\`.
- Windows File Explorer **Properties** counts hard-linked files once per project folder (so a project can look like `700 MB–1 GB` even when almost zero extra SSD space was consumed). Check drive free space or `fsutil hardlink list <file>` to see real disk usage.
- On a **different drive**, NTFS cannot hard-link across volumes and falls back to copying (`global-spfx doctor` warns automatically).

## Development & Production Packaging

```powershell
# With Global SPFx
global-spfx dev
global-spfx build

# Portable pnpm commands (without Global SPFx)
pnpm install --frozen-lockfile
pnpm run start           # Terminal 1
pnpm run watch:tailwind  # Terminal 2
pnpm run build           # Regenerates Tailwind CSS, runs tests, packages .sppkg
```

Output package: `sharepoint/solution/<project-slug>.sppkg`.

## Migrating Existing npm Projects

Always run a dry run first:

```powershell
cd D:\Path\To\ExistingProject
global-spfx migrate --dry-run
global-spfx migrate
```

- Creates a timestamped backup in `.global-spfx-backup/<timestamp>/` with a `manifest.json` tracking backed-up and newly created files.
- Converts npm `overrides` / yarn `resolutions` into `pnpm-workspace.yaml` with `nodeLinker: hoisted`, `autoInstallPeers`, `strictPeerDependencies`, `onlyBuiltDependencies`, and `allowBuilds` (pnpm v12+).
- Never upgrades the project's SPFx version or rewrites business logic.
- **Risks:** Under pnpm's strict dependency resolution, previously undeclared direct imports (such as `@microsoft/sp-http` or `@types/jest`) or floating `webpack` ranges may surface and need explicit declarations.

## Offline Usage

Once dependencies are cached in `pnpm-store`, pass `--offline` to create projects without network access:

```powershell
global-spfx create OfflineApp --portal --offline --yes
```

If any package is missing from the cache, `global-spfx` fails clearly instead of downloading silently.

## Troubleshooting

- **`global-spfx` not recognized:** Open a new PowerShell/CMD terminal so it reloads User `PATH`.
- **Cross-drive warning:** Create projects on the same drive as `pnpm-store` for hard-link deduplication.
- **Permission denied on `Program Files`:** Install to a user-writable directory (e.g., `D:\GlobalSPFx` or `%LOCALAPPDATA%\GlobalSPFx`).
- **Local HTTPS cert warning:** Run `npx heft trust-dev-cert` inside your project.

## Verified Test Results vs Unverified Live Items

### Locally Verified
- `spfx-1.24.2` & `spfx-1.22.2` scaffolding, unique GUIDs, Tailwind scoping (Preflight disabled), offline creation (`100%` cache reuse), clean independent checkout (`pnpm install --frozen-lockfile && pnpm run build` without `global-spfx` on `PATH`).
- **14/14 Jest unit tests** passing on both `spfx-1.24.2` (Jest 30) and `spfx-1.22.2` (Jest 29).
- Valid `.sppkg` generation on standard, `--portal`, `--pnp`, and `--teams` builds.
- `global-spfx migrate` verified on isolated copies of real production apps with byte-for-byte SHA256 rollback verification.
- `global-spfx add common-services --dry-run` verified to preserve existing customized files.

### Not Yet Verified Live
- Uploading and activating `.sppkg` packages in a live **SharePoint Tenant App Catalog**.
- Runtime visual behavior of `SharePointLayoutService` (chrome hiding, fullscreen canvas, `DisplayMode.Edit` preservation, Fluent UI dialogs/callouts/People Picker, and `onDispose()` style restoration) inside a live SharePoint Modern Page.
- Publishing `create-global-spfx` to npm (not published).
- Transitive moderate advisories in `@rushstack/node-core-library` (`ajv` in `1.22.2`, `semver` in `1.22.2` & `1.24.2`) are build-time tooling only and left un-forced to preserve official SPFx rig compatibility.

## License

MIT License — see [LICENSE](LICENSE).
