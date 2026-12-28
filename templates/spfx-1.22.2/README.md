# __PROJECT_TITLE__

SharePoint Framework (SPFx) **1.22.2** web part with **React 17.0.1**, **TypeScript 5.8.3**, **Heft 1.1.2**, and scoped **Tailwind CSS**.

- **CSS Scope Root:** `.__CSS_ROOT_CLASS__` (`corePlugins.preflight` is disabled so styles never leak into SharePoint).
- **Package Manager:** `pnpm` (`node-linker=hoisted` via `.npmrc`). Works on any machine with `pnpm` installed — no dependency on `global-spfx`.

## Commands

| Command | Description |
| :--- | :--- |
| `pnpm install` | Install dependencies (uses your global pnpm store automatically). |
| `global-spfx dev` | Start Heft dev server and Tailwind watcher together. |
| `pnpm run start` | Start Heft dev server only (runs `build:tailwind` first). |
| `pnpm run watch:tailwind` | Watch and regenerate `src/tailwind.generated.css`. |
| `pnpm run build:tailwind` | Regenerate minified `src/tailwind.generated.css` once. |
| `pnpm run build` | Production build: regenerates Tailwind CSS, runs `heft test --clean --production`, and packages `.sppkg`. |
| `pnpm run build:debug` | Non-production debug build and `.sppkg` package. |
| `pnpm run clean` | Run `heft clean`. |
| `global-spfx clean` | Remove `node_modules`, `temp`, `lib`, `dist`, `release`, `sharepoint`, `solution`, `.heft`, and generated CSS. |

## Output Package

Production builds output:

```
sharepoint/solution/__PROJECT_SLUG__.sppkg
```

Upload this file to your SharePoint Tenant or Site Collection App Catalog.

## Local Workbench

Update `initialPage` in `config/serve.json` with your SharePoint tenant domain before running `global-spfx dev` or `pnpm run start`.
