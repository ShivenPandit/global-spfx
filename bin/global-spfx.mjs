#!/usr/bin/env node
/**
 * Global SPFx CLI v2.0.0
 * Zero-dependency Node.js (ESM) CLI for scaffolding, developing, building,
 * migrating, and maintaining SharePoint Framework (SPFx) projects with a shared pnpm store.
 */

import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import readline from "node:readline/promises";
import { spawn, spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const CLI_VERSION = "2.0.0";
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, "..");
const TEMPLATES_DIR = path.join(ROOT_DIR, "templates");
const SHARED_STORE_DIR = path.join(ROOT_DIR, "pnpm-store");
const DEFAULT_TEMPLATE = "spfx-1.24.2";

const IS_WIN = process.platform === "win32";
const PNPM_CMD = IS_WIN ? "pnpm.cmd" : "pnpm";

// ─── ANSI Helpers ─────────────────────────────────────────────────────────────

const c = {
  reset: "\x1b[0m",
  bold: "\x1b[1m",
  dim: "\x1b[2m",
  red: "\x1b[31m",
  green: "\x1b[32m",
  yellow: "\x1b[33m",
  blue: "\x1b[34m",
  cyan: "\x1b[36m",
  magenta: "\x1b[35m"
};

function logInfo(msg) {
  console.log(`${c.cyan}ℹ${c.reset} ${msg}`);
}
function logOk(msg) {
  console.log(`${c.green}✔${c.reset} ${msg}`);
}
function logWarn(msg) {
  console.log(`${c.yellow}⚠${c.reset} ${msg}`);
}
function logErr(msg) {
  console.error(`${c.red}✖${c.reset} ${msg}`);
}

// ─── Naming & Path Helpers ────────────────────────────────────────────────────

function toPascalCase(raw) {
  const words = raw
    .replace(/[^a-zA-Z0-9]+/g, " ")
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  if (words.length === 0) return "";
  const joined = words
    .map((w) => w.charAt(0).toUpperCase() + w.slice(1))
    .join("");
  return /^[0-9]/.test(joined) ? `Spfx${joined}` : joined;
}

function toKebabCase(raw) {
  return raw
    .replace(/([a-z0-9])([A-Z])/g, "$1-$2")
    .replace(/[^a-zA-Z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .toLowerCase();
}

function getDriveRoot(p) {
  const resolved = path.resolve(p);
  if (IS_WIN) {
    const match = resolved.match(/^([a-zA-Z]:)/);
    return match ? match[1].toUpperCase() : "";
  }
  return path.parse(resolved).root;
}

function warnIfCrossDrive(targetPath) {
  const storeDrive = getDriveRoot(SHARED_STORE_DIR);
  const targetDrive = getDriveRoot(targetPath);
  if (storeDrive && targetDrive && storeDrive !== targetDrive) {
    logWarn(
      `Project drive (${targetDrive}) differs from pnpm store drive (${storeDrive}). ` +
        `Hard-link deduplication only works on the same NTFS volume — consider creating projects on ${storeDrive}\\.`
    );
    return true;
  }
  return false;
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(2)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

// ─── Argument Parsing ─────────────────────────────────────────────────────────

function parseFlags(args) {
  const flags = {
    template: DEFAULT_TEMPLATE,
    pnp: false,
    portal: false,
    hideChrome: false,
    fullscreen: false,
    teams: false,
    offline: false,
    dryRun: false,
    skipBuild: false,
    force: false,
    yes: false,
    noInstall: false
  };
  const positional = [];

  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (arg === "--pnp") flags.pnp = true;
    else if (arg === "--portal") flags.portal = true;
    else if (arg === "--hide-chrome") flags.hideChrome = true;
    else if (arg === "--fullscreen") flags.fullscreen = true;
    else if (arg === "--teams") flags.teams = true;
    else if (arg === "--offline") flags.offline = true;
    else if (arg === "--dry-run") flags.dryRun = true;
    else if (arg === "--skip-build") flags.skipBuild = true;
    else if (arg === "--force") flags.force = true;
    else if (arg === "--yes" || arg === "-y") flags.yes = true;
    else if (arg === "--no-install") flags.noInstall = true;
    else if (arg === "--template" && args[i + 1]) {
      flags.template = args[++i];
    } else if (arg.startsWith("--template=")) {
      flags.template = arg.slice("--template=".length);
    } else if (!arg.startsWith("-")) {
      positional.push(arg);
    } else {
      throw new Error(`Unknown option: ${arg}`);
    }
  }

  return { flags, positional };
}

// ─── Template Helpers ─────────────────────────────────────────────────────────

function listTemplates() {
  if (!fs.existsSync(TEMPLATES_DIR)) return [];
  return fs
    .readdirSync(TEMPLATES_DIR, { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => {
      const metaPath = path.join(TEMPLATES_DIR, entry.name, "template.json");
      let meta = { id: entry.name, displayName: entry.name };
      if (fs.existsSync(metaPath)) {
        try {
          meta = JSON.parse(fs.readFileSync(metaPath, "utf8"));
        } catch {
          // ignore invalid meta
        }
      }
      return meta;
    });
}

const TEXT_EXTENSIONS = new Set([
  ".json",
  ".js",
  ".mjs",
  ".cjs",
  ".ts",
  ".tsx",
  ".css",
  ".scss",
  ".md",
  ".txt",
  ".yml",
  ".yaml",
  ".npmrc",
  ".gitignore"
]);

function applyTokens(content, tokens) {
  let result = content;
  for (const [key, value] of Object.entries(tokens)) {
    result = result.split(key).join(value);
  }
  return result;
}

function copyAndRenderTemplate(srcDir, destDir, tokens, templateRoot) {
  const entries = fs.readdirSync(srcDir, { withFileTypes: true });
  fs.mkdirSync(destDir, { recursive: true });

  for (const entry of entries) {
    // Skip template metadata and _optional staging folder at template root
    if (
      srcDir === templateRoot &&
      (entry.name === "template.json" || entry.name === "_optional")
    ) {
      continue;
    }

    const srcPath = path.join(srcDir, entry.name);
    const destName = applyTokens(entry.name, tokens);
    const destPath = path.join(destDir, destName);

    if (entry.isDirectory()) {
      copyAndRenderTemplate(srcPath, destPath, tokens, templateRoot);
    } else {
      const ext = path.extname(entry.name).toLowerCase();
      const base = path.basename(entry.name).toLowerCase();
      if (
        TEXT_EXTENSIONS.has(ext) ||
        base === ".npmrc" ||
        base === ".gitignore" ||
        base === ".eslintrc.js"
      ) {
        const raw = fs.readFileSync(srcPath, "utf8");
        fs.writeFileSync(destPath, applyTokens(raw, tokens), "utf8");
      } else {
        fs.copyFileSync(srcPath, destPath);
      }
    }
  }
}

// ─── Optional Features ────────────────────────────────────────────────────────

function applyOptionalFeatures(targetDir, templateDir, meta, tokens, options) {
  const projectName = tokens.__PROJECT_NAME__;
  const slug = tokens.__PROJECT_SLUG__;
  const wpDir = path.join(targetDir, "src", "webparts", slug);
  const wpFile = path.join(wpDir, `${projectName}WebPart.ts`);
  const pkgPath = path.join(targetDir, "package.json");
  const isModular = !!meta?.modularArchitecture;

  const imports = [];
  const fields = [];
  const onInitLines = [];
  const onDisposeLines = [];

  // 1. Optional PnPjs
  if (options.pnp) {
    const pnpDeps = meta?.optionalFeatures?.pnp?.dependencies || {
      "@pnp/sp": "4.23.0",
      "@pnp/logging": "4.23.0",
      "@pnp/queryable": "4.23.0"
    };
    const pkg = JSON.parse(fs.readFileSync(pkgPath, "utf8"));
    pkg.dependencies = { ...pkg.dependencies, ...pnpDeps };
    pkg.dependencies = Object.fromEntries(
      Object.entries(pkg.dependencies).sort(([a], [b]) => a.localeCompare(b))
    );
    fs.writeFileSync(pkgPath, JSON.stringify(pkg, null, 2) + "\n", "utf8");

    const pnpHelper = `import { spfi, SPFx, type SPFI } from "@pnp/sp";
import { LogLevel, PnPLogging } from "@pnp/logging";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import { type WebPartContext } from "@microsoft/sp-webpart-base";

let _sp: SPFI | undefined;

export function getSP(context?: WebPartContext): SPFI {
  if (!_sp && context) {
    _sp = spfi().using(SPFx(context)).using(PnPLogging(LogLevel.Warning));
  }
  if (!_sp) {
    throw new Error("[${projectName}] PnPjs has not been initialized. Call getSP(this.context) in onInit().");
  }
  return _sp;
}
`;
    const pnpPath = isModular
      ? path.join(wpDir, "services", "pnpConfig.ts")
      : path.join(wpDir, "pnpConfig.ts");
    fs.mkdirSync(path.dirname(pnpPath), { recursive: true });
    fs.writeFileSync(pnpPath, pnpHelper, "utf8");
    imports.push(
      isModular
        ? `import { getSP } from "./services/pnpConfig";`
        : `import { getSP } from "./pnpConfig";`
    );
    onInitLines.push(`    getSP(this.context);`);
  }

  // 2. Modular templates (spfx-1.24.2+): configure PortalConfig.ts directly
  if (isModular) {
    const portalCfgPath = path.join(wpDir, "config", "PortalConfig.ts");
    if (fs.existsSync(portalCfgPath)) {
      let cfg = fs.readFileSync(portalCfgPath, "utf8");
      cfg = cfg
        .replace(/portalMode:\s*(true|false)/, `portalMode: ${options.portal}`)
        .replace(/hideChrome:\s*(true|false)/, `hideChrome: ${options.hideChrome}`)
        .replace(/fullscreen:\s*(true|false)/, `fullscreen: ${options.fullscreen}`)
        .replace(
          /setDocumentTitle:\s*(true|false)/,
          `setDocumentTitle: ${options.portal}`
        );
      fs.writeFileSync(portalCfgPath, cfg, "utf8");
    }
  } else if (options.hideChrome || options.fullscreen || options.portal) {
    // Legacy templates (spfx-1.22.2): generate chromeUtils.ts
    const hideChrome = options.hideChrome || options.portal;
    const fullscreen = options.fullscreen || options.portal;
    const chromeLines = [
      `export interface IChromeHandle {`,
      `  dispose: () => void;`,
      `}`,
      ``,
      `export function applyPageLayoutOptions(rootElement: HTMLElement): IChromeHandle {`,
      `  const styleEl = document.createElement("style");`,
      `  styleEl.setAttribute("data-spfx-layout", "${slug}");`
    ];
    const cssBlocks = [];
    if (hideChrome) {
      cssBlocks.push(`    #spLeftNav,
    #SuiteNavWrapper,
    #CommentsWrapper,
    #sp-appBar,
    div[data-automation-id="pageHeader"],
    div[data-automation-id="SiteHeader"],
    div[data-automation-id="MegaFooter"],
    div[data-automation-id="SimpleFooter"],
    div[data-automation-id="gradientBox"],
    div[data-automation-id="LeftNavGroups"] {
      display: none !important;
    }`);
    }
    if (fullscreen) {
      cssBlocks.push(`    .CanvasZone,
    .CanvasSection,
    .ControlZone,
    div[data-automation-id="CanvasZone"],
    div[data-automation-id="CanvasSection"],
    div[data-automation-id="contentScrollRegion"] > div {
      max-width: 100% !important;
      width: 100% !important;
      padding: 0 !important;
      margin: 0 !important;
    }`);
    }
    chromeLines.push(`  styleEl.textContent = \`\n${cssBlocks.join("\n\n")}\n  \`;`);
    chromeLines.push(`  document.head.appendChild(styleEl);`);
    if (fullscreen) {
      chromeLines.push(`  rootElement.style.width = "100%";`);
      chromeLines.push(`  rootElement.style.minHeight = "100vh";`);
    }
    chromeLines.push(`  return {`);
    chromeLines.push(`    dispose: () => {`);
    chromeLines.push(`      if (styleEl.parentNode) styleEl.parentNode.removeChild(styleEl);`);
    chromeLines.push(`    }`);
    chromeLines.push(`  };`);
    chromeLines.push(`}`);

    fs.writeFileSync(path.join(wpDir, "chromeUtils.ts"), chromeLines.join("\n") + "\n", "utf8");
    imports.push(`import { applyPageLayoutOptions, type IChromeHandle } from "./chromeUtils";`);
    fields.push(`  private _chromeHandle: IChromeHandle | undefined;`);
    onInitLines.push(`    this._chromeHandle = applyPageLayoutOptions(this.domElement);`);
    onDisposeLines.push(
      `    if (this._chromeHandle) {\n      this._chromeHandle.dispose();\n      this._chromeHandle = undefined;\n    }`
    );
  }

  // 3. Optional Teams assets (for templates with _optional/teams/)
  const optionalTeamsDir = path.join(templateDir, "_optional", "teams");
  if (options.teams && fs.existsSync(optionalTeamsDir)) {
    copyAndRenderTemplate(optionalTeamsDir, path.join(targetDir, "teams"), tokens, optionalTeamsDir);
  }

  let wpContent = fs.readFileSync(wpFile, "utf8");
  wpContent = wpContent
    .replace("  // __OPTIONAL_FIELDS__\n", fields.length ? fields.join("\n") + "\n" : "")
    .replace("// __OPTIONAL_IMPORTS__\n", imports.length ? imports.join("\n") + "\n" : "")
    .replace("    // __OPTIONAL_ON_INIT__\n", onInitLines.length ? onInitLines.join("\n") + "\n" : "")
    .replace(
      "    // __OPTIONAL_ON_DISPOSE__\n",
      onDisposeLines.length ? onDisposeLines.join("\n") + "\n" : ""
    );
  fs.writeFileSync(wpFile, wpContent, "utf8");
}

// ─── Interactive Prompt Helper ────────────────────────────────────────────────

async function askYesNo(rl, question, defaultValue = false) {
  const hint = defaultValue ? "[Y/n]" : "[y/N]";
  const answer = (await rl.question(`${c.cyan}?${c.reset} ${question} ${c.dim}${hint}${c.reset} `))
    .trim()
    .toLowerCase();
  if (!answer) return defaultValue;
  return answer === "y" || answer === "yes";
}

// ─── Run Command Helpers ──────────────────────────────────────────────────────

function runSync(cmd, args, cwd, extraEnv = {}) {
  const res = spawnSync(cmd, args, {
    cwd,
    stdio: "inherit",
    shell: IS_WIN,
    env: { ...process.env, ...extraEnv }
  });
  return res.status ?? 1;
}

function killProcessTree(child) {
  if (!child || child.killed || child.pid === undefined) return;
  if (IS_WIN) {
    spawnSync("taskkill", ["/T", "/F", "/PID", String(child.pid)], {
      stdio: "ignore"
    });
  } else {
    try {
      process.kill(-child.pid, "SIGTERM");
    } catch {
      child.kill("SIGTERM");
    }
  }
}

function findSppkgFiles(projectDir) {
  const found = [];
  const candidates = [
    path.join(projectDir, "sharepoint", "solution"),
    path.join(projectDir, "solution")
  ];
  for (const dir of candidates) {
    if (!fs.existsSync(dir)) continue;
    for (const entry of fs.readdirSync(dir)) {
      if (entry.toLowerCase().endsWith(".sppkg")) {
        const full = path.join(dir, entry);
        const stat = fs.statSync(full);
        found.push({ path: full, size: stat.size });
      }
    }
  }
  return found;
}

function assertInSpfxProject(cwd) {
  const pkgPath = path.join(cwd, "package.json");
  const yoPath = path.join(cwd, ".yo-rc.json");
  if (!fs.existsSync(pkgPath) || !fs.existsSync(yoPath)) {
    throw new Error(`Not inside an SPFx project directory: ${cwd}`);
  }
}

// ─── Commands ─────────────────────────────────────────────────────────────────

async function cmdCreate(rawArgs) {
  const { flags, positional } = parseFlags(rawArgs);
  const rawName = positional[0];

  if (!rawName) {
    logErr("Project name is required. Usage: global-spfx create <ProjectName> [options]");
    process.exit(1);
  }

  const projectName = toPascalCase(rawName);
  const projectSlug = toKebabCase(rawName);
  if (!projectName || !projectSlug) {
    logErr(`Invalid project name: "${rawName}"`);
    process.exit(1);
  }

  const templateDir = path.join(TEMPLATES_DIR, flags.template);
  if (!fs.existsSync(templateDir)) {
    const available = listTemplates().map((t) => t.id).join(", ") || "none";
    logErr(`Template "${flags.template}" not found. Available templates: ${available}`);
    process.exit(1);
  }

  const targetDir = path.resolve(process.cwd(), rawName);
  if (fs.existsSync(targetDir)) {
    logErr(`Target directory already exists: ${targetDir}`);
    logErr("Refusing to overwrite an existing directory.");
    process.exit(1);
  }

  let options = {
    pnp: flags.pnp,
    portal: flags.portal,
    hideChrome: flags.hideChrome || flags.portal,
    fullscreen: flags.fullscreen || flags.portal,
    teams: flags.teams
  };

  if (!flags.yes && process.stdin.isTTY) {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    try {
      if (!flags.portal) {
        options.portal = await askYesNo(
          rl,
          "Enable Enterprise Portal mode (full-width, hide chrome, sticky header)?",
          false
        );
        if (options.portal) {
          options.hideChrome = true;
          options.fullscreen = true;
        }
      }
      if (!flags.pnp) {
        options.pnp = await askYesNo(rl, "Include PnPjs (@pnp/sp) SharePoint helper?", false);
      }
      if (!options.portal && !flags.hideChrome) {
        options.hideChrome = await askYesNo(
          rl,
          "Hide native SharePoint header and navigation chrome?",
          false
        );
      }
      if (!options.portal && !flags.fullscreen) {
        options.fullscreen = await askYesNo(
          rl,
          "Enable fullscreen canvas mode for the web part?",
          false
        );
      }
      if (!flags.teams) {
        options.teams = await askYesNo(
          rl,
          "Include Microsoft Teams tab & personal app support?",
          false
        );
      }
    } finally {
      rl.close();
    }
  }

  warnIfCrossDrive(targetDir);

  const metaPath = path.join(templateDir, "template.json");
  const meta = fs.existsSync(metaPath) ? JSON.parse(fs.readFileSync(metaPath, "utf8")) : {};

  const solutionId = crypto.randomUUID();
  const webpartId = crypto.randomUUID();
  const featureId = crypto.randomUUID();
  const libraryId = crypto.randomUUID();

  const supportedHosts = options.teams
    ? '["SharePointWebPart", "SharePointFullPage", "TeamsPersonalApp", "TeamsTab"]'
    : '["SharePointWebPart", "SharePointFullPage"]';

  const tokens = {
    __PROJECT_NAME__: projectName,
    __PROJECT_TITLE__: rawName,
    __PROJECT_SLUG__: projectSlug,
    __PROJECT_LOWER__: projectName.toLowerCase(),
    __CSS_ROOT_CLASS__: `spfx-${projectSlug}-root`,
    __SOLUTION_ID__: solutionId,
    __WEBPART_ID__: webpartId,
    __FEATURE_ID__: featureId,
    __LIBRARY_ID__: libraryId,
    __STRINGS_MODULE__: `${projectName}WebPartStrings`,
    __SUPPORTED_HOSTS__: supportedHosts
  };

  console.log("");
  logInfo(`Creating ${c.bold}${rawName}${c.reset} from template ${c.cyan}${flags.template}${c.reset}...`);

  copyAndRenderTemplate(templateDir, targetDir, tokens, templateDir);
  applyOptionalFeatures(targetDir, templateDir, meta, tokens, options);

  logOk(`Scaffolded ${targetDir}`);
  console.log(`  ${c.dim}Web Part Class:${c.reset} ${projectName}WebPart`);
  console.log(`  ${c.dim}CSS Root Scope:${c.reset} .${tokens.__CSS_ROOT_CLASS__}`);
  console.log(`  ${c.dim}Solution ID:   ${c.reset} ${solutionId}`);
  console.log(`  ${c.dim}Web Part ID:   ${c.reset} ${webpartId}`);
  console.log(`  ${c.dim}Feature ID:    ${c.reset} ${featureId}`);
  console.log(`  ${c.dim}Library ID:    ${c.reset} ${libraryId}`);
  console.log(
    `  ${c.dim}Options:       ${c.reset} portal=${options.portal}, pnp=${options.pnp}, hideChrome=${options.hideChrome}, fullscreen=${options.fullscreen}, teams=${options.teams}`
  );

  if (!flags.noInstall) {
    console.log("");
    const installArgs = flags.offline ? ["install", "--offline"] : ["install"];
    if (flags.offline) {
      logInfo(`Installing dependencies OFFLINE from cache (${SHARED_STORE_DIR})...`);
    } else {
      logInfo(`Installing dependencies with pnpm (shared store: ${SHARED_STORE_DIR})...`);
    }

    const status = runSync(PNPM_CMD, installArgs, targetDir);
    if (status !== 0) {
      if (flags.offline) {
        logErr(
          `Offline install failed (exit code ${status}). One or more packages are missing from ${SHARED_STORE_DIR}.`
        );
        logInfo(
          `No packages were downloaded. Connect to the internet and run: cd "${rawName}" && global-spfx install`
        );
        process.exit(status);
      }
      logWarn(
        `pnpm install exited with code ${status}. You can retry with: cd "${rawName}" && global-spfx install`
      );
    } else {
      logOk(flags.offline ? "Offline install succeeded from cache." : "Dependencies installed.");
    }
  }

  console.log("");
  logOk(`${c.bold}Project "${rawName}" is ready!${c.reset}`);
  console.log(`  cd "${rawName}"`);
  if (flags.noInstall) console.log("  global-spfx install");
  console.log("  global-spfx dev");
  console.log("  global-spfx build");
  console.log("");
}

function cmdMigrate(rawArgs) {
  const { flags } = parseFlags(rawArgs);
  const cwd = process.cwd();
  assertInSpfxProject(cwd);

  const pkgPath = path.join(cwd, "package.json");
  const yoPath = path.join(cwd, ".yo-rc.json");
  const lockPath = path.join(cwd, "package-lock.json");
  const npmrcPath = path.join(cwd, ".npmrc");
  const workspacePath = path.join(cwd, "pnpm-workspace.yaml");

  const pkg = JSON.parse(fs.readFileSync(pkgPath, "utf8"));
  const yo = JSON.parse(fs.readFileSync(yoPath, "utf8"));
  const gen = yo["@microsoft/generator-sharepoint"] || {};
  const spfxDepVersion =
    pkg.dependencies?.["@microsoft/sp-core-library"] ||
    pkg.dependencies?.["@microsoft/sp-webpart-base"] ||
    "unknown";

  console.log(`${c.bold}Global SPFx Migration Analyzer${c.reset}\n`);
  logInfo(`Project directory:   ${cwd}`);
  logInfo(`Package name:        ${pkg.name || "(unnamed)"}`);
  logInfo(`.yo-rc.json version: ${gen.version || "unknown"}`);
  logInfo(`SPFx package ver:    ${spfxDepVersion}`);
  logInfo(`Has package-lock:    ${fs.existsSync(lockPath) ? "yes" : "no"}`);
  logInfo(`Has .npmrc:          ${fs.existsSync(npmrcPath) ? "yes" : "no"}`);
  logInfo(`Has pnpm-workspace:  ${fs.existsSync(workspacePath) ? "yes" : "no"}`);

  if (gen.version && spfxDepVersion !== "unknown" && !spfxDepVersion.includes(gen.version)) {
    logWarn(
      `Version mismatch detected: .yo-rc.json says "${gen.version}", package.json uses "${spfxDepVersion}". Existing versions will be preserved.`
    );
  }

  const npmOverrides = { ...(pkg.overrides || {}), ...(pkg.resolutions || {}) };
  const overrideKeys = Object.keys(npmOverrides);
  if (overrideKeys.length > 0) {
    logInfo(`Detected npm/yarn overrides to migrate: ${overrideKeys.join(", ")}`);
  }

  warnIfCrossDrive(cwd);

  const plannedActions = [
    `Create backup of affected config files in .global-spfx-backup/<timestamp>/`,
    `Write .npmrc with node-linker=hoisted, auto-install-peers=true, strict-peer-dependencies=false`,
    `Write pnpm-workspace.yaml with converted overrides (${overrideKeys.length}) and onlyBuiltDependencies allowlist`
  ];
  if (fs.existsSync(lockPath)) {
    plannedActions.push(`Back up and remove package-lock.json after copying into backup folder`);
  }
  if (!flags.noInstall) {
    plannedActions.push(`Run pnpm install backed by ${SHARED_STORE_DIR} (preserving existing dependency versions)`);
  }
  if (!flags.skipBuild && !flags.noInstall) {
    plannedActions.push(`Validate production build with pnpm run build`);
  }

  console.log(`\n${c.bold}Migration Plan:${c.reset}`);
  for (const step of plannedActions) {
    console.log(`  - ${step}`);
  }

  if (flags.dryRun) {
    console.log("");
    logOk("Dry run complete — no files were modified.");
    return;
  }

  // Backup existing config files + track newly created files
  const stamp = new Date().toISOString().replace(/[:.]/g, "-");
  const backupDir = path.join(cwd, ".global-spfx-backup", stamp);
  fs.mkdirSync(backupDir, { recursive: true });
  const backedUp = [];
  const created = [];
  for (const file of [pkgPath, lockPath, npmrcPath, workspacePath, path.join(cwd, "pnpm-lock.yaml")]) {
    const base = path.basename(file);
    if (fs.existsSync(file)) {
      fs.copyFileSync(file, path.join(backupDir, base));
      backedUp.push(base);
    } else if (base === ".npmrc" || base === "pnpm-workspace.yaml" || base === "pnpm-lock.yaml") {
      created.push(base);
    }
  }
  fs.writeFileSync(
    path.join(backupDir, "manifest.json"),
    JSON.stringify({ timestamp: stamp, backedUp, created }, null, 2) + "\n",
    "utf8"
  );
  logOk(`Backed up existing config files to ${backupDir}`);

  // Warn if sass.json excludes tailwind.generated.css (breaks clean builds)
  const sassJsonPath = path.join(cwd, "config", "sass.json");
  if (fs.existsSync(sassJsonPath)) {
    const sassRaw = fs.readFileSync(sassJsonPath, "utf8");
    if (sassRaw.includes("tailwind.generated.css")) {
      logWarn(
        `config/sass.json excludes "tailwind.generated.css". Clean builds may fail with "Can't resolve '../../tailwind.generated.css'" unless .css is handled by Heft.`
      );
    }
  }

  // Write .npmrc
  const npmrcContent = `node-linker=hoisted\nauto-install-peers=true\nstrict-peer-dependencies=false\n`;
  fs.writeFileSync(npmrcPath, npmrcContent, "utf8");
  logOk("Wrote .npmrc (node-linker=hoisted)");

  // Write pnpm-workspace.yaml
  const yamlLines = [
    "packages:",
    '  - "."',
    "",
    "nodeLinker: hoisted",
    "autoInstallPeers: true",
    "strictPeerDependencies: false",
    ""
  ];
  if (overrideKeys.length > 0) {
    yamlLines.push("overrides:");
    for (const [k, v] of Object.entries(npmOverrides)) {
      yamlLines.push(`  "${k}": "${String(v)}"`);
    }
    yamlLines.push("");
  }
  yamlLines.push(
    "onlyBuiltDependencies:",
    "  - esbuild",
    "  - core-js",
    "",
    "allowBuilds:",
    "  esbuild: true",
    "  core-js: true",
    ""
  );
  fs.writeFileSync(workspacePath, yamlLines.join("\n"), "utf8");
  logOk("Wrote pnpm-workspace.yaml");

  // Remove package-lock.json only after backup
  if (fs.existsSync(lockPath)) {
    fs.unlinkSync(lockPath);
    logOk("Removed package-lock.json (preserved in backup)");
  }

  let depsStatus = "SKIPPED";
  let buildStatusLabel = "SKIPPED";
  let buildExit = 0;

  if (!flags.noInstall) {
    console.log("");
    logInfo("Running pnpm install...");
    const installStatus = runSync(PNPM_CMD, ["install"], cwd);
    if (installStatus !== 0) {
      depsStatus = `FAILED (exit ${installStatus})`;
      logErr(`pnpm install failed (exit code ${installStatus}).`);
      console.log(`\n${c.bold}Migration Status:${c.reset}`);
      console.log(`  Migration config: ${c.green}COMPLETED${c.reset}`);
      console.log(`  Dependencies:     ${c.red}${depsStatus}${c.reset}`);
      console.log(`  Production build: ${c.dim}NOT RUN${c.reset}`);
      console.log(`  Project ready:    ${c.red}NO${c.reset}`);
      console.log(`\n${c.bold}Rollback Instructions:${c.reset}`);
      console.log(`  1. Copy backed-up files from: ${backupDir}`);
      console.log(`     back into: ${cwd}`);
      if (created.length > 0) {
        console.log(`  2. Remove newly created files: ${created.join(", ")}`);
      }
      console.log(`  3. Run: npm install\n`);
      process.exit(installStatus);
    }
    depsStatus = "INSTALLED";
    logOk("pnpm install completed using shared store.");
  }

  if (!flags.skipBuild && !flags.noInstall) {
    console.log("");
    logInfo("Validating production build (pnpm run build)...");
    buildExit = runSync(PNPM_CMD, ["run", "build"], cwd);
    if (buildExit !== 0) {
      buildStatusLabel = `FAILED (exit ${buildExit})`;
      logErr(`Production build failed with exit code ${buildExit}.`);
    } else {
      buildStatusLabel = "PASSED";
      logOk("Production build validation passed.");
    }
  }

  const isReady = depsStatus !== "FAILED" && buildExit === 0 && (flags.skipBuild || flags.noInstall ? false : true);
  console.log(`\n${c.bold}Migration Status:${c.reset}`);
  console.log(`  Migration config: ${c.green}COMPLETED${c.reset}`);
  console.log(`  Dependencies:     ${depsStatus === "INSTALLED" ? c.green : c.yellow}${depsStatus}${c.reset}`);
  console.log(
    `  Production build: ${
      buildStatusLabel === "PASSED"
        ? c.green
        : buildStatusLabel.startsWith("FAILED")
          ? c.red
          : c.yellow
    }${buildStatusLabel}${c.reset}`
  );
  console.log(
    `  Project ready:    ${isReady ? `${c.green}YES${c.reset}` : `${c.red}NO${c.reset}`}`
  );

  console.log(`\n${c.bold}Rollback Instructions:${c.reset}`);
  console.log(`  1. Copy backed-up files (${backedUp.join(", ")}) from: ${backupDir}`);
  console.log(`     back into: ${cwd}`);
  if (created.length > 0) {
    console.log(`  2. Remove newly created files: ${created.join(", ")}`);
  }
  console.log(`  3. Run: npm install`);
  console.log("");

  if (buildExit !== 0) {
    process.exit(buildExit);
  }
}

function cmdDev() {
  const cwd = process.cwd();
  assertInSpfxProject(cwd);

  logInfo("Generating initial Tailwind CSS...");
  const twInit = runSync(PNPM_CMD, ["run", "build:tailwind"], cwd);
  if (twInit !== 0) {
    logErr("Initial Tailwind CSS generation failed.");
    process.exit(twInit);
  }

  logInfo("Starting Tailwind CSS watcher and SPFx Heft dev server...");
  logInfo("Press Ctrl+C to stop both processes.");

  const children = [];
  let shuttingDown = false;

  const pipePrefixed = (stream, label, color) => {
    let buffer = "";
    stream.on("data", (chunk) => {
      buffer += chunk.toString();
      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() ?? "";
      for (const line of lines) {
        if (line.length > 0) {
          console.log(`${color}[${label}]${c.reset} ${line}`);
        }
      }
    });
    stream.on("end", () => {
      if (buffer.length > 0) {
        console.log(`${color}[${label}]${c.reset} ${buffer}`);
      }
    });
  };

  const shutdown = (code = 0) => {
    if (shuttingDown) return;
    shuttingDown = true;
    console.log("");
    logInfo("Stopping dev processes...");
    for (const child of children) {
      killProcessTree(child);
    }
    setTimeout(() => process.exit(code), 300);
  };

  process.on("SIGINT", () => shutdown(0));
  process.on("SIGTERM", () => shutdown(0));

  const pkg = JSON.parse(fs.readFileSync(path.join(cwd, "package.json"), "utf8"));
  const twScript = pkg.scripts?.["watch:tailwind"] ? "watch:tailwind" : "build:tailwind";

  const twChild = spawn(PNPM_CMD, ["run", twScript], {
    cwd,
    shell: IS_WIN,
    stdio: ["ignore", "pipe", "pipe"]
  });
  children.push(twChild);
  pipePrefixed(twChild.stdout, "tailwind", c.magenta);
  pipePrefixed(twChild.stderr, "tailwind", c.magenta);

  const heftChild = spawn(PNPM_CMD, ["exec", "heft", "start", "--clean"], {
    cwd,
    shell: IS_WIN,
    stdio: ["ignore", "pipe", "pipe"]
  });
  children.push(heftChild);
  pipePrefixed(heftChild.stdout, "heft", c.cyan);
  pipePrefixed(heftChild.stderr, "heft", c.cyan);

  heftChild.on("exit", (code) => {
    if (!shuttingDown) {
      logInfo(`Heft dev server exited (code ${code ?? 0}). Stopping Tailwind watcher.`);
      shutdown(code ?? 0);
    }
  });
  twChild.on("exit", (code) => {
    if (!shuttingDown && code !== 0) {
      logWarn(`Tailwind watcher exited unexpectedly (code ${code}).`);
    }
  });
}

function cmdBuild() {
  const cwd = process.cwd();
  assertInSpfxProject(cwd);

  logInfo("Running production build...");
  const status = runSync(PNPM_CMD, ["run", "build"], cwd);
  if (status !== 0) {
    logErr(`Production build failed with exit code ${status}.`);
    process.exit(status);
  }

  const pkgs = findSppkgFiles(cwd);
  console.log("");
  if (pkgs.length > 0) {
    logOk("Production build succeeded! Generated package(s):");
    for (const pkg of pkgs) {
      console.log(`  ${c.green}${pkg.path}${c.reset} ${c.dim}(${formatBytes(pkg.size)})${c.reset}`);
    }
  } else {
    logWarn("Build completed, but no .sppkg file was found in sharepoint/solution/.");
  }
}

function cmdClean() {
  const cwd = process.cwd();
  assertInSpfxProject(cwd);

  const targets = [
    "node_modules",
    "temp",
    "lib",
    "dist",
    "release",
    "sharepoint",
    "solution",
    "jest-output",
    ".heft",
    path.join("src", "tailwind.generated.css")
  ];

  let removed = 0;
  for (const rel of targets) {
    const full = path.join(cwd, rel);
    if (fs.existsSync(full)) {
      fs.rmSync(full, { recursive: true, force: true });
      logOk(`Removed ${rel}`);
      removed++;
    }
  }

  if (removed === 0) {
    logInfo("Nothing to clean — project is already clean.");
  } else {
    logOk(`Cleaned ${removed} path(s).`);
  }
}

function cmdInstall() {
  const cwd = process.cwd();
  assertInSpfxProject(cwd);
  warnIfCrossDrive(cwd);

  logInfo(`Running pnpm install (shared store: ${SHARED_STORE_DIR})...`);
  const status = runSync(PNPM_CMD, ["install"], cwd);
  if (status !== 0) {
    logErr(`pnpm install failed with exit code ${status}.`);
    process.exit(status);
  }
  logOk("Dependencies installed.");
}

function cmdDoctor() {
  console.log(`${c.bold}Global SPFx Doctor${c.reset} (v${CLI_VERSION})\n`);

  const nodeMajor = Number(process.versions.node.split(".")[0]);
  if (nodeMajor >= 22) {
    logOk(`Node.js: v${process.versions.node}`);
  } else {
    logWarn(`Node.js: v${process.versions.node} (SPFx 1.22+/1.24+ recommends Node.js >= 22.14.0)`);
  }

  const pnpmVerRes = spawnSync(PNPM_CMD, ["-v"], { encoding: "utf8", shell: IS_WIN });
  if (pnpmVerRes.status === 0) {
    logOk(`pnpm: ${pnpmVerRes.stdout.trim()}`);
  } else {
    logErr("pnpm: not found on PATH. Install with: npm install -g pnpm");
  }

  const storeRes = spawnSync(PNPM_CMD, ["config", "get", "store-dir"], {
    encoding: "utf8",
    shell: IS_WIN
  });
  const configuredStore = storeRes.status === 0 ? storeRes.stdout.trim() : "";
  const storeExists = fs.existsSync(SHARED_STORE_DIR);
  if (
    configuredStore &&
    path.resolve(configuredStore).toLowerCase() === path.resolve(SHARED_STORE_DIR).toLowerCase()
  ) {
    logOk(`pnpm store-dir: ${configuredStore} (${storeExists ? "exists" : "will be created on first install"})`);
  } else {
    logWarn(
      `pnpm store-dir is "${configuredStore || "(unset)"}", expected "${SHARED_STORE_DIR}". ` +
        `Run: pnpm config set store-dir "${SHARED_STORE_DIR}"`
    );
  }

  const cwd = process.cwd();
  const isCrossDrive = warnIfCrossDrive(cwd);
  if (!isCrossDrive) {
    logOk(`Current directory (${cwd}) is on the same drive (${getDriveRoot(cwd)}) as the pnpm store.`);
  }

  const envPath = process.env.PATH || process.env.Path || "";
  const binNorm = path.resolve(__dirname).toLowerCase();
  const inPath = envPath
    .split(path.delimiter)
    .some((p) => p && path.resolve(p).toLowerCase() === binNorm);
  if (inPath) {
    logOk(`CLI bin directory is on PATH: ${__dirname}`);
  } else {
    logWarn(`CLI bin directory (${__dirname}) is not in this shell's PATH. Open a new terminal if you just added it.`);
  }

  const templates = listTemplates();
  if (templates.length > 0) {
    logOk(`Templates (${templates.length}):`);
    for (const t of templates) {
      const tag = t.id === DEFAULT_TEMPLATE ? " [default]" : "";
      console.log(`    - ${c.cyan}${t.id}${c.reset}${tag}: ${t.displayName}`);
    }
  } else {
    logErr(`No templates found in ${TEMPLATES_DIR}`);
  }

  console.log("");
}

function cmdAdd(rawArgs) {
  const { flags, positional } = parseFlags(rawArgs);
  const feature = positional[0];

  if (feature !== "common-services") {
    logErr(`Unknown add target: "${feature || "(missing)"}". Supported: common-services`);
    console.log("  Usage: global-spfx add common-services [--dry-run] [--force]");
    process.exit(1);
  }

  const cwd = process.cwd();
  assertInSpfxProject(cwd);

  const webpartsRoot = path.join(cwd, "src", "webparts");
  if (!fs.existsSync(webpartsRoot)) {
    throw new Error(`No src/webparts directory found in ${cwd}`);
  }
  const wpFolders = fs
    .readdirSync(webpartsRoot, { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => d.name);

  if (wpFolders.length === 0) {
    throw new Error(`No web part folder found under ${webpartsRoot}`);
  }
  const targetWpDir = path.join(webpartsRoot, wpFolders[0]);
  const srcRoot = path.join(TEMPLATES_DIR, DEFAULT_TEMPLATE, "src", "webparts", "__PROJECT_SLUG__");

  const commonFiles = [
    "models/SharePointModels.ts",
    "models/UserModel.ts",
    "utils/sanitizationUtils.ts",
    "utils/odataUtils.ts",
    "utils/errorUtils.ts",
    "services/CurrentUserService.ts",
    "services/PersonFieldService.ts",
    "services/SharePointListService.ts",
    "services/DocumentLibraryService.ts",
    "hooks/useSharePoint.ts",
    "hooks/fetchHooks.ts",
    "__tests__/commonServices.test.ts"
  ];

  console.log(`${c.bold}Global SPFx — Add Common Services${c.reset}\n`);
  logInfo(`Target web part: ${targetWpDir}`);
  if (flags.dryRun) {
    logInfo("Mode: DRY RUN (no files will be written)");
  }

  let written = 0;
  let skipped = 0;

  for (const rel of commonFiles) {
    const srcFile = path.join(srcRoot, rel);
    const dstFile = path.join(targetWpDir, rel);
    const exists = fs.existsSync(dstFile);

    if (exists && !flags.force) {
      logWarn(`Skip (already exists, use --force to overwrite): ${rel}`);
      skipped++;
      continue;
    }

    if (flags.dryRun) {
      logInfo(`Would ${exists ? "overwrite" : "create"}: ${rel}`);
      written++;
      continue;
    }

    fs.mkdirSync(path.dirname(dstFile), { recursive: true });
    fs.copyFileSync(srcFile, dstFile);
    logOk(`${exists ? "Overwrote" : "Created"}: ${rel}`);
    written++;
  }

  console.log("");
  if (flags.dryRun) {
    logOk(`Dry run complete: ${written} file(s) would be written, ${skipped} skipped.`);
  } else {
    logOk(`Done: ${written} file(s) written, ${skipped} existing file(s) preserved.`);
  }
}

function showHelp() {
  console.log(`${c.bold}Global SPFx CLI${c.reset} v${CLI_VERSION}

${c.bold}Usage:${c.reset}
  global-spfx <command> [options]

${c.bold}Commands:${c.reset}
  create <ProjectName>   Create a new SPFx project in the current directory
  add common-services    Safely add reusable SharePoint services to an existing project
  migrate                Safely migrate an existing npm SPFx project to pnpm (shared store)
  dev                    Start Tailwind CSS watcher and Heft dev server together
  build                  Run production build and display generated .sppkg path
  install                Run pnpm install using the shared store
  clean                  Remove node_modules, temp, lib, dist, release, sharepoint, and generated CSS
  doctor                 Check Node.js, pnpm, store-dir, drive alignment, PATH, and templates

${c.bold}Create Options:${c.reset}
  --template <id>        Template ID (default: ${DEFAULT_TEMPLATE})
  --portal               Enterprise Portal mode (full-width, hide chrome, sticky header, document title)
  --pnp                  Include PnPjs (@pnp/sp) helper (default: off)
  --hide-chrome          Hide native SharePoint header and navigation chrome (default: off)
  --fullscreen           Enable fullscreen canvas styling (default: off)
  --teams                Include Microsoft Teams tab & personal app support (default: off)
  --offline              Install strictly from cached pnpm store (never downloads)
  --yes, -y              Skip interactive prompts and use defaults/flags
  --no-install           Skip pnpm install after scaffolding

${c.bold}Add Options:${c.reset}
  --dry-run              Preview files to create/skip without modifying the project
  --force                Overwrite existing files (default: preserve existing files)

${c.bold}Migrate Options:${c.reset}
  --dry-run              Analyze project and show migration plan without modifying files
  --no-install           Update config files only without running pnpm install
  --skip-build           Skip production build validation after migration

${c.bold}Global Flags:${c.reset}
  --help, -h             Show this help message
  --version, -v          Show CLI version
`);
}

// ─── Main ─────────────────────────────────────────────────────────────────────

async function main() {
  const args = process.argv.slice(2);
  const cmd = args[0];

  if (!cmd || cmd === "--help" || cmd === "-h" || cmd === "help") {
    showHelp();
    return;
  }
  if (cmd === "--version" || cmd === "-v" || cmd === "version") {
    console.log(CLI_VERSION);
    return;
  }

  switch (cmd) {
    case "create":
      await cmdCreate(args.slice(1));
      break;
    case "add":
      cmdAdd(args.slice(1));
      break;
    case "migrate":
      cmdMigrate(args.slice(1));
      break;
    case "dev":
      cmdDev();
      break;
    case "build":
      cmdBuild();
      break;
    case "clean":
      cmdClean();
      break;
    case "install":
      cmdInstall();
      break;
    case "doctor":
      cmdDoctor();
      break;
    default:
      logErr(`Unknown command: "${cmd}"`);
      showHelp();
      process.exit(1);
  }
}

main().catch((err) => {
  logErr(err instanceof Error ? err.message : String(err));
  process.exit(1);
});
