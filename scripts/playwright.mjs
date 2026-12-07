import { existsSync, readdirSync } from "node:fs";
import { spawnSync } from "node:child_process";
import { createRequire } from "node:module";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("../", import.meta.url));
const require = createRequire(import.meta.url);
function hasPlaywrightChromium() {
  try {
    const playwrightRequire = createRequire(require.resolve("@playwright/test/package.json"));
    const executable = playwrightRequire("playwright-core").chromium.executablePath();
    return Boolean(executable && existsSync(executable));
  } catch {
    return false;
  }
}
/** @param {string} dir */
function hasRepoPlaywrightBrowsers(dir) {
  return existsSync(dir) && readdirSync(dir, { withFileTypes: true }).some(entry => entry.name !== ".links" && entry.isDirectory());
}
function findSystemChromium() {
  return [
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser",
    ...[process.env.PROGRAMFILES, process.env["PROGRAMFILES(X86)"], process.env.LOCALAPPDATA]
      .filter(Boolean).flatMap(directory => [resolve(directory, "Google/Chrome/Application/chrome.exe"), resolve(directory, "Microsoft/Edge/Application/msedge.exe")]),
  ].find(path => existsSync(path));
}
/** @returns {string | undefined} */
export function resolveLocalBrowserExecutable() {
  const executable = process.env.DOFFI_BROWSER_EXECUTABLE || process.env.DOFFI_CHROMIUM_EXECUTABLE;
  if (executable) return executable;
  if (hasPlaywrightChromium()) return undefined;
  return findSystemChromium();
}
/** @returns {{ browserExecutable?: string; browserCacheDirectory?: string }} */
export function resolveLocalBrowserOptions() {
  const browserExecutable = process.env.DOFFI_BROWSER_EXECUTABLE || process.env.DOFFI_CHROMIUM_EXECUTABLE;
  if (browserExecutable) return { browserExecutable };
  const browserCacheDirectory = resolve(root, ".playwright");
  if (hasRepoPlaywrightBrowsers(browserCacheDirectory)) return { browserCacheDirectory };
  if (hasPlaywrightChromium()) return {};
  const systemExecutable = findSystemChromium();
  return systemExecutable ? { browserExecutable: systemExecutable } : {};
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const result = spawnSync(process.execPath, [
    require.resolve("@playwright/test/cli"), ...process.argv.slice(2),
  ], {
    cwd: root,
    stdio: "inherit",
    env: {
      ...process.env,
      PLAYWRIGHT_BROWSERS_PATH: process.env.PLAYWRIGHT_BROWSERS_PATH ?? resolve(root, ".playwright"),
      PLAYWRIGHT_SKIP_BROWSER_GC: "1",
    },
  });
  if (result.error) throw result.error;
  process.exitCode = result.status ?? 1;
}
