import { build, preview } from "vite";
import { chromium } from "@playwright/test";
import { resolve } from "node:path";
import { readFileSync } from "node:fs";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";

export async function serve(outDir) {
  const probes = new Set();
  let source;
  const config = {
    root: resolve(import.meta.dirname, "../daily"),
    configFile: false,
    logLevel: "error",
    build: { outDir, target: "es2022", reportCompressedSize: false },
    preview: { host: "127.0.0.1", port: 0 },
    plugins: [
      {
        name: "daily-measurements",
        enforce: "pre",
        transform(code, id) {
          // React owns the thumbnail strip outside PresentationEditorController.
          if (id.endsWith("/presentation/stage/thumbnail-strip.js")) {
            const ready = "this.ready = this.refresh();";
            if (!code.includes(ready)) throw Error("Missing thumbnail strip probe");
            probes.add("thumbnail strip");
            return code.replace(ready, ready + " globalThis.daily.strip=this;");
          }
          // The virtual canvas measures one more chunk every 40 ms. Attribute
          // those scheduled requests separately from foreground gestures.
          if (id.endsWith("/word/virtualized-canvas.js")) {
            const sweep = 'void pool.request(id, "background")';
            if (!code.includes(sweep)) throw Error("Missing Word background pagination probe");
            probes.add("background pagination");
            return code.replace(sweep, "globalThis.daily?.probe.background(id); " + sweep);
          }
          if (id.endsWith("/document/assets.js") && code.includes("export function assetDigest(")) {
            probes.add("assetDigest");
            return code.replace(
              /(export function assetDigest\([^)]*\)\s*\{)/,
              "$1 globalThis.dailyDigests=(globalThis.dailyDigests??0)+1;",
            );
          }
          // Keep the font aliases and loading path of Playground, with bundled faces only.
          if (id.endsWith("/word-web-fonts.ts")) {
            const bundled = code.replace(
              /const internalAssets[\s\S]*?export const wordWebFonts/,
              "const internalFonts=[]; export const wordWebFonts",
            );
            if (bundled !== code) probes.add("bundled fonts");
            return bundled;
          }
        },
        configurePreviewServer(server) {
          const worker = readFileSync("packages/core/dist/workbook/columnar/workbook-worker.js");
          server.middlewares.use((req, res, next) => {
            if (req.url !== "/fixture" && req.url !== "/workbook-worker.js") return next();
            res.setHeader("Cache-Control", "no-store");
            res.setHeader(
              "Content-Type",
              req.url === "/fixture" ? "application/octet-stream" : "text/javascript",
            );
            res.end(req.url === "/fixture" ? source : worker);
          });
        },
      },
    ],
  };
  await build(config);
  for (const probe of ["assetDigest", "thumbnail strip", "background pagination", "bundled fonts"]) {
    if (!probes.has(probe)) throw Error("Missing daily probe " + probe);
  }
  console.log("Installed daily probes", [...probes].sort().join(", "));
  const server = await preview(config);
  return {
    url: server.resolvedUrls.local[0],
    install(bytes) {
      source = bytes;
    },
    close: () => server.close(),
  };
}
export async function openBrowser(options) {
  const browser = await chromium.launch({
    headless: !options.headed,
    executablePath: resolveLocalBrowserExecutable(),
    args: ["--disable-background-timer-throttling", "--disable-renderer-backgrounding"],
  });
  try {
    const context = await browser.newContext({
      viewport: options.viewport,
      deviceScaleFactor: options.dpr,
      permissions: ["clipboard-read", "clipboard-write"],
    });
    const page = await context.newPage();
    page.setDefaultTimeout(3000);
    const cdp = await context.newCDPSession(page);
    await cdp.send("Emulation.setCPUThrottlingRate", { rate: options.cpuThrottle });
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.stack || String(e)));
    page.on("crash", () => errors.push("Chromium page crashed"));
    return { browser, page, cdp, errors };
  } catch (e) {
    await browser.close();
    throw e;
  }
}

export async function heap(cdp) {
  const { usedSize } = await cdp.send("Runtime.getHeapUsage");
  return usedSize;
}
export async function workerHeap(cdp) {
  const { targetInfos } = await cdp.send("Target.getTargets");
  const worker = targetInfos.find((t) => t.type === "worker" && t.url.endsWith("/workbook-worker.js"));
  if (!worker) throw Error("No Workbook worker");
  const { sessionId } = await cdp.send("Target.attachToTarget", { targetId: worker.targetId });
  let listener, timeout;
  try {
    const reply = new Promise((resolve, reject) => {
      timeout = setTimeout(() => reject(Error("Worker CDP timeout")), 5000);
      listener = (e) => {
        if (e.sessionId !== sessionId) return;
        const response = JSON.parse(e.message);
        if (response.id === 1) resolve(response.result.usedSize);
      };
      cdp.on("Target.receivedMessageFromTarget", listener);
    });
    await cdp.send("Target.sendMessageToTarget", {
      sessionId,
      message: JSON.stringify({ id: 1, method: "Runtime.getHeapUsage" }),
    });
    return await reply;
  } finally {
    cdp.off("Target.receivedMessageFromTarget", listener);
    clearTimeout(timeout);
    await cdp.send("Target.detachFromTarget", { sessionId });
  }
}
