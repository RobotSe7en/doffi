import { createHash, randomUUID } from "node:crypto";
import { mkdirSync, readFileSync, readdirSync, renameSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { fixture, seed, sizes, externalPath } from "./fixtures.mjs";

const digest = (bytes) => createHash("sha256").update(bytes).digest("hex");
function cacheKey(format, tier) {
  const hash = createHash("sha256").update(JSON.stringify([format, tier, seed]));
  const ext = { word: "docx", excel: "xlsx", ppt: "pptx" }[format];
  const examples = new URL("../../../examples/" + ext + "/", import.meta.url);
  const files = [
    "./fixtures.mjs",
    "../stress/large-xlsx.mjs",
    "../../fidelity/shared/docx-v3-complete-fixture.ts",
    "../../fidelity/shared/presentation-v3-harness.mjs",
    "../../../pnpm-lock.yaml",
  ];
  for (const file of files) hash.update(readFileSync(new URL(file, import.meta.url)));
  for (const name of readdirSync(examples).sort()) {
    if (name.endsWith("." + ext)) hash.update(name).update(readFileSync(new URL(name, examples)));
  }
  return hash.digest("hex");
}

// Cache only generated archives. Hashing, verification and file I/O finish
// before launching Chromium, outside both cold-open and interaction timing.
export function cachedFixture(format, tier, dir = resolve(".cache/perf-fixtures")) {
  if (externalPath(format)) {
    const source = fixture(format, tier);
    return { ...source, sha256: digest(source.bytes), cacheHit: false };
  }
  const file = resolve(dir, format + "-" + tier + "-" + cacheKey(format, tier));
  try {
    const cached = readFileSync(file);
    const sha256 = cached.subarray(0, 64).toString("ascii");
    const bytes = cached.subarray(64);
    if (sha256 === digest(bytes))
      return { bytes, size: sizes[tier][format], external: false, sha256, cacheHit: true };
  } catch (error) {
    if (error.code !== "ENOENT") throw error;
  }
  const source = fixture(format, tier);
  const sha256 = digest(source.bytes);
  mkdirSync(dir, { recursive: true });
  const temporary = file + "." + randomUUID();
  writeFileSync(temporary, Buffer.concat([Buffer.from(sha256), source.bytes]));
  renameSync(temporary, file);
  return { ...source, sha256, cacheHit: false };
}
