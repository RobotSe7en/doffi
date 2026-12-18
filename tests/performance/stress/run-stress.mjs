import { spawnSync } from "node:child_process";
import { resolve } from "node:path";
import { parseArgs } from "node:util";

const tasks = {
  "phase2-3": ["word-editor-benchmark.mjs"],
  "phase2-4": ["word-acceptance.mjs"],
  "phase3-2": ["workbook-ui-benchmark.mjs"],
  "phase4-2": ["presentation-ui-benchmark.mjs"],
  "phase5-1": ["node-benchmark.mjs"],
  "word-long": ["word-v3-long-session.ts"],
  "excel-long": ["workbook-v3-long-session.mjs"],
  "ppt-long": ["presentation-v3-stage6-capacity.mjs"],
  "native-xlsx": ["native-xlsx.mjs"],
  "complex-xlsx": ["native-xlsx.mjs", "500000", "complex"],
  "native-browser": ["native-xlsx-browser.mjs"],
  "complex-browser": ["complex-xlsx-browser.mjs"],
  "native-word": ["native-front-door.mjs", "word"],
  "native-ppt": ["native-front-door.mjs", "presentation"],
  "node-word": ["node-native-capacity.mjs", "docx"],
  "node-excel": ["node-native-capacity.mjs", "xlsx"],
  "node-ppt": ["node-native-capacity.mjs", "pptx"],
};
const groups = {
  official: ["phase2-4", "phase3-2", "phase4-2", "phase5-1"],
  "long-session": ["word-long", "excel-long", "ppt-long"],
  capacity: Object.keys(tasks).slice(8),
};
const { values, positionals } = parseArgs({
  allowPositionals: true,
  options: {
    only: { type: "string" },
    list: { type: "boolean" },
    smoke: { type: "boolean" },
  },
});
if (values.list) console.log({ groups, tasks });
else {
  const names = (values.only ?? positionals.join(",")) || "official";
  const queue = names.split(",").flatMap((name) => (Object.hasOwn(groups, name) ? groups[name] : [name]));
  if (values.smoke && names !== "word-long") throw Error("--smoke requires --only word-long");
  for (const name of queue) if (!Object.hasOwn(tasks, name)) throw Error("Unknown stress test " + name);
  for (const name of queue) {
    const [file, ...args] = tasks[name];
    if (values.smoke) args.push("--smoke");
    console.log("Running", name, ...args);
    const result = spawnSync(process.execPath, [resolve(import.meta.dirname, file), ...args], {
      stdio: "inherit",
    });
    if (result.error) throw result.error;
    if (result.status !== 0) {
      process.exitCode = result.status ?? 1;
      break;
    }
  }
}
