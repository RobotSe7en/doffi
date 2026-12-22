#!/usr/bin/env node
import { runChunkedCommand, CLI_HELP } from "./chunked/cli.js";
const args = process.argv.slice(2);
if (!args.length || args.includes("--help")) process.stdout.write(CLI_HELP);
else {
  const controller = new AbortController(), stop = (): void => { controller.abort(); process.stdin.destroy(); };
  process.once("SIGTERM", stop); process.once("SIGINT", stop);
  try { await runChunkedCommand(args, controller.signal); }
  catch (error) {
    process.stderr.write(JSON.stringify({ code: (error as {code?: string})?.code ?? "ExportFailed", message: error instanceof Error ? error.message : "Document command failed." }) + "\n");
    process.exitCode = 1;
  } finally { process.off("SIGTERM", stop); process.off("SIGINT", stop); }
}
