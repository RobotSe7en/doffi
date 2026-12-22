import { DEFAULT_OFFICE_FILE_BYTES } from "@doffi/office";
import { readFile, writeFile, stat } from "node:fs/promises";
import { DocumentError } from "@doffi/core";
import type { ConverterOptions } from "../render.js";
import type { VersionVector } from "@doffi/core";
import { detectOfficeKind, importOfficeToChunkedPackage, exportChunkedPackageToOffice } from "./codec.js";
import { readDocumentOutline, readSemanticChunk } from "./agent-bridge.js";
import type { SemanticChunkSelector } from "./agent-bridge.js";
import { compactChunkSnapshot } from "./compaction.js";
import { renderToPdfPng } from "./render-pdf-png.js";
import { emptyChunkPackage, readChunkedPackageEnvelope, writeChunkedPackageEnvelope } from "./package-io.js";
import type { ChunkedPackageEnvelope } from "./package-io.js";
const commands = new Set(["outline", "chunk", "import", "export", "compact", "render"]);
export function isChunkedCommand(value: string | undefined): boolean { return value !== undefined && commands.has(value); }
export const CLI_HELP: string = "doffi outline|chunk|import|export|compact|render [--input path] [--output path] [--selector JSON] [--vector JSON] [--format pdf|png] [--page index] [--document-id id]. Omitted input/output use bounded stdin/stdout; packages use doffi-chunked-envelope JSON.\n";
/** One bounded command, no server, socket, network listener or resident task. */
export async function runChunkedCommand(args: readonly string[], signal?: AbortSignal): Promise<void> {
    const command = args[0];
    if (!isChunkedCommand(command))
        throw new DocumentError("InvalidOperation", "Unknown document command.");
    const flags = new Map<string, string>();
    for (let i = 1; i < args.length; i += 2) {
        const key = args[i], value = args[i + 1];
        if (!key || !value || !["--input", "--output", "--selector", "--vector", "--format", "--page", "--document-id", "--max-bytes", "--timeout", "--kind", "--verify-reopen", "--max-pixels", "--scale", "--max-pages", "--max-print-nodes"].includes(key) || flags.has(key))
            throw new DocumentError("InvalidOperation", "Invalid or repeated command option.");
        flags.set(key, value);
    }
    if (flags.has("--verify-reopen") && !["true", "false"].includes(flags.get("--verify-reopen")!))
        throw new DocumentError("InvalidOperation", "verify-reopen must be true or false.");
    const maximum = Number(flags.get("--max-bytes") ?? DEFAULT_OFFICE_FILE_BYTES);
    if (!Number.isSafeInteger(maximum) || maximum < 1)
        throw new DocumentError("InvalidOperation", "Invalid CLI byte budget.");
    let host: ConverterOptions = {};
    if (command === "render" && process.env.DOFFI_CONVERSION_CONFIG) {
        try { host = (JSON.parse(process.env.DOFFI_CONVERSION_CONFIG) as { converter?: ConverterOptions }).converter ?? {}; }
        catch { throw new DocumentError("InvalidOperation", "Invalid conversion configuration JSON."); }
    }
    const inputLimit = Math.min(maximum, host.maxInputBytes ?? maximum), outputLimit = Math.min(maximum, host.maxOutputBytes ?? maximum);
    let input: Uint8Array;
    const path = flags.get("--input");
    if (path) {
        if ((await stat(path)).size > inputLimit)
            throw new DocumentError("ResourceLimitExceeded", "CLI input exceeds its byte budget.");
        input = new Uint8Array(await readFile(path));
    }
    else {
        const parts: Uint8Array[] = [];
        let size = 0;
        for await (const part of process.stdin) {
            const data = typeof part === "string" ? Buffer.from(part) : new Uint8Array(part);
            size += data.length;
            if (size > inputLimit)
                throw new DocumentError("ResourceLimitExceeded", "CLI input exceeds its byte budget.");
            parts.push(data);
        }
        input = new Uint8Array(size);
        let offset = 0;
        for (const part of parts) {
            input.set(part, offset);
            offset += part.length;
        }
    }
    if (signal?.aborted)
        throw new DocumentError("OperationCancelled", "The command was cancelled.");
    let output: Uint8Array;
    if (command === "import") {
        const requested = flags.get("--kind");
        if (requested !== undefined && !["docx", "xlsx", "pptx"].includes(requested))
            throw new DocumentError("InvalidOperation", "Invalid Office kind option.");
        const kind = (requested as "docx" | "xlsx" | "pptx" | undefined) ?? detectOfficeKind(input), store = emptyChunkPackage(kind === "docx" ? "document" : kind === "xlsx" ? "workbook" : "presentation", flags.get("--document-id") ?? "cli-document");
        await importOfficeToChunkedPackage(input, store, { kind, documentId: flags.get("--document-id") ?? "cli-document", maxInputBytes: inputLimit });
        output = Buffer.from(JSON.stringify(await writeChunkedPackageEnvelope(store, maximum)) + "\n");
    }
    else {
        const store = command === "render" && input[0] === 0x50 && input[1] === 0x4b
            ? await (async () => { const kind = detectOfficeKind(input), target = emptyChunkPackage(kind === "docx" ? "document" : kind === "xlsx" ? "workbook" : "presentation", flags.get("--document-id") ?? "cli-document"); await importOfficeToChunkedPackage(input, target, { documentId: flags.get("--document-id") ?? "cli-document", maxInputBytes: inputLimit }); return target; })()
            : await (async () => {
                let envelope: ChunkedPackageEnvelope;
                try { envelope = JSON.parse(new TextDecoder().decode(input)) as ChunkedPackageEnvelope; }
                catch { throw new DocumentError("InvalidDocument", "Invalid package JSON."); }
                return readChunkedPackageEnvelope(envelope, inputLimit);
            })();
        if (command === "outline")
            output = Buffer.from(JSON.stringify(await readDocumentOutline(store)) + "\n");
        else if (command === "chunk") {
            const raw = flags.get("--selector");
            if (!raw)
                throw new DocumentError("InvalidOperation", "chunk requires --selector JSON.");
            let selector: SemanticChunkSelector;
            try { selector = JSON.parse(raw) as SemanticChunkSelector; }
            catch { throw new DocumentError("InvalidOperation", "Invalid selector JSON."); }
            output = Buffer.from(JSON.stringify(await readSemanticChunk(store, selector)) + "\n");
        }
        else if (command === "export")
            output = (await exportChunkedPackageToOffice(store, { maxOutputBytes: maximum, verifyReopen: flags.get("--verify-reopen") === "true" })).bytes;
        else if (command === "compact") {
            const raw = flags.get("--vector");
            if (!raw)
                throw new DocumentError("InvalidOperation", "compact requires --vector JSON.");
            let vector: VersionVector;
            try { vector = JSON.parse(raw) as VersionVector; }
            catch { throw new DocumentError("InvalidOperation", "Invalid version vector JSON."); }
            await compactChunkSnapshot(store, vector);
            output = Buffer.from(JSON.stringify(await writeChunkedPackageEnvelope(store, maximum)) + "\n");
        }
        else {
            const format = flags.get("--format") ?? "pdf";
            if (format !== "pdf" && format !== "png")
                throw new DocumentError("InvalidOperation", "render --format must be pdf or png.");
            const executable = process.env.DOFFI_BROWSER_EXECUTABLE ?? process.env.DOFFI_CHROMIUM_EXECUTABLE;
            const rendered = await renderToPdfPng(store, { ...host, format, ...signal ? { signal } : {}, maxInputBytes: inputLimit, maxOutputBytes: outputLimit, ...flags.has("--page") ? { pageIndex: Number(flags.get("--page")) } : {}, ...flags.has("--timeout") ? { timeoutMs: Number(flags.get("--timeout")) } : {}, ...flags.has("--max-pixels") ? { maxPixels: Number(flags.get("--max-pixels")) } : {}, ...flags.has("--scale") ? { scale: Number(flags.get("--scale")) } : {}, ...flags.has("--max-pages") || flags.has("--max-print-nodes") ? { limits: { ...host.limits, ...flags.has("--max-pages") ? { maxPages: Number(flags.get("--max-pages")) } : {}, ...flags.has("--max-print-nodes") ? { maxPrintNodes: Number(flags.get("--max-print-nodes")) } : {} } } : {}, ...executable ? { browserExecutable: executable } : {} });
            if (rendered.pages && rendered.pages.length > 1)
                output = Buffer.from(JSON.stringify({ mimeType: rendered.mimeType, pages: rendered.pages.map(page => ({ pageIndex: page.pageIndex, bytesBase64: Buffer.from(page.bytes).toString("base64") })), report: rendered.report, engine: rendered.engine }) + "\n");
            else
                output = rendered.bytes;
        }
    }
    if (signal?.aborted)
        throw new DocumentError("OperationCancelled", "The command was cancelled.");
    if (output.length > outputLimit)
        throw new DocumentError("ResourceLimitExceeded", "CLI output exceeds its byte budget.");
    const destination = flags.get("--output");
    if (destination)
        await writeFile(destination, output);
    else
        await new Promise<void>((resolve, reject) => process.stdout.write(output, error => error ? reject(error) : resolve()));
}
