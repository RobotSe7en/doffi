import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import type { DocumentPackage, DocumentReadLimits, OpenDocumentOptions } from "@doffi/core";
import { Inflate, Zip, ZipDeflate, ZipPassThrough } from "fflate/browser";
import { inspectZip, invalidZip, updateCrc32, zipLimit } from "./zip-format.js";
import type { ZipEntry } from "./zip-format.js";
import { ImportControl } from "./import-control.js";

export interface DocumentZipOptions extends OpenDocumentOptions {
  readonly maxZipBytes?: number;
  /** Explicit native Office/OPC bytes; paths and ZIP budgets remain validated. */
  readonly container?: "document" | "opc";
}

export const DEFAULT_MAX_ZIP_BYTES: number = 64 * 1024 * 1024;

const PRECOMPRESSED_EXTENSIONS = new Set([
  ".png",
  ".jpg",
  ".jpeg",
  ".webp",
  ".gif",
  ".mp4",
  ".m4v",
  ".mov",
  ".woff2",
  ".xlsx",
  ".docx",
  ".pptx",
  ".zip",
]);

function isPrecompressedPath(path: string): boolean {
  const dot = path.lastIndexOf(".");
  if (dot < 0) return false;
  return PRECOMPRESSED_EXTENSIONS.has(path.slice(dot).toLowerCase());
}

function zipOptions(options: DocumentZipOptions): { limits: DocumentReadLimits; maxZipBytes: number } {
  if (options.container !== undefined && options.container !== "document" && options.container !== "opc") throw new DocumentError("InvalidDocument", "Unknown ZIP container kind.");
  const limits = { ...DEFAULT_DOCUMENT_READ_LIMITS, ...options.limits };
  for (const [name, value] of Object.entries(options.limits ?? {})) {
    if (!Object.prototype.hasOwnProperty.call(DEFAULT_DOCUMENT_READ_LIMITS, name) || !Number.isSafeInteger(value) || value <= 0) {
      throw new DocumentError("InvalidDocument", "Document limits must be positive safe integers with supported names.");
    }
  }
  const maxZipBytes = options.maxZipBytes ?? DEFAULT_MAX_ZIP_BYTES;
  if (!Number.isSafeInteger(maxZipBytes) || maxZipBytes <= 0)
    throw new DocumentError("InvalidDocument", "The ZIP byte limit must be a positive safe integer.");
  return { limits, maxZipBytes };
}

export interface DeferredZipPart {
  readonly entry: ZipEntry;
  readonly compressed: Uint8Array;
}

/** Shares the ZIP budget, exact length and CRC checks with ordinary reads. */
export function* inflatePart({compressed, entry}: DeferredZipPart, limits: DocumentReadLimits): Generator<Uint8Array> {
  let crc = 0xffffffff, written = 0;
  zipLimit(entry.size, limits.maxFileBytes);
  if (compressed.length !== entry.compressedSize || (entry.method !== 0 && entry.method !== 8)) invalidZip();
  const pending: Uint8Array[] = [];
  const accept = (chunk: Uint8Array): void => {
    written += chunk.length;
    if (written > entry.size) invalidZip();
    crc = updateCrc32(chunk, crc);
    if (chunk.length) pending.push(chunk);
  };
  const inflater = entry.method === 8 ? new Inflate(accept) : undefined;
  if (inflater && !compressed.length) invalidZip();
  for (let cursor = 0; cursor < compressed.length;) {
    // At most 1032 output bytes per compressed byte.
    const step = inflater ? Math.max(128, Math.min(4096, Math.floor((entry.size - written) / 1032))) : 65536;
    const chunk = compressed.subarray(cursor, cursor + step);
    cursor += chunk.length;
    if (inflater) inflater.push(chunk, cursor === compressed.length);
    else accept(chunk);
    yield* pending;
    pending.length = 0;
  }
  if (written !== entry.size || ((crc ^ 0xffffffff) >>> 0) !== entry.crc) invalidZip();
}

function* extractSteps(bytes: Uint8Array, entry: ZipEntry, limits: DocumentReadLimits): Generator<number, Uint8Array> {
  const compressed = bytes.subarray(entry.dataOffset, entry.dataOffset + entry.compressedSize);
  const result = new Uint8Array(entry.size);
  let written = 0;
  for (const chunk of inflatePart({compressed, entry}, limits)) {
    result.set(chunk, written);
    written += chunk.length;
    yield written;
  }
  return result;
}

function extractSync(bytes: Uint8Array, entry: ZipEntry, limits: DocumentReadLimits): Uint8Array {
  const compressed = bytes.subarray(entry.dataOffset, entry.dataOffset + entry.compressedSize);
  let result: Uint8Array;
  let crc = 0xffffffff;
  if (entry.method === 0) {
    if (entry.compressedSize !== entry.size) invalidZip();
    result = new Uint8Array(entry.size);
    if (compressed.length > 0) {
      result.set(compressed, 0);
      crc = updateCrc32(compressed, crc);
    }
  } else {
    result = new Uint8Array(entry.size);
    let written = 0;
    const inflater = new Inflate((chunk) => {
      written += chunk.length;
      zipLimit(written, limits.maxFileBytes);
      if (written > entry.size) invalidZip();
      result.set(chunk, written - chunk.length);
      crc = updateCrc32(chunk, crc);
    });
    if (!compressed.length) invalidZip();
    for (let cursor = 0; cursor < compressed.length; ) {
      const remaining = Math.max(0, limits.maxFileBytes - written);
      const step = Math.max(128, Math.min(16384, Math.floor(remaining / 1032)));
      const next = Math.min(compressed.length, cursor + step);
      inflater.push(compressed.subarray(cursor, next), next >= compressed.length);
      cursor = next;
    }
    if (written !== entry.size) invalidZip();
  }
  if (((crc ^ 0xffffffff) >>> 0) !== entry.crc) invalidZip();
  return result;
}

/** Internal asynchronous variant with identical ZIP validation and bounded inflate. */
export async function readDocumentZipAsync(
  input: Uint8Array,
  options: DocumentZipOptions,
  control: ImportControl,
  defer?: (part: DeferredZipPart) => boolean,
  ownedInput = false,
): Promise<DocumentPackage> {
  const { limits, maxZipBytes } = zipOptions(options);
  control.check();
  if (!(input instanceof Uint8Array)) invalidZip();
  zipLimit(input.byteLength, maxZipBytes);
  const bytes = ownedInput ? input : new Uint8Array(input), files = new Map<string, Uint8Array>();
  let entries: ZipEntry[];
  try {
    entries = inspectZip(bytes, limits);
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    return invalidZip();
  }
  const total = entries.reduce((sum, entry) => sum + entry.size, 0);
  let completed = 0;
  await control.checkpoint({ phase: "zip", completed, total }, true);
  try {
    for (const entry of entries) {
      if (!entry.directory && defer?.({entry, compressed: bytes.subarray(entry.dataOffset, entry.dataOffset + entry.compressedSize)})) {
        files.set(entry.path, new Uint8Array(0));
        completed += entry.size;
        continue;
      }
      const steps = extractSteps(bytes, entry, limits);
      let lastYield = 0, stepsSinceYield = 0;
      while (true) {
        const step = steps.next();
        if (step.done) {
          if (!entry.directory) files.set(entry.path, step.value);
          break;
        }
        control.check();
        if (step.value - lastYield >= 1024 * 1024 || ++stepsSinceYield >= 512) {
          await control.checkpoint({ phase: "zip", completed: completed + step.value, total }, true);
          lastYield = step.value;
          stepsSinceYield = 0;
        }
      }
      completed += entry.size;
      await control.checkpoint({ phase: "zip", completed, total });
    }
    return files;
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    return invalidZip();
  }
}

/** Read a bounded ZIP into independent package files. Use format import APIs to validate and import Office documents. */
export function readDocumentZip(input: Uint8Array, options: DocumentZipOptions = {}): DocumentPackage {
  const { limits, maxZipBytes } = zipOptions(options);
  if (!(input instanceof Uint8Array)) invalidZip();
  zipLimit(input.byteLength, maxZipBytes);
  try {
    const entries = inspectZip(input, limits);
    const files = new Map<string, Uint8Array>();
    for (const entry of entries) {
      const bytes = extractSync(input, entry, limits);
      if (!entry.directory) files.set(entry.path, bytes);
    }
    return files;
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    return invalidZip();
  }
}

/** Write a complete validated document package, retaining source files and resource bytes. */
export function writeDocumentZip(input: DocumentPackage, options: DocumentZipOptions = {}): Uint8Array {
  return writeZip(input, options, options.container !== "opc", true);
}

/** Write the same validated package with cooperative cancellation during compression. */
export async function writeDocumentZipAsync(
  input: DocumentPackage,
  options: DocumentZipOptions & { readonly signal?: { readonly aborted: boolean } } = {},
): Promise<Uint8Array> {
  const { signal, ...zip } = options;
  const scheduler = globalThis as unknown as { setTimeout(callback: () => void, delay: number): unknown };
  const check = (): void => {
    if (signal?.aborted)
      throw new DocumentError("OperationCancelled", "Document package export was cancelled.");
  };
  let lastYieldAt = Date.now();
  const checkpoint = async (force = false): Promise<void> => {
    check();
    const now = Date.now();
    if (!force && now - lastYieldAt < 12) return;
    await new Promise<void>((resolve) => scheduler.setTimeout(resolve, 0));
    lastYieldAt = Date.now();
    check();
  };
  check();
  const bytes = await compressZip(writeZipSteps(input, zip, zip.container !== "opc", true), () => checkpoint(false));
  await checkpoint(true);
  return bytes;
}

/** Internal OPC output primitive; shares all raw ZIP/path and byte limits. */
export function writeOpcZip(input: DocumentPackage, options: DocumentZipOptions = {}): Uint8Array {
  return writeZip(input, options, false, false);
}

export function writeOpcZipAsync(
  input: DocumentPackage,
  options: DocumentZipOptions,
  checkpoint: () => Promise<void>,
  streams?: ReadonlyMap<string, AsyncIterable<Uint8Array>>,
): Promise<Uint8Array> {
  return compressZip(writeZipSteps(input, options, false, true, streams), checkpoint);
}

async function compressZip(steps: Generator<void | Promise<void>, Uint8Array>, checkpoint: () => Promise<void>): Promise<Uint8Array> {
  try {
    for (let next = steps.next(); ; next = steps.next()) {
      if (next.done) return next.value;
      if (next.value) await next.value;
      await checkpoint();
    }
  } finally {
    steps.return(new Uint8Array(0));
  }
}

function writeZip(
  input: DocumentPackage,
  options: DocumentZipOptions,
  document: boolean,
  copyInput: boolean,
): Uint8Array {
  const steps = writeZipSteps(input, options, document, copyInput);
  for (let next = steps.next(); ; next = steps.next()) if (next.done) return next.value;
}

function* writeZipSteps(
  input: DocumentPackage,
  options: DocumentZipOptions,
  document: boolean,
  copyInput: boolean,
  streams?: ReadonlyMap<string, AsyncIterable<Uint8Array>>,
): Generator<void | Promise<void>, Uint8Array> {
  const { limits } = zipOptions(options);
  const files = new Map<string, Uint8Array>();
  let inputSize = 0;
  for (const [path, bytes] of input) {
    if (files.has(path) || !(bytes instanceof Uint8Array)) invalidZip();
    zipLimit(files.size + 1, limits.maxFiles);
    zipLimit(bytes.length, limits.maxFileBytes);
    if (!streams?.has(path)) inputSize += bytes.length;
    zipLimit(inputSize, limits.maxPackageBytes);
    files.set(path, copyInput ? new Uint8Array(bytes) : bytes);
  }
  // Validate stable copied bytes, including every declared resource. Normalization
  // remains an explicit document-model serialization step rather than an archive side effect.
  if (document)
    openDocument(files, {
      limits,
      ...(options.workbookLimits ? { workbookLimits: options.workbookLimits } : {}),
      ...(options.kind ? { kind: options.kind } : {}),
    });
  const writer = openOpcZipWriter(options, async () => {});
  try {
    for (const [path, bytes] of [...files].sort(([left], [right]) => left < right ? -1 : left > right ? 1 : 0)) {
      const stream = streams?.get(path);
      if (stream) {
        const entry = writer.openStream(path);
        yield (async () => {
          for await (const chunk of stream) entry.push(chunk);
          entry.end();
        })();
      } else yield* writer.steps(path, bytes);
    }
    return writer.finish();
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    throw new DocumentError("ExportFailed", "The document package could not be written as ZIP.");
  }
}

interface OpcZipWriter {
  openStream(path: string): { push(bytes: Uint8Array): void; end(): void };
  steps(path: string, bytes: Uint8Array): Generator<void>;
  addPart(path: string, bytes: Uint8Array): Promise<void>;
  finish(): Uint8Array;
}

/** A single open entry keeps fflate from buffering later entries behind it. */
export function openOpcZipWriter(options: DocumentZipOptions, checkpoint: () => Promise<void>): OpcZipWriter {
  const { limits, maxZipBytes } = zipOptions(options);
  const chunks: Uint8Array[] = [], paths = new Set<string>();
  let length = 0, total = 0, blocks = 0, busy = false, finished = false;
  const archive = new Zip((error, chunk) => {
    if (error instanceof DocumentError) throw error;
    if (error) throw new DocumentError("ExportFailed", "Could not compress the Office package.");
    zipLimit(length += chunk.length, maxZipBytes);
    chunks.push(chunk);
  });
  function start(path: string) {
    if (busy || finished || paths.has(path)) invalidZip();
    zipLimit(paths.size + 1, limits.maxFiles);
    paths.add(path);
    const file = isPrecompressedPath(path) ? new ZipPassThrough(path) : new ZipDeflate(path, { level: 6 });
    file.mtime = new Date(1980, 0, 1);
    archive.add(file);
    busy = true;
    let size = 0, closed = false;
    return (bytes: Uint8Array, final: boolean) => {
      if (closed || !(bytes instanceof Uint8Array)) invalidZip();
      zipLimit(size += bytes.length, limits.maxFileBytes);
      zipLimit(total += bytes.length, limits.maxPackageBytes);
      file.push(bytes, final);
      if (final) { closed = true; busy = false; }
    };
  }
  function* steps(path: string, bytes: Uint8Array): Generator<void> {
    const push = start(path);
    if (!bytes.length) push(bytes, true);
    for (let i = 0; i < bytes.length; i += 65536) {
      push(bytes.subarray(i, i + 65536), i + 65536 >= bytes.length);
      if (++blocks % 16 === 0) yield;
    }
  }
  return {
    steps,
    openStream(path) {
      const write = start(path);
      return {
        push(bytes) {
          for (let i = 0; i < bytes.length; i += 65536) write(bytes.subarray(i, i + 65536), false);
        },
        end() { write(new Uint8Array(0), true); },
      };
    },
    async addPart(path, bytes) {
      for (const _ of steps(path, bytes)) await checkpoint();
    },
    finish() {
      if (busy || finished) invalidZip();
      finished = true;
      archive.end();
      const result = new Uint8Array(length);
      let offset = 0;
      for (const chunk of chunks) { result.set(chunk, offset); offset += chunk.length; }
      inspectZip(result, limits);
      return result;
    },
  };
}
