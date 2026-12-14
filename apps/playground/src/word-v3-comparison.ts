import { createOpaqueId, createWordKernelSession, DocumentError, InMemoryChunkStore, wordNativeText } from "@doffi/core";
import type { WordKernelSession, WordNodeView } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";

const MAX_COMPARISON_BYTES = 64 * 1024 * 1024;
function checkAbort(signal: AbortSignal): void {
  if (signal.aborted) throw new DocumentError("OperationCancelled", "Document comparison was cancelled.");
}
async function readBytes(file: File, signal: AbortSignal, maxBytes: number): Promise<Uint8Array> {
  checkAbort(signal);
  if (!Number.isSafeInteger(maxBytes) || maxBytes < 1) throw new DocumentError("InvalidOperation", "Invalid comparison byte limit.");
  if (file.size > maxBytes) throw new DocumentError("ResourceLimitExceeded", `Comparison files must not exceed ${maxBytes / 1024 / 1024} MiB.`);
  let onAbort: (() => void) | undefined;
  try {
    const cancelled = new Promise<never>((_, reject) => {
      onAbort = () => reject(new DocumentError("OperationCancelled", "Document comparison was cancelled."));
      signal.addEventListener("abort", onAbort, { once: true });
    });
    const buffer = await Promise.race([file.arrayBuffer(), cancelled]);
    checkAbort(signal);
    if (buffer.byteLength > maxBytes) throw new DocumentError("ResourceLimitExceeded", `Comparison files must not exceed ${maxBytes / 1024 / 1024} MiB.`);
    return new Uint8Array(buffer);
  } finally {
    if (onAbort) signal.removeEventListener("abort", onAbort);
  }
}

/** The host reads an authorized file in an isolated current Word Kernel. */
export async function readWordV3ComparisonDocument(file: File, signal: AbortSignal, maxBytes: number = MAX_COMPARISON_BYTES): Promise<string> {
  const bytes = await readBytes(file, signal, maxBytes), documentId = createOpaqueId();
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  let session: WordKernelSession | undefined;
  try {
    checkAbort(signal);
    await importDocxToChunkedPackage(bytes, store, { documentId, maxZipBytes: maxBytes });
    checkAbort(signal);
    session = createWordKernelSession({ actorId: "word-comparison-reader", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const paragraphs: string[] = [];
    let textLength = 0;
    const visit = (node: WordNodeView): void => {
      checkAbort(signal);
      if (node.text !== undefined) {
        const text = wordNativeText(node).replace(/\ufffc/g, "");
        textLength += text.length + (paragraphs.length ? 1 : 0);
        if (textLength > 2_000_000) throw new DocumentError("ResourceLimitExceeded", "Comparison text exceeds its 2,000,000 UTF-16 unit budget.");
        paragraphs.push(text);
      }
      else for (const child of node.children) visit(child);
    };
    // Match compareText's body descriptor and paragraph traversal order. Story
    // chunks (headers, footers and text boxes) are separate comparison inputs.
    for (const descriptor of session.getStyles().word.chunks) {
      if (descriptor.sectionIndex === undefined) continue;
      await session.ensureChunksLoaded([descriptor.chunkId]);
      checkAbort(signal);
      for (const node of session.getChunk(descriptor.chunkId)!.blocks) visit(node);
    }
    checkAbort(signal);
    return paragraphs.join("\n");
  } finally {
    await session?.dispose();
  }
}
