import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { DocumentError } from "@doffi/core";
import type { DocxExportReport, PptxExportReport } from "@doffi/office";
import { disposeOfficeOpenWorker, importOfficeInWorker } from "../apps/playground/src/open-docx.js";
import type { OfficeOpenRequest, OfficeOpenResponse } from "../apps/playground/src/open-docx.js";
import {
  disposeOfficeExportWorker,
  exportCurrentDocx,
  exportCurrentPptx,
  exportCurrentZip,
} from "../apps/playground/src/office-export.js";
import type {
  OfficeExportKind,
  OfficeExportWorkerRequest,
  OfficeExportWorkerResponse,
} from "../apps/playground/src/office-export.js";

type WorkerResponse = OfficeOpenResponse | OfficeExportWorkerResponse;

class MockWorker {
  static readonly instances: MockWorker[] = [];
  onmessage: ((event: MessageEvent<WorkerResponse>) => void) | null = null;
  onerror: (() => void) | null = null;
  onmessageerror: (() => void) | null = null;
  received: OfficeOpenRequest | OfficeExportWorkerRequest | undefined;
  readonly terminate = vi.fn();
  readonly postMessage = vi.fn((message: OfficeOpenRequest | OfficeExportWorkerRequest, transfer: ArrayBuffer[]) => {
    // Record original references, then perform a real transfer to exercise detachment.
    this.received = structuredClone(message, { transfer });
  });

  constructor(readonly url: URL, readonly options: WorkerOptions) {
    MockWorker.instances.push(this);
  }

  emit(message: WorkerResponse): void {
    this.onmessage?.(new MessageEvent("message", { data: message }));
  }
}

const input = () => new Uint8Array([1, 2, 3]);
const entries: [string, Uint8Array][] = [["content.html", new Uint8Array([4, 5, 6])]];
const docxReport: DocxExportReport = {
  documentId: "document", revision: 0, exportedAnnotationIds: [], unexportedAnnotations: [],
};
const pptxReport: PptxExportReport = {
  documentId: "document", revision: 0, exportedAnnotationIds: [], unexportedAnnotations: [], annotationLosses: [],
};

function completeOpen(worker: MockWorker, taskId: string): void {
  worker.emit({ taskId, ok: true, files: entries });
}

function completeExport(worker: MockWorker, taskId: string, kind: OfficeExportKind): void {
  if (kind === "docx") worker.emit({ taskId, ok: true, kind, bytes: input(), report: docxReport });
  else if (kind === "pptx") worker.emit({ taskId, ok: true, kind, bytes: input(), report: pptxReport });
  else worker.emit({ taskId, ok: true, kind, bytes: input() });
}

const exporters = { docx: exportCurrentDocx, pptx: exportCurrentPptx, zip: exportCurrentZip };

beforeEach(() => {
  MockWorker.instances.length = 0;
  vi.stubGlobal("Worker", MockWorker);
  vi.useFakeTimers();
});

afterEach(() => {
  disposeOfficeOpenWorker();
  disposeOfficeExportWorker();
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe("Office open worker", () => {
  test("reuses one idle worker across sequential DOCX and PPTX opens", async () => {
    const first = importOfficeInWorker(input(), "docx", "first", "document", new AbortController().signal);
    const worker = MockWorker.instances[0]!;
    completeOpen(worker, "first");
    await expect(first).resolves.toEqual(new Map(entries));

    const second = importOfficeInWorker(input(), "pptx", "second", "presentation", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(1);
    expect(worker.postMessage.mock.calls[1]![0]).toMatchObject({ kind: "pptx", taskId: "second" });
    completeOpen(worker, "second");
    await expect(second).resolves.toEqual(new Map(entries));
    expect(worker.terminate).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
  });

  test.each([
    { name: "copies owned bytes by default", transfer: undefined, subarray: false, zeroCopy: false },
    { name: "copies owned bytes when transfer is false", transfer: false, subarray: false, zeroCopy: false },
    { name: "transfers owned exact-length bytes without copying", transfer: true, subarray: false, zeroCopy: true },
    { name: "copies a subarray even when transfer is true", transfer: true, subarray: true, zeroCopy: false },
    { name: "copies a subarray when transfer is false", transfer: false, subarray: true, zeroCopy: false },
  ])("$name", async ({ transfer, subarray, zeroCopy }) => {
    const bytes = subarray ? new Uint8Array([9, 1, 2, 3, 9]).subarray(1, 4) : input();
    const buffer = bytes.buffer;
    const result = importOfficeInWorker(bytes, "docx", "transfer", "document", new AbortController().signal,
      transfer === undefined ? undefined : { transfer });
    const worker = MockWorker.instances[0]!;
    const [message, transfers] = worker.postMessage.mock.calls[0]!;
    const request = message as OfficeOpenRequest;
    expect(transfers).toEqual([request.bytes.buffer]);
    expect(request.bytes.buffer === buffer).toBe(zeroCopy);
    const received = worker.received as OfficeOpenRequest;
    expect([...received.bytes]).toEqual([1, 2, 3]);
    expect(received.bytes.buffer.byteLength).toBe(3);
    expect(received.bytes.byteOffset).toBe(0);
    if (zeroCopy) expect(buffer.byteLength).toBe(0);
    else expect([...bytes]).toEqual([1, 2, 3]);
    completeOpen(worker, "transfer");
    await result;
  });

  test("forwards matching phases and ignores stale task IDs and settled handlers", async () => {
    const onProgress = vi.fn();
    const first = importOfficeInWorker(input(), "docx", "first", "document", new AbortController().signal, { onProgress });
    const worker = MockWorker.instances[0]!;
    const oldHandler = worker.onmessage!;
    worker.emit({ taskId: "other", kind: "progress", label: "stale", percent: 50 });
    worker.emit({ taskId: "other", ok: true, files: entries });
    expect(onProgress).not.toHaveBeenCalled();
    worker.emit({ taskId: "first", kind: "progress", label: "parse", percent: 10 });
    worker.emit({ taskId: "first", kind: "progress", label: "transfer" });
    expect(onProgress.mock.calls).toEqual([[{ label: "parse", percent: 10 }], [{ label: "transfer" }]]);
    completeOpen(worker, "first");
    await first;

    const secondProgress = vi.fn();
    const second = importOfficeInWorker(input(), "pptx", "second", "presentation", new AbortController().signal,
      { onProgress: secondProgress });
    oldHandler(new MessageEvent("message", { data: { taskId: "first", kind: "progress", label: "late" } }));
    worker.emit({ taskId: "first", kind: "progress", label: "late" });
    completeOpen(worker, "first");
    expect(onProgress).toHaveBeenCalledTimes(2);
    expect(secondProgress).not.toHaveBeenCalled();
    worker.emit({ taskId: "second", kind: "progress", label: "parse PPTX", percent: 10 });
    expect(secondProgress).toHaveBeenCalledExactlyOnceWith({ label: "parse PPTX", percent: 10 });
    completeOpen(worker, "second");
    await second;
  });

  test("aborts a busy worker with OperationCancelled and creates a fresh worker next time", async () => {
    const controller = new AbortController();
    const first = importOfficeInWorker(input(), "docx", "first", "document", controller.signal);
    const rejected = expect(first).rejects.toMatchObject({ code: "OperationCancelled" });
    const worker = MockWorker.instances[0]!;
    controller.abort();
    await rejected;
    await expect(first).rejects.toBeInstanceOf(DocumentError);
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    expect(worker.onmessage).toBeNull();

    const second = importOfficeInWorker(input(), "docx", "second", "document", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(2);
    completeOpen(MockWorker.instances[1]!, "second");
    await second;
  });

  test("supersedes a busy open immediately and isolates late callbacks from the replacement", async () => {
    const controller = new AbortController();
    const first = importOfficeInWorker(input(), "docx", "first", "document", controller.signal);
    const rejected = expect(first).rejects.toMatchObject({ code: "OperationCancelled" });
    const worker = MockWorker.instances[0]!;
    const oldHandler = worker.onmessage!;
    const second = importOfficeInWorker(input(), "pptx", "second", "presentation", new AbortController().signal);
    await rejected;
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    expect(MockWorker.instances).toHaveLength(2);
    controller.abort();
    oldHandler(new MessageEvent("message", { data: { taskId: "first", ok: true, files: entries } }));
    expect(MockWorker.instances[1]!.terminate).not.toHaveBeenCalled();
    completeOpen(MockWorker.instances[1]!, "second");
    await expect(second).resolves.toEqual(new Map(entries));
  });

  test.each(["idle", "active"] as const)("disposes an %s worker and can restart", async (state) => {
    const result = importOfficeInWorker(input(), "docx", "dispose", "document", new AbortController().signal);
    const worker = MockWorker.instances[0]!;
    const rejected = state === "active" ? expect(result).rejects.toMatchObject({ code: "OperationCancelled" }) : undefined;
    if (state === "idle") { completeOpen(worker, "dispose"); await result; }
    disposeOfficeOpenWorker();
    await rejected;
    disposeOfficeOpenWorker();
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    expect(vi.getTimerCount()).toBe(0);
    const next = importOfficeInWorker(input(), "docx", "next", "document", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(2);
    completeOpen(MockWorker.instances[1]!, "next");
    await next;
  });

  test.each(["timeout", "error", "messageerror"] as const)("replaces a worker after %s", async (failure) => {
    const result = importOfficeInWorker(input(), "docx", "failure", "document", new AbortController().signal);
    const rejected = expect(result).rejects.toMatchObject({ code: "InvalidDocument" });
    const worker = MockWorker.instances[0]!;
    if (failure === "timeout") vi.advanceTimersByTime(120_000);
    else if (failure === "error") worker.onerror!();
    else worker.onmessageerror!();
    await rejected;
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    const next = importOfficeInWorker(input(), "docx", "next", "document", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(2);
    completeOpen(MockWorker.instances[1]!, "next");
    await next;
  });

  test("rejects an already aborted open without constructing a worker", async () => {
    const controller = new AbortController();
    controller.abort();
    await expect(importOfficeInWorker(input(), "docx", "cancelled", "document", controller.signal))
      .rejects.toMatchObject({ code: "OperationCancelled" });
    expect(MockWorker.instances).toHaveLength(0);
  });
});

describe("Office export worker", () => {
  test("reuses one worker across DOCX, PPTX and ZIP exports without detaching source assets", async () => {
    for (const kind of ["docx", "pptx", "zip"] as const) {
      const result = exporters[kind](new Map(entries), kind, new AbortController().signal);
      expect(MockWorker.instances).toHaveLength(1);
      const worker = MockWorker.instances[0]!;
      const request = worker.postMessage.mock.calls.at(-1)![0] as OfficeExportWorkerRequest;
      expect(request.files[0]![1].buffer).not.toBe(entries[0]![1].buffer);
      expect([...entries[0]![1]]).toEqual([4, 5, 6]);
      completeExport(worker, kind, kind);
      const output = await result;
      expect(output instanceof Uint8Array ? output : output.bytes).toEqual(input());
      expect(worker.terminate).not.toHaveBeenCalled();
    }
    expect(vi.getTimerCount()).toBe(0);
  });

  test.each(["docx", "pptx", "zip"] as const)("forwards %s phases and ignores mismatched task IDs", async (kind) => {
    const onProgress = vi.fn();
    const result = exporters[kind](new Map(entries), "export", new AbortController().signal, { onProgress });
    const worker = MockWorker.instances[0]!;
    worker.emit({ taskId: "other", kind: "progress", label: "stale", percent: 10 });
    completeExport(worker, "other", kind);
    expect(onProgress).not.toHaveBeenCalled();
    worker.emit({ taskId: "export", kind: "progress", label: "model", percent: 5 });
    worker.emit({ taskId: "export", kind: "progress", label: "export", percent: 20 });
    worker.emit({ taskId: "export", kind: "progress", label: "transfer" });
    expect(onProgress.mock.calls).toEqual([
      [{ label: "model", percent: 5 }], [{ label: "export", percent: 20 }], [{ label: "transfer" }],
    ]);
    expect(worker.terminate).not.toHaveBeenCalled();
    completeExport(worker, "export", kind);
    await result;
  });

  test("ignores stale export progress after reusing the worker", async () => {
    const onProgress = vi.fn();
    const first = exportCurrentDocx(new Map(entries), "first", new AbortController().signal, { onProgress });
    const worker = MockWorker.instances[0]!;
    const oldHandler = worker.onmessage!;
    completeExport(worker, "first", "docx");
    await first;
    const secondProgress = vi.fn();
    const second = exportCurrentZip(new Map(entries), "second", new AbortController().signal, { onProgress: secondProgress });
    oldHandler(new MessageEvent("message", { data: { taskId: "first", kind: "progress", label: "late" } }));
    worker.emit({ taskId: "first", kind: "progress", label: "late" });
    completeExport(worker, "first", "docx");
    expect(onProgress).not.toHaveBeenCalled();
    expect(secondProgress).not.toHaveBeenCalled();
    worker.emit({ taskId: "second", kind: "progress", label: "zip", percent: 5 });
    expect(secondProgress).toHaveBeenCalledExactlyOnceWith({ label: "zip", percent: 5 });
    completeExport(worker, "second", "zip");
    await second;
  });

  test("terminates on abort and starts the next export on a fresh worker", async () => {
    const controller = new AbortController();
    const result = exportCurrentDocx(new Map(entries), "abort", controller.signal);
    const reason = new DocumentError("OperationCancelled", "已取消导出。");
    const rejected = expect(result).rejects.toBe(reason);
    const worker = MockWorker.instances[0]!;
    controller.abort(reason);
    await rejected;
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    const next = exportCurrentPptx(new Map(entries), "next", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(2);
    completeExport(MockWorker.instances[1]!, "next", "pptx");
    await next;
  });

  test.each(["idle", "active"] as const)("disposes an %s export worker and can restart", async (state) => {
    const result = exportCurrentZip(new Map(entries), "dispose", new AbortController().signal);
    const worker = MockWorker.instances[0]!;
    const rejected = state === "active" ? expect(result).rejects.toMatchObject({ code: "OperationCancelled" }) : undefined;
    if (state === "idle") { completeExport(worker, "dispose", "zip"); await result; }
    disposeOfficeExportWorker();
    await rejected;
    disposeOfficeExportWorker();
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    expect(vi.getTimerCount()).toBe(0);
    const next = exportCurrentZip(new Map(entries), "next", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(2);
    completeExport(MockWorker.instances[1]!, "next", "zip");
    await next;
  });

  test("allows exports beyond 30 seconds and times out at 120 seconds", async () => {
    const result = exportCurrentDocx(new Map(entries), "timeout", new AbortController().signal);
    const rejected = expect(result).rejects.toThrow("DOCX 导出超时");
    const worker = MockWorker.instances[0]!;
    vi.advanceTimersByTime(30_000);
    expect(worker.terminate).not.toHaveBeenCalled();
    vi.advanceTimersByTime(89_999);
    expect(worker.terminate).not.toHaveBeenCalled();
    vi.advanceTimersByTime(1);
    await rejected;
    expect(worker.terminate).toHaveBeenCalledExactlyOnceWith();
    const next = exportCurrentDocx(new Map(entries), "next", new AbortController().signal);
    expect(MockWorker.instances).toHaveLength(2);
    completeExport(MockWorker.instances[1]!, "next", "docx");
    await next;
  });
});
