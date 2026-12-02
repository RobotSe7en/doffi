import { DocumentError } from "@doffi/core";
import type { DocumentSelection } from "@doffi/core";
import type { WorkbookClipboardData } from "./clipboard-data.js";

interface ClipboardEntry {
  readonly key: string;
  readonly abort: AbortController;
  readonly work: Promise<void>;
  flushNow?: (() => void) | undefined;
  data?: WorkbookClipboardData;
  error?: unknown;
}

/** Keep only the current bounded selection, so native ClipboardEvent handlers
 * can set both formats synchronously even when the source belongs to a Worker.
 * Rapid selection moves are debounced so arrow-key navigation avoids redundant
 * background clipboard reads. */
export class WorkbookSystemClipboard {
  private current: ClipboardEntry | undefined;
  private readonly debounceMs: number;

  constructor(
    private readonly read: (selection: DocumentSelection, signal: AbortSignal) => Promise<WorkbookClipboardData>,
    debounceMs = 0,
  ) {
    this.debounceMs = Math.max(0, debounceMs);
  }

  prepare(selection: DocumentSelection): void {
    const key = JSON.stringify(selection);
    if (this.current?.key === key) return;
    this.cancelCurrent();
    const abort = new AbortController();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let started = false;
    let resolveWork!: () => void;
    const work = new Promise<void>((resolve) => {
      resolveWork = resolve;
    });
    const entry: ClipboardEntry = { key, abort, work };
    const startRead = (): void => {
      if (started) return;
      started = true;
      entry.flushNow = undefined;
      if (timer !== undefined) {
        clearTimeout(timer);
        timer = undefined;
      }
      if (abort.signal.aborted) {
        resolveWork();
        return;
      }
      Promise.resolve()
        .then(() => this.read(selection, abort.signal))
        .then(
          (data) => {
            if (!abort.signal.aborted) entry.data = data;
          },
          (error) => {
            entry.error = error;
          },
        )
        .finally(() => resolveWork());
    };
    this.current = entry;
    if (this.debounceMs > 0) {
      entry.flushNow = startRead;
      abort.signal.addEventListener(
        "abort",
        () => {
          if (timer !== undefined) {
            clearTimeout(timer);
            timer = undefined;
          }
          if (!started) {
            started = true;
            entry.flushNow = undefined;
            resolveWork();
          }
        },
        { once: true },
      );
      timer = setTimeout(startRead, this.debounceMs);
    } else {
      startRead();
    }
  }

  async settled(): Promise<void> {
    for (;;) {
      const entry = this.current;
      entry?.flushNow?.();
      await entry?.work;
      if (entry === this.current) return;
    }
  }

  flush(): void {
    this.current?.flushNow?.();
  }

  data(selection: DocumentSelection): WorkbookClipboardData {
    const entry = this.current;
    if (!entry || entry.key !== JSON.stringify(selection) || entry.abort.signal.aborted)
      throw new DocumentError("RevisionConflict", "Clipboard selection belongs to a previous source.");
    entry.flushNow?.();
    if (entry.error) throw entry.error;
    if (!entry.data)
      throw new DocumentError("InvalidOperation", "剪贴板内容正在准备，请稍后重试复制。");
    return entry.data;
  }

  dispose(): void {
    this.cancelCurrent();
  }

  private cancelCurrent(): void {
    const previous = this.current;
    this.current = undefined;
    previous?.abort.abort();
  }
}
