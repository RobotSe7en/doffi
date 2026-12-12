interface Capture {
  readonly sourceChunkId: string;
  readonly nodeIds: readonly string[];
  readonly pasteCount: number;
  readonly cut: boolean;
  readonly capture?: object;
  readonly token?: string;
}
interface SharedClipboard {
  readonly subscribers: Set<() => void>;
  owner?: symbol;
  value?: Capture;
  timer?: number;
}
const windows = new WeakMap<Window, SharedClipboard>();

/** Only workbenches in the same Window share a live Doffi object reference.
 * Native clipboard data contains a correlation marker and harmless text only. */
export class PresentationV3ObjectClipboard {
  private readonly owner = Symbol();
  private readonly shared: SharedClipboard;
  private cached: Capture | undefined;
  private current: Capture | undefined;
  private readonly host: Window | undefined;
  constructor(host?: Window) {
    this.host = host;
    this.shared = (host && windows.get(host)) ?? { subscribers: new Set() };
    if (host) windows.set(host, this.shared);
  }
  subscribe(listener: () => void): () => void {
    this.shared.subscribers.add(listener);
    return () => {
      this.shared.subscribers.delete(listener);
      this.current = this.cached = undefined;
    };
  }
  private notify(): void {
    for (const callback of this.shared.subscribers) callback();
  }
  copy(sourceChunkId: string, nodeIds: readonly string[], cut = false, capture?: object, token?: string): void {
    if (!nodeIds.length) return this.clear();
    const value = {
      sourceChunkId,
      nodeIds: [...nodeIds],
      pasteCount: 0,
      cut,
      ...(capture ? { capture } : {}),
      ...(token ? { token } : {}),
    };
    this.shared.value = value;
    this.shared.owner = this.owner;
    if (this.host) {
      this.host.clearTimeout(this.shared.timer);
      this.shared.timer = this.host.setTimeout(() => this.clear(), 300_000);
    }
    this.notify();
  }
  read(): Capture | undefined {
    const value = this.shared.value;
    if (value !== this.current) {
      this.current = value;
      // Deleting objects from another session cannot be part of the local
      // Kernel transaction. Pasting a cross-document cut is therefore a copy.
      this.cached = value && this.shared.owner !== this.owner ? { ...value, cut: false } : value;
    }
    return this.cached;
  }
  match(data: DataTransfer): boolean {
    const token = this.read()?.token;
    if (!token) return false;
    const declared = data.getData("application/x-doffi-presentation");
    if (declared) return declared === token;
    const html = data.getData("text/html");
    if (html.length > 1_000_000) return false;
    const span = html
      .trim()
      .replace(/^<!--StartFragment-->/i, "")
      .replace(/<!--EndFragment-->$/i, "")
      .trim();
    return (
      /^<span data-doffi-presentation="[a-f0-9-]+">[^<]*<\/span>$/i.test(span) &&
      span.startsWith('<span data-doffi-presentation="' + token + '">')
    );
  }
  pasted(targetChunkId: string, nodeIds: readonly string[], expected?: Capture): void {
    const value = this.read();
    if (!value || (expected && expected !== value)) return;
    if (value.cut) {
      this.cached = value.capture
        ? { ...value, cut: false, pasteCount: 0 }
        : { sourceChunkId: targetChunkId, nodeIds: [...nodeIds], cut: false, pasteCount: 0 };
      return;
    }
    this.cached = { ...value, pasteCount: value.pasteCount + 1 };
  }
  clear(): void {
    this.host?.clearTimeout(this.shared.timer);
    delete this.shared.value;
    delete this.shared.owner;
    this.current = this.cached = undefined;
    this.notify();
  }
}
