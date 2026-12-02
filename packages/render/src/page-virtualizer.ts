import type { RenderedPage } from "./contracts.js";

const eagerPageLimit = 12;
const overscan = 4;

export interface PageWindow {
  readonly start: number;
  readonly end: number;
}

/** Inclusive page indices. The initial viewport reserves the first nine pages. */
export function pageWindow(count: number, visibleStart = 0, visibleEnd = 4): PageWindow {
  return count <= eagerPageLimit
    ? { start: 0, end: count - 1 }
    : {
        start: Math.max(0, visibleStart - overscan),
        end: Math.min(count - 1, Math.max(visibleEnd, visibleStart === 0 ? 4 : 0) + overscan),
      };
}

export interface PageChrome {
  attach(): void;
  detach(): void;
}

/** Owns decorative DOM only. Detached, measured chrome can be reattached without
 * changing page-specific fields or floating story geometry; the source never moves. */
export class PageVirtualizer {
  private readonly chrome = new Map<number, PageChrome>();
  private readonly mounted = new Set<number>();
  private window: PageWindow | undefined;

  constructor(
    private readonly pages: readonly RenderedPage[],
    private readonly create: (index: number) => PageChrome,
    private readonly afterMount: () => void = () => {},
  ) {}

  syncViewport(top?: number, bottom?: number): void {
    let window: PageWindow;
    if (top === undefined) window = pageWindow(this.pages.length);
    else {
      // Page bands are ordered and non-overlapping, including section geometry changes.
      let low = 0, high = this.pages.length;
      while (low < high) {
        const mid = (low + high) >>> 1, rect = this.pages[mid]!.rect;
        if (rect.y + rect.height <= top) low = mid + 1;
        else high = mid;
      }
      const start = Math.min(this.pages.length - 1, low);
      let end = start;
      while (end + 1 < this.pages.length && this.pages[end + 1]!.rect.y < (bottom ?? top)) end++;
      window = pageWindow(this.pages.length, start, end);
    }
    this.mount(window);
  }

  materializeAll(): void {
    this.mount({ start: 0, end: this.pages.length - 1 });
  }

  private mount(window: PageWindow): void {
    if (window.start === this.window?.start && window.end === this.window.end) return;
    this.window = window;
    for (const index of this.mounted)
      if (index < window.start || index > window.end) {
        this.chrome.get(index)!.detach();
        this.mounted.delete(index);
      }
    let entering = false;
    for (let index = window.start; index <= window.end; index++) {
      let chrome = this.chrome.get(index);
      if (!chrome) {
        chrome = this.create(index);
        this.chrome.set(index, chrome);
        entering = true;
      }
      // Append in page order, including previously attached pages.
      chrome.attach();
      this.mounted.add(index);
    }
    if (entering) this.afterMount();
  }

  dispose(): void {
    for (const index of this.mounted) this.chrome.get(index)!.detach();
    this.mounted.clear();
    this.chrome.clear();
    this.window = undefined;
  }
}
