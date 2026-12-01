import type { ContentDocumentModel } from "@doffi/core";
import type { DocumentRenderReport, FontResolution, RenderLimits } from "./contracts.js";
import type { WordWebFont } from "./fonts.js";

export interface DocumentPreview {
  readonly element: HTMLIFrameElement;
  readonly ready: Promise<void>;
  fonts(): readonly FontResolution[];
  layout(): DocumentRenderReport;
  update(model: ContentDocumentModel): void;
  settled(): Promise<DocumentRenderReport>;
  printDocument(): Document;
  dispose(): void;
}

export interface DocumentPreviewOptions {
  readonly title?: string;
  readonly layout?: "pages" | "continuous";
  readonly draft?: boolean;
  readonly showGridlines?: boolean;
  readonly limits?: Partial<RenderLimits>;
  readonly wordWebFonts?: readonly WordWebFont[];
  /** When provided, the input owner recomposes after new fonts load instead of
   * the preview replacing its DOM independently of the active input binding. */
  readonly onFontsReady?: () => void;
  /** Read-only editing projection of a registered master/layout/notes-master root. */
  readonly presentationSurfaceId?: string;
  /** Compose slides on demand in a presentation editing viewport. */
  readonly presentationEditingSlideId?: string;
}
