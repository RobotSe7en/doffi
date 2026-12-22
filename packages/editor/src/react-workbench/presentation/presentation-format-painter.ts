import { DocumentError } from "@doffi/core";
import type {
  PresentationAtomicEdit,
  PresentationParagraphProperties,
  PresentationTextFormat,
} from "@doffi/core";
import type { PresentationEditorController, PresentationV3EditorState, PresentationV3TextFormatState } from "../../editors/presentation/index.js";
import { quotePresentationFont } from "../../editors/presentation/state.js";

type BrushMode = "once" | "sticky";
interface Sample {
  mode: BrushMode;
  text?: PresentationTextFormat;
  paragraph?: PresentationParagraphProperties;
  paint?: { fillColor: string | null; fillOpacity: number; strokeColor: string | null; strokeWidth: number };
}

export function canSamplePresentationFormat(state: PresentationV3EditorState | undefined): boolean {
  if (state?.selectedObjects.length !== 1) return false;
  const type = state.selectedObjects[0]?.type;
  return type === "text" || type === "geometry" || (type === "table" && !!state.activeTableCell);
}

/** Store the concrete values at pick-up time, never the source object or
 * geometry. A mixed attribute is left alone on the destination. */
function characterStyle(state: PresentationV3TextFormatState): PresentationTextFormat {
  const entries: [string, string | number | boolean][] = [];
  for (const key of [
    "bold", "italic", "strike", "underlineStyle", "verticalAlign", "fontVariant", "textTransform",
    "fontSize", "letterSpacing", "color", "ascii", "hAnsi", "eastAsia", "cs",
  ] as const) {
    const value = state[key];
    if (state.mixed?.[key] || value === undefined || value === "") continue;
    if (typeof value === "number") {
      if (Number.isFinite(value)) entries.push([key, Math.round(value * 10) / 10]);
    } else if (typeof value === "string" && ["ascii", "hAnsi", "eastAsia", "cs"].includes(key)) {
      entries.push([key, quotePresentationFont(value)]);
    } else entries.push([key, value]);
  }
  return Object.fromEntries(entries);
}

function sample(editor: PresentationEditorController, mode: BrushMode): Sample | undefined {
  const state = editor.getState();
  if (!canSamplePresentationFormat(state)) return;
  const source = state.selectedObjects[0]!;
  const format = state.textEditing ?? state.selectionTextFormat;
  const result: Sample = { mode };
  const view = editor.session.getSlide(editor.stage.activeChunkId!);
  if (format && view?.nodes.get(state.activeTableCell?.cellNodeId ?? source.nodeId)?.text) {
    result.text = characterStyle(format);
    if (!state.textEditing || state.textEditing.from === state.textEditing.to) {
      const { textAlign, lineHeight, spaceBefore, spaceAfter, mixed } = format;
      result.paragraph = {
        ...(!mixed?.textAlign && textAlign ? { textAlign } : {}),
        ...(!mixed?.lineHeight && lineHeight && lineHeight >= .1 && lineHeight <= 20 ? { lineHeight } : {}),
        ...(!mixed?.spaceBefore && spaceBefore !== undefined && spaceBefore >= 0 ? { marginTop: spaceBefore } : {}),
        ...(!mixed?.spaceAfter && spaceAfter !== undefined && spaceAfter >= 0 ? { marginBottom: spaceAfter } : {}),
      };
    }
  }
  if (source.type === "geometry" && !state.textEditing) {
    const { fillColor, fillOpacity, strokeColor, strokeWidth } = source;
    // The object-paint API takes concrete colors. Resolve inherited theme
    // variables on the mounted shape, never add its CSS to the target.
    const element = editor.stage.objectElement(source.nodeId);
    const css = element && element.ownerDocument.defaultView!.getComputedStyle(element);
    const resolve = (raw: string | null, field: string) =>
      raw?.includes("var(") ? css?.getPropertyValue(field).trim() || raw : raw;
    result.paint = {
      fillColor: resolve(fillColor, "--office-fill-color"), fillOpacity,
      strokeColor: resolve(strokeColor, "--office-line-color"), strokeWidth,
    };
  }
  return result.text || result.paint ? result : undefined;
}

export class PresentationFormatPainter {
  private sample?: Sample;
  private release?: () => void;
  get active(): boolean { return !!this.sample; }

  cancel(): void {
    this.release?.();
    delete this.release;
    delete this.sample;
  }

  arm(
    editor: PresentationEditorController,
    mode: BrushMode,
    apply: (job: () => Promise<void>) => void,
    refresh: () => void,
  ): void {
    this.cancel();
    const brush = sample(editor, mode);
    if (!brush) return;
    this.sample = brush;
    editor.focusTextSelection();
    const { stage, session } = editor;
    const style = stage.element.ownerDocument.createElement("style");
    style.textContent = "[data-presentation-object], [data-presentation-object] * { cursor: copy !important }";
    stage.root.append(style);
    stage.element.dataset.formatPainter = mode;
    const consume = (): void => {
      if (brush.mode === "once" && this.sample === brush) { this.cancel(); refresh(); }
    };
    let pressed: { pointerId: number; source: string } | undefined;
    const pick = (event: Event): void => {
      const pointer = event as PointerEvent;
      if (pointer.button !== 0 || !pointer.isPrimary) return;
      const target = event.target as HTMLElement;
      const object = target.closest<HTMLElement>("[data-presentation-object]");
      const objectId = object?.dataset.nodeId;
      const cellId = target.closest<HTMLElement>("[data-presentation-table-cell]")?.dataset.nodeId;
      const chunkId = stage.activeChunkId;
      if (event.type === "pointerdown") pressed = undefined;
      if (!objectId || !chunkId || object?.dataset.presentationInherited) return;
      const source = cellId ?? objectId;
      if (event.type === "pointerdown") pressed = { pointerId: pointer.pointerId, source };
      else {
        const down = pressed;
        pressed = undefined;
        if (down?.pointerId !== pointer.pointerId || down.source !== source) return;
      }
      if (target.closest("[contenteditable=true]")) {
        if (event.type === "pointerup" && brush.text) {
          const text = brush.text;
          apply(async () => {
            const range = editor.getState().textEditing;
            if (!range || range.from === range.to) return;
            await editor.formatSelection(text);
            consume();
          });
        }
        return;
      }
      // Painting cannot also start a shape drag or resize.
      event.preventDefault();
      event.stopPropagation();
      if (event.type !== "pointerup") return;
      const view = session.getSlide(chunkId);
      const kind = view?.objects.find(item => item.nodeId === objectId)?.kind;
      if (!view || !(kind === "text" || kind === "geometry" || (kind === "table" && cellId))) return;
      const nodeId = cellId ?? objectId;
      const node = view.nodes.get(nodeId);
      if (!node) return;
      const edits: PresentationAtomicEdit[] = [], destination = { chunkId, nodeId };
      if (brush.paint && kind === "geometry") {
        edits.push({ kind: "setObjectProperties", target: destination, properties: brush.paint });
      }
      if (brush.text) {
        edits.push({ kind: "formatText", target: destination, from: 0, to: node.text?.length ?? 0, format: brush.text });
        if (brush.paragraph && Object.keys(brush.paragraph).length)
          edits.push({ kind: "setParagraphProperties", target: destination, paragraphIndices: "all", properties: brush.paragraph });
      }
      if (!edits.length) return;
      apply(async () => {
        await editor.finishTextEdit();
        const fonts = [brush.text?.ascii, brush.text?.eastAsia, brush.text?.cs].filter((name): name is string => !!name);
        if (fonts.length) await stage.loadTextFonts(fonts);
        if (this.sample !== brush) return;
        if (stage.activeChunkId !== chunkId || editor.editingMode !== "edit")
          throw new DocumentError("RevisionConflict", "格式刷目标已变化。");
        await session.applyAtomicEdits(edits, { expectedProjections: [view.projection] });
        consume();
        if (stage.activeChunkId === chunkId) editor.select([objectId]);
      });
    };
    stage.root.addEventListener("pointerdown", pick, true);
    stage.root.addEventListener("pointerup", pick, true);
    this.release = () => {
      stage.root.removeEventListener("pointerdown", pick, true);
      stage.root.removeEventListener("pointerup", pick, true);
      style.remove();
      delete stage.element.dataset.formatPainter;
    };
  }
}
