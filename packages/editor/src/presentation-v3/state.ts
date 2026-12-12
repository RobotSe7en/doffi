import { wordScriptRole } from "@doffi/core";
import type { PresentationV3Scene } from "@doffi/render";
import type { PresentationGeometry, PresentationObject, SlideAnnotation, SlideChunkView, SlideNodeView } from "@doffi/core";

/** CSS quoted-string escaping for font declarations, independent of JSON. */
export function quotePresentationFont(value: string): string {
  return '"' + value.replace(/[\\"]/g, "\\$&").replace(/[\r\n\f]/g, " ") + '"';
}

export interface PresentationV3ChromeOptions {
  readonly toolbar?: boolean;
  readonly notes?: boolean;
  readonly collaboration?: boolean;
}
export interface PresentationV3ObjectStylePatch {
  readonly fillColor?: string | null;
  readonly fillOpacity?: number;
  readonly strokeColor?: string | null;
  /** Native CSS pixels, as consumed by the renderer and native PPTX writer. */
  readonly strokeWidth?: number;
}
export interface PresentationV3ObjectSummary extends PresentationGeometry {
  readonly nodeId: string;
  readonly type: PresentationObject["kind"];
  readonly name?: string;
  readonly fillColor: string | null;
  readonly fillOpacity: number;
  readonly strokeColor: string | null;
  readonly strokeWidth: number;
}
export interface PresentationV3TableCellRef {
  readonly tableNodeId: string;
  readonly cellNodeId: string;
  readonly row: number;
  readonly column: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}
export interface PresentationV3TextFormatValues {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strike?: boolean;
  readonly underlineStyle?: "none" | "solid" | "double" | "dotted" | "dashed";
  readonly fontFamily?: string;
  readonly ascii?: string;
  readonly hAnsi?: string;
  readonly eastAsia?: string;
  readonly cs?: string;
  readonly fontSize?: number;
  readonly color?: string;
  readonly verticalAlign?: "baseline" | "super" | "sub";
  readonly fontVariant?: "normal" | "small-caps";
  readonly textTransform?: "none" | "uppercase";
  readonly letterSpacing?: number;
  readonly textAlign?: "left" | "center" | "right" | "justify";
  readonly lineHeight?: number;
  readonly spaceBefore?: number;
  readonly spaceAfter?: number;
  readonly listKind?: "none" | "bullet" | "number";
  readonly listLevel?: number;
  readonly autoFit?: "none" | "normal" | "shape" | null;
  readonly wrap?: boolean | null;
  readonly textAnchor?: "t" | "ctr" | "b" | null;
  readonly themeColors?: readonly string[];
}
export interface PresentationV3TextFormatState extends PresentationV3TextFormatValues {
  readonly mixed?: Readonly<Partial<Record<keyof PresentationV3TextFormatValues, boolean>>>;
}
export const presentationV3FormatFields: readonly (keyof PresentationV3TextFormatValues)[] = ["bold", "italic", "underline", "strike", "underlineStyle", "fontFamily", "ascii", "hAnsi", "eastAsia", "cs", "fontSize", "color", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "textAlign", "lineHeight", "spaceBefore", "spaceAfter", "listKind", "listLevel", "autoFit", "wrap", "textAnchor", "themeColors"];
const unquote = (value: string): string => {
  const match = /^"((?:[^"\\]|\\.)*)"$/.exec(value);
  return match ? match[1]!.replace(/\\(["\\])/g, "$1") : value.replace(/^'|'$/g, "");
};
const points = (raw: string, fallback = 0): number => { const value = parseFloat(raw); return Number.isFinite(value) ? value * (/px$/.test(raw) ? .75 : 1) : fallback; };
export function presentationV3FormatFromCss(css: Readonly<Record<string, string>>, node?: SlideNodeView): PresentationV3TextFormatState {
  const text = node?.properties.object as unknown as Extract<PresentationObject, { kind: "text" | "geometry" }> | undefined, decoration = css["text-decoration-line"] ?? css["text-decoration"] ?? "", underline = css["--office-underline"], strike = css["--office-strike"], size = css["font-size"] ?? "18pt";
  const ascii = unquote(css["--office-font-ascii"] || css["font-family"] || ""), eastAsia = unquote(css["--office-font-east-asia"] || css["font-family"] || ""), numbered = node?.attributes["data-office-numbering"], bullet = node?.attributes["data-office-bullet"];
  return { bold: css["font-weight"] === "bold" || Number(css["font-weight"]) >= 600, italic: ["italic", "oblique"].includes(css["font-style"] ?? ""), underline: underline ? underline !== "none" : decoration.split(" ").includes("underline"), strike: strike ? strike !== "none" : decoration.split(" ").includes("line-through"),
    underlineStyle: (underline === "single" ? "solid" : ["none", "double", "dotted", "dashed"].includes(underline ?? "") ? underline : decoration.includes("underline") ? css["text-decoration-style"] || "solid" : "none") as NonNullable<PresentationV3TextFormatValues["underlineStyle"]>,
    fontFamily: ascii || eastAsia, ascii, hAnsi: unquote(css["--office-font-h-ansi"] || ascii), eastAsia, cs: unquote(css["--office-font-complex-script"] || ""), fontSize: points(size, 18), color: css["--office-text-color"] || css.color || "#000000", verticalAlign: css["vertical-align"] === "super" || /^[-+]?[\d.]+%$/.test(css["vertical-align"]??"") && parseFloat(css["vertical-align"]!) > 0 ? "super" : css["vertical-align"] === "sub" || /^[-+]?[\d.]+%$/.test(css["vertical-align"]??"") && parseFloat(css["vertical-align"]!) < 0 ? "sub" : "baseline", fontVariant: css["font-variant"] === "small-caps" ? "small-caps" : "normal", textTransform: css["text-transform"] === "uppercase" ? "uppercase" : "none", letterSpacing: points(css["letter-spacing"] ?? "0"),
    textAlign: (["left", "center", "right", "justify"].includes(css["text-align"] ?? "") ? css["text-align"] : "left") as NonNullable<PresentationV3TextFormatValues["textAlign"]>, lineHeight: /(?:pt|px)$/.test(css["line-height"] ?? "") ? points(css["line-height"]!) / points(size, 18) : Number(css["line-height"]) || 1, spaceBefore: points(css["margin-top"] ?? "0"), spaceAfter: points(css["margin-bottom"] ?? "0"), listKind: numbered || node?.tagName === "li" && node.parentId && !bullet ? "number" : bullet ? "bullet" : "none", listLevel: Number(node?.attributes["data-office-level"] ?? 0), autoFit: text?.text?.autoFit ?? null, wrap: text?.text?.wrap ?? null, textAnchor: (css["--office-text-anchor"] || null) as NonNullable<PresentationV3TextFormatValues["textAnchor"]> | null,
  };
}
export function presentationV3FormatFromScene(scene: PresentationV3Scene | undefined, node: SlideNodeView): PresentationV3TextFormatState {
  let current: SlideNodeView | undefined = node;
  while (current && !scene?.sources.has(current.nodeId)) current = current.parentId ? scene?.view.nodes.get(current.parentId) : undefined;
  const source = current ? scene?.sources.get(current.nodeId) : undefined, css: Record<string, string> = source ? { ...scene?.resolver.get(source) } : {};
  let paragraph: SlideNodeView | undefined = node, owner: SlideNodeView | undefined = node;
  while (paragraph && !["p", "li", "h1", "h2", "h3", "h4", "h5", "h6"].includes(paragraph.tagName)) paragraph = paragraph.parentId ? scene?.view.nodes.get(paragraph.parentId) : undefined;
  if (paragraph) { const style = scene?.sources.get(paragraph.nodeId); if (style) { const resolved = scene!.resolver.get(style); for (const key of ["text-align", "line-height", "margin-top", "margin-bottom"]) if (resolved[key]) css[key] = resolved[key]!; } }
  while (owner && !owner.properties.object) owner = owner.parentId ? scene?.view.nodes.get(owner.parentId) : undefined;
  const state = presentationV3FormatFromCss(css, paragraph ?? node), object = scene?.objects.find(object => object.node.nodeId === owner?.nodeId), text = object && "text" in object.definition ? object.definition.text : undefined;
  return { ...state, autoFit: text?.autoFit ?? null, wrap: text?.wrap ?? null, themeColors: ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].map(key => css["--office-theme-" + key] || "#000000") };
}
export function presentationV3MergeTextFormats(formats: readonly PresentationV3TextFormatState[]): PresentationV3TextFormatState {
  const first = formats[0] ?? { bold: false, italic: false, underline: false }, mixed: Partial<Record<keyof PresentationV3TextFormatValues, boolean>> = {};
  for (const field of presentationV3FormatFields) mixed[field] = formats.some(format => format.mixed?.[field] || (Array.isArray(format[field]) && Array.isArray(first[field]) ? String(format[field]) !== String(first[field]) : format[field] !== first[field]));
  return { ...first, bold: formats.length > 0 && formats.every(format => format.bold), italic: formats.length > 0 && formats.every(format => format.italic), underline: formats.length > 0 && formats.every(format => format.underline), mixed };
}
export interface PresentationV3EditorState {
  readonly mode: "readonly" | "edit";
  readonly presenting: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly canPaste: boolean;
  readonly activeSlideIndex: number;
  readonly slideCount: number;
  readonly slides: readonly {
    readonly chunkId: string;
    readonly title: string;
    /** Null means this slide has not been loaded and has no persisted count. */
    readonly commentCount: number | null;
  }[];
  readonly selectedObjects: readonly PresentationV3ObjectSummary[];
  readonly activeTableCell: PresentationV3TableCellRef | null;
  readonly textEditing: (PresentationV3TextFormatState & {
    readonly nodeId: string;
    readonly from: number;
    readonly to: number;
    readonly composing: boolean;
  }) | null;
  readonly notesComposing: boolean;
  readonly selectionTextFormat: PresentationV3TextFormatState | null;
  readonly notes: string;
  readonly comments: readonly SlideAnnotation[];
  readonly zoom: number;
}

/** Resolves marks in logical object coordinates, without confusing slide sentinels
 * with text offsets. The fallback carries imported/inherited source formatting. */
export function presentationV3ReadTextFormat(view: SlideChunkView, nodeId: string, from: number, to: number, fallback: (node: SlideNodeView) => PresentationV3TextFormatState = () => ({ bold: false, italic: false, underline: false })): PresentationV3TextFormatState {
  const root = view.nodes.get(nodeId), length = root?.text?.length ?? 0;
  if (!root) return { bold: false, italic: false, underline: false };
  if (from === to) { from = Math.max(0, from - 1); to = Math.min(length, from + 1); }
  const formats: PresentationV3TextFormatState[] = [];
  const visit = (node: SlideNodeView, offset: number): void => {
    if (node.from !== undefined && node.to !== undefined) {
      const start = Math.max(from - offset, 0), end = Math.min(to - offset, node.to - node.from);
      if (end <= start) return;
      const source = fallback(node), a = node.from + start, b = node.from + end, marks = view.projection.marks.filter(mark => mark.from < b && mark.to > a), boundaries = [...new Set([a, b, ...marks.flatMap(mark => [Math.max(a, mark.from), Math.min(b, mark.to)])])].sort((one, two) => one - two);
      for (let index = 0; index + 1 < boundaries.length; index++) {
        const point = boundaries[index]!, end = boundaries[index + 1]!, values: Record<string, unknown> = { ...source };
        for (const mark of marks.filter(mark => mark.from <= point && mark.to >= end && mark.value !== null)) {
          values[mark.key] = mark.key === "fontSize" && typeof mark.value === "string" ? points(mark.value) : ["ascii", "hAnsi", "eastAsia", "cs"].includes(mark.key) ? unquote(String(mark.value)) : mark.value;
          if (mark.key === "ascii" || mark.key === "eastAsia") values.fontFamily = unquote(String(mark.value));
          if (mark.key === "underline") { values.underline = mark.value === true; if (!values.underline) values.underlineStyle = "none"; else if (values.underlineStyle === "none") values.underlineStyle = "solid"; }
          if (mark.key === "underlineStyle") values.underline = mark.value !== "none";
        }
        const first = view.projection.text.slice(point, end)[Symbol.iterator]().next().value as string | undefined;
        if (first) values.fontFamily = values[wordScriptRole(first)] || values.fontFamily;
        formats.push(values as unknown as PresentationV3TextFormatState);
      }
      return;
    }
    let at = offset; for (const child of node.children) { visit(child, at); at += child.text?.length ?? 0; }
  };
  visit(root, 0); return formats.length ? presentationV3MergeTextFormats(formats) : fallback(root);
}

export function presentationV3TableCells(view: SlideChunkView, tableNodeId: string): readonly PresentationV3TableCellRef[] {
  const table = view.nodes.get(tableNodeId);
  if (!table || (table.properties.object as unknown as PresentationObject | undefined)?.kind !== "table") return [];
  const rows: SlideNodeView[] = [];
  const visit = (node: SlideNodeView): void => { if (node.tagName === "tr") rows.push(node); else node.children.forEach(visit); };
  table.children.forEach(visit);
  const occupied: boolean[][] = rows.map(() => []), result: PresentationV3TableCellRef[] = [];
  rows.forEach((row, y) => {
    let column = 0;
    for (const cell of row.children.filter(node => node.tagName === "td" || node.tagName === "th")) {
      while (occupied[y]![column]) column++;
      const colSpan = Number(cell.attributes.colspan ?? 1), rowSpan = Number(cell.attributes.rowspan ?? 1) || rows.length - y;
      result.push({ tableNodeId, cellNodeId: cell.nodeId, row: y, column, rowSpan, colSpan });
      for (let a = y; a < Math.min(rows.length, y + rowSpan); a++) for (let b = column; b < column + colSpan; b++) occupied[a]![b] = true;
      column += colSpan;
    }
  });
  return result;
}
