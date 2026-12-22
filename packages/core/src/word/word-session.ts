import { wordChunkNodeBucket, wordNodeChunk } from "./node-chunk-index.js";
import { AnchorSchema } from "../contracts/annotations.js";
import { controlDefinition, fillControl, controlText, protectInlineBoundaries, type WordControlChanges, type WordControlInput } from "./controls.js";
import type { WordControl } from "../contracts/word-control.js";
import { editedChart, equationValue, type EquationInput, type WordEquationValue, type EditableChart } from "./rich-objects.js";
import { hasWordObject, routedConnections } from "./drawing-connections.js";
import { type WordWatermark, watermarkFrame, storyEmbeds, firstStoryParagraph, resolveSection, storyUsers, type PageStoryOptions, type PageNumberOptions, type PageStory } from "./page-stories.js";
import { sectionIndexAt } from "./section-runs.js";
import { drawingEntries, type DrawingEntry } from "./drawing-directory.js";
import { ReviewIndex } from "../kernel/review-index.js";
import { drawingGroup, fixedDrawing, groupSource, ungroupedGeometry } from "./drawing-groups.js";
import type { WordDrawingMeasurements } from "./drawing-groups.js";
import { diffWordText } from "./parity-diff.js";
import { wordSourceHasTable, wordTablePresence } from "./table-presence.js";
import type { z } from "zod";
import { WordDrawingSchema, WordDrawingInputSchema, WordDrawingLayoutSchema } from "../contracts/word-drawing.js";
import type { WordDrawing, WordDrawingLayout } from "../contracts/word-drawing.js";
import { DrawingGeometrySchema } from "../contracts/drawing.js";
import { wordBuildingBlockContent } from "./parity-content.js";
import { rebindWordNumbering, builtinWordStyle, compileWordStyle, compileWordNumbering, validateWordFormat, validateWordProperties } from "./daily-format.js";
import { DocumentSectionSchema } from "../contracts/word-page.js";
import type { DocumentSection } from "../contracts/word-page.js";
import { equalDefinition, validateWordDocumentOptions, wordThemeStyleInputs } from "./parity-overlay.js";
import type { WordDocumentOptions } from "./parity-overlay.js";
import { overlayWordDefinitions, wordDefinitionRecord } from "./definition-overlay.js";
import { wordCssMarks, wordMarkCssEntries, wordStage3MarkKeys, wordMarkResetValue } from "./mark-css.js";
import { planWordFieldRefresh, planWordTocRefresh } from "./toc-plan.js";
import { tocInstruction, type WordTocOptions, createWordFieldLinesResult, createWordTocResult } from "./toc.js";
import type { DeepReadonly } from "../runtime.js";
import type { WordDirectoryLine, WordTocEntry } from "./toc.js";
import { WordSyncHistory, wordVectorSeq } from "./sync-history.js";
import { createDocumentKernel } from "../kernel/document-kernel.js";
import { observeSnapshot, respondToStateVector } from "../chunk-package/snapshot-sync.js";
import { readIndexedChunk } from "../chunk-package/memory-store.js";
import { wordImageSize } from "./image-size.js";
import { validateAssetFormat } from "../document/assets.js";
import { wordChunkAssetReferences } from "./asset-references.js";
import { isValidCssPropertyValue } from "../document/css.js";
import { SourceStyleResolver } from "../document/source-css.js";
import type { SourceStyleNode } from "../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import { createKernelClient } from "../worker/kernel-worker-client.js";
import type { KernelClient, KernelClientOptions } from "../worker/kernel-worker-client.js";
import { AssetCacheManager } from "../chunk-package/asset-cache.js";
import type { CachedAsset } from "../chunk-package/asset-cache.js";
import { decodeChunkManifest, decodeOpLogFrame, encodeChunkManifest, encodeChunkSnapshot, encodeOpLogFrame } from "../chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../chunk-package/sync-codec.js";
import type { ChunkManifest } from "../chunk-package/schema.js";
import { ItemRangeAnchorSchema } from "../chunk-package/schema.js";
import type { ActorPresence, AssetStreamProvider, BranchId, ChunkProjectionSnapshot, ChunkStore, CompactionStats, KernelChunkSnapshot, VersionVector, ItemId, ItemRangeAnchor, ItemSpan, KernelActorOptions, KernelApplyResult, KernelMarkKey, KernelOpOptions, KernelOpPayload, KernelValue, MovableContainerAnchor, OpEnvelope, SyncTransport } from "../kernel/types.js";
import { itemKey } from "../kernel/fugue-text.js";
import { expandWordRevisionGroups } from "../word-revision-groups.js";
import type { WordMetadata } from "../contracts/word.js";
import type { WordRevision } from "../contracts/word-revision.js";
import { priorRunMarks } from "./revision-view.js";
import { reviewWordTableStructures } from "./table-review.js";
import { wordTableLayout } from "./table-layout.js";
import { isWordDirectoryField, wordCssProperties, wordSequenceEffect } from "./chunk-model.js";
import { projectWordChunk, reserveNodeIds, wordNativeText, wordNativeOffset, WordTextIndex } from "./block-projection.js";
import { WordLayoutVersions } from "./layout-versions.js";
import { readWordStyles, setWordStyles, wordStore, wordValue } from "./storage.js";
import { isTextBoundary } from "../document/text.js";
import { cleanWordClipboardText, portableWordField, wordClipboardRunText, wordParagraphContentEnd, WORD_V3_OBJECT, WORD_V3_SEPARATOR } from "./types.js";
import type { WordParagraphItemRange, WordRecord, WordChunkDescriptor, WordClipboardContent, WordClipboardParagraph, WordClipboardRange, WordClipboardRun, WordPasteMode, WordAnnotation, WordAnnotationView, WordChunkView, WordEmbed, WordInlineOrigin, WordNodeView, WordPackageStore, WordSourceElement, WordStyles } from "./types.js";
export type WordNodeTarget = string | {
  readonly chunkId: string;
  readonly nodeId: string;
};
export interface WordKernelSessionOptions extends KernelActorOptions {
  readonly store: ChunkStore & AssetStreamProvider;
  readonly client?: KernelClient;
  readonly clientOptions?: Omit<KernelClientOptions, "actorId" | "actorKind" | "allowDirectCommit" | "initialSequence" | "initialClock">;
  readonly assetCache?: AssetCacheManager;
  readonly transport?: SyncTransport;
  readonly collaborationMode?: "suggestion_overlay" | "direct_commit";
  readonly agentRunId?: string;
}
/** Coordinates are evaluated against the same pre-edit source. */
export interface WordTextRangeEdit {
  readonly target: WordNodeTarget;
  readonly from: number;
  readonly to: number;
  readonly text?: string;
}
export interface WordFormat {
  readonly bold?: boolean | null; readonly italic?: boolean | null; readonly underline?: boolean | null; readonly strike?: boolean | null; readonly dstrike?: boolean | null;
  readonly background?: string | null; readonly color?: string | null; readonly fontSize?: string | number | null;
  readonly ascii?: string | null; readonly hAnsi?: string | null; readonly eastAsia?: string | null; readonly cs?: string | null; readonly hyperlink?: string | null; readonly revision?: KernelValue;
  readonly underlineStyle?: string | null; readonly underlineColor?: string | null; readonly verticalAlign?: "baseline" | "super" | "sub" | null;
  readonly fontVariant?: "normal" | "small-caps" | null; readonly textTransform?: "none" | "uppercase" | null;
  readonly letterSpacing?: number | string | null; readonly charScale?: number | null; readonly charPosition?: number | null;
  readonly vanish?: boolean | null; readonly emphasis?: "none" | "dot" | "comma" | "circle" | "underDot" | null; readonly charBorder?: string | null; readonly runShading?: string | null;
  readonly kerning?: number | string | null; readonly snapToGrid?: boolean | null; readonly openTypeLigatures?: string | null; readonly openTypeNumSpacing?: string | null; readonly openTypeNumForm?: string | null; readonly openTypeStylisticSet?: string | number | null; readonly openTypeContextualAlternates?: boolean | null;
  readonly csFontSize?: number | string | null; readonly csBold?: boolean | null; readonly csItalic?: boolean | null;
  readonly textOutlineEffect?:string|null; readonly textShadowEffect?:string|null; readonly textEmboss?:boolean|null; readonly textImprint?:boolean|null;
  readonly textOutline?: boolean | null; readonly textShadow?: boolean | null; readonly textGlow?: string | null; readonly textReflection?: boolean | null; readonly textFillGradient?: string | null; readonly textBevel?: string | null; readonly text3d?: string | null; readonly eastAsianCombine?: string | null; readonly eastAsianVertical?: boolean | "compress" | null; readonly fitText?: number | null;
  readonly langVal?: string | null; readonly langEastAsia?: string | null; readonly langBidi?: string | null;
}
/** An authored CSS shadow may omit the zero blur unit. Imported native
 * records use a bare number for direction and bypass this input conversion. */
function authoredShadow(format: WordFormat): WordFormat {
  const shadow = format.textShadowEffect;
  if (typeof shadow !== "string") return format;
  const explicit = shadow.replace(/^(\s*\S+\s+\S+\s+)0(?=\s)/, (_, offsets: string) => offsets + "0pt");
  return explicit === shadow ? format : { ...format, textShadowEffect: explicit };
}
/** Normalize underline toggles against each run, preserving explicit native styles. */
function underlineFormat(values: WordFormat, effective: Readonly<Record<string, KernelValue>> = {}): WordFormat {
  if (values.underline === false && values.underlineStyle === undefined) return { ...values, underlineStyle: "none" };
  if (values.underlineStyle !== undefined && values.underline === undefined) return { ...values, underline: values.underlineStyle !== null && values.underlineStyle !== "none" };
  if (values.underline === true && values.underlineStyle === undefined && (effective.underlineStyle === "none" || effective.underline !== true && !effective.underlineStyle)) return { ...values, underlineStyle: "single" };
  return values;
}
export interface WordTabStops { readonly defaultInterval: number; readonly stops: readonly { readonly position: number; readonly alignment: "left" | "center" | "right" | "decimal" | "clear"; readonly leader: "none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot" }[] }
export interface WordStyleInput {
  readonly styleId: string; readonly name?: string; readonly aliases?: string; readonly kind: "paragraph" | "character" | "table";
  readonly basedOn?: string | null; readonly nextStyleId?: string | null; readonly linkedStyleId?: string | null; readonly outlineLevel?: number | null; readonly qFormat?: boolean; readonly uiPriority?: number; readonly default?: boolean;
  readonly hidden?: boolean; readonly semiHidden?: boolean; readonly unhideWhenUsed?: boolean; readonly locked?: boolean; readonly rowBandSize?: number | null; readonly columnBandSize?: number | null;
  readonly cell?: Readonly<Record<string, string | null>>; readonly row?: Readonly<Record<string, string | null>>;
  readonly font?: Readonly<Record<string, string | null>>; readonly paragraph?: Readonly<Record<string, string | null>>; readonly table?: Readonly<Record<string, string | null>>;
  readonly conditions?: readonly { readonly region: NonNullable<WordMetadata["styles"][number]["conditions"]>[number]["region"]; readonly properties?: Readonly<Record<string,string | null>>; readonly clear?: boolean; readonly paragraph?: Readonly<Record<string,string | null>>; readonly font?: Readonly<Record<string,string | null>>; readonly table?: Readonly<Record<string,string | null>>; readonly cell?: Readonly<Record<string,string | null>>; readonly row?: Readonly<Record<string,string | null>>; readonly resetFont?: boolean; readonly resetParagraph?: boolean; readonly resetTable?: boolean }[];
  readonly resetFont?: boolean; readonly resetParagraph?: boolean; readonly resetTable?: boolean;
}
export interface WordNumberingInput { readonly numberingId: string; readonly name?:string; readonly multiLevelType?:"singleLevel"|"multilevel"|"hybridMultilevel"; readonly styleLink?:string; readonly numStyleLink?:string; readonly preset?: "disc" | "circle" | "square" | "decimal" | "lowerLetter" | "upperRoman"; readonly levels?: readonly { readonly level: number; readonly start: number; readonly format: WordMetadata["numbering"][number]["levels"][number]["format"]; readonly text: string; readonly suffix: "tab" | "space" | "nothing"; readonly font?: string; readonly indent?: number; readonly hanging?: number; readonly pStyle?: string; readonly isLgl?: boolean; readonly pictureBullet?: boolean; readonly pictureBulletAssetPath?: string; readonly pictureBulletWidthPt?: number; readonly pictureBulletHeightPt?: number }[] }

export interface WordDrawingChanges {
  readonly fillColor?: string | null;
  readonly strokeColor?: string | null;
  readonly strokeWidth?: number;
  readonly connector?:Extract<WordDrawing,{kind:"connector"}>["connector"];
  readonly crop?: NonNullable<Extract<WordDrawing, { kind: "image" }>["crop"]>;
  readonly chart?:DeepReadonly<Partial<EditableChart>>;
  readonly replaceChart?:DeepReadonly<EditableChart>;
  readonly name?:string;readonly hidden?:boolean;readonly zOrder?:number;readonly geometry?:WordDrawing["geometry"];readonly layout?:Partial<Omit<WordDrawingLayout,"alignH"|"alignV">>&{readonly alignH?:WordDrawingLayout["alignH"]|null;readonly alignV?:WordDrawingLayout["alignV"]|null};readonly properties?:Readonly<Record<string,string|null>>}
export interface WordParagraphProperties {
  readonly align?: "left" | "right" | "center" | "justify" | "distributed";
  readonly outlineLevel?: number | null;
  readonly lineHeight?: string | number;
  readonly indent?: string | number;
  readonly properties?: Readonly<Record<string, string | null>>;
}
// Pending imported revisions are visible review state, not paint data.
// More owners remain addressable through revisionChunks without keeping
// an entire document resident when every page contains tracked changes.
const REVIEW_SOURCE_WINDOW = 32;
type ChangeListener = (changedChunkIds: readonly string[]) => void;
interface Loaded {
  readonly projection: ChunkProjectionSnapshot;
  readonly view: WordChunkView;
  readonly index: WordTextIndex;
}
interface DrawingDefinition {
  readonly key: string;
  readonly record: { field: "drawings"; index: number; value: WordDrawing };
}
interface History {
  readonly permission?: "form" | "comment" | "protection";
  readonly branchId: BranchId;
  readonly chunks: readonly string[];
  readonly payloads: readonly {
    readonly chunkId: string;
    readonly payload: KernelOpPayload;
  }[];
}
function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}
const item = (op: OpEnvelope, offset: number): ItemId => ({ actor: op.opId.actor, seq: op.opId.seq + offset });
const finite = (n: number): void => {
  if (!Number.isFinite(n) || n <= 0)
    fail("Word dimensions must be positive finite numbers.");
};
const clipboardSource = (run: WordClipboardRun):string => run.text === undefined ? WORD_V3_OBJECT : cleanWordClipboardText(run.text);
/** One bounded validator is shared by native clipboard parsing and the kernel command. */
export function validateWordClipboardContent(value: unknown): asserts value is WordClipboardContent {
  let characters = 0, media = 0, blocks = 0, runs = 0, comments = 0;
  const object = (v: unknown, keys: readonly string[]): Record<string, any> => {
    if (!v || typeof v !== "object" || Array.isArray(v) || Object.keys(v).some(k => !keys.includes(k))) fail("Invalid Word clipboard object.");
    return v as Record<string, any>;
  };
  const string = (v: unknown): void => { if (typeof v !== "string" || v.length > 2000000) fail("Invalid Word clipboard text."); characters += v.length; };
  const contentText=(value:string):void=>{
    string(value);
    if(value.length>65536||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(value))fail("Invalid clipboard object text.");
  };
  const paragraph = (v: unknown): void => {
    if (++blocks > 10000) fail("Word clipboard exceeds its block budget.");
    const p = object(v, ["kind", "runs", "styleId", "properties", "numberingId", "level", "tabs", "paragraphMark","comments"]);
    if (p.kind !== "paragraph" || !Array.isArray(p.runs)) fail("Invalid Word clipboard paragraph.");
    for (const key of ["styleId", "numberingId"]) if (p[key] !== undefined) string(p[key]);
    if (p.level !== undefined && (!Number.isInteger(p.level) || p.level < 0 || p.level > 8)) fail("Invalid clipboard list level.");
    if (p.properties !== undefined) {
      if (!p.properties || typeof p.properties !== "object" || Array.isArray(p.properties)) fail("Invalid clipboard paragraph properties.");
      for (const [key, val] of Object.entries(p.properties)) {
        if (!key.startsWith("--word-") && !isValidCssPropertyValue(key, String(val))) fail("Unsupported clipboard paragraph property.");
        string(val); if (/[;{}]|url\s*\(|expression\s*\(/i.test(val as string)) fail("Unsafe clipboard paragraph property.");
      }
    }
    if (p.paragraphMark !== undefined) validateWordProperties(p.paragraphMark);
    if (p.tabs !== undefined) { const tabs = object(p.tabs, ["defaultInterval", "stops"]); if (!Number.isFinite(tabs.defaultInterval) || tabs.defaultInterval < 6 || tabs.defaultInterval > 400 || !Array.isArray(tabs.stops) || tabs.stops.length > 1000) fail("Invalid clipboard tab stops."); for (const entry of tabs.stops) { const stop = object(entry,["position","alignment","leader"]); if (!Number.isFinite(stop.position) || stop.position < 0 || stop.position > 1000 || !["left","center","right","decimal","clear"].includes(stop.alignment) || !["none","dot","hyphen","underscore","heavy","middleDot"].includes(stop.leader)) fail("Invalid clipboard tab stop."); } }
    for (const entry of p.runs) {
      if (++runs > 100000) fail("Word clipboard exceeds its run budget.");
      const run = object(entry, ["text", "marks", "image", "styleId","imagePlacement","field","note","drawing"]);
      if (run.styleId !== undefined) string(run.styleId);
      if(["text","image","field","note","drawing"].filter(key=>run[key]!==undefined).length!==1)fail("A clipboard run needs one text or object value.");
      if(run.field!==undefined){
        const field=object(run.field,["instruction","result"]);
        contentText(field.instruction);contentText(field.result);
        if(!portableWordField(field.instruction))fail("Unsupported or external clipboard field.");
      }
      if(run.note!==undefined){
        const note=object(run.note,["kind","text","customMark"]);
        if(note.kind!=="footnote"&&note.kind!=="endnote")fail("Unsupported clipboard note.");
        contentText(note.text);if(note.customMark!==undefined)contentText(note.customMark);
      }
      if(run.imagePlacement!==undefined){
        if(!run.image)fail("Clipboard image placement needs an authorized image.");
        const placement=object(run.imagePlacement,["geometry","layout","crop"]);
        WordDrawingSchema.parse({...placement,kind:"image",nodeId:"clipboard"});
      }
      if(run.drawing!==undefined){
        const drawing=object(run.drawing,["layout","geometry","object","properties"]);
        const geometry=DrawingGeometrySchema.parse(drawing.geometry);
        finite(geometry.width);finite(geometry.height);
        WordDrawingLayoutSchema.parse(drawing.layout);
        const value=WordDrawingInputSchema.parse(drawing.object);
        if(value.kind!=="shape"&&value.kind!=="textBox")fail("Unsupported clipboard drawing.");
        if(value.text!==undefined)contentText(value.text);
        if(drawing.properties!==undefined)validateWordProperties(drawing.properties);
      }
      if (run.text !== undefined) string(run.text);
      if (run.marks !== undefined) {
        const marks = object(run.marks, wordStage3MarkKeys);
        validateWordFormat(marks as WordFormat);

      }
      if (run.image !== undefined) {
        const image = object(run.image, ["bytes", "sha256", "path", "mimeType", "width", "height", "alt"]);
        if (!["image/png", "image/jpeg", "image/gif", "image/webp", "image/svg+xml"].includes(image.mimeType)) fail("Unsupported clipboard image type.");
        finite(image.width); finite(image.height);
        for (const key of ["path", "sha256", "alt"]) if (image[key] !== undefined) string(image[key]);
        if (image.bytes !== undefined) { if (!(image.bytes instanceof Uint8Array)) fail("Invalid clipboard image bytes."); media += image.bytes.byteLength; }
        else if (typeof image.path !== "string" || !/^[a-f0-9]{64}$/.test(image.sha256 ?? "")) fail("A clipboard image needs authorized bytes or a local asset reference.");
      }
    }
    if (p.comments!==undefined){
      if(!Array.isArray(p.comments)||(comments+=p.comments.length)>10000)fail("Clipboard comments exceed the budget.");
      const text=p.runs.map(clipboardSource).join("");
      for(const entry of p.comments){
        const comment=object(entry,["body","from","to","resolved","replies"]);
        contentText(comment.body);
        const {from,to}=comment;
        if(!comment.body.trim()||!Number.isInteger(from)||!Number.isInteger(to)||from<0||to<=from||to>text.length||
          !isTextBoundary(text,from)||!isTextBoundary(text,to)||comment.resolved!==undefined&&typeof comment.resolved!=="boolean")fail("Invalid clipboard annotation.");
        if(comment.replies!==undefined){
          if(!Array.isArray(comment.replies)||(comments+=comment.replies.length)>10000)fail("Clipboard replies exceed the budget.");
          for(const reply of comment.replies){contentText(reply);if(!reply.trim())fail("Empty clipboard reply.");}
        }
      }
    }
  };
  const content = object(value, ["version", "blocks", "styles", "numbering"]);
  if (content.version !== 1 && content.version !== 2 || !Array.isArray(content.blocks)) fail("Unknown Word clipboard version.");
  if (content.styles !== undefined) { if (!Array.isArray(content.styles) || content.styles.length > 1000) fail("Clipboard style budget exceeded."); for (const definition of content.styles) { const input=object(definition,["styleId","name","aliases","kind","basedOn","nextStyleId","linkedStyleId","outlineLevel","qFormat","uiPriority","default","hidden","semiHidden","unhideWhenUsed","locked","rowBandSize","columnBandSize","cell","row","font","paragraph","table","conditions","resetFont","resetParagraph","resetTable"]); for(const role of ["font","paragraph","table","cell","row"])if(input[role])validateWordProperties(input[role]); } }
  if (content.numbering !== undefined) {
    if (!Array.isArray(content.numbering) || content.numbering.length > 1000) fail("Clipboard numbering budget exceeded.");
    for (const definition of content.numbering) {
      const entry = object(definition, ["numberingId", "name", "multiLevelType", "numStyleLink", "styleLink", "levels", "css"]);
      if (typeof entry.numberingId !== "string" || !/^[A-Za-z0-9_-]+$/.test(entry.numberingId) || !Array.isArray(entry.levels) || !entry.levels.length || entry.levels.length > 9) fail("Invalid clipboard numbering definition.");
    }
  }
  for (const block of content.blocks) {
    if (block?.kind === "paragraph") paragraph(block);
    else {
      if (++blocks > 10000) fail("Word clipboard exceeds its block budget.");
      const table = object(block, ["kind", "rows", "widths", "styleId", "properties"]);
      if (table.kind !== "table" || !Array.isArray(table.rows) || !table.rows.length || table.rows.length > 10000) fail("Invalid clipboard table.");
      if (table.widths !== undefined && (!Array.isArray(table.widths) || !table.widths.length || table.widths.length > 10000 || table.widths.some((n: number) => !Number.isFinite(n) || n <= 0))) fail("Invalid clipboard table grid.");
      if(table.styleId!==undefined)string(table.styleId);if(table.properties!==undefined)validateWordProperties(table.properties);
      let cells = 0, columns = 0;
      for (const row of table.rows) {
        if (!Array.isArray(row) || !row.length || (cells += row.length) > 10000) fail("Invalid clipboard table row.");
        let rowColumns = 0;
        for (const entry of row) {
          const cell = object(entry, ["paragraphs", "colspan", "rowspan", "properties"]);
          if(cell.properties!==undefined)validateWordProperties(cell.properties);
          for (const key of ["colspan", "rowspan"]) if (cell[key] !== undefined && (!Number.isInteger(cell[key]) || cell[key] < 1 || cell[key] > 10000)) fail("Invalid clipboard cell span.");
          if (!Array.isArray(cell.paragraphs) || !cell.paragraphs.length) fail("Invalid clipboard cell paragraphs.");
          cell.paragraphs.forEach(paragraph); rowColumns += cell.colspan ?? 1;
        }
        columns = Math.max(columns, rowColumns);
        if (columns > 10000 || columns * table.rows.length > 10000) fail("Word clipboard table exceeds its grid budget.");
      }
      if (table.widths && table.widths.length < columns) fail("Clipboard table grid is narrower than its cells.");
    }
    if (characters > 2000000 || media > 16 * 1024 * 1024) fail("Word clipboard exceeds its text or media budget.");
  }
}
interface DrawingStoryCopy {
  readonly children?: ReadonlyMap<string,DrawingStoryCopy>;
  readonly blocks: readonly WordNodeView[];
  readonly records: WordChunkView["records"];
}

/** Small command-local compensation log. It retains touched registers and item spans only. */
class WordTransaction {
  private readonly registers = new Map<string, KernelValue | undefined>();
  private readonly insertions = new Map<string, OpEnvelope>();
  readonly operations: OpEnvelope[] = [];
  readonly rerouteChunks = new Set<string>();
  readonly bindingChanges = new Set<string>();
  readonly inverse: {
    chunkId: string;
    payload: KernelOpPayload;
  }[] = [];
  constructor(private readonly session: WordKernelSession, readonly options: KernelOpOptions = {}) {
  }
  op(chunkId: string, payload: KernelOpPayload, inverse?: KernelOpPayload): OpEnvelope {
    const op = this.session.allocate(chunkId, payload, this.options);
    this.operations.push(op);
    if (inverse)
      this.inverse.unshift({ chunkId, payload: inverse });
    return op;
  }
  value(chunkId: string, nodeId: string, key: string): KernelValue | undefined {
    const id = JSON.stringify([chunkId, nodeId, key]);
    return this.registers.has(id) ? this.registers.get(id) : this.session.loadedChunk(chunkId).projection.properties[nodeId]?.[key];
  }
  set(chunkId: string, nodeId: string, key: string, value: unknown): void {
    const prior = this.value(chunkId, nodeId, key);
    this.registers.set(JSON.stringify([chunkId, nodeId, key]), wordValue(value));
    this.op(chunkId, { kind: "map-set", nodeId, key, value: wordValue(value) }, prior === undefined ? { kind: "map-delete", nodeId, key } : { kind: "map-set", nodeId, key, value: prior });
  }
  removeKey(chunkId: string, nodeId: string, key: string): void {
    const prior = this.value(chunkId, nodeId, key);
    this.registers.set(JSON.stringify([chunkId, nodeId, key]), undefined);
    if (prior !== undefined)
      this.op(chunkId, { kind: "map-delete", nodeId, key }, { kind: "map-set", nodeId, key, value: prior });
  }
  insert(chunkId: string, at: number, text: string): OpEnvelope {
    const index = this.session.loadedChunk(chunkId).index;
    const previous = this.insertions.get(`${chunkId}:${at}`);
    const op = this.op(chunkId, { kind: "text-insert", left: previous ? item(previous, (previous.payload as {
        text: string;
      }).text.length - 1) : at ? index.itemAt(at - 1) : null, right: at < index.length ? index.itemAt(at) : null, text });
    this.insertions.set(`${chunkId}:${at}`, op);
    this.inverse.unshift({ chunkId, payload: { kind: "text-delete", spans: [{ start: op.opId, length: text.length }] } });
    return op;
  }
  delete(chunkId: string, spans: readonly ItemSpan[]): void {
    if (!spans.length)
      return;
    const op = this.op(chunkId, { kind: "text-delete", spans });
    this.inverse.unshift({ chunkId, payload: { kind: "text-restore", spans, deletion: op.opId } });
  }
  create(chunkId: string, nodeId: string, parentId: string | null, position: string, nodeKind: string, tagName: string): void {
    this.op(chunkId, { kind: "tree-create", nodeId, parentId, position, nodeKind }, { kind: "tree-delete", nodeId, deleted: true });
    this.set(chunkId, nodeId, "tagName", tagName);
    this.set(chunkId, nodeId, "sourceIdentity", true);
  }
  deleted(chunkId: string, nodeId: string, deleted = true): void {
    const old = this.session.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === nodeId)?.deleted ?? false;
    this.op(chunkId, { kind: "tree-delete", nodeId, deleted }, { kind: "tree-delete", nodeId, deleted: old });
  }
  mark(chunkId: string, from: number, to: number, key: KernelMarkKey, value: KernelValue): void {
    const loaded = this.session.loadedChunk(chunkId);
    if (to <= from)
      return;
    const boundaries = new Set([from, to]);
    for (const mark of loaded.projection.marks)
      if (mark.key === key && mark.from < to && mark.to > from) {
        boundaries.add(Math.max(from, mark.from));
        boundaries.add(Math.min(to, mark.to));
      }
    const points = [...boundaries].sort((a, b) => a - b);
    this.op(chunkId, { kind: "mark", start: loaded.index.itemAt(from), end: loaded.index.itemAt(to - 1), key, value, expand: "after", context: loaded.index.spans(Math.max(0, from - 1), Math.min(loaded.index.length, to + 1)) });
    for (let i = 0; i < points.length - 1; i++) {
      const a = points[i]!, b = points[i + 1]!, prior = loaded.projection.marks.find(m => m.key === key && m.from <= a && m.to >= b)?.value ?? null;
      this.inverse.unshift({ chunkId, payload: { kind: "mark", start: loaded.index.itemAt(a), end: loaded.index.itemAt(b - 1), key, value: prior, expand: "after", context: loaded.index.spans(Math.max(0, from - 1), Math.min(loaded.index.length, to + 1)) } });
    }
  }
}
/** Word semantics over the Phase 1 client. Hosts retain transport/storage ownership. */
export class WordKernelSession {
  readonly client: KernelClient;
  readonly assetCache: AssetCacheManager;
  private readonly store: WordPackageStore;
  private readonly loaded = new Map<string, Loaded>();
  private readonly dirtySnapshotChunks = new Set<string>();
  private readonly unflushedCheckpoints = new Set<string>();
  private readonly incomingSnapshots = new Map<string, Promise<void>>();
  private readonly dirtyMetadataChunks = new Set<string>();
  private stylesDirty = false;
  private outlineDirty = false;
  private definitionsDirty = false;
  private readonly chunkOrder = new Map<string, number>();
  private readonly definitionRecords = new Map<string, readonly WordRecord[]>();
  private readonly layoutVersions = new WordLayoutVersions();
  private readonly readPins = new Map<() => ReadonlySet<string>, (id: string) => boolean>();
  private readonly reviewSources = new Set<string>();
  private readonly releasing = new Map<string, Promise<boolean>>();
  private releaseCandidates: Set<string> | undefined;
  private readonly pendingLoads = new Map<string, Promise<WordChunkView>>();
  private manifest!: ChunkManifest;
  private styles!: WordStyles;
  private baseStyles!: WordStyles;
  private outline: ChunkManifest["outline"] = [];
  private formattingResolver?: {
    theme: string;
    resolver: SourceStyleResolver;
  };
  private sequence = 0;
  private clock = 0;
  private serial = 0;
  private opened = false;
  private disposed = false;
  private queue: Promise<unknown> = Promise.resolve();
  get canUndo(): boolean { return this.undoStack.length > 0; }
  get canRedo(): boolean { return this.redoStack.length > 0; }
  private readonly undoStack: History[] = [];
  private readonly redoStack: History[] = [];
  private readonly unsubs: (() => void)[] = [];
  private readonly peers = new Map<string, ActorPresence>();
  private readonly changeListeners = new Map<ChangeListener, ChangeListener>();
  private readonly syncHistory = new WordSyncHistory();
  private readonly derivedChangedChunks = new Set<string>();
  private readonly noteTargetChunks = new Set<string>();
  private readonly bookmarkTargetChunks = new Set<string>();
  private readonly chunkHeadings = new Map<string, WordChunkView["headings"]>();
  private readonly agentRunChunks = new Map<string, Set<string>>();
  private readonly pendingOperations = new Map<string, OpEnvelope>();
  private readonly reviews = new ReviewIndex("word-command:");
  private readonly branchChunks = new Map<string, Set<string>>();
  private connected = false;
  private syncError: unknown;
  constructor(readonly options: WordKernelSessionOptions) {
    if (!options.actorId)
      fail("A Word actor identity is required.");
    this.store = wordStore(options.store);
    this.client = options.client ?? createKernelClient({ ...options.clientOptions, actorId: options.actorId, ...(options.initialSequence === undefined ? {} : { initialSequence: options.initialSequence }), ...(options.initialClock === undefined ? {} : { initialClock: options.initialClock }), ...(options.actorKind ? { actorKind: options.actorKind } : {}), ...(options.allowDirectCommit !== undefined ? { allowDirectCommit: options.allowDirectCommit } : {}) });
    this.assetCache = options.assetCache ?? new AssetCacheManager();
  }
  async open(options: {
    readonly initialChunkIds?: readonly string[];
  } = {}): Promise<readonly WordChunkView[]> {
    if (this.opened || this.disposed)
      fail("The Word session cannot be opened twice.");
    const bytes = await this.store.readManifest();
    this.manifest = decodeChunkManifest(bytes);
    this.syncHistory.seed(this.manifest.versionVector, Object.keys(this.manifest.chunkIndex).map(id => `word-import:${id}`));
    if (this.manifest.kind !== "document")
      fail("A Word session needs a document package.");
    const styles = await this.store.readStyles();
    this.styles = readWordStyles(styles.tokens, styles.themeCss);
    this.baseStyles = this.styles;
    this.styles.word.chunks.forEach((chunk, index) => this.chunkOrder.set(chunk.chunkId, index));
    for (const target of this.styles.word.noteTargets ?? []) this.noteTargetChunks.add(target.chunkId);
    for (const target of Object.values(this.styles.word.bookmarkTargets ?? {})) this.bookmarkTargetChunks.add(target.chunkId);
    this.reviews.seed(this.styles.word.collaboration?.pendingHunks);
    for (const [id, chunks] of Object.entries(this.styles.word.collaboration?.agentRunChunks ?? {}))
      this.agentRunChunks.set(id, new Set(chunks));
    for (const [id, chunks] of Object.entries(this.styles.word.collaboration?.branchChunks ?? {}))
      this.branchChunks.set(id, new Set(chunks));
    this.outline = this.manifest.outline;
    this.sequence = Math.max(this.options.initialSequence ?? 0, this.manifest.versionVector[this.options.actorId] ?? 0, this.manifest.allocationHighWater?.actors[this.options.actorId] ?? 0);
    this.clock = Math.max(this.options.initialClock ?? 0, this.manifest.allocationHighWater?.clock ?? 0);
    for (const entry of Object.values(this.manifest.chunkIndex)) this.clock = Math.max(this.clock, entry.compactedClock ?? 0);
    await this.client.openPackage(bytes);
    this.opened = true;
    const first = this.styles.word.chunks.find(d => d.sectionIndex === 0), ids = options.initialChunkIds ?? (first ? [first.chunkId] : []);
    const stories = new Set<string>();
    for (const id of ids) {
      const descriptor = this.styles.word.chunks.find(d => d.chunkId === id), section = descriptor?.sectionIndex === undefined ? undefined : this.styles.word.metadata.sections[descriptor.sectionIndex];
      if (section)
        for (const [key, value] of Object.entries(section))
          if (/header|footer/i.test(key) && typeof value === "string")
            stories.add(value);
    }
    // Section references use story IDs. Only the selected sections' stories load.
    const visitRefs = (value: unknown): void => {
      if (!value || typeof value !== "object")
        return;
      for (const [key, v] of Object.entries(value)) {
        if (/header|footer/i.test(key)) {
          if (typeof v === "string")
            stories.add(v);
          else if (v && typeof v === "object")
            for (const name of Object.values(v))
              if (typeof name === "string")
                stories.add(name);
        }
      }
    };
    for (const id of ids) {
      const d = this.styles.word.chunks.find(d => d.chunkId === id);
      if (d?.sectionIndex !== undefined)
        visitRefs(this.styles.word.metadata.sections[d.sectionIndex]);
    }
    const initial = [...new Set([...ids, ...this.styles.word.chunks.filter(d => d.storyIds.some(id => stories.has(id))).map(d => d.chunkId)])];
    const views = await this.ensureChunksLoaded(initial);
    if (this.options.transport) {
      this.unsubs.push(this.options.transport.onSyncFrame(frame => {
        void this.enqueue(() => this.receive(frame)).catch(error => {
          this.syncError = error;
        });
      }), this.options.transport.onPresence(p => this.peers.set(p.actorId, p)));
      await this.connect();
    }
    return views;
  }
  get loadedChunkIds(): readonly string[] {
    return [...this.loaded.keys()];
  }
  /** Re-read only directory owners. SEQ, XE/TA entries and unrelated stories
   * remain cold until an explicit content or pagination operation needs them. */
  async loadDirectoryFields(): Promise<void> {
    this.ready();
    const owners = this.styles.word.chunks.filter(c => c.hasDirectoryFields && !this.loaded.has(c.chunkId));
    if (owners.length) await this.ensureChunksLoaded(owners.map(c => c.chunkId));
  }
  readOutline(): ChunkManifest["outline"] {
    this.ready();
    return this.outline;
  }
  getStyles(): WordStyles {
    this.ready();
    return this.styles;
  }
  /** Session-local identities for measured top-level blocks. */
  layoutBlockVersions(view: WordChunkView): readonly symbol[] {
    return this.layoutVersions.forView(view);
  }
  getChunk(chunkId: string): WordChunkView | undefined {
    return this.loaded.get(chunkId)?.view;
  }
  /** A viewport may handle remote suggestions separately when the main
   * projection and all derived inputs are unchanged. */
  subscribe(listener: ChangeListener, remoteOverlay: ChangeListener = listener): () => void {
    this.ready(); this.changeListeners.set(listener, remoteOverlay);
    return () => { this.changeListeners.delete(listener); };
  }
  private ready(): void {
    if (!this.opened || this.disposed)
      fail("The Word session is not open.");
  }
  loadedChunk(chunkId: string): Loaded {
    this.releaseCandidates?.delete(chunkId);
    const value = this.loaded.get(chunkId);
    return value ?? fail("The Word chunk has not been loaded.");
  }
  private observe(operations: readonly OpEnvelope[]): void {
    for (const op of operations) {
      if (op.payload.kind === "suggestion-status" || op.branchId !== "main" && !this.reviews.has(itemKey(op.opId)))
        this.stylesDirty = true;
      this.reviews.observe(op);
      if (op.branchId !== "main") this.pendingOperations.set(itemKey(op.opId), op);
      if (op.branchId === "main" && op.actorKind === "agent" && op.agentRunId) {
        const chunks = this.agentRunChunks.get(op.agentRunId) ?? new Set<string>();
        if (!chunks.has(op.chunkId)) this.stylesDirty = true;
        chunks.add(op.chunkId);
        this.agentRunChunks.set(op.agentRunId, chunks);
      }
      if (op.branchId !== "main") {
        const chunks = this.branchChunks.get(op.branchId) ?? new Set<string>();
        if (!chunks.has(op.chunkId)) this.stylesDirty = true;
        chunks.add(op.chunkId);
        this.branchChunks.set(op.branchId, chunks);
      }
      this.clock = Math.max(this.clock, op.clock);
      if (op.opId.actor === this.options.actorId)
        this.sequence = Math.max(this.sequence, op.opId.seq + (op.payload.kind === "text-insert" ? op.payload.text.length - 1 : 0));
    }
  }
  allocate(chunkId: string, payload: KernelOpPayload, options: KernelOpOptions = {}): OpEnvelope {
    const run = options.agentRunId ?? this.options.agentRunId ?? (this.options.actorKind === "agent" ? this.options.actorId : undefined), branchId: BranchId = options.branchId ?? (this.options.actorKind === "agent" && this.options.collaborationMode !== "direct_commit" ? `sug:${run}` : "main");
    const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId, branchId, actorKind: this.options.actorKind ?? "human", ...(run ? { agentRunId: run } : {}), payload };
    this.sequence += (payload.kind === "text-insert" ? payload.text.length : 1) - 1;
    return op;
  }
  private enqueue<T>(work: () => Promise<T>): Promise<T> {
    const result = this.queue.then(work);
    this.queue = result.catch(() => {
    });
    return result;
  }
  async ensureChunksLoaded(chunkIds: readonly string[]): Promise<readonly WordChunkView[]> {
    this.ready();
    const result: WordChunkView[] = [];
    for (const id of chunkIds)
      result.push(await this.ensure(id));
    return result;
  }
  /** Viewports and editors own their live endpoints. A concurrent scan never
   * releases an input surface or an in-flight measurement. */
  protectReadChunks(collect: () => ReadonlySet<string>, isPinned = (id: string) => collect().has(id)): () => void {
    this.readPins.set(collect, isPinned);
    return () => { this.readPins.delete(collect); };
  }
  /** Drop only unchanged snapshots. Kernel owns the authoritative dirty,
   * branch and unresolved-operation checks. Releases serialize with edits.
   * A subsequent read waits for the matching worker release and rehydrates. */
  releaseReadChunks(ids: readonly string[]): Promise<readonly string[]> {
    return this.enqueue(async () => {
      if (this.disposed || !this.client.releaseChunk || !ids.length) return [];
      const released: string[] = [], definition = this.definitionChunk();
      // Snapshot the initial exclusions once, then check live owners again
      // after each asynchronous release, including newly registered readers.
      const held = Array.from(this.readPins.keys(), collect => collect());
      const reclaimed = (id: string): boolean => {
        for (const isPinned of this.readPins.values()) if (isPinned(id)) return true;
        return false;
      };
      const candidates = this.releaseCandidates = new Set(ids);
      try {
        for (const id of candidates) {
          if (id === definition || !this.loaded.has(id) || this.pendingLoads.has(id) ||
            this.dirtySnapshotChunks.has(id) || this.dirtyMetadataChunks.has(id) ||
            this.definitionRecords.has(id) || held.some(set => set.has(id))) continue;
          if (this.reviewSources.has(id)) continue;
          if (this.reviewSources.size < REVIEW_SOURCE_WINDOW &&
              this.loaded.get(id)!.view.records.some(record => record.field === "revisions")) {
            this.reviewSources.add(id);
            continue;
          }
          const release = this.client.releaseChunk(id).then(async dropped => {
            if (!dropped) return false;
            if (!candidates.has(id) || reclaimed(id)) {
              // A synchronous caret capture may take ownership while the
              // worker is returning the lease. Keep its projection visible
              // until the clean source is back in the worker.
              await this.hydrate(id);
              return false;
            }
            this.loaded.delete(id);
            return true;
          });
          this.releasing.set(id, release);
          try { if (await release) released.push(id); }
          finally { this.releasing.delete(id); }
        }
      } finally { this.releaseCandidates = undefined; }
      return released;
    });
  }
  private async ensure(chunkId: string): Promise<WordChunkView> {
    this.releaseCandidates?.delete(chunkId);
    const incoming = this.incomingSnapshots.get(chunkId);
    if (incoming) await incoming;
    const releasing = this.releasing.get(chunkId);
    if (releasing) await releasing;
    const existing = this.loaded.get(chunkId);
    if (existing)
      return existing.view;
    const pending = this.pendingLoads.get(chunkId);
    if (pending)
      return pending;
    if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, chunkId))
      fail("The requested Word chunk is not indexed.");
    return this.hydrate(chunkId);
  }
  private async hydrate(chunkId: string): Promise<WordChunkView> {
    const promise = (async () => {
      const bytes = await this.store.readChunk(chunkId);
      const tail = bytes.opLog?.length ? decodeOpLogFrame(bytes.opLog) : [];
      if (tail.some(op => op.chunkId !== chunkId)) fail("Word delta identity does not match its chunk.");
      let projection = await this.client.loadChunk(chunkId, bytes.snapshot ?? encodeChunkSnapshot({ formatVersion: 3, chunkId, operations: [], versionVector: {} }));
      for (const hunk of projection.suggestions) if (hunk.status === "pending") this.observe([hunk.operation]);
      this.observe(tail);
      for (const op of tail) this.syncHistory.observe(op);
      if (tail.length) {
        await this.client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: tail }));
        projection = (await this.client.querySemanticSlice({ chunkIds: [chunkId] })).chunks[0]!;
      }
      if (!bytes.snapshot || tail.length) this.dirtySnapshotChunks.add(chunkId);
      if (tail.length || this.styles.word.drawingDeltaChunks?.includes(chunkId)) this.markMetadata(chunkId);
      return this.cache(this.ownBranch() === "main" ? projection : (await this.client.querySemanticSlice({ chunkIds: [chunkId], branchId: this.ownBranch() })).chunks[0]!).view;
    })();
    this.pendingLoads.set(chunkId, promise);
    try {
      return await promise;
    }
    finally {
      this.pendingLoads.delete(chunkId);
    }
  }
  private registerViewAssets(view: WordChunkView): void {
    const assets = wordChunkAssetReferences(view).filter(ref => !this.styles.word.assets[ref.path]);
    if (assets.length) {
      this.stylesDirty = true;
      this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, assets: { ...this.styles.word.assets, ...Object.fromEntries(assets.map(ref => [ref.path, ref])) } });
    }
  }
  private cache(projection: ChunkProjectionSnapshot, inspectTables = true, inspectDefinitions = true, operations?: readonly OpEnvelope[]): Loaded {
    const index = new WordTextIndex(projection), value = { projection, view: projectWordChunk(projection, this.styles, index), index };
    this.registerViewAssets(value.view);
    const previous = this.loaded.get(projection.chunkId);
    if (previous && operations && this.ownBranch() === "main") this.layoutVersions.advance(previous, value, operations);
    this.loaded.set(projection.chunkId, value);
    if (this.reviewSources.has(projection.chunkId) && !value.view.records.some(record => record.field === "revisions"))
      this.reviewSources.delete(projection.chunkId);
    if (inspectTables) {
      const at = this.chunkOrder.get(projection.chunkId)!, descriptor = this.styles.word.chunks[at]!;
      const mayHaveTables = value.view.blocks.some(wordTablePresence);
      if (descriptor.mayHaveTables !== mayHaveTables) {
        const chunks = [...this.styles.word.chunks]; chunks[at] = { ...descriptor, mayHaveTables };
        this.stylesDirty = true;
        this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, chunks });
      }
    }
    if (inspectDefinitions) this.updateDefinitions(value);
    this.updateOutline(projection.chunkId, value.view);
    this.updateFieldIndices(value.view);

    return value;
  }
  /** Project definitions only when this chunk's effective registers changed.
   * Normal typing must not rewalk other loaded chunks or rebuild the theme. */
  private updateDefinitions({ view, projection }: Loaded): void {
    const { chunkId } = view;
    let records = view.records.filter(wordDefinitionRecord);
    if (records.length && this.ownBranch() !== "main") {
      const branch = this.ownBranch();
      const pending = new Set(projection.suggestions.flatMap(hunk => {
        const p = hunk.operation.payload;
        return hunk.branchId === branch && hunk.status === "pending" && (p.kind === "map-set" || p.kind === "map-delete")
          ? [projection.properties[this.root(chunkId)]?.[p.key]] : [];
      }));
      records = records.filter(record => !pending.has(wordValue(record)));
    }
    const previous = this.definitionRecords.get(chunkId);
    if (previous ? equalDefinition(previous, records) : !records.length && !(this.baseStyles.word.themeSource && chunkId === this.definitionChunk())) return;
    if (records.length || chunkId === this.definitionChunk()) this.definitionRecords.set(chunkId, records);
    else this.definitionRecords.delete(chunkId);
    const inputs = [...this.definitionRecords].sort(([a], [b]) => this.chunkOrder.get(a)! - this.chunkOrder.get(b)!)
      .map(([id, values]) => ({ chunkId: id, records: values }));
    const before=this.styles.word.metadata.word;
    const styles = overlayWordDefinitions(this.baseStyles, this.styles, inputs);
    const edited = this.dirtySnapshotChunks.has(chunkId);
    if (edited) this.definitionsDirty = true;
    if (styles !== this.styles) {
      // Imported tab stops live in their paragraph's snapshot. Adding these
      // entries to the live projection on first read is not a shared edit.
      const scopedTabs = !edited && !previous && records.length > 0 &&
        records.every(record => record.field === "tabs" && record.versionClock === undefined) &&
        styles.word.metadata.word?.tabs.length === (before?.tabs.length ?? 0) + records.length &&
        styles.themeCss === this.styles.themeCss && styles.word.assets === this.styles.word.assets;
      if (!scopedTabs) this.stylesDirty = true;
      this.styles = styles;
    }
    const next=this.styles.word.metadata.word;
    if (before?.footnoteOptions!==next?.footnoteOptions || before?.endnoteOptions!==next?.endnoteOptions ||
        before?.notes!==next?.notes) for (const owner of this.noteTargetChunks) this.derivedChangedChunks.add(owner);
  }
  /** Maintain small derived indices from a changed local view; never warm another chunk. */
  private updateFieldIndices(view: WordChunkView): void {
    const shared = this.styles.word, descriptor = shared.chunks[this.chunkOrder.get(view.chunkId)!]!;
    const fields = new Map((shared.metadata.word?.fields ?? []).filter(field => {
      const owner = wordNodeChunk(shared, field.nodeId);
      return !owner || owner === view.chunkId;
    }).map(field => [field.nodeId, field])), bookmarks = new Map((shared.metadata.word?.bookmarks ?? []).filter(bookmark => wordNodeChunk(shared, bookmark.startNodeId) === view.chunkId).map(bookmark => [bookmark.name, bookmark]));
    const removedFields = new Set<string>();
    for (const record of view.records) {
      if (record.field === "fields") { const field = record.value as unknown as WordMetadata["fields"][number]; fields.set(field.nodeId, field); }
      if (record.field === "fieldRemovals") for (const id of record.value as readonly string[]) removedFields.add(id);
      if (record.field === "bookmarks") { const bookmark = record.value as unknown as WordMetadata["bookmarks"][number]; bookmarks.set(bookmark.name, bookmark); }
    }
    let noteTargets = shared.noteTargets;
    const references = view.records.filter(record=>record.field==="noteReferences");
    if (references.length || this.noteTargetChunks.has(view.chunkId)) {
      type Reference = NonNullable<WordMetadata["noteReferences"]>[number];
      const local = new Map(references.map(record=>{const ref=record.value as unknown as Reference;return [ref.nodeId,ref];}));
      const ordered:Reference[]=[];
      const walk=(node:WordNodeView):void=>{
        for(const run of node.runs??[])if(run.embed?.kind==="note-ref"){
          const ref=local.get(run.embed.source.attributes["data-node-id"]!);
          if(ref)ordered.push(ref);
        }
        node.children.forEach(walk);
      };
      view.blocks.forEach(walk);
      const previous = noteTargets?.filter(ref=>ref.chunkId===view.chunkId)??[];
      if (ordered.length!==previous.length || ordered.some((ref,i)=>ref.nodeId!==previous[i]?.nodeId||ref.noteId!==previous[i]?.noteId||ref.customMark!==previous[i]?.customMark)){
        const retained = noteTargets?.filter(ref=>ref.chunkId!==view.chunkId)??[];
        const at=this.chunkOrder.get(view.chunkId)!;
        const start=retained.findIndex(ref=>this.chunkOrder.get(ref.chunkId)!>at);
        retained.splice(start<0?retained.length:start,0,...ordered.map(ref=>({...ref,chunkId:view.chunkId})));
        noteTargets=retained;
        if (ordered.length) this.noteTargetChunks.add(view.chunkId);else this.noteTargetChunks.delete(view.chunkId);
        for (const ref of retained) if(this.chunkOrder.get(ref.chunkId)!>at)this.derivedChangedChunks.add(ref.chunkId);
      }
    }
    let bookmarkTargets = shared.bookmarkTargets;
    if (bookmarks.size || this.bookmarkTargetChunks.has(view.chunkId)) {
      const owners = new Map<string, string>(), wanted = new Set([...bookmarks.values()].map(bookmark => bookmark.startNodeId));
      const source = (value: import("./types.js").WordSourceNode, block: string): void => { if (value.kind !== "element") return; const id = value.attributes["data-node-id"]; if (id && wanted.has(id)) owners.set(id, block); value.children.forEach(child => source(child, block)); };
      const visit = (node: WordNodeView, block: string): void => { if (wanted.has(node.nodeId)) owners.set(node.nodeId, block); for (const run of node.runs ?? []) { for (const path of run.path) { const id = path.attributes["data-node-id"]; if (id && wanted.has(id)) owners.set(id, block); } if (run.embed) source(run.embed.source, block); } node.children.forEach(child => visit(child, block)); };
      for (const block of view.blocks) visit(block, block.nodeId);
      const next = Object.fromEntries(Object.entries(bookmarkTargets ?? {}).filter(([, target]) => target.chunkId !== view.chunkId));
      for (const bookmark of bookmarks.values()) { const blockNodeId = owners.get(bookmark.startNodeId); if (blockNodeId) Object.defineProperty(next, bookmark.name, { value: { startNodeId: bookmark.startNodeId, blockNodeId, chunkId: view.chunkId }, enumerable: true, configurable: true, writable: true }); }
      if (owners.size) this.bookmarkTargetChunks.add(view.chunkId); else this.bookmarkTargetChunks.delete(view.chunkId);
      const before = Object.entries(bookmarkTargets ?? {}), after = Object.entries(next);
      if (before.length !== after.length || after.some(([name, target]) => { const prior = bookmarkTargets && Object.prototype.hasOwnProperty.call(bookmarkTargets, name) ? bookmarkTargets[name] : undefined; return !prior || prior.startNodeId !== target.startNodeId || prior.blockNodeId !== target.blockNodeId || prior.chunkId !== target.chunkId; })) bookmarkTargets = next;
    }
    let chunks = shared.chunks;
    const sequenceFields = new Map([...fields].filter(([id, field]) => !removedFields.has(id) && /^\s*SEQ\s/i.test(field.instruction)));
    if (sequenceFields.size || descriptor.seqEffects && Object.keys(descriptor.seqEffects).length) {
      const effects: Record<string, { reset?: number; increment: number }> = Object.create(null), seen = new Set<string>();
      const source = (value: import("./types.js").WordSourceNode): void => { if (value.kind !== "element") return; const id = value.attributes["data-node-id"], field = id ? sequenceFields.get(id) : undefined; if (field && !seen.has(id!)) { seen.add(id!); wordSequenceEffect(effects, field.instruction); } value.children.forEach(source); };
      const visit = (node: WordNodeView): void => { const field = sequenceFields.get(node.nodeId); if (field && !seen.has(node.nodeId)) { seen.add(node.nodeId); wordSequenceEffect(effects, field.instruction); } for (const run of node.runs ?? []) if (run.embed) source(run.embed.source); node.children.forEach(visit); }; view.blocks.forEach(visit);
      const equalEffects = (a: WordChunkDescriptor["seqEffects"], b: WordChunkDescriptor["seqEffects"]): boolean => Object.keys(a ?? {}).length === Object.keys(b ?? {}).length && Object.entries(a ?? {}).every(([key, effect]) => !!b && Object.prototype.hasOwnProperty.call(b, key) && effect.reset === b[key]?.reset && effect.increment === b[key]?.increment);
      if (!equalEffects(descriptor.seqEffects, effects)) {
        const next = [...chunks], at = this.chunkOrder.get(view.chunkId)!; next[at] = { ...descriptor, seqEffects: effects };
        const state: Record<string, number> = Object.assign(Object.create(null), descriptor.seqStart);
        for (let index = at; index < next.length; index++) {
          const chunk = next[index]!;
          if (index > at) {
            const previous = chunk.seqStart ?? {}, keys = Object.keys(state);
            if (keys.length !== Object.keys(previous).length || keys.some(key => !Object.prototype.hasOwnProperty.call(previous, key) || state[key] !== previous[key])) { next[index] = { ...chunk, seqStart: { ...state } }; this.derivedChangedChunks.add(chunk.chunkId); }
          }
          for (const [key, effect] of Object.entries(chunk.seqEffects ?? {})) state[key] = (effect.reset ?? state[key] ?? 0) + effect.increment;
        }
        chunks = next;
      }
    }
    const definitions = new Map((shared.metadata.word?.numbering ?? []).map(d=>[d.numberingId,d])), effects: Record<string,{increment:number;reset?:number}[]> = Object.create(null);
    const styleLinks = new Map<string, { id: string; level: number }>();
    for (const definition of definitions.values()) for (const level of definition.levels) if (level.pStyle && !styleLinks.has(level.pStyle)) styleLinks.set(level.pStyle, { id: definition.numberingId, level: level.level });
    if (definitions.size || descriptor.numberingEffects) for(const node of view.nodes.values()) { if(node.text===undefined||node.attributes["data-word-numbering-off"]==="true")continue;const linked=styleLinks.get(node.attributes["data-word-style"]??""),id=node.attributes["data-word-numbering"]??linked?.id,level=Number(node.attributes["data-word-level"]??linked?.level??0),definition=id?definitions.get(id):undefined;if(!id||!definition)continue;const list=effects[id]??=Array.from({length:9},()=>({increment:0}));list[level]!.increment++;for(const deeper of definition.levels)if(deeper.level>level&&deeper.restart!==0&&(deeper.restart===undefined||deeper.restart-1>=level))list[deeper.level]={reset:deeper.start-1,increment:0}; }
    const sameEffects=(a:WordChunkDescriptor["numberingEffects"],b:WordChunkDescriptor["numberingEffects"]):boolean=>Object.keys(a??{}).length===Object.keys(b??{}).length&&Object.entries(a??{}).every(([id,values])=>b?.[id]?.length===values.length&&values.every((value,index)=>value.increment===b[id]![index]?.increment&&value.reset===b[id]![index]?.reset));
    if(!sameEffects(descriptor.numberingEffects,effects)) {const next=[...chunks],at=this.chunkOrder.get(view.chunkId)!;next[at]={...next[at]!,numberingEffects:effects};const state:Record<string,number[]> = Object.fromEntries(Object.entries(descriptor.numberingStart).map(([id,values])=>[id,[...values]]));for(let index=at;index<next.length;index++){const chunk=next[index]!;if(index>at&&(Object.keys(state).length!==Object.keys(chunk.numberingStart).length||Object.entries(state).some(([id,values])=>values.length!==chunk.numberingStart[id]?.length||values.some((value,index)=>value!==chunk.numberingStart[id]?.[index])))){next[index]={...chunk,numberingStart:Object.fromEntries(Object.entries(state).map(([id,values])=>[id,[...values]]))};this.derivedChangedChunks.add(chunk.chunkId);}for(const[id,changes]of Object.entries(chunk.numberingEffects??{})){const counters=state[id]??=Array.from({length:9},(_,level)=>(definitions.get(id)?.levels.find(l=>l.level===level)?.start??1)-1);changes.forEach((change,level)=>counters[level]=(change.reset??counters[level]??0)+change.increment);}}chunks=next;}
    let hasDirectoryEntries = false, hasDirectoryFields = false;
    for (const field of fields.values()) {
      if (removedFields.has(field.nodeId)) continue;
      hasDirectoryEntries ||= /^\s*(XE|TA)\s/i.test(field.instruction);
      hasDirectoryFields ||= isWordDirectoryField(field.instruction);
      if (hasDirectoryFields && hasDirectoryEntries) break;
    }
    if (hasDirectoryEntries !== (descriptor.hasDirectoryEntries ?? false) || hasDirectoryFields !== (descriptor.hasDirectoryFields ?? false)) {
      const next = [...chunks], at = this.chunkOrder.get(view.chunkId)!;
      next[at] = { ...next[at]!, hasDirectoryEntries, hasDirectoryFields };
      chunks = next;
    }
    if (noteTargets !== shared.noteTargets || bookmarkTargets !== shared.bookmarkTargets || chunks !== shared.chunks) {
      this.stylesDirty = true;
      this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...shared, chunks, ...(noteTargets?{noteTargets}:{}), ...(bookmarkTargets ? { bookmarkTargets } : {}) });
    }
  }
  private updateOutline(chunkId: string, view: WordChunkView): void {
    const previous = this.chunkHeadings.get(chunkId) ?? this.outline.filter(entry => entry.chunkId === chunkId), next = view.headings;
    this.chunkHeadings.set(chunkId, next);
    if (previous.length === next.length && previous.every((entry, i) => entry.nodeId === next[i]!.nodeId && entry.level === next[i]!.level && entry.title === next[i]!.title)) return;
    if (this.dirtySnapshotChunks.has(chunkId)) this.markMetadata(chunkId);
    const order = this.chunkOrder;
    this.outline = [...this.outline.filter(entry => entry.chunkId !== chunkId), ...view.headings].sort((a, b) => (order.get(a.chunkId) ?? 0) - (order.get(b.chunkId) ?? 0));
  }
  private ownBranch(): BranchId {
    return this.options.actorKind === "agent" && this.options.collaborationMode !== "direct_commit" ? `sug:${this.options.agentRunId ?? this.options.actorId}` : "main";
  }
  private markMetadata(chunkId: string): void {
    this.dirtyMetadataChunks.add(chunkId);
    this.stylesDirty = true;
    this.outlineDirty = true;
  }
  /** A deletion can retire an inline source ID without a tree or map op.
   * Inspect it while visible, before deletion or after restoration. */
  private plainSpan({ index, view, projection }: Loaded, { start, length }: ItemSpan): boolean {
    const first = index.locate(start), last = length === 1 ? first : index.locate({ actor: start.actor, seq: start.seq + length - 1 });
    if (!first || first.deleted || !last || last.deleted || last.offset !== first.offset + length - 1) return false;
    if (projection.text.slice(first.offset, last.offset + 1).includes(WORD_V3_OBJECT)) return false;
    for (const node of view.nodes.values()) {
      if (node.from === undefined || node.to === undefined || first.offset < node.from || last.offset >= node.to) continue;
      if (view.headings.some(entry => entry.nodeId === node.nodeId)) return false;
      const origins = (node.properties.origins ?? []) as unknown as readonly WordInlineOrigin[];
      for (const origin of origins) {
        if (!origin.path.some(element => element.attributes["data-node-id"])) continue;
        const range = index.range(origin.start, origin.end);
        if (!range || range.from <= last.offset && range.to > first.offset) return false;
      }
      return true;
    }
    return false;
  }
  private plainTextChange(before: Loaded, after: Loaded, operations?: readonly OpEnvelope[]): boolean {
    if (!operations?.length || this.ownBranch() !== "main") return false;
    for (const op of operations) {
      if (op.branchId !== "main" || op.actorKind === "agent" && op.agentRunId) return false;
      const p = op.payload;
      if (p.kind === "text-insert") {
        if (p.text.includes(WORD_V3_OBJECT) || p.text.includes(WORD_V3_SEPARATOR)) return false;
      } else if (p.kind === "text-delete" || p.kind === "text-restore") {
        const source = p.kind === "text-delete" ? before : after;
        for (const span of p.spans) if (!this.plainSpan(source, span)) return false;
      } else return false;
    }
    return true;
  }
  private async refresh(chunkIds: readonly string[], inspectTables: boolean, inspectDefinitions: boolean,
    changes: ReadonlyMap<string, readonly OpEnvelope[]>, local: boolean): Promise<void> {
    for (const chunkId of chunkIds) if (this.loaded.has(chunkId)) {
      const operations = changes.get(chunkId);
      // A remote main frame can resolve deferred operations or a competing
      // review decision. Its effect need not be limited to the incoming IDs.
      const safe = local || operations?.every(op => op.branchId !== "main");
      for (const chunk of (await this.client.querySemanticSlice({ chunkIds: [chunkId], branchId: this.ownBranch() })).chunks) {
        const before = this.loaded.get(chunkId)!;
        const after = this.cache(chunk, inspectTables, inspectDefinitions, safe ? operations : undefined);
        if (!safe || !this.plainTextChange(before, after, operations)) this.markMetadata(chunkId);
      }
    }
  }
  private async persist(operations: readonly OpEnvelope[]): Promise<ReadonlyMap<string, readonly OpEnvelope[]>> {
    const chunks = new Map<string, OpEnvelope[]>();
    for (const op of operations) {
      this.syncHistory.observe(op);
      const list = chunks.get(op.chunkId) ?? [];
      list.push(op);
      chunks.set(op.chunkId, list);
    }
    // Persist a conservative positive before an introducing/restoring delta.
    // A crash or reopen without flush must never leave a durable false hint
    // in front of a newly persisted table. Text and paragraph-only edits do
    // not write the shared style package or hash any source.
    const promoted = new Set<string>();
    for (const [id, ops] of chunks) if (this.styles.word.chunks[this.chunkOrder.get(id)!]?.mayHaveTables !== true && ops.some(op => this.operationMayIntroduceTable(op))) promoted.add(id);
    // Durable hints cover a reopen before flush. Never persist suggestion
    // values in the main selection pane. A hinted owner is projected first.
    const drawingDeltaChunks = new Set(this.styles.word.drawingDeltaChunks);
    const previousSize = drawingDeltaChunks.size;
    for (const [id, ops] of chunks) if (ops.some(({payload}) =>
      (payload.kind === "map-set" || payload.kind === "map-delete") &&
      (payload.key.startsWith("record:drawings:") || payload.key.startsWith("record:") &&
        payload.kind === "map-set" && (payload.value as { field?: string } | null)?.field === "drawings")))
      drawingDeltaChunks.add(id);
    if (previousSize !== drawingDeltaChunks.size)
      this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, drawingDeltaChunks: [...drawingDeltaChunks] });
    if (promoted.size || previousSize !== drawingDeltaChunks.size) {
      this.stylesDirty = true;
      this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, chunks: this.styles.word.chunks.map(descriptor => promoted.has(descriptor.chunkId) ? { ...descriptor, mayHaveTables: true } : descriptor) });
      await this.store.writeStyles(this.styles.tokens, this.styles.themeCss);
    }
    for (const [id, ops] of chunks)
      await this.store.writeChunkDelta(id, encodeOpLogFrame(ops));
    for (const op of operations) if (op.payload.kind === "suggestion-status")
      for (const id of op.payload.hunkIds) this.pendingOperations.delete(id);
    return chunks;
  }
  private operationMayIntroduceTable(operation: OpEnvelope): boolean {
    const payload = operation.payload;
    if (payload.kind === "tree-create") return payload.nodeKind === "table";
    if (payload.kind === "map-set") return payload.key === "tagName" && typeof payload.value === "string" && payload.value.toLowerCase() === "table"
      || payload.key === "opaque" || payload.key === "embeds" && wordSourceHasTable(payload.value);
    if (payload.kind === "suggestion-status" && payload.status === "accepted") {
      return payload.hunkIds.some(id => {
        const suggestion = this.pendingOperations.get(id);
        return !suggestion || this.operationMayIntroduceTable(suggestion);
      });
    }
    if (payload.kind !== "tree-move" && !(payload.kind === "tree-delete" && !payload.deleted)) return false;
    const loaded = this.loaded.get(operation.chunkId), current = loaded?.view.nodes.get(payload.nodeId);
    if (current) return wordTablePresence(current);
    // Deleted paragraphs retain their typed source properties. This proof
    // keeps ordinary Enter/Redo on the same no-style-write hot path. Unknown
    // cold targets are conservative because they may restore a container.
    const node = loaded?.projection.nodes.find(node => node.nodeId === payload.nodeId), properties = loaded?.projection.properties[payload.nodeId];
    if (node?.nodeKind === "paragraph") return wordSourceHasTable(properties?.embeds) || wordSourceHasTable(properties?.opaque)
      || !!loaded?.projection.nodes.some(child => child.parentId === node.nodeId && !child.deleted);
    return true;
  }
  private async finish(result: KernelApplyResult, broadcast = true): Promise<void> {
    for (const id of result.changedChunkIds) if (this.loaded.has(id)) this.dirtySnapshotChunks.add(id);
    this.observe(result.operations);
    const changes = await this.persist(result.operations);
    const inspectTables = result.operations.some(({ payload }) =>
      payload.kind === "tree-create" || payload.kind === "tree-move" || payload.kind === "tree-delete" ||
      payload.kind === "suggestion-status" || (payload.kind === "map-set" || payload.kind === "map-delete") &&
      (payload.key === "tagName" || payload.key === "opaque" || payload.key === "embeds"));
    const inspectDefinitions = result.operations.some(({ payload }) =>
      payload.kind === "suggestion-status" || (payload.kind === "map-set" || payload.kind === "map-delete") && payload.key.startsWith("record:"));
    await this.refresh(result.changedChunkIds, inspectTables, inspectDefinitions, changes, broadcast);
    // A remote overlay cannot change the main text or any field derived
    // from it. Main frames can also resolve previously deferred operations.
    const overlayOnly = !broadcast && this.ownBranch() === "main" && result.operations.every(op => op.branchId !== "main");
    this.notifyChanges(result.changedChunkIds, overlayOnly);
    if (broadcast && this.connected && result.operations.length)
      this.options.transport?.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: result.operations }));
  }
  private notifyChanges(changedChunkIds: readonly string[], overlayOnly = false): void {
    if (this.derivedChangedChunks.size) overlayOnly = false;
    for (const id of this.derivedChangedChunks) {
      const view = this.loaded.get(id)?.view;
      if (view) this.layoutVersions.invalidate(view);
    }
    if (changedChunkIds.length || this.derivedChangedChunks.size) {
      const ids = Object.freeze([...new Set([...changedChunkIds, ...this.derivedChangedChunks])]); this.derivedChangedChunks.clear();
      for (const [listener, remoteOverlay] of this.changeListeners) (overlayOnly ? remoteOverlay : listener)(ids);
    }
  }
  private async target(target: WordNodeTarget): Promise<{
    chunkId: string;
    node: WordNodeView;
  }> {
    this.ready();
    const nodeId = typeof target === "string" ? target : target.nodeId, chunkId = typeof target === "string" ? wordNodeChunk(this.styles.word, nodeId) ?? [...this.loaded].find(([, c]) => c.view.nodes.has(nodeId))?.[0] : target.chunkId;
    if (!chunkId)
      fail("Unknown Word node identity.");
    await this.ensure(chunkId);
    return { chunkId, node: this.loadedChunk(chunkId).view.nodes.get(nodeId) ?? fail("The Word node is deleted or missing.") };
  }
  private edit<T>(work: (transaction: WordTransaction) => Promise<T>, options: KernelOpOptions & {readonly expectedVersionVector?:Readonly<Record<string,number>>} = {}, permission?: "protection" | "form" | "comment"): Promise<T> {
    const expected=options.expectedVersionVector?{...options.expectedVersionVector}:undefined;
    return this.enqueue(async () => {
      this.ready();
      if(expected){const current=this.syncHistory.vector();if(Object.entries(expected).some(([actor,seq])=>!actor||!Number.isSafeInteger(seq)||seq<0))fail("Invalid Word edit version vector.");if(new Set([...Object.keys(expected),...Object.keys(current)]).size&&[...new Set([...Object.keys(expected),...Object.keys(current)])].some(actor=>(expected[actor]??0)!==(current[actor]??0)))throw new DocumentError("RevisionConflict","Word source changed before the conditional edit.");}
      const protection=this.styles.word.metadata.word?.protection;
      if (protection?.enforcement && permission !== "protection" && (protection.edit === "readOnly" ||
          protection.edit === "forms" && permission !== "form" || protection.edit === "comments" && permission !== "comment"))
        fail("Document protection does not allow this edit.");
      const tx = new WordTransaction(this, options), result = await work(tx);
      for(const chunkId of tx.rerouteChunks)this.routeConnectors(tx,chunkId);
      if (tx.operations.length) {
        if (tx.operations[0]!.branchId !== "main" && tx.operations.length > 1) {
          const chunkId = tx.operations[0]!.chunkId, root = this.root(chunkId);
          tx.op(chunkId, { kind: "map-set", nodeId: root, key: `word-command:${itemKey(tx.operations[0]!.opId)}`, value: tx.operations.map(op => itemKey(op.opId)) });
        }
        await this.finish(await this.client.applyLocalOps(tx.operations));
        this.undoStack.push({ ...(permission ? {permission}:{}), branchId: tx.operations[0]!.branchId, chunks: [...new Set(tx.operations.map(op => op.chunkId))], payloads: tx.inverse });
        this.redoStack.length = 0;
      }
      return result;
    });
  }
  private textRange(node: WordNodeView, from: number, to = from): void {
    if (node.attributes["data-word-native-object"])
      throw new DocumentError("UnsupportedFeature", "Preserved native objects have no editable text representation.");
    const text = node.text ?? "", splitsPair = (at: number): boolean => at > 0 && at < text.length && text.charCodeAt(at - 1) >= 0xd800 && text.charCodeAt(at - 1) <= 0xdbff && text.charCodeAt(at) >= 0xdc00 && text.charCodeAt(at) <= 0xdfff;
    if (splitsPair(from) || splitsPair(to))
      fail("A Word edit cannot split a Unicode surrogate pair.");
    if (node.from === undefined || node.to === undefined || !Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < from || to > (node.text?.length ?? 0))
      fail("Word range is outside its paragraph.");
  }
  private async fragments(target: WordNodeTarget): Promise<{
    chunkId: string;
    node: WordNodeView;
  }[]> {
    let current = await this.target(target);
    const visited = new Set<string>();
    while (current.node.properties.continuationOf) {
      const ref = current.node.properties.continuationOf as unknown as {
        chunkId: string;
        nodeId: string;
      };
      if (visited.has(ref.nodeId))
        fail("A paragraph continuation has a cycle.");
      visited.add(ref.nodeId);
      current = await this.target(ref);
    }
    const parts = [current];
    visited.clear();
    while (current.node.properties.continuationNext) {
      const ref = current.node.properties.continuationNext as unknown as {
        chunkId: string;
        nodeId: string;
      };
      if (visited.has(ref.nodeId))
        fail("A paragraph continuation has a cycle.");
      visited.add(ref.nodeId);
      current = await this.target(ref);
      parts.push(current);
    }
    return parts;
  }
  /** Explicit logical paragraph read may load its continuation; chunk projection stays local. */
  async readParagraph(target: WordNodeTarget): Promise<WordNodeView> {
    const parts = await this.fragments(target), first = parts[0]!.node;
    let offset = 0;
    const runs = parts.flatMap(({ node }) => {
      const result = (node.runs ?? []).map(run => ({ ...run, from: run.from + offset, to: run.to + offset }));
      offset += node.text?.length ?? 0;
      return result;
    });
    return { ...first, text: parts.map(p => p.node.text ?? "").join(""), runs };
  }
  private async textParts(target: WordNodeTarget, from: number, to = from): Promise<{
    chunkId: string;
    node: WordNodeView;
    from: number;
    to: number;
  }[]> {
    const fragments = await this.fragments(target), length = fragments.reduce((n, p) => n + (p.node.text?.length ?? 0), 0);
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < from || to > length)
      fail("Word range is outside its logical paragraph.");
    let offset = 0;
    const result: {
      chunkId: string;
      node: WordNodeView;
      from: number;
      to: number;
    }[] = [];
    for (const part of fragments) {
      const end = offset + (part.node.text?.length ?? 0);
      if (from === to ? from >= offset && from <= end && !result.length : from < end && to > offset) {
        const a = Math.max(0, from - offset), b = Math.min(end - offset, to - offset);
        this.textRange(part.node, a, b);
        result.push({ ...part, from: a, to: b });
      }
      offset = end;
    }
    return result;
  }
  private insertFormatted(tx: WordTransaction, chunkId: string, node: WordNodeView, at: number, text: string, format?: WordFormat, track: boolean|string = this.tracking): void {
    if (!text) return;
    at = Math.min(at, node.from! + wordParagraphContentEnd(node));
    const op = tx.insert(chunkId, at, text);
    if(track){
      const index=this.loadedChunk(chunkId).index,old=(tx.value(chunkId,node.nodeId,"origins")??node.properties.origins??[]) as unknown as readonly WordInlineOrigin[],origins:WordInlineOrigin[]=[];
      let inherited:WordInlineOrigin|undefined;
      for(const origin of old){const range=index.range(origin.start,origin.end);if(!range){origins.push(origin);continue;}if(range.from<at&&range.to>at){origins.push({...origin,end:index.itemAt(at-1)},{...origin,start:index.itemAt(at)});inherited=origin;}else{origins.push(origin);if(range.from<=at&&range.to>=at)inherited=origin;}}
      const wrapper=this.revision(tx,chunkId,"insert",typeof track==="string"?{author:track}:{});origins.push({start:op.opId,end:item(op,text.length-1),path:[...(inherited?.path??[]).filter(p=>!p.attributes["data-word-revision"]),wrapper],...(inherited?.markProfile?{markProfile:inherited.markProfile}:{})});tx.set(chunkId,node.nodeId,"origins",origins);
    }
    if (!format) return;
    const run = node.runs?.find(run => run.from <= at - node.from! && run.to >= at - node.from!);
    format = underlineFormat(authoredShadow(format), { ...run?.sourceMarks, ...run?.marks });
    validateWordFormat(format);
    const defaults = Object.values(format).some(value => value === null) ? this.paragraphDefaults(chunkId, node) : {};
    for (const [key, value] of Object.entries(format)) if (value !== undefined) tx.op(chunkId, { kind: "mark", start: item(op, 0), end: item(op, text.length - 1), key: key as KernelMarkKey, value: value === null ? defaults[key] ?? wordMarkResetValue(key) : value, expand: "after", context: [] });
  }
  getVersionVector():Readonly<Record<string,number>> {this.ready();return Object.freeze({...this.syncHistory.vector()});}
  insertText(target: WordNodeTarget, offset: number, text: string, options: KernelOpOptions & {readonly expectedVersionVector?:Readonly<Record<string,number>>; readonly format?: WordFormat } = {}): Promise<void> {
    return this.edit(async (tx) => {
      const part = (await this.textParts(target, offset))[0]!;
      if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(text))
        fail("Use Word object and paragraph commands for control characters.");
      this.insertFormatted(tx, part.chunkId, part.node, part.node.from! + part.from, text, options.format);
    }, options);
  }
  deleteText(target: WordNodeTarget, from: number, to: number, options: KernelOpOptions &{readonly expectedVersionVector?:Readonly<Record<string,number>>}= {}): Promise<void> {
    return this.edit(async (tx) => {
      for (const part of await this.textParts(target, from, to))
        this.deletePart(tx,part);
    }, options);
  }
  replaceText(target: WordNodeTarget, from: number, to: number, text: string, options: KernelOpOptions & {readonly expectedVersionVector?:Readonly<Record<string,number>>; readonly format?: WordFormat } = {}): Promise<void> {
    return this.edit(async (tx) => {
      const parts = await this.textParts(target, from, to), start = (await this.textParts(target, from))[0]!;
      if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(text))
        fail("Use Word object and paragraph commands for control characters.");
      for (const part of parts)
        this.deletePart(tx,part);
      this.insertFormatted(tx, start.chunkId, start.node, start.node.from! + Math.min(start.from, wordParagraphContentEnd(start.node)), text, options.format);
    }, options);
  }
  /** Validate every range before applying one operation batch and one undo step.
   * Multiple ranges in one logical paragraph must not overlap. */
  replaceTextRanges(ranges: readonly WordTextRangeEdit[], options: KernelOpOptions & {readonly expectedVersionVector?:Readonly<Record<string,number>>; readonly joinParagraphs?: boolean } = {}): Promise<void> {
    return this.edit(async tx => {
      const prepared = [];
      const seen = new Map<string, { from: number; to: number }[]>();
      for (const range of ranges) {
        const text = range.text ?? "";
        if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(text))
          fail("Use Word object and paragraph commands for control characters.");
        const parts = await this.textParts(range.target, range.from, range.to);
        const start = (await this.textParts(range.target, range.from))[0]!;
        for (const part of parts.length ? parts : [start]) {
          const key = JSON.stringify([part.chunkId, part.node.nodeId]), prior = seen.get(key) ?? [];
          if (prior.some(other => part.from < other.to && part.to > other.from || part.from === other.from))
            fail("Batch text ranges must not overlap.");
          prior.push({ from: part.from, to: part.to }); seen.set(key, prior);
        }
        prepared.push({ parts, start, text });
      }
      if (options.joinParagraphs && ranges.length > 1)
        await this.joinParagraphs(tx, ranges.map(range => range.target));
      for (const { parts, start, text } of prepared) {
        for (const part of parts)
          this.deletePart(tx,part);
        if (text) tx.insert(start.chunkId, start.node.from! + Math.min(start.from, wordParagraphContentEnd(start.node)), text);
      }
    }, options);
  }
  /** One clipboard command uses one kernel batch, revision and compensation step. */
  async pasteContent(range: WordClipboardRange, content: WordClipboardContent, options: { readonly mode?: WordPasteMode } = {}): Promise<{ chunkId: string; nodeId: string; offset: number }> {
    validateWordClipboardContent(content);
    const mode = options.mode ?? "keepSource";
    if (!["keepSource", "mergeFormat", "plainText"].includes(mode)) fail("Unknown Word paste mode.");
    if (mode === "plainText") content = { version: 1, blocks: content.blocks.flatMap(block => block.kind === "paragraph" ? [{ kind: "paragraph" as const, runs: [{ text: block.runs.map(wordClipboardRunText).join("") }] }] : block.rows.map(row => ({ kind: "paragraph" as const, runs: [{ text: row.map(cell => cell.paragraphs.map(p => p.runs.map(wordClipboardRunText).join("")).join("\n")).join("\t") }] }))) };
    else {
      const copyParagraph = (p: WordClipboardParagraph): WordClipboardParagraph => ({ ...p, ...(p.comments?{comments:p.comments.map(c=>({...c,...(c.replies?{replies:[...c.replies]}:{})}))}:{}), ...(p.tabs ? { tabs: { defaultInterval: p.tabs.defaultInterval, stops: p.tabs.stops.map(stop => ({...stop})) } } : {}), ...(p.paragraphMark ? { paragraphMark: {...p.paragraphMark} } : {}), ...(p.properties ? { properties: { ...p.properties } } : {}), runs: p.runs.map(run => ({ ...run,
        ...(run.field?{field:{...run.field}}:{}),...(run.note?{note:{...run.note}}:{}),
        ...(run.imagePlacement?{imagePlacement:{geometry:{...run.imagePlacement.geometry},layout:WordDrawingLayoutSchema.parse(run.imagePlacement.layout),...(run.imagePlacement.crop?{crop:{...run.imagePlacement.crop}}:{})}}:{}),
        ...(run.drawing?{drawing:{geometry:{...run.drawing.geometry},layout:WordDrawingLayoutSchema.parse(run.drawing.layout),object:{...run.drawing.object},...(run.drawing.properties?{properties:{...run.drawing.properties}}:{})}}:{}),
        ...(run.marks ? { marks: { ...run.marks } } : {}), ...(run.image ? { image: { ...run.image, ...(run.image.bytes ? { bytes: new Uint8Array(run.image.bytes) } : {}) } } : {}) })) });
      content = { ...content, blocks: content.blocks.map(block => block.kind === "paragraph" ? copyParagraph(block) : { ...block, ...(block.widths ? { widths: [...block.widths] } : {}), rows: block.rows.map(row => row.map(cell => ({ ...cell, paragraphs: cell.paragraphs.map(copyParagraph) }))) }) };
    }
    return this.edit(async tx => {
      const importedStyles = new Map<string,string>();
      if(content.styles?.length && mode === "keepSource") {
        const chunkId=this.definitionChunk();await this.ensure(chunkId);
        const resolver=new SourceStyleResolver([this.styles.themeCss],DEFAULT_DOCUMENT_READ_LIMITS),inputs=new Map(content.styles.map(input=>[input.styleId,input]));
        for (const input of content.styles) {
          const existing = this.styles.word.metadata.word?.styles.find(style => style.styleId === input.styleId), current = existing ? resolver.specifiedClass(existing.cssClass) : {};
          const conflict = existing && (existing.kind !== input.kind || existing.name !== input.name ||
            (["p", "r", "table", "cell", "row"] as const).some(role => {
              const props = existing.components?.[role] ? resolver.specifiedClass(existing.components[role]!) : current;
              return Object.entries(input[role === "p" ? "paragraph" : role === "r" ? "font" : role] ?? {}).some(([key, value]) => value !== null && props[key] !== value);
            }) || (["qFormat", "hidden", "semiHidden", "unhideWhenUsed", "locked"] as const).some(key => Boolean(existing[key]) !== Boolean(input[key])) ||
            existing.rowBandSize !== input.rowBandSize || existing.columnBandSize !== input.columnBandSize);
          importedStyles.set(input.styleId, conflict ? this.newId("style") : input.styleId);
        }
        const alias=(id:string|null|undefined):string|null=>id?(importedStyles.get(id)??(this.styles.word.metadata.word?.styles.some(style=>style.styleId===id)?id:null)):null;
        let working=this.styles;
        const placeholders:WordMetadata["styles"][number][]=content.styles.flatMap(input=>{const id=importedStyles.get(input.styleId)!;return working.word.metadata.word!.styles.some(style=>style.styleId===id)?[]:[{styleId:id,kind:input.kind,cssClass:"word-v3-style-"+id.replace(/[^A-Za-z0-9_-]/g,"_"),...(alias(input.basedOn)?{basedOn:alias(input.basedOn)!}:{})}];});
        working=setWordStyles(working.tokens,working.themeCss,{...working.word,metadata:{...working.word.metadata,word:{...working.word.metadata.word!,styles:[...working.word.metadata.word!.styles,...placeholders]}}});
        const done=new Set<string>(),active=new Set<string>();
        const add=(id:string):void=>{if(done.has(id))return;if(active.has(id))fail("Clipboard style inheritance is cyclic.");active.add(id);const input=inputs.get(id)!;if(input.basedOn&&inputs.has(input.basedOn))add(input.basedOn);const mapped=importedStyles.get(id)!;if(!this.styles.word.metadata.word!.styles.some(style=>style.styleId===mapped)){
          const definition=compileWordStyle(working,{...input,styleId:mapped,basedOn:alias(input.basedOn),nextStyleId:alias(input.nextStyleId),linkedStyleId:alias(input.linkedStyleId),default:false});
          tx.set(chunkId,this.root(chunkId),`record:styleDefinitions:${mapped}`,{field:"styleDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:definition});
          working=setWordStyles(working.tokens,working.themeCss+"\n"+definition.css,{...working.word,metadata:{...working.word.metadata,word:{...working.word.metadata.word!,styles:working.word.metadata.word!.styles.map(style=>style.styleId===mapped?definition.style:style)}}});
        }active.delete(id);done.add(id);};for(const id of inputs.keys())add(id);
      }
      const importedNumbering = new Map<string,string>();
      if (content.numbering?.length && mode === "keepSource") {
        const chunkId = this.definitionChunk(); await this.ensure(chunkId);
        for (const definition of content.numbering) {
          const alias = this.styles.word.metadata.word?.numbering.some(n => n.numberingId === definition.numberingId) ? this.newId("numbering") : definition.numberingId;
          const levels = definition.levels.map(level => {
            const copy = { ...level };
            if (!copy.pictureBulletAssetPath || !this.styles.word.assets[copy.pictureBulletAssetPath]) {
              delete copy.pictureBulletAssetPath; delete copy.pictureBulletWidthPt; delete copy.pictureBulletHeightPt;
            }
            return copy;
          });
          const next = rebindWordNumbering({ ...definition, levels }, alias, (definition as typeof definition & { css?: string }).css ?? this.styles.themeCss);
          importedNumbering.set(definition.numberingId, alias);
          tx.set(chunkId, this.root(chunkId), `record:numberingDefinitions:${alias}`, { field: "numberingDefinitions", versionClock: this.clock + 1, versionActor: this.options.actorId, index: 1000000, value: { ...next, assets: this.numberingAssets(next.levels) } });
        }
      }
      const descriptors = this.styles.word.chunks, order = new Map(descriptors.map((d, i) => [d.chunkId, i]));
      const endpoints = [range.anchor, range.focus];
      for (const point of endpoints) { const { node } = await this.target(point); this.textRange(node, point.offset); }
      const nodes: { chunkId: string; node: WordNodeView }[] = [];
      const a = order.get(range.anchor.chunkId), b = order.get(range.focus.chunkId);
      if (a === undefined || b === undefined) fail("Unknown clipboard range chunk.");
      for (let i = Math.min(a, b); i <= Math.max(a, b); i++) {
        const chunkId = descriptors[i]!.chunkId; await this.ensure(chunkId);
        const visit = (node: WordNodeView): void => { if (node.text !== undefined) nodes.push({ chunkId, node }); else node.children.forEach(visit); };
        this.loadedChunk(chunkId).view.blocks.forEach(visit);
      }
      const ai = nodes.findIndex(n => n.chunkId === range.anchor.chunkId && n.node.nodeId === range.anchor.nodeId), bi = nodes.findIndex(n => n.chunkId === range.focus.chunkId && n.node.nodeId === range.focus.nodeId);
      if (ai < 0 || bi < 0) fail("Clipboard range endpoints must be paragraphs.");
      const reversed = ai > bi || ai === bi && range.anchor.offset > range.focus.offset, start = reversed ? range.focus : range.anchor, end = reversed ? range.anchor : range.focus;
      const parts = nodes.slice(Math.min(ai, bi), Math.max(ai, bi) + 1), first = parts[0]!, last = parts[parts.length - 1]!, chunkId = first.chunkId, node = first.node, loaded = this.loadedChunk(chunkId);
      // Local assets carry no authority by themselves. Check every reference before storing bytes or allocating any operation.
      const paragraphs = content.blocks.flatMap(block => block.kind === "paragraph" ? [block] : block.rows.flatMap(row => row.flatMap(cell => cell.paragraphs)));
      for (const paragraph of paragraphs) for (const run of paragraph.runs) if (run.image && !run.image.bytes) {
        if (this.styles.word.assets[run.image.path!]?.sha256 !== run.image.sha256) fail("Clipboard asset reference is not authorized by this document.");
      }
      for (const paragraph of paragraphs) for (const run of paragraph.runs) if (run.image?.bytes) validateAssetFormat({ path: "assets/pending", mimeType: run.image.mimeType, sha256: "" }, run.image.bytes);
      if(paragraphs.some(p=>p.runs.some(run=>run.note)))await this.ensure(this.definitionChunk());
      const images = new Map<WordClipboardRun, { source: WordSourceElement; sha256: string; mimeType: string; byteLength: number }>();
      const assets = { ...this.styles.word.assets }, assetIndex = { ...this.manifest.assetIndex }, addedAssets: Record<string, { mimeType: string; byteLength: number }> = {};
      let assetsChanged = false;
      if (mode !== "plainText") for (const paragraph of paragraphs) for (const run of paragraph.runs) if (run.image) {
        const image = run.image; let ref = image.path ? assets[image.path] : undefined;
        if (image.bytes) {
          const stored = await this.store.putAsset(image.bytes, image.mimeType), ext = ({ "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/webp": "webp", "image/svg+xml": "svg" } as Record<string, string>)[image.mimeType]!;
          const path = `assets/${stored.sha256}.${ext}`; ref = { ...stored, mimeType: image.mimeType, path }; assets[path] = ref;
          assetIndex[stored.sha256] = addedAssets[stored.sha256] = { mimeType: image.mimeType, byteLength: stored.byteLength }; assetsChanged = true;
        }
        images.set(run, { source: this.imageDrawing(tx,chunkId,{ kind: "element", tagName: "img", attributes: { "data-node-id": this.newId("image"), src: ref!.path, width: String(image.width), height: String(image.height), alt: cleanWordClipboardText(image.alt ?? "") }, children: [] },run.imagePlacement), sha256: ref!.sha256, mimeType: ref!.mimeType, byteLength: ref!.byteLength });
      }
      const blocks = content.blocks;
      const defaults = mode === "mergeFormat" ? this.paragraphDefaults(chunkId, node) : {};
      const inline = (p: WordClipboardParagraph, includeMark = true): string => p.runs.map(clipboardSource).join("") + (includeMark && mode === "keepSource" && p.paragraphMark ? WORD_V3_OBJECT : "");
      const applyRuns = (id: string, p: WordClipboardParagraph, op: OpEnvelope, base: number, isolateCut: boolean, includeMark = true): void => {
        const origins = [...((tx.value(chunkId, id, "origins") ?? []) as unknown as WordInlineOrigin[])];
        let offset = base; const embeds = [...((tx.value(chunkId, id, "embeds") ?? []) as unknown as WordEmbed[])];
        for (const run of p.runs) {
          const text = clipboardSource(run), from = offset; offset += text.length;
          if (mode === "keepSource" && text.length) {
            let path: readonly WordSourceElement[] = [];
            if (run.styleId) {
              const mapped = importedStyles.get(run.styleId) ?? run.styleId, style = this.styles.word.metadata.word?.styles.find(style => style.styleId === mapped) ?? content.styles?.find(style => style.styleId === run.styleId);
              if (!style || style.kind !== "character") fail("Unknown clipboard character style.");
              const cssClass = "cssClass" in style ? style.cssClass : "word-v3-style-" + mapped.replace(/[^A-Za-z0-9_-]/g,"_");
              path = [{kind:"element",tagName:"span",attributes:{"data-node-id":this.newId("style-run"),"data-word-style":mapped,class:cssClass},children:[]}];
            }
            // Explicit clipboard runs also own unstyled ranges. Native typing
            // and the merge/plain modes retain their destination inheritance.
            origins.unshift({ start:item(op,from), end:item(op,offset-1), path });
          }
          if(run.field){
            const field=this.fieldEmbed(tx,chunkId,item(op,from),run.field.instruction,run.field.result);
            embeds.push(field);
          }else if(run.note){
            const story=this.noteStory(tx,run.note.kind,run.note.text);
            embeds.push(this.addNoteReference(tx,chunkId,item(op,from),run.note.kind,story.noteId,run.note.customMark));
          }else if(run.drawing){
            const {geometry,layout,object,properties}=run.drawing;
            const nodeId=this.newId("drawing"),textStoryId=object.text===undefined?undefined:this.createDrawingStory(tx,chunkId,object.text);
            const value=WordDrawingSchema.parse({nodeId,geometry,layout,kind:object.kind,...(object.kind==="shape"?{preset:object.preset}:{}),...(textStoryId?{textStoryId}:{})});
            const style=Object.entries(properties??{}).map(([key,item])=>key+":"+item).join(";");
            tx.set(chunkId,this.root(chunkId),"record:drawings:"+nodeId,{field:"drawings",index:1000000+this.serial,value});
            embeds.push({itemId:item(op,from),kind:"drawing",path:[],source:{kind:"element",tagName:"span",
              attributes:{"data-node-id":nodeId,"data-word-drawing":object.kind,...(style?{style}:{})},children:[{kind:"text",text:WORD_V3_OBJECT}]}});
          }
          const asset = images.get(run); if (asset) embeds.push({ itemId: item(op, from), kind: "img", path: [], ...asset });
          const marks = mode === "plainText" ? {} : mode === "mergeFormat" ? { ...defaults, ...Object.fromEntries(Object.entries(run.marks??{}).filter(([key])=>!["ascii","hAnsi","eastAsia","cs","fontSize","csFontSize","color","background","runShading"].includes(key))) } : run.marks ?? {};
          if (isolateCut && text.length && mode !== "plainText") {
            for (const key of cutActiveMarks) {
              if (Object.prototype.hasOwnProperty.call(run.marks ?? {}, key)) continue;
              if (mode === "mergeFormat" && (key !== "hyperlink" && key !== "revision" || Object.prototype.hasOwnProperty.call(defaults, key))) continue;
              tx.op(chunkId, { kind: "mark", start: item(op, from), end: item(op, offset - 1), key, value: null, expand: "none", context: [] });
            }
            if (cutInOriginLink && !run.marks?.hyperlink) tx.op(chunkId, { kind: "mark", start: item(op, from), end: item(op, offset - 1), key: "hyperlink", value: { wordReset: true }, expand: "none", context: [] });
          }
          if (text.length) for (const [key, value] of Object.entries(marks)) if (value !== undefined && value !== null) tx.op(chunkId, { kind: "mark", start: item(op, from), end: item(op, offset - 1), key: key as KernelMarkKey, value, expand: "none", context: [] });
        }
        if(p.comments?.length){
          const text=inline(p,false);
          for(const comment of p.comments){
            const start=item(op,base+comment.from),end=item(op,base+comment.to-1);
            const anchor:ItemRangeAnchor={kind:"item-range",chunkId,start,end,bias:"after",quoteFallback:text.slice(comment.from,comment.to),originalSpans:[{start,length:comment.to-comment.from}]};
            const add=(body:string,replyTo?:string)=>{
              const annotationId=this.newId("comment");
              tx.set(chunkId,"annotation:"+annotationId,"annotation",{annotationId,chunkId,body,anchor,status:comment.resolved?"resolved":"open",...(replyTo?{replyTo}:{})});
              return annotationId;
            };
            const root=add(comment.body);for(const reply of comment.replies??[])add(reply,root);
          }
        }
        if (includeMark && mode === "keepSource" && p.paragraphMark) embeds.push({ itemId: item(op,offset), kind:"paragraph-mark", path:[], source:{kind:"element",tagName:"span",attributes:{"data-node-id":this.newId("mark"),"data-word-paragraph-mark":"true",style:Object.entries(p.paragraphMark).map(([key,value])=>key+":"+value).join(";")},children:[]} });
        if (origins.length) tx.set(chunkId,id,"origins",origins);
        tx.set(chunkId, id, "embeds", embeds);
      };
      const applyParagraph = (id: string, p: WordClipboardParagraph): void => {
        if (mode !== "keepSource") return;
        if (p.tabs) tx.set(chunkId,this.root(chunkId),`record:tabs:${id}`,{field:"tabs",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:{paragraphNodeId:id,...p.tabs}});
        if (p.styleId) {
          const mapped=importedStyles.get(p.styleId)??p.styleId;const style = (mapped!==p.styleId?undefined:this.styles.word.metadata.word?.styles.find(style => style.styleId === p.styleId)) ?? content.styles?.find(style=>style.styleId===p.styleId);
          if (style) { tx.set(chunkId, id, "attr:data-word-style", importedStyles.get(p.styleId)??p.styleId); tx.set(chunkId, id, "attr:class", "cssClass" in style ? style.cssClass : "word-v3-style-"+(importedStyles.get(p.styleId)??p.styleId)); const nextTag = style.outlineLevel != null && style.outlineLevel < 6 ? `h${style.outlineLevel + 1}` : "p"; if (tx.value(chunkId, id, "tagName") !== nextTag) tx.set(chunkId, id, "tagName", nextTag); if(style.outlineLevel!=null)tx.set(chunkId,id,"attr:data-word-outline-level",String(style.outlineLevel));else tx.removeKey(chunkId,id,"attr:data-word-outline-level"); }
        }
        for (const [key, val] of Object.entries(p.properties ?? {})) tx.set(chunkId, id, `css:${key}`, val);
        if (p.numberingId) {
          if (this.styles.word.metadata.word?.numbering.some(n => n.numberingId === p.numberingId) || importedNumbering.has(p.numberingId)) { tx.set(chunkId, id, "attr:data-word-numbering", importedNumbering.get(p.numberingId)??p.numberingId); tx.set(chunkId, id, "attr:data-word-level", String(p.level ?? 0)); }
          else tx.set(chunkId, id, "css:margin-left", `${18 * ((p.level ?? 0) + 1)}pt`);
        }
      };
      // Merge only actual adjacent siblings; selections crossing cells/sections keep their structural owners.
      const source = loaded.projection.nodes.find(n => n.nodeId === node.nodeId)!, sameParent = parts.every(part => part.chunkId === chunkId && loaded.projection.nodes.find(n => n.nodeId === part.node.nodeId)!.parentId === source.parentId);
      if (sameParent && parts.length > 1) await this.joinParagraphs(tx, parts.map(part => ({ chunkId, nodeId: part.node.nodeId })));
      for (let i = 0; i < parts.length; i++) { const part = parts[i]!, from = i === 0 ? start.offset : 0, to = i === parts.length - 1 ? end.offset : part.node.text!.length; this.textRange(part.node, from, to); protectInlineBoundaries(part.node,from,to); const index = this.loadedChunk(part.chunkId).index;
        tx.delete(part.chunkId, index.spans(part.node.from! + from, part.node.from! + to));
        if (!sameParent && i > 0) {
          const embeds = (tx.value(part.chunkId, part.node.nodeId, "embeds") ?? []) as unknown as WordEmbed[];
          const kept = embeds.filter(embed => { const offset = index.locate(embed.itemId)?.offset; return offset === undefined || offset < part.node.from! + from || offset >= part.node.from! + to; });
          if (kept.length !== embeds.length) tx.set(part.chunkId, part.node.nodeId, "embeds", kept);
        }
      }
      const currentRange = tx.value(chunkId, node.nodeId, "textRange") as unknown as WordNodeView["textRange"], origins = (tx.value(chunkId, node.nodeId, "origins") ?? []) as unknown as WordInlineOrigin[], embeds = (tx.value(chunkId, node.nodeId, "embeds") ?? []) as unknown as WordEmbed[];
      const cut = node.from! + start.offset, siblings = loaded.projection.nodes.filter(n => n.parentId === source.parentId && !n.deleted).sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.nodeId.localeCompare(b.nodeId)), nextPos = siblings[siblings.findIndex(n => n.nodeId === node.nodeId) + 1]?.position;
      const cutActiveMarks = new Set<KernelMarkKey>(loaded.projection.marks.filter(mark => mark.from < cut && mark.to >= cut).map(mark => mark.key));
      const cutInOriginLink = origins.some(origin => origin.path.some(path => path.tagName === "a") && (loaded.index.locate(origin.start)?.offset ?? Infinity) < cut && (loaded.index.locate(origin.end)?.offset ?? -1) >= cut);
      let prevPos = source.position, cursor = { chunkId, nodeId: node.nodeId, offset: start.offset }, currentId = node.nodeId;
      // All new paragraph boundaries and text share a single insertion stream. The final paragraph keeps the existing suffix and its item identities.
      const flow: (WordClipboardParagraph | { readonly kind: "table-marker"; readonly table: Extract<WordClipboardContent["blocks"][number], { kind: "table" }> })[] = [];
      for (let i = 0; i < blocks.length; i++) { const block = blocks[i]!; if (block.kind === "paragraph") flow.push(block); else { if (!flow.length) flow.push({ kind: "paragraph", runs: [] }); flow.push({ kind: "table-marker", table: block }); if (blocks[i + 1]?.kind !== "paragraph") flow.push({ kind: "paragraph", runs: [] }); } }
      if (!flow.length) flow.push({ kind: "paragraph", runs: [] });
      const paragraphFlow = flow.filter((p): p is WordClipboardParagraph => p.kind === "paragraph");
      const suffixAt = sameParent ? last.node.from! + end.offset : node.from! + (parts.length === 1 ? end.offset : node.text!.length);
      const leftOrigins = origins.filter(o => (loaded.index.locate(o.start)?.offset ?? Infinity) < cut), rightOrigins = origins.filter(o => (loaded.index.locate(o.end)?.offset ?? -1) >= suffixAt);
      const leftEmbeds = embeds.filter(e => (loaded.index.locate(e.itemId)?.offset ?? Infinity) < cut), rightEmbeds = embeds.filter(e => (loaded.index.locate(e.itemId)?.offset ?? -1) >= suffixAt);
      const rightHasParagraphMark = rightEmbeds.some(embed => embed.kind === "paragraph-mark");
      const includeMark = (final: boolean): boolean => !final || end.offset >= wordParagraphContentEnd(last.node) && !rightHasParagraphMark;
      const text = paragraphFlow.map((entry, index) => inline(entry, includeMark(index === paragraphFlow.length - 1))).join(WORD_V3_SEPARATOR + WORD_V3_SEPARATOR), op = text ? tx.insert(chunkId, cut, text) : undefined;
      const leftPathIds = new Set(leftOrigins.flatMap(origin => origin.path.map(p => p.attributes["data-node-id"])).filter(Boolean)), aliases = new Map<string, string>();
      const reidentify = (path: readonly WordSourceElement[]): readonly WordSourceElement[] => path.map(source => {
        const id = source.attributes["data-node-id"]; if (!id || !leftPathIds.has(id)) return source;
        let alias = aliases.get(id); if (!alias) { alias = this.newId("inline"); aliases.set(id, alias); }
        return { ...source, attributes: { ...source.attributes, "data-node-id": alias } };
      });
      const suffixOrigins = paragraphFlow.length > 1 ? rightOrigins.map(origin => ({ ...origin, path: reidentify(origin.path) })) : rightOrigins;
      if (paragraphFlow.length === 1) tx.set(chunkId, node.nodeId, "embeds", [...leftEmbeds, ...rightEmbeds]);
      let offset = 0, pi = 0;
      for (const entry of flow) {
        if (entry.kind === "table-marker") {
          const table = entry.table, tableId = this.newId("table"); prevPos = this.between(prevPos, nextPos); tx.create(chunkId, tableId, source.parentId, prevPos, "table", "table");
          if(mode==="keepSource"){for(const[key,value]of Object.entries(table.properties??{}))tx.set(chunkId,tableId,"css:"+key,value);if(table.styleId){const id=importedStyles.get(table.styleId)??table.styleId,style=this.styles.word.metadata.word?.styles.find(s=>s.styleId===id);tx.set(chunkId,tableId,"attr:data-word-style",id);tx.set(chunkId,tableId,"attr:class",style?.cssClass??"word-v3-style-"+id);}}
          const columns = Math.max(...table.rows.map(row => row.reduce((sum, cell) => sum + (cell.colspan ?? 1), 0))); tx.set(chunkId, tableId, "grid", table.widths ?? Array(columns).fill(72));
          for (let r = 0; r < table.rows.length; r++) {
            const row = this.newId("row"); tx.create(chunkId, row, tableId, String(r).padStart(8, "0"), "row", "tr");
            for (let c = 0; c < table.rows[r]!.length; c++) {
              const cell = table.rows[r]![c]!, cellId = this.newId("cell"); tx.create(chunkId, cellId, row, String(c).padStart(8, "0"), "cell", "td");
              if(mode==="keepSource")for(const[key,value]of Object.entries(cell.properties??{}))tx.set(chunkId,cellId,"css:"+key,value);
              if (cell.colspan) tx.set(chunkId, cellId, "attr:colspan", String(cell.colspan)); if (cell.rowspan) tx.set(chunkId, cellId, "attr:rowspan", String(cell.rowspan));
              const cellText = cell.paragraphs.map(paragraph => inline(paragraph)).join(WORD_V3_SEPARATOR + WORD_V3_SEPARATOR), cellOp = tx.insert(chunkId, loaded.index.length, WORD_V3_SEPARATOR + cellText + WORD_V3_SEPARATOR); let cellOffset = 1;
              for (let p = 0; p < cell.paragraphs.length; p++) {
                const paragraph = cell.paragraphs[p]!, id = this.newId("p"), length = inline(paragraph).length; tx.create(chunkId, id, cellId, String(p).padStart(8, "0"), "paragraph", "p"); tx.set(chunkId, id, "textRange", { start: item(cellOp, cellOffset - 1), end: item(cellOp, cellOffset + length) }); tx.set(chunkId, id, "origins", []); tx.set(chunkId, id, "embeds", []); applyRuns(id, paragraph, cellOp, cellOffset, false); applyParagraph(id, paragraph); cellOffset += length + 2;
              }
            }
          }
          continue;
        }
        const final = pi === paragraphFlow.length - 1, include = includeMark(final), length = inline(entry, include).length;
        if (pi) { currentId = this.newId("p"); prevPos = this.between(prevPos, nextPos); tx.create(chunkId, currentId, source.parentId, prevPos, "paragraph", "p"); for (const [key, value] of Object.entries(node.properties)) if (key.startsWith("attr:") || key.startsWith("css:")) tx.set(chunkId, currentId, key, value); }
        if (paragraphFlow.length > 1) {
          tx.set(chunkId, currentId, "textRange", { start: pi ? item(op!, offset - 1) : currentRange!.start, end: final ? currentRange!.end : item(op!, offset + length) });
          tx.set(chunkId, currentId, "origins", pi ? final ? suffixOrigins : [] : leftOrigins); tx.set(chunkId, currentId, "embeds", pi ? final ? rightEmbeds : [] : leftEmbeds);
        }
        if (op) applyRuns(currentId, entry, op, offset, true, include);
        if (final && !include && end.offset >= wordParagraphContentEnd(last.node) && mode === "keepSource" && entry.paragraphMark && rightHasParagraphMark) {
          const currentEmbeds = (tx.value(chunkId, currentId, "embeds") ?? []) as unknown as WordEmbed[];
          tx.set(chunkId, currentId, "embeds", currentEmbeds.map(embed => embed.kind === "paragraph-mark" ? { ...embed, source: { ...embed.source, attributes: { ...embed.source.attributes, style: Object.entries(entry.paragraphMark!).map(([key, value]) => key + ":" + value).join(";") } } } : embed));
        } if (pi > 0 || start.offset === 0) applyParagraph(currentId, entry);
        cursor = { chunkId, nodeId: currentId, offset: (pi ? 0 : start.offset) + length }; offset += length + 2; pi++;
      }
      if (assetsChanged) {
        this.stylesDirty = true;
        this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, assets }); this.manifest = { ...this.manifest, assetIndex };
        if (!this.store.managesAssetIndex) {
          const indexed = decodeChunkManifest(await this.store.readManifest()), missing = Object.entries(addedAssets).filter(([sha]) => !Object.prototype.hasOwnProperty.call(indexed.assetIndex, sha));
          if (missing.length) await this.store.writeManifest(encodeChunkManifest({ ...indexed, assetIndex: { ...indexed.assetIndex, ...Object.fromEntries(missing) } }));
        }
      }
      return cursor;
    });
  }
  private paragraphDefaults(chunkId: string, node: WordNodeView, resetParagraph = false): Readonly<Record<string, KernelValue>> {
    if (!this.formattingResolver || this.formattingResolver.theme !== this.styles.themeCss) {
      const defaults = new SourceStyleResolver([this.styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS), base = defaults.get({ tag: "span", attrs: { class: this.styles.word.metadata.word?.defaultRunCssClass ?? "" }, parent: undefined }), initial: Record<string, string> = {};
      for (const [key, value] of Object.entries(base))
        if (key.startsWith("--word-font-") || ["color", "font-family", "font-size", "font-weight", "font-style", "text-decoration-line"].includes(key))
          initial[key] = value;
      this.formattingResolver = { theme: this.styles.themeCss, resolver: new SourceStyleResolver([this.styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS, new Set(), { initial }) };
    }
    const loaded = this.loadedChunk(chunkId), root = this.root(chunkId), ancestry = (loaded.projection.properties[root]?.styleAncestry ?? []) as unknown as WordSourceElement[];
    let parent: SourceStyleNode | undefined;
    for (const source of ancestry)
      parent = { tag: source.tagName, attrs: source.attributes, parent };
    const chain: WordNodeView[] = [];
    let current: WordNodeView | undefined = node;
    while (current && current.kind !== "section-slice") {
      chain.unshift(current);
      const id = loaded.projection.nodes.find(n => n.nodeId === current!.nodeId)?.parentId;
      current = id ? loaded.view.nodes.get(id) : undefined;
    }
    for (const current of chain) { const attrs={...current.attributes};if(resetParagraph&&current.nodeId===node.nodeId)delete attrs.style; parent = { tag: current.tagName, attrs, parent }; }
    const style = this.styles.word.metadata.word?.styles.find(s => s.styleId === node.attributes["data-word-style"]), css = this.formattingResolver.resolver.get({ tag: "span", attrs: { class: [style?.runCssClass, style?.components?.r].filter(Boolean).join(" ") }, parent }), family = css["font-family"] ?? "serif";
    return { ...wordCssMarks(css), bold: /bold|^[6-9]00$/.test(css["font-weight"] ?? ""), italic: css["font-style"] === "italic", underline: (css["text-decoration-line"] ?? "").includes("underline"), strike: (css["text-decoration-line"] ?? "").includes("line-through"), background: css["background-color"] ?? "transparent", color: css.color ?? "#000000", fontSize: css["font-size"] ?? "12pt", ...Object.fromEntries(["ascii", "hAnsi", "eastAsia", "cs"].map(role => [role, css[`--word-font-${role}`] ?? family])) };
  }
  formatText(target: WordNodeTarget, from: number, to: number, format: WordFormat | "clear", options: KernelOpOptions = {}): Promise<void> {
    return this.formatTextRanges([{ target, from, to }], format, options);
  }
  private markFormatted(tx: WordTransaction, part: { chunkId: string; node: WordNodeView; from: number; to: number }, values: WordFormat): void {
    const defaults = Object.values(values).some(value => value === null) ? this.paragraphDefaults(part.chunkId, part.node) : {};
    const ranges = values.underline === true && values.underlineStyle === undefined ? (part.node.runs ?? []).map(run => ({ from: Math.max(part.from, run.from), to: Math.min(part.to, run.to), values: underlineFormat(values, { ...run.sourceMarks, ...run.marks }) })) : [{ from: part.from, to: part.to, values: underlineFormat(values) }];
    for (const range of ranges) if (range.to > range.from) for (const [key, value] of Object.entries(range.values)) if (value !== undefined) tx.mark(part.chunkId, part.node.from! + range.from, part.node.from! + range.to, key as KernelMarkKey, value === null ? defaults[key] ?? wordMarkResetValue(key) : value);
  }
  /** A cross-paragraph format command commits and compensates as one operation. */
  formatTextRanges(ranges: readonly Pick<WordTextRangeEdit, "target" | "from" | "to">[], format: WordFormat | "clear", options: KernelOpOptions = {}): Promise<void> {
    return this.edit(async tx => {
      const values = format === "clear" ? Object.fromEntries(wordStage3MarkKeys.map(key => [key, null])) : format;
      if (values.strike !== undefined && values.strike !== null && typeof values.strike !== "boolean") fail("Invalid strike mark.");
      if (values.background !== undefined && values.background !== null && (typeof values.background !== "string" || !isValidCssPropertyValue("background-color", values.background) || /[;{}!]|var\(/i.test(values.background))) fail("Invalid highlight color.");
      validateWordFormat(values);
      const normalized: WordFormat = { ...authoredShadow(values), ...(values.dstrike === true ? { strike: false } : {}), ...(values.strike === true ? { dstrike: false } : {}), ...(values.fontVariant === "small-caps" ? { textTransform: "none" } : {}), ...(values.textTransform === "uppercase" ? { fontVariant: "normal" } : {}) };
      const parts = [];
      for (const range of ranges) parts.push(...await this.textParts(range.target, range.from, range.to));
      for (const part of parts) {
        if (this.tracking && part.to > part.from) {
          const run = part.node.runs?.find(run => run.from <= part.from && run.to > part.from);
          const current = { ...run?.sourceMarks, ...run?.marks };
          const keys = new Set(Object.keys(underlineFormat(normalized, current)));
          // A run revision owns only these overrides. An absent mark still
          // needs a before value when first applying e.g. bold to plain text.
          const defaults = this.paragraphDefaults(part.chunkId, part.node);
          if (keys.has("underline")) keys.add("underlineStyle");
          if (keys.has("strike") || keys.has("dstrike")) { keys.add("strike"); keys.add("dstrike"); }
          const prior: Record<string, KernelValue> = {};
          for (const key of keys) prior[key] = current[key] ?? defaults[key] ?? null;
          if (keys.has("underline") && !prior.underlineStyle) prior.underlineStyle = prior.underline ? "single" : "none";
          const properties = Object.fromEntries(wordMarkCssEntries(prior));
          if (!keys.has("underline") && !keys.has("strike")) {
            delete properties["text-decoration-line"];
            delete properties["--office-font-decoration-reset"];
          }
          this.wrapOrigin(tx, part, this.revision(tx, part.chunkId, "format", { property: "run", before: { properties } }));
        }
        this.markFormatted(tx, part, normalized);
      }
    }, options);
  }
  private newId(kind: string): string {
    return `w-${kind}-${this.options.actorId.replace(/[^A-Za-z0-9]/g, char => `_${char.charCodeAt(0).toString(16)}_`)}-${this.sequence + 1}-${++this.serial}`;
  }
  private positionAfter(chunkId: string, nodeId: string): string {
    const nodes = this.loadedChunk(chunkId).projection.nodes, node = nodes.find(n => n.nodeId === nodeId)!, siblings = nodes.filter(n => n.parentId === node.parentId && !n.deleted).sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.nodeId.localeCompare(b.nodeId)), at = siblings.findIndex(n => n.nodeId === nodeId);
    return this.between(node.position, siblings[at + 1]?.position);
  }
  private between(left: string | undefined, right: string | undefined): string {
    if (left !== undefined && right !== undefined && left >= right) fail("Word positions must be strictly ordered.");
    let prefix = "", i = 0;
    // Generated keys use printable ASCII and never end in the minimum digit.
    // Adjacent digits carry the lower prefix and open the remaining upper bound.
    while (true) {
      if (right !== undefined && i >= right.length) fail("There is no printable position inside these legacy bounds.");
      const a = left && i < left.length ? left.charCodeAt(i) : 33, b = right === undefined ? 127 : right.charCodeAt(i);
      if (a > b) fail("There is no printable position inside these legacy bounds.");
      if (a + 1 < b) return prefix + String.fromCharCode(Math.floor((a + b) / 2));
      prefix += String.fromCharCode(a);
      if (a < b) right = undefined;
      i++;
    }
  }

  splitParagraph(target: WordNodeTarget, offset: number): Promise<string> {
    return this.edit(tx => this.splitParagraphIn(tx, target, offset));
  }
  private async splitParagraphIn(tx: WordTransaction, target: WordNodeTarget, offset: number): Promise<string> {
      const part = (await this.textParts(target, offset))[0]!, { chunkId, node } = part;
      offset = part.from;
      this.textRange(node, offset);
      const loaded = this.loadedChunk(chunkId), source = loaded.projection.nodes.find(n => n.nodeId === node.nodeId)!, nodeId = this.newId("p"), cut = node.from! + offset, op = tx.insert(chunkId, cut, WORD_V3_SEPARATOR + WORD_V3_SEPARATOR);
      tx.create(chunkId, nodeId, source.parentId, this.positionAfter(chunkId, node.nodeId), "paragraph", "p");
      for (const [key, value] of Object.entries(node.properties))
        if (key.startsWith("attr:") || key.startsWith("css:"))
          tx.set(chunkId, nodeId, key, value);
      tx.set(chunkId, node.nodeId, "textRange", { start: node.textRange!.start, end: item(op, 0) });
      tx.set(chunkId, nodeId, "textRange", { start: item(op, 1), end: node.textRange!.end });
      const origins = (node.properties.origins ?? []) as unknown as WordInlineOrigin[], left: WordInlineOrigin[] = [], right: WordInlineOrigin[] = [];
      for (const origin of origins) {
        const range = loaded.index.range(origin.start, origin.end);
        if (!range)
          continue;
        const a = Math.max(node.from!, range.from), b = Math.min(node.to!, range.to);
        if (a < Math.min(cut, b))
          left.push({ ...origin, start: loaded.index.itemAt(a), end: loaded.index.itemAt(Math.min(cut, b) - 1) });
        if (Math.max(cut, a) < b)
          right.push({ ...origin, start: loaded.index.itemAt(Math.max(cut, a)), end: loaded.index.itemAt(b - 1) });
      }
      const embeds = (node.properties.embeds ?? []) as unknown as WordEmbed[], leftEmbeds = embeds.filter(embed => (loaded.index.locate(embed.itemId)?.offset ?? Infinity) < cut), rightEmbeds = embeds.filter(embed => (loaded.index.locate(embed.itemId)?.offset ?? -1) >= cut);
      const leftIds = new Set([...left.flatMap(o => o.path), ...leftEmbeds.flatMap(e => e.path)].map(p => p.attributes["data-node-id"]).filter(Boolean)), aliases = new Map<string, string>();
      const reidentify = (path: readonly WordSourceElement[]): readonly WordSourceElement[] => path.map(p => {
        const id = p.attributes["data-node-id"];
        if (!id || !leftIds.has(id))
          return p;
        let alias = aliases.get(id);
        if (!alias) {
          alias = this.newId("inline");
          aliases.set(id, alias);
        }
        return { ...p, attributes: { ...p.attributes, "data-node-id": alias } };
      });
      tx.set(chunkId, node.nodeId, "origins", left);
      tx.set(chunkId, nodeId, "origins", right.map(origin => ({ ...origin, path: reidentify(origin.path) })));
      tx.set(chunkId, node.nodeId, "embeds", leftEmbeds);
      tx.set(chunkId, nodeId, "embeds", rightEmbeds.map(embed => ({ ...embed, path: reidentify(embed.path) })));
      const root = this.root(chunkId);
      for (const [key, value] of Object.entries(loaded.projection.properties[root] ?? {}))
        if (key.startsWith("record:")) {
          const record = value as unknown as {
            field: string;
            index: number;
            value: Record<string, KernelValue>;
          }, original = record.value.nodeId;
          if (typeof original !== "string" || !aliases.has(original))
            continue;
          const alias = aliases.get(original)!, next: Record<string, KernelValue> = { ...record.value, nodeId: alias };
          if (record.field === "nativeFragments" && typeof next.nativeId === "string") {
            const originalNativeId = next.nativeId;
            next.nativeId = this.newId("native");
            if (next.fragmentFormat === "json")
              next.fragmentKey ??= originalNativeId;
            const ref = loaded.projection.properties[original]?.[`nativeResidual:${originalNativeId}`];
            if (ref && typeof ref === "object" && !Array.isArray(ref))
              tx.set(chunkId, alias, `nativeResidual:${next.nativeId}`, { ...ref, nativeId: next.nativeId });
          }
          if (record.field === "revisions") {
            const groupId = record.value.groupId ?? record.value.revisionId ?? original;
            next.revisionId = this.newId("revision");
            next.groupId = groupId;
            tx.set(chunkId, root, key, { ...record, value: { ...record.value, groupId } });
          }
          tx.set(chunkId, root, `record:${record.field}:${alias}:${record.index}`, { ...record, index: 1000000 + this.serial, value: next });
        }
      if (node.properties.continuationNext) {
        const next = node.properties.continuationNext as unknown as {
          chunkId: string;
          nodeId: string;
        };
        await this.ensure(next.chunkId);
        tx.set(chunkId, nodeId, "continuationNext", next);
        tx.removeKey(chunkId, node.nodeId, "continuationNext");
        tx.set(next.chunkId, next.nodeId, "continuationOf", { chunkId, nodeId });
      }
      return nodeId;
  }
  sectionAt(chunkId: string, nodeId: string): DeepReadonly<DocumentSection> {
    const view = this.getChunk(chunkId);
    const initial = this.styles.word.chunks[this.chunkOrder.get(chunkId)!]?.sectionIndex ?? 0;
    const index = view ? sectionIndexAt(this.styles.word, view, nodeId, initial) : initial;
    return this.styles.word.metadata.sections[index]!;
  }
  insertSectionBreak(target: WordNodeTarget, offset: number, kind: "continuous" | "nextPage" | "evenPage" | "oddPage"): Promise<{chunkId:string;nodeId:string;sectionId:string}> {
    return this.edit(async tx => {
      const { chunkId, node } = (await this.textParts(target, offset))[0]!;
      const view = this.loadedChunk(chunkId).view;
      if (!view.blocks.includes(node) || this.styles.word.chunks[this.chunkOrder.get(chunkId)!]?.sectionIndex === undefined)
        fail("分节符只能插入正文顶层段落。");
      const current = this.sectionAt(chunkId, node.nodeId), sectionId = this.newId("section");
      const section = DocumentSectionSchema.parse({...current, sectionId, rootNodeId:this.newId("section-root"),breakType:kind});
      const position = this.positionAfter(chunkId,node.nodeId);
      const nodeId = await this.splitParagraphIn(tx,target,offset);
      const owner = this.definitionChunk(); await this.ensure(owner);
      tx.set(owner,this.root(owner),"record:sectionStarts:"+sectionId,{
        field:"sectionStarts",index:1000000+this.serial,value:{sectionId,section,start:{chunkId,nodeId,position}},
      });
      return {chunkId,nodeId,sectionId};
    });
  }
  removeSectionBreak(sectionId: string): Promise<void> {
    return this.edit(async tx => {
      const section = this.styles.word.metadata.sections.findIndex(value=>value.sectionId===sectionId);
      if (section < 1) fail("请选择分节符之后的一节。");
      const start = this.styles.word.sectionStarts?.[section];
      if (start?.nodeId) {
        const view = await this.ensure(start.chunkId), index = view.blocks.findIndex(node=>node.nodeId===start.nodeId);
        const previous = view.blocks[index-1], current = view.blocks[index];
        if (previous?.text !== undefined && current?.text !== undefined)
          await this.joinParagraphs(tx,[{chunkId:start.chunkId,nodeId:previous.nodeId},{chunkId:start.chunkId,nodeId:current.nodeId}]);
      }
      const owner = this.definitionChunk(); await this.ensure(owner);
      tx.set(owner,this.root(owner),"record:sectionStarts:"+sectionId,{field:"sectionStarts",index:1000000,value:{sectionId,removed:true}});
    });
  }
  insertWordBreak(target: WordNodeTarget, offset: number, kind: "page" | "column" | "textWrapping"): Promise<void> {
    if (kind === "page") return this.insertPageBreak(target,offset);
    if (kind !== "column" && kind !== "textWrapping") fail("Invalid Word break.");
    return this.embed(target,offset,"br",{kind:"element",tagName:"br",attributes:{"data-node-id":this.newId("break"),
      ...(kind==="column"?{"data-word-break":"column"}:{})},children:[]});
  }
  removeWordBreak(target: WordNodeTarget, offset: number): Promise<void> {
    return this.edit(async tx => {
      const {chunkId,node,from} = (await this.textParts(target,offset))[0]!;
      const embeds = (node.properties.embeds ?? []) as unknown as WordEmbed[], loaded = this.loadedChunk(chunkId);
      const match = [from, from-1].map(at => embeds.find(e=>e.kind==="br" && loaded.index.locate(e.itemId)?.offset === node.from! + at)).find(Boolean);
      if (!match) return fail("请把光标放在分隔符旁。");
      tx.delete(chunkId,[{start:match.itemId,length:1}]);
      tx.set(chunkId,node.nodeId,"embeds",embeds.filter(e=>e!==match));
    });
  }
  /** Merge an ordered adjacent paragraph chain using permanent item streams. */
  private async joinParagraphs(tx: WordTransaction, targets: readonly WordNodeTarget[]): Promise<void> {
    const parts = [];
    const ids = new Set<string>();
    for (const target of targets) for (const part of await this.fragments(target)) {
      const key = JSON.stringify([part.chunkId, part.node.nodeId]);
      if (ids.has(key)) fail("A paragraph cannot merge with itself.");
      ids.add(key); this.textRange(part.node, 0); parts.push(part);
    }
    for (let i = 1; i < parts.length; i++) {
      const a = parts[i - 1]!, b = parts[i]!;
      if (a.chunkId === b.chunkId) {
        const loaded = this.loadedChunk(a.chunkId), an = loaded.projection.nodes.find(n => n.nodeId === a.node.nodeId)!, bn = loaded.projection.nodes.find(n => n.nodeId === b.node.nodeId)!;
        if (an.parentId !== bn.parentId || loaded.index.locate(a.node.textRange!.end)!.offset + 1 !== loaded.index.locate(b.node.textRange!.start)!.offset)
          fail("Only adjacent paragraphs can merge.");
      } else {
        const chunks = this.styles.word.chunks, ai = chunks.findIndex(d => d.chunkId === a.chunkId), bi = chunks.findIndex(d => d.chunkId === b.chunkId);
        if (bi !== ai + 1 || chunks[ai]!.sectionIndex === undefined || chunks[ai]!.sectionIndex !== chunks[bi]!.sectionIndex || this.loadedChunk(a.chunkId).view.blocks[this.loadedChunk(a.chunkId).view.blocks.length - 1]?.nodeId !== a.node.nodeId || this.loadedChunk(b.chunkId).view.blocks[0]?.nodeId !== b.node.nodeId)
          fail("Cross-chunk merge requires adjacent body paragraphs in one section.");
      }
    }
    const groups: typeof parts[] = [];
    for (const part of parts) {
      const last = groups[groups.length - 1];
      if (last && last[0]!.chunkId === part.chunkId) last.push(part); else groups.push([part]);
    }
    for (let g = 0; g < groups.length; g++) {
      const group = groups[g]!, first = group[0]!, last = group[group.length - 1]!;
      if (group.length > 1) {
        for (let i = 1; i < group.length; i++) {
          tx.delete(first.chunkId, [{ start: group[i - 1]!.node.textRange!.end, length: 1 }, { start: group[i]!.node.textRange!.start, length: 1 }]);
          tx.deleted(first.chunkId, group[i]!.node.nodeId);
        }
        tx.set(first.chunkId, first.node.nodeId, "textRange", { start: first.node.textRange!.start, end: last.node.textRange!.end });
        tx.set(first.chunkId, first.node.nodeId, "origins", group.flatMap(part => part.node.properties.origins as unknown as WordInlineOrigin[] ?? []));
        tx.set(first.chunkId, first.node.nodeId, "embeds", group.flatMap(part => part.node.properties.embeds as unknown as WordEmbed[] ?? []));
      }
      const next = groups[g + 1]?.[0];
      if (next) {
        tx.set(first.chunkId, first.node.nodeId, "continuationNext", { chunkId: next.chunkId, nodeId: next.node.nodeId });
        tx.set(next.chunkId, next.node.nodeId, "continuationOf", { chunkId: first.chunkId, nodeId: first.node.nodeId });
      } else tx.removeKey(first.chunkId, first.node.nodeId, "continuationNext");
    }
  }
  mergeParagraphs(left: WordNodeTarget, right: WordNodeTarget): Promise<void> {
    return this.edit(tx => this.joinParagraphs(tx, [left, right]));
  }
  private writeTheme(tx: WordTransaction, chunkId: string, theme: NonNullable<WordMetadata["theme"]>, styles: Iterable<string>): void {
    const prior = this.styles.word.metadata.word?.theme, source = this.styles.word.themeSource;
    const value = { ...prior, ...theme, ...(theme.colors && { colors: { ...prior?.colors, ...theme.colors } }) };
    // Successive theme edits may update different styles before the next save.
    const ids = new Set(source?.styles.map(style => style.styleId));
    if (source) for (const id of source.created) ids.add(id);
    for (const id of styles) ids.add(id);
    tx.set(chunkId, this.root(chunkId), "record:documentOptions:theme", {
      field: "documentOptions", index: 1000000, value: { key: "theme", value, ...(ids.size && { styleIds: [...ids] }) },
    });
  }
  /** Document-wide settings remain Kernel registers, never a mutable second model. */
  private documentOptions(tx: WordTransaction, chunkId: string, options: WordDocumentOptions): void {
    for (const [key, supplied] of Object.entries(options)) if (supplied !== undefined) {
      if (key === "theme") {
        const inputs = wordThemeStyleInputs(this.styles, options.theme!);
        for (const input of inputs) {
          const definition = compileWordStyle(this.styles, input);
          tx.set(chunkId, this.root(chunkId), `record:styleDefinitions:${input.styleId}`, {
            field: "styleDefinitions", versionClock: this.clock + 1, versionActor: this.options.actorId, index: 1000000, value: definition,
          });
        }
        this.writeTheme(tx, chunkId, options.theme!, inputs.map(input => input.styleId));
      } else {
        const value = key === "properties" ? { ...this.styles.word.metadata.word?.properties, ...options.properties } : supplied;
        tx.set(chunkId, this.root(chunkId), `record:documentOptions:${key}`, { field: "documentOptions", index: 1000000, value: { key, value } });
      }
    }
  }
  setWordOptions(input: WordDocumentOptions, layout:{readonly sections?:readonly {readonly sectionId:string;readonly changes:Partial<Omit<DocumentSection,"sectionId"|"rootNodeId">>}[]}={}): Promise<void> {
    const options=validateWordDocumentOptions(input),sections=(layout.sections??[]).map(section=>({sectionId:section.sectionId,changes:DocumentSectionSchema.omit({sectionId:true,rootNodeId:true}).partial().parse(section.changes)}));
    if(options.footnoteOptions?.position && !["pageBottom","beneathText"].includes(options.footnoteOptions.position) ||
       options.endnoteOptions?.position && !["sectEnd","docEnd"].includes(options.endnoteOptions.position))
      return Promise.reject(new DocumentError("InvalidOperation","注释位置与类型不匹配。"));
    const protectionOnly = options.protection !== undefined && !sections.length &&
      Object.keys(options).every(key => key === "protection" || key === "trackChanges");
    return this.edit(async tx=>{
      const current = this.styles.word.metadata.word?.protection;
      const next = options.protection === undefined ? current : options.protection;
      if (next?.enforcement && next.edit==="trackedChanges") {
        if (options.trackChanges===false) fail("强制修订保护下无法关闭修订。");
        if (options.protection) options.trackChanges=true;
      }
      const resolved=sections.map(change=>({...change,section:this.styles.word.metadata.sections.find(section=>section.sectionId===change.sectionId||section.rootNodeId===change.sectionId)??fail("Unknown Word section.")}));
      const chunkId=this.definitionChunk();await this.ensure(chunkId);
      this.documentOptions(tx,chunkId,options);
      for(const {section,changes}of resolved)for(const[key,value]of Object.entries(changes))if(value!==undefined)
        tx.set(chunkId,this.root(chunkId),'record:sectionProperties:'+section.sectionId+':'+key,{field:"sectionProperties",index:1000000,value:{sectionId:section.sectionId,key,value}});
    },{},protectionOnly?"protection":undefined);
  }
  setWordSection(sectionId: string, changes: Partial<Omit<DocumentSection, "sectionId" | "rootNodeId">>): Promise<void> {
    const owned = DocumentSectionSchema.omit({ sectionId: true, rootNodeId: true }).partial().parse(changes);
    return this.edit(async tx => {
      const section = this.styles.word.metadata.sections.find(s => s.sectionId === sectionId || s.rootNodeId === sectionId) ?? fail("Unknown Word section.");
      const chunkId = this.definitionChunk(); await this.ensure(chunkId);
      for (const [key, value] of Object.entries(owned)) if (value !== undefined)
        tx.set(chunkId, this.root(chunkId), `record:sectionProperties:${section.sectionId}:${key}`, { field: "sectionProperties", index: 1000000, value: { sectionId: section.sectionId, key, value } });
    });
  }
  private sectionValue(tx: WordTransaction, sectionId:string, key:string, value:unknown): void {
    const owner=this.definitionChunk();
    tx.set(owner,this.root(owner),"record:sectionProperties:"+sectionId+":"+key,
      {field:"sectionProperties",index:1000000,value:{sectionId,key,value}});
  }
  private setStoryReference(tx: WordTransaction, target:PageStoryOptions, storyId?:string): void {
    const shared=this.styles.word, {key,id,index}=resolveSection(shared,target);
    for(let i=index;i<shared.metadata.sections.length;i++) {
      const section=shared.metadata.sections[i]!;
      if (i!==index && (!id || section[key]?.[target.variant]!==id)) break;
      const owner=this.definitionChunk();
      const pending=tx.value(owner,this.root(owner),"record:sectionProperties:"+section.sectionId+":"+key) as unknown as {value:{value:DocumentSection["headers"]}} | undefined;
      const refs:NonNullable<DocumentSection["headers"]>={...pending?.value.value??section[key]};
      if(storyId) refs[target.variant]=storyId;
      else delete refs[target.variant];
      this.sectionValue(tx,section.sectionId,key,refs);
    }
  }
  private activateVariant(tx:WordTransaction,target:PageStoryOptions):void {
    const {section}=resolveSection(this.styles.word,target);
    if(target.variant==="first" && !section.differentFirstPage) this.sectionValue(tx,section.sectionId,"differentFirstPage",true);
    if(target.variant==="even" && !this.styles.word.metadata.word?.evenAndOddHeaders)
      this.documentOptions(tx,this.definitionChunk(),{evenAndOddHeaders:true});
  }
  private createPageStory(tx:WordTransaction,target:PageStoryOptions,content:string|DrawingStoryCopy|null) {
    const chunkId=this.definitionChunk(),storyId=this.createDrawingStory(tx,chunkId,content,target.kind);
    const entry=tx.value(chunkId,this.root(chunkId),"record:storyDefinitions:"+storyId) as unknown as {value:{paragraphId:string;story:{rootNodeId:string}}};
    this.setStoryReference(tx,target,storyId);
    return {chunkId,nodeId:entry.value.paragraphId,storyId,rootNodeId:entry.value.story.rootNodeId};
  }
  private async pageStory(id:string) {
    const shared=this.styles.word;
    const story=shared.metadata.word?.stories.find(story=>story.storyId===id)??fail("Missing Word story.");
    const chunkId=wordNodeChunk(shared, story.rootNodeId)??shared.chunks.find(chunk=>chunk.storyIds.includes(id))?.chunkId??fail("Missing story owner.");
    const view=await this.ensure(chunkId),root=view.nodes.get(story.rootNodeId)??fail("Missing story root.");
    return {chunkId,root,view,paragraph:firstStoryParagraph(root)};
  }
  insertWordStory(sectionId: string, kind: PageStory, variant: PageStoryOptions["variant"], text: string): Promise<{chunkId:string;nodeId:string;storyId:string}> {
    if (typeof text!=="string" || text.length>65536 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(text)) return Promise.reject(new DocumentError("InvalidOperation","Invalid Word story."));
    return this.edit(async tx=>{
      const target={sectionId,kind,variant};
      await this.ensure(this.definitionChunk());
      this.activateVariant(tx,target);
      return this.createPageStory(tx,target,text);
    });
  }
  private async storySource(id:string,ancestors:readonly string[]=[]):Promise<DrawingStoryCopy> {
    if(ancestors.length>=64 || ancestors.includes(id)) return fail("A Word story cannot contain itself.");
    const {view,root}=await this.pageStory(id), children=new Map<string,DrawingStoryCopy>();
    const nodes=new Set(storyEmbeds(root).map(item=>item.id));
    for(const record of view.records) {
      if(record.field!=="drawings") continue;
      const drawing=record.value as unknown as WordDrawing;
      if(nodes.has(drawing.nodeId) && "textStoryId" in drawing && drawing.textStoryId)
        children.set(drawing.textStoryId,await this.storySource(drawing.textStoryId,[...ancestors,id]));
    }
    return {blocks:root.children,records:view.records,children};
  }
  private async discardOrphanHeader(tx:WordTransaction,id:string):Promise<void> {
    for(const section of this.styles.word.metadata.sections) for(const key of ["headers","footers"] as const) {
      const owner=this.definitionChunk();
      const pending=tx.value(owner,this.root(owner),"record:sectionProperties:"+section.sectionId+":"+key) as unknown as {value:{value:DocumentSection["headers"]}} | undefined;
      if(Object.values(pending?.value.value??section[key]??{}).includes(id)) return;
    }
    const {chunkId,root}=await this.pageStory(id),owner=this.definitionChunk();
    const definitions=this.drawingDefinitions(chunkId);
    const drawings=storyEmbeds(root).map(item=>item.id).filter(id=>definitions.has(id));
    if(drawings.length) await this.removeDrawingSet(tx,drawings);
    tx.deleted(chunkId,root.nodeId);
    tx.set(owner,this.root(owner),"record:storyRemovals:"+id,{field:"storyRemovals",index:1000000,value:{storyId:id}});
  }
  linkWordStoryToPrevious(target:PageStoryOptions, linked:boolean):Promise<void> {
    return this.edit(async tx=>{
      const {prior,id,previous}=resolveSection(this.styles.word,target);
      if(!previous) fail("第一节没有可链接的上一节。");
      await this.ensure(this.definitionChunk());
      if(linked) {
        const storyId=prior??this.createPageStory(tx,{...target,sectionId:previous!.sectionId},"").storyId;
        this.setStoryReference(tx,target,storyId);
        if(id && id!==storyId) await this.discardOrphanHeader(tx,id);
      } else if (!id || id===prior) {
        this.createPageStory(tx,target,id?await this.storySource(id):"");
      }
    });
  }
  removeWordStory(target:PageStoryOptions):Promise<void> {
    return this.edit(async tx=>{
      const shared=this.styles.word,{id,prior}=resolveSection(shared,target);
      if(!id) return;
      const owner=this.definitionChunk();await this.ensure(owner);
      // An omitted reference inherits in Word. A local empty story is the
      // explicit native override when the previous section has contents.
      if(prior) this.createPageStory(tx,target,"");
      else this.setStoryReference(tx,target);
      await this.discardOrphanHeader(tx,id);
    });
  }
  private async pageSlot(tx:WordTransaction,options:PageStoryOptions) {
    const {id}=resolveSection(this.styles.word,options);
    if(id) {
      const story=await this.pageStory(id),p=story.paragraph??fail("页眉或页脚没有可编辑段落。");
      return {chunkId:story.chunkId,nodeId:p.nodeId,itemId:tx.insert(story.chunkId,p.from!+wordParagraphContentEnd(p),WORD_V3_OBJECT).opId};
    }
    const {chunkId,nodeId}=this.createPageStory(tx,options,null);
    const range=tx.value(chunkId,nodeId,"textRange") as unknown as WordParagraphItemRange;
    return {chunkId,nodeId,itemId:{actor:range.start.actor,seq:range.start.seq+1}};
  }
  async setWordWatermark(sectionId:string,input:WordWatermark|null):Promise<void> {
    const mark=input?{...input}:null;
    const base={sectionId,kind:"header" as const,variant:"default" as const};
    resolveSection(this.styles.word,base);
    const image=mark?.kind==="image"?await this.storeImage(mark.bytes.slice(),mark.mimeType):undefined;
    const frame=mark?watermarkFrame(mark,image?image.width/image.height:4):undefined;
    return this.edit(async tx=>{
      const {section}=resolveSection(this.styles.word,base);
      const owner=this.definitionChunk(),seen=new Set<string>();
      await this.ensure(owner);
      for(const variant of ["default","first","even"] as const) {
        const target={...base,variant}, {id,prior}=resolveSection(this.styles.word,target);
        if(id) {
          if(seen.has(id)) continue;
          seen.add(id);
          const {chunkId,root,paragraph}=await this.pageStory(id);
          const records=this.drawingDefinitions(chunkId);
          const marked=storyEmbeds(root).filter(entry=>records.get(entry.id)?.record.value.watermark);
          if(marked.length) {
            await this.removeDrawingSet(tx,marked.map(entry=>entry.id));
            if(!mark && !prior && root.children.length===1 && paragraph?.text===WORD_V3_OBJECT.repeat(marked.length)
              && storyUsers(this.styles.word,id).length===1 && Object.values(section.headers??{}).filter(v=>v===id).length===1) {
              this.setStoryReference(tx,target);
              tx.deleted(chunkId,root.nodeId);
              tx.set(owner,this.root(owner),"record:storyRemovals:"+id,{field:"storyRemovals",index:1000000,value:{storyId:id}});
            }
          }
        }
        if(!mark || !frame || (variant==="first"&&!section.differentFirstPage) || (variant==="even"&&!this.styles.word.metadata.word?.evenAndOddHeaders)) continue;
        const {chunkId,nodeId,itemId}=await this.pageSlot(tx,target),drawingId=this.newId("watermark");
        const textStoryId=mark.kind==="text"?this.createDrawingStory(tx,chunkId,mark.text):undefined;
        if(textStoryId && mark.kind==="text") {
          const record=tx.value(chunkId,this.root(chunkId),"record:storyDefinitions:"+textStoryId) as unknown as {value:{paragraphId:string}};
          const p=record.value.paragraphId, size=Math.max(1,Math.min(frame.geometry.height*.65,frame.geometry.width/(Array.from(mark.text).length+1)));
          tx.set(chunkId,p,"css:text-align","center");
          tx.set(chunkId,p,"css:color","#c0c0c0");
          tx.set(chunkId,p,"css:font-size",size+"pt");
        }
        const value=WordDrawingSchema.parse({...frame,nodeId:drawingId,name:"DoffiWatermark-"+drawingId,
          ...(textStoryId?{kind:"textBox",textStoryId,text:{wrap:false,vertical:"middle",autoFit:"none"}}:{kind:"image"})});
        const source:WordSourceElement={kind:"element",tagName:image?"img":"span",
          attributes:{"data-node-id":drawingId,"data-word-drawing":value.kind,
            ...(image?{src:image.path,alt:"水印"}:{style:"--office-line-kind:none;--office-fill-kind:none"})},
          children:image?[]:[{kind:"text",text:WORD_V3_OBJECT}]};
        const embeds=(tx.value(chunkId,nodeId,"embeds")??[]) as unknown as WordEmbed[];
        tx.set(chunkId,nodeId,"embeds",[...embeds,{itemId,kind:"drawing",source,path:[],...image?.asset}]);
        tx.set(chunkId,this.root(chunkId),"record:drawings:"+drawingId,{field:"drawings",index:1000000+this.serial,value});
      }
    });
  }
  insertPageNumber(options:PageNumberOptions):Promise<void> {
    return this.edit(async tx=>{
      const {section}=resolveSection(this.styles.word,options);
      if(options.field!=="PAGE" && options.field!=="NUMPAGES" && options.field!=="none") fail("Invalid Word page field.");
      const parsed=DocumentSectionSchema.parse({...section,...(options.start!=null?{pageNumberStart:options.start}:{}),
        ...(options.format?{pageNumberFormat:options.format}:{})});
      await this.ensure(this.definitionChunk());
      for (const key of ["headerDistance","footerDistance"] as const) if(options[key]!==undefined)
        this.sectionValue(tx,section.sectionId,key,DocumentSectionSchema.parse({...section,[key]:options[key]})[key]);
      if(options.start!==undefined) this.sectionValue(tx,section.sectionId,"pageNumberStart",options.start===null?null:parsed.pageNumberStart);
      if(options.format) this.sectionValue(tx,section.sectionId,"pageNumberFormat",parsed.pageNumberFormat);
      if(options.field==="none") return;
      this.activateVariant(tx,options);
      const {chunkId,nodeId,itemId}=await this.pageSlot(tx,options);
      const fieldId=this.newId("field"),source:WordSourceElement={kind:"element",tagName:"span",attributes:{"data-node-id":fieldId,"data-word-field":"simple"},children:[{kind:"text",text:String(options.field==="PAGE"?options.start??1:1)}]};
      const embeds=(tx.value(chunkId,nodeId,"embeds")??[]) as unknown as WordEmbed[];
      tx.set(chunkId,nodeId,"embeds",[...embeds,{itemId,kind:"field",source,path:[]}]);
      tx.set(chunkId,this.root(chunkId),"record:fields:"+fieldId,{field:"fields",index:1000000+this.serial,value:{nodeId:fieldId,instruction:options.field,resultState:"cached"}});
    });
  }
  formatNode(target:WordNodeTarget|readonly WordNodeTarget[],properties:Readonly<Record<string,string|null>>):Promise<void>{return this.formatNodes((Array.isArray(target)?target:[target as WordNodeTarget]).map(target=>({target,properties})));}
  /** Table grid changes and CSS must be committed as one history item. */
  formatNodes(edits: readonly {
    readonly target: WordNodeTarget;
    readonly properties: Readonly<Record<string, string | null>>;
    readonly columnWidths?: readonly number[];
  }[]): Promise<void> {
    const owned = edits.map(edit => ({
      target: typeof edit.target === "string" ? edit.target : { ...edit.target },
      properties: { ...edit.properties },
      columnWidths: edit.columnWidths?.slice(),
    }));
    return this.edit(async tx => {
      if (owned.length > 10000) fail("Node formatting exceeds its budget.");
      for (const {target, properties, columnWidths} of owned) {
        validateWordProperties(properties);
        const {chunkId, node} = await this.target(target);
        this.trackParagraph(tx,chunkId,node);
        const direction = properties["--word-cell-text-direction"];
        if (direction !== undefined) {
          if (node.kind !== "cell" || (direction !== null && !["lrTb","tbRl","btLr","lrTbV","tbRlV","tbLrV"].includes(direction)))
            fail("Invalid table cell text direction.");
          tx.removeKey(chunkId, node.nodeId, "attr:data-word-text-direction");
        }
        const header = properties["--word-row-repeat-header"];
        if (header !== undefined) {
          if (node.kind !== "row" || (header !== null && header !== "0" && header !== "1")) fail("Invalid table row header.");
          if (header === null) tx.removeKey(chunkId, node.nodeId, "attr:data-word-repeat-header");
          else tx.set(chunkId, node.nodeId, "attr:data-word-repeat-header", header === "1" ? "true" : "false");
          tx.removeKey(chunkId, node.nodeId, "attr:data-word-tbl-header");
        }
        if (columnWidths) {
          if (node.kind !== "table" || !columnWidths.length || (node.properties.grid as number[]|undefined)?.length !== columnWidths.length)
            fail("Table widths must match its grid.");
          for (const width of columnWidths) finite(width);
          tx.set(chunkId, node.nodeId, "grid", columnWidths);
        }
        for (const [key, value] of Object.entries(properties))
          value === null ? tx.removeKey(chunkId, node.nodeId, "css:" + key) : tx.set(chunkId, node.nodeId, "css:" + key, value);
      }
    });
  }
  insertRuby(target: WordNodeTarget, from: number, to: number, rubyText: string, options:{readonly align?:"center"|"distributeLetter"|"distributeSpace"|"left"|"right"|"rightVertical";readonly fontSize?:number;readonly raise?:number;readonly languageId?:string}={}): Promise<void> {
    if (!rubyText.trim() || rubyText.length > 4096 || /[\u0000-\u001f]/.test(rubyText) || options.align!==undefined&&!["center","distributeLetter","distributeSpace","left","right","rightVertical"].includes(options.align) || options.fontSize!==undefined&&(!Number.isFinite(options.fontSize)||options.fontSize<1||options.fontSize>1638) || options.raise!==undefined&&(!Number.isFinite(options.raise)||options.raise<0||options.raise>1638) || options.languageId!==undefined&&!/^[A-Za-z]{2,8}(?:-[A-Za-z0-9]{1,8})*$/.test(options.languageId)) return Promise.reject(new DocumentError("InvalidOperation", "Invalid phonetic guide."));
    return this.inlineWrapper(target, from, to, { "data-word-ruby": "true", "data-word-ruby-text": rubyText, "data-word-ruby-align": options.align??"distributeSpace",...options.fontSize!==undefined?{"data-word-ruby-size":String(options.fontSize)}:{},...options.raise!==undefined?{"data-word-ruby-raise":String(options.raise)}:{},...options.languageId?{"data-word-ruby-lang":options.languageId}:{} });
  }
  removeRuby(target: WordNodeTarget, from: number, to: number): Promise<void> { return this.inlineWrapper(target, from, to); }
  private wrapOrigin(tx:WordTransaction,part:{chunkId:string;node:WordNodeView;from:number;to:number},wrapper:WordSourceElement|undefined,removeRuby=false):void{
    const{chunkId,node}=part,index=this.loadedChunk(chunkId).index,a=node.from!+part.from,b=node.from!+part.to,result:WordInlineOrigin[]=[];
    const origins=(tx.value(chunkId,node.nodeId,"origins")??node.properties.origins??[]) as unknown as readonly WordInlineOrigin[];
    const append=(origin:WordInlineOrigin,x:number,y:number,selected:boolean):void=>{if(y<=x)return;const path=selected&&removeRuby?origin.path.filter(p=>p.attributes["data-word-ruby"]!=="true"):origin.path;result.push({...origin,start:index.itemAt(x),end:index.itemAt(y-1),path:selected&&wrapper?[...path,wrapper]:path});};
    // Tracked inserts append and keep-source paste prepends. Follow the same
    // stable order as paragraph projection, including overlapping older ranges.
    const visible: { origin: WordInlineOrigin; from: number; to: number }[] = [];
    for (const origin of origins) {
      const range = index.range(origin.start, origin.end);
      if (!range) result.push(origin); // pending inserts in this transaction
      else visible.push({ origin, ...range });
    }
    visible.sort((left, right) => left.from - right.from);
    const split = (from: number, to: number, original?: WordInlineOrigin) => {
      if (to <= from) return;
      const origin = original ?? { start: index.itemAt(from), end: index.itemAt(to - 1), path: [] };
      append(origin, from, Math.min(to, a), false);
      append(origin, Math.max(from, a), Math.min(to, b), true);
      append(origin, Math.max(from, b), to, false);
    };
    let cursor = node.from!;
    for (const range of visible) {
      const from = Math.max(cursor, range.from), to = Math.min(node.to!, range.to);
      if (to <= from) continue;
      split(cursor, from);
      split(from, to, range.origin);
      cursor = to;
    }
    split(cursor, node.to!);
    tx.set(chunkId,node.nodeId,"origins",result);
  }
  private structuralRevision(tx:WordTransaction, chunkId:string, nodeId:string,
    kind:"rowInsert"|"rowDelete"|"cellInsert"|"cellDelete"|"format",
    extra:Partial<WordRevision>={}):void {
    if(!this.tracking)return;
    const id=this.newId("revision");
    const value:WordRevision={nodeId,sourceId:String(this.serial),revisionId:id,kind,
      author:this.styles.word.metadata.word?.trackingAuthor??"作者",date:new Date().toISOString().replace(/\.\d+Z$/,"Z"),...extra};
    tx.set(chunkId,this.root(chunkId),"record:revisions:"+id,{field:"revisions",index:1000000+this.serial,value});
  }
  /** Capture the first paragraph history, preserving the pre-edit style when
   * several successive commands adjust the same pending paragraph. */
  private trackParagraph(tx:WordTransaction,chunkId:string,node:WordNodeView):void {
    if (!this.tracking || node.text===undefined) return;
    const exists=(record:WordRecord):boolean=>{
      if(record?.field!=="revisions")return false;
      const revision=record.value as unknown as WordRevision;
      return revision.nodeId===node.nodeId&&revision.property==="paragraph";
    };
    if(this.loadedChunk(chunkId).view.records.some(exists)||tx.operations.some(op=>op.chunkId===chunkId&&op.payload.kind==="map-set"&&op.payload.key.startsWith("record:revisions:")&&exists(op.payload.value as unknown as WordRecord)))return;
    const a=node.attributes;
    this.structuralRevision(tx,chunkId,node.nodeId,"format",{property:"paragraph",before:{
      tagName:node.tagName as "p",attributes:{style:a.style??null,class:a.class??null,"data-word-style":a["data-word-style"]??null,
      "data-word-outline-level":a["data-word-outline-level"]??null,"data-word-level":a["data-word-level"]??null,
      "data-word-numbering":a["data-word-numbering"]??null,"data-word-numbering-off":a["data-word-numbering-off"]??null}
    }});
  }
  private revision(tx:WordTransaction,chunkId:string,kind:"insert"|"delete"|"format",extra:Partial<WordRevision>={}):WordSourceElement{
    const id=this.newId("revision"),value:WordRevision={nodeId:id,sourceId:String(this.serial),revisionId:id,kind,author:this.styles.word.metadata.word?.trackingAuthor??"作者",date:new Date().toISOString().replace(/\.\d+Z$/,"Z"),...extra};
    tx.set(chunkId,this.root(chunkId),`record:revisions:${id}`,{field:"revisions",index:1000000+this.serial,value});
    return {kind:"element",tagName:kind==="insert"?"ins":kind==="delete"?"del":"span",attributes:{"data-node-id":id,"data-word-revision":kind},children:[]};
  }
  private get tracking():boolean{return this.styles.word.metadata.word?.trackChanges===true||this.styles.word.metadata.word?.protection?.enforcement===true&&this.styles.word.metadata.word.protection.edit==="trackedChanges";}
  private deletePart(tx:WordTransaction,part:{chunkId:string;node:WordNodeView;from:number;to:number}):void{
    const from=Math.min(part.from,wordParagraphContentEnd(part.node)),to=Math.min(part.to,wordParagraphContentEnd(part.node));if(to<=from)return;
    protectInlineBoundaries(part.node,from,to);
    if(this.tracking)this.wrapOrigin(tx,{...part,from,to},this.revision(tx,part.chunkId,"delete"));else tx.delete(part.chunkId,this.loadedChunk(part.chunkId).index.spans(part.node.from!+from,part.node.from!+to));
  }
  private inlineWrapper(target: WordNodeTarget, from: number, to: number, attributes?: Readonly<Record<string, string>>): Promise<void> {
    return this.edit(async tx=>{if(to<=from)fail("A phonetic guide requires selected text.");for(const part of await this.textParts(target,from,to)){const wrapper:WordSourceElement|undefined=attributes?{kind:"element",tagName:"span",attributes:{"data-node-id":this.newId("ruby"),...attributes},children:[]}:undefined;this.wrapOrigin(tx,part,wrapper,true);}});
  }
  compareText(revised: string, options:{readonly author?:string;readonly title?:string;readonly expectedVersionVector?:Readonly<Record<string,number>>}={}):Promise<void>{
    const documentOptions=validateWordDocumentOptions({trackChanges:true,...(options.title===undefined?{}:{title:options.title})});
    return this.edit(async tx=>{
      if(revised.length>2000000||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(revised))fail("Comparison text is invalid or exceeds its budget.");
      const author=options.author??"文档比较";if(!author.trim()||author.length>512)fail("Invalid comparison author.");
      const paragraphs:{chunkId:string;node:WordNodeView}[]=[];
      for(const descriptor of this.styles.word.chunks.filter(chunk=>chunk.sectionIndex!==undefined)){const view=await this.ensure(descriptor.chunkId);const visit=(node:WordNodeView):void=>{if(node.text!==undefined)paragraphs.push({chunkId:view.chunkId,node});else for(const child of node.children)visit(child);};for(const node of view.blocks)visit(node);}
      if(!paragraphs.length)fail("There are no paragraphs to compare.");const lines=revised.replace(/\r\n?/g,"\n").split("\n");
      const tail = paragraphs.at(-1)!, lastBlock = this.loadedChunk(tail.chunkId).view.blocks.at(-1)!;
      const appendPosition = lines.length > paragraphs.length ? this.positionAfter(tail.chunkId, lastBlock.nodeId) : "";
      for(let index=0;index<Math.max(paragraphs.length,lines.length);index++){
        const part=paragraphs[index],line=lines[index];
        if(part){let offset=0;for(const difference of diffWordText(part.node.text??"",line??"")){if(difference.kind==="delete"){this.wrapOrigin(tx,{...part,from:offset,to:offset+difference.text.length},this.revision(tx,part.chunkId,"delete",{author}));offset+=difference.text.length;}else if(difference.kind==="insert")this.insertFormatted(tx,part.chunkId,part.node,part.node.from!+offset,difference.text,undefined,author);else offset+=difference.text.length;}}
        else if (line !== undefined) {
          const position = appendPosition + String(index).padStart(8, "0");
          const id = this.textParagraph(tx, tail.chunkId, this.root(tail.chunkId), position, line);
          const range = tx.value(tail.chunkId, id, "textRange") as unknown as { start: ItemId; end: ItemId };
          if (line) tx.set(tail.chunkId, id, "origins", [{ start: { ...range.start, seq: range.start.seq + 1 }, end: { ...range.end, seq: range.end.seq - 1 }, path: [this.revision(tx, tail.chunkId, "insert", { author })] }]);
        }
      }
      const owner=this.definitionChunk();await this.ensure(owner);this.documentOptions(tx,owner,documentOptions);
    },options);
  }
  insertEnclosed(target: WordNodeTarget, from: number, to: number, shape: "circle" | "square" | "triangle" | "diamond" = "circle"): Promise<void> {
    const signs = {circle:"○",square:"□",triangle:"△",diamond:"◇"};
    if (!signs[shape]) return Promise.reject(new DocumentError("InvalidOperation", "Unknown enclosure shape."));
    return this.edit(async tx => {
      const parts = await this.textParts(target, from, to); if (parts.length !== 1 || to <= from) fail("Enclosed characters require one selected paragraph.");
      const part = parts[0]!, { chunkId, node } = part, selected = node.text!.slice(part.from, part.to), id = this.newId("field");
      if ([...selected].length !== 1) fail("Select one character to enclose.");
      tx.delete(chunkId, this.loadedChunk(chunkId).index.spans(node.from! + part.from, node.from! + part.to));
      const op = tx.insert(chunkId, node.from! + part.from, WORD_V3_OBJECT), source: WordSourceElement = { kind:"element",tagName:"span",attributes:{"data-node-id":id,"data-word-field":"simple"},children:[{kind:"text",text:selected}] };
      tx.set(chunkId,node.nodeId,"embeds",[...(node.properties.embeds as unknown as WordEmbed[] ?? []),{itemId:op.opId,kind:"field",source,path:[]}]);
      tx.set(chunkId,this.root(chunkId),`record:fields:${id}`,{field:"fields",index:1000000,value:{nodeId:id,instruction:` EQ \\o\\ac(${signs[shape]},${selected}) `,resultState:"cached"}});
    });
  }
  setParagraphStyle(target: WordNodeTarget | readonly WordNodeTarget[], styleId: string): Promise<void> { return this.applyStyle(target,styleId === "正文" ? this.styles.word.metadata.word?.styles.find(s=>s.default&&s.kind==="paragraph")?.styleId??"Normal" : styleId.replace(/^标题\s?([1-6])$/, "Heading$1")); }
  setParagraphProperties(target: WordNodeTarget | readonly WordNodeTarget[], properties: WordParagraphProperties): Promise<void> {
    return this.edit(async tx => {
      const css = { ...properties.properties, ...(properties.align ? { "text-align":properties.align === "distributed" ? "justify" : properties.align, "--word-distributed":properties.align === "distributed" ? "1" : "0" } : {}), ...(properties.lineHeight !== undefined ? { "line-height":String(properties.lineHeight) } : {}), ...(properties.indent !== undefined ? { "text-indent":typeof properties.indent === "number" ? properties.indent + "pt" : properties.indent } : {}) };
      validateWordProperties(css);
      if(properties.outlineLevel!==undefined && properties.outlineLevel!==null && (!Number.isInteger(properties.outlineLevel)||properties.outlineLevel<0||properties.outlineLevel>8))fail("Outline level must be 0–8 or body text.");
      for(const {chunkId,node} of await this.paragraphTargets(target)) {
        this.trackParagraph(tx,chunkId,node);
        for(const [key,value] of Object.entries(css))value===null?tx.removeKey(chunkId,node.nodeId,`css:${key}`):tx.set(chunkId,node.nodeId,`css:${key}`,value);
        if(properties.outlineLevel!==undefined) {
          if(properties.outlineLevel!==null && node.attributes["data-word-numbering"])
            tx.set(chunkId,node.nodeId,"attr:data-word-level",String(properties.outlineLevel));
          tx.set(chunkId,node.nodeId,"attr:data-word-outline-level",properties.outlineLevel===null?"9":String(properties.outlineLevel));tx.set(chunkId,node.nodeId,"tagName",properties.outlineLevel!==null&&properties.outlineLevel<6?"h"+(properties.outlineLevel+1):"p"); }
      }
    });
  }
  setListNumbering(target: WordNodeTarget | readonly WordNodeTarget[], numberingId: string | null, level = 0, options: {restart?:boolean;continuePrevious?:boolean;includeFollowingGroup?:boolean} = {}): Promise<void> {
    return this.edit(async tx => {
      if(!Number.isInteger(level)||level<0||level>8)fail("List level must be 0–8.");
      const parts=await this.paragraphTargets(target);
      const following = options.includeFollowingGroup ? await this.followingListParts(parts) : [];
      if(numberingId && options.continuePrevious) { const first=parts[0]; if(first) { const descriptors=this.styles.word.chunks,at=descriptors.findIndex(d=>d.chunkId===first.chunkId); for(let index=at;index>=0;index--) { await this.ensure(descriptors[index]!.chunkId);const nodes=[...this.loadedChunk(descriptors[index]!.chunkId).view.nodes.values()].filter(n=>n.text!==undefined),stop=index===at?nodes.findIndex(n=>n.nodeId===first.node.nodeId):nodes.length;const prior=nodes.slice(0,stop).reverse().find(n=>n.attributes["data-word-numbering"]);if(prior){numberingId=prior.attributes["data-word-numbering"]!;break;} } } }
      let definition=numberingId?this.styles.word.metadata.word?.numbering.find(n=>n.numberingId===numberingId):undefined;
      if(numberingId&&!definition&&!["doffi-bullet","doffi-circle","doffi-square","doffi-decimal","doffi-lowerLetter","doffi-upperRoman"].includes(numberingId))fail("Unknown list definition.");
      if(numberingId && (!definition || options.restart)) { const root=parts[0]?.chunkId??this.definitionChunk();await this.ensure(root);const id=options.restart?this.newId("numbering"):numberingId;const next=definition?rebindWordNumbering(definition,id,this.styles.themeCss):compileWordNumbering({numberingId:id,preset:numberingId.includes("bullet")?"disc":numberingId.includes("circle")?"circle":numberingId.includes("square")?"square":numberingId.includes("lowerLetter")?"lowerLetter":numberingId.includes("upperRoman")?"upperRoman":"decimal"});tx.set(root,this.root(root),`record:numberingDefinitions:${id}`,{field:"numberingDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:{...next,assets:this.numberingAssets(next.levels)}});numberingId=id; }
      this.assignList(tx, parts, numberingId, level); this.assignList(tx, following, numberingId);
    });
  }
  private root(chunkId: string): string { return this.styles.word.chunks[this.chunkOrder.get(chunkId)!]!.rootNodeId; }
  private definitionChunk(): string { return this.styles.word.chunks.find(d => d.sectionIndex !== undefined)?.chunkId ?? this.styles.word.chunks[0]!.chunkId; }
  private async paragraphTargets(targets: WordNodeTarget | readonly WordNodeTarget[]): Promise<{ chunkId: string; node: WordNodeView }[]> {
    const result: { chunkId: string; node: WordNodeView }[] = [], seen = new Set<string>();
    for (const target of Array.isArray(targets) ? targets : [targets as WordNodeTarget]) for (const part of await this.fragments(target)) {
      const key = part.chunkId + ":" + part.node.nodeId; if (!seen.has(key)) { seen.add(key); result.push(part); }
    }
    return result;
  }
  applyFormatSnapshot(ranges: readonly Pick<WordTextRangeEdit,"target"|"from"|"to">[],targets:readonly WordNodeTarget[],snapshot:{format:WordFormat;paragraph:WordParagraphProperties}):Promise<void>{return this.edit(async tx=>{validateWordFormat(snapshot.format);validateWordProperties(snapshot.paragraph.properties??{});for(const range of ranges)for(const part of await this.textParts(range.target,range.from,range.to))this.markFormatted(tx,part,snapshot.format);for(const{chunkId,node}of await this.paragraphTargets(targets))for(const[key,value]of Object.entries(snapshot.paragraph.properties??{}))if(value!==null)tx.set(chunkId,node.nodeId,"css:"+key,value);});}
  clearFormatting(ranges: readonly Pick<WordTextRangeEdit,"target" | "from" | "to">[], options: { resetParagraph?: boolean } = {}): Promise<void> {
    return this.edit(async tx => {
      for (const range of ranges) for (const part of await this.textParts(range.target,range.from,range.to)) {
        const defaults = this.paragraphDefaults(part.chunkId,part.node,!!options.resetParagraph&&part.from===0&&part.to>=wordParagraphContentEnd(part.node));
        for (const key of wordStage3MarkKeys) tx.mark(part.chunkId,part.node.from!+part.from,part.node.from!+part.to,key, defaults[key] ?? wordMarkResetValue(key));
        if (options.resetParagraph && part.from === 0 && part.to >= wordParagraphContentEnd(part.node)) for (const key of Object.keys(part.node.properties)) if (key.startsWith("css:")) tx.removeKey(part.chunkId,part.node.nodeId,key);
      }
    });
  }
  formatParagraphMark(targets: WordNodeTarget | readonly WordNodeTarget[], format: WordFormat): Promise<void> {
    return this.edit(async tx => {
      validateWordFormat(format);
      format = authoredShadow(format);
      for (const {chunkId,node} of await this.paragraphTargets(targets)) {
        const embeds = [...(node.properties.embeds ?? []) as unknown as WordEmbed[]], index = embeds.findIndex(e => e.kind === "paragraph-mark"), prior = embeds[index];
        const styles = { ...wordCssProperties(prior?.source.attributes.style ?? ""), ...Object.fromEntries(wordMarkCssEntries(format as Readonly<Record<string,KernelValue>>)) }, source: WordSourceElement = { kind:"element",tagName:"span",attributes:{ ...(prior?.source.attributes ?? {"data-node-id":this.newId("mark"),"data-word-paragraph-mark":"true"}), style:Object.entries(styles).map(([k,v]) => k+":"+v).join(";") },children:[] };
        if (prior) embeds[index] = {...prior,source};
        else { const op = tx.insert(chunkId,node.to!,WORD_V3_OBJECT); embeds.push({itemId:op.opId,kind:"paragraph-mark",source,path:[]}); }
        tx.set(chunkId,node.nodeId,"embeds",embeds);
      }
    });
  }
  insertTab(target: WordNodeTarget, offset: number): Promise<void> {
    return this.edit(async tx => { const part = (await this.textParts(target,offset))[0]!, op = tx.insert(part.chunkId,part.node.from!+part.from,WORD_V3_OBJECT), source: WordSourceElement = {kind:"element",tagName:"span",attributes:{"data-node-id":this.newId("tab"),"data-word-tab":"true"},children:[]}; tx.set(part.chunkId,part.node.nodeId,"embeds",[...(part.node.properties.embeds ?? []) as unknown as WordEmbed[],{itemId:op.opId,kind:"tab",source,path:[]}]); });
  }
  setParagraphTabStops(targets: WordNodeTarget | readonly WordNodeTarget[], config: WordTabStops): Promise<void> {
    return this.edit(async tx => {
      if (!Number.isFinite(config.defaultInterval) || config.defaultInterval < 6 || config.defaultInterval > 400 || config.stops.length > 1000) fail("Invalid default tab interval (6–400pt).");
      const stops = new Map<number,WordTabStops["stops"][number]>();
      for (const stop of config.stops) { if (!Number.isFinite(stop.position) || stop.position < 0 || stop.position > 1000 || !["left","center","right","decimal","clear"].includes(stop.alignment) || !["none","dot","hyphen","underscore","heavy","middleDot"].includes(stop.leader)) fail("Invalid tab stop."); stops.set(stop.position,stop); }
      for (const {chunkId,node} of await this.paragraphTargets(targets)) tx.set(chunkId,this.root(chunkId),`record:tabs:${node.nodeId}`,{field:"tabs",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:{paragraphNodeId:node.nodeId,defaultInterval:config.defaultInterval,stops:[...stops.values()].sort((a,b)=>a.position-b.position)}});
    });
  }
  changeCase(ranges: readonly Pick<WordTextRangeEdit,"target" | "from" | "to">[], mode: "sentence" | "lower" | "upper" | "title" | "toggle"): Promise<void> {
    return this.edit(async tx => {
      if (!["sentence","lower","upper","title","toggle"].includes(mode)) fail("Unknown case conversion.");
      for (const original of ranges) {
        let range = original;
        if (range.from === range.to) { const node = await this.readParagraph(range.target); const word = [...(node.text ?? "").matchAll(/[\p{L}\p{N}_]+/gu)].find(match => match.index! <= range.from && match.index! + match[0].length >= range.from); if (!word) continue; range = { ...range, from: word.index!, to: word.index! + word[0].length }; }
        for (const part of await this.textParts(range.target,range.from,range.to)) {
        let wordStart = true, sentenceStart = true;
        for (const run of part.node.runs ?? []) {
          if (run.embed) continue;
          const from = Math.max(run.from,part.from), to = Math.min(run.to,part.to); if (to <= from) continue;
          const text = run.text.slice(from-run.from,to-run.from);
          let offset = from, changedFrom = from, changedTo = from, replacement = "";
          const flush = (): void => { if (!replacement) return; tx.delete(part.chunkId, this.loadedChunk(part.chunkId).index.spans(part.node.from! + changedFrom, part.node.from! + changedTo)); this.insertFormatted(tx, part.chunkId, part.node, part.node.from! + changedFrom, replacement, { ...run.sourceMarks, ...run.marks } as WordFormat); replacement = ""; };
          for (const char of Array.from(text)) {
            const letter = char.toLowerCase() !== char.toUpperCase();
            const next = mode === "upper" ? char.toUpperCase() : mode === "lower" ? char.toLowerCase() : mode === "toggle" ? char === char.toUpperCase() ? char.toLowerCase() : char.toUpperCase() : mode === "title" ? wordStart ? char.toUpperCase() : char.toLowerCase() : sentenceStart ? char.toUpperCase() : char.toLowerCase();
            if (letter) { wordStart = false; sentenceStart = false; } else if (/\s|[-–—]/u.test(char)) wordStart = true;
            if (/[.!?。！？]/u.test(char)) sentenceStart = true;
            if (next !== char) { if (!replacement) changedFrom = offset; replacement += next; changedTo = offset + char.length; } else flush();
            offset += char.length;
          }
          flush();
        }
      }
      }
    });
  }
  defineWordStyle(input: WordStyleInput): Promise<void> {
    return this.edit(async tx => { const chunkId = this.definitionChunk(); await this.ensure(chunkId); const definition = compileWordStyle(this.styles,input); tx.set(chunkId,this.root(chunkId),`record:styleDefinitions:${input.styleId}`,{field:"styleDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:definition}); });
  }
  applyStyleSet(input:{readonly theme?:NonNullable<WordMetadata["theme"]>;readonly styles:readonly WordStyleInput[]}):Promise<void>{
    return this.edit(async tx=>{
      if(input.styles.length>256)fail("Style set exceeds its budget.");
      const theme=input.theme===undefined?undefined:validateWordDocumentOptions({theme:input.theme}).theme,chunkId=this.definitionChunk();await this.ensure(chunkId);
      const inputs=new Map((theme?wordThemeStyleInputs(this.styles,theme):[]).map(style=>[style.styleId,style]));
      for(const style of input.styles){const prior=inputs.get(style.styleId);inputs.set(style.styleId,{...prior,...style,...prior?.font||style.font?{font:{...prior?.font,...style.font}}:{}});}
      const definitions=[...inputs.values()].map(style=>({style,definition:compileWordStyle(this.styles,style)}));
      for(const{style,definition}of definitions)tx.set(chunkId,this.root(chunkId),`record:styleDefinitions:${style.styleId}`,{field:"styleDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:definition});
      if (theme) this.writeTheme(tx, chunkId, theme, inputs.keys());
    });
  }
  deleteWordStyle(styleId: string, replacementStyleId: string): Promise<void> {
    return this.edit(async tx => {
      const styles = this.styles.word.metadata.word!.styles, old = styles.find(s=>s.styleId===styleId), replacement = styles.find(s=>s.styleId===replacementStyleId);
      if (!old || !replacement || old === replacement || old.kind !== replacement.kind || old.default || ["Normal","DefaultParagraphFont","TableNormal"].includes(styleId)) fail("Choose a different replacement of the same kind; default styles cannot be deleted.");
      for (const descriptor of this.styles.word.chunks) await this.ensure(descriptor.chunkId);
      const source = (value: WordSourceElement): WordSourceElement => ({...value,attributes:value.attributes["data-word-style"]===styleId ? {...value.attributes,"data-word-style":replacementStyleId,class:(value.attributes.class??"").split(/\s+/).filter(c=>c!==old.cssClass&&c!==old.runCssClass).concat(replacement.cssClass).join(" ")} : value.attributes,children:value.children.map(child=>child.kind==="element"?source(child):child)});
      for (const [chunkId,loaded] of this.loaded) for (const node of loaded.view.nodes.values()) {
        if (node.attributes["data-word-style"]===styleId) { tx.set(chunkId,node.nodeId,"attr:data-word-style",replacementStyleId); tx.set(chunkId,node.nodeId,"attr:class",(node.attributes.class??"").split(/\s+/).filter(c=>c!==old.cssClass&&c!==old.runCssClass).concat(replacement.cssClass).join(" ")); if (replacement.kind === "paragraph") { const level = replacement.outlineLevel; tx.set(chunkId,node.nodeId,"tagName",level !== undefined && level < 6 ? `h${level + 1}` : "p"); if (level !== undefined) tx.set(chunkId,node.nodeId,"attr:data-word-outline-level",String(level)); else tx.removeKey(chunkId,node.nodeId,"attr:data-word-outline-level"); } }
        if (node.properties.origins) { const origins = node.properties.origins as unknown as WordInlineOrigin[]; if (origins.some(o=>o.path.some(p=>p.attributes["data-word-style"]===styleId))) tx.set(chunkId,node.nodeId,"origins",origins.map(o=>({...o,path:o.path.map(source)}))); }
        if (node.properties.embeds) { const embeds = node.properties.embeds as unknown as WordEmbed[]; if (embeds.some(e=>e.path.some(p=>p.attributes["data-word-style"]===styleId))) tx.set(chunkId,node.nodeId,"embeds",embeds.map(e=>({...e,source:source(e.source),path:e.path.map(source)}))); }
      }
      const chunkId = this.definitionChunk();
      for (const style of styles) if (style.basedOn===styleId || style.nextStyleId===styleId || style.linkedStyleId===styleId) { const next = compileWordStyle(this.styles,{styleId:style.styleId,kind:style.kind as "paragraph"|"character"|"table",...(style.basedOn===styleId?{basedOn:replacementStyleId}:{}),...(style.nextStyleId===styleId?{nextStyleId:replacementStyleId}:{}),...(style.linkedStyleId===styleId?{linkedStyleId:null}:{})}); tx.set(chunkId,this.root(chunkId),`record:styleDefinitions:${style.styleId}`,{field:"styleDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:next}); }
      tx.set(chunkId,this.root(chunkId),`record:styleDefinitions:${styleId}`,{field:"styleDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:{styleId,deleted:true}});
    });
  }
  applyStyle(targets: WordNodeTarget | readonly WordNodeTarget[], styleId: string, options: {clearDirectFormatting?:boolean;ranges?:readonly Pick<WordTextRangeEdit,"target"|"from"|"to">[]} = {}): Promise<void> {
    return this.edit(async tx => {
      let style = this.styles.word.metadata.word?.styles.find(s=>s.styleId===styleId);
      if (!style) { const chunkId=this.definitionChunk(); await this.ensure(chunkId); const input=builtinWordStyle(styleId);const definition=compileWordStyle(this.styles,input.basedOn==="Normal"&&!this.styles.word.metadata.word?.styles.some(s=>s.styleId==="Normal")?{...input,basedOn:this.styles.word.metadata.word?.styles.find(s=>s.kind===input.kind&&s.default)?.styleId??null}:input); style=definition.style; tx.set(chunkId,this.root(chunkId),`record:styleDefinitions:${styleId}`,{field:"styleDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:definition}); }
      if (style.kind === "character") {
        const ranges = options.ranges ?? (await this.paragraphTargets(targets)).map(p=>({target:{chunkId:p.chunkId,nodeId:p.node.nodeId},from:0,to:p.node.text!.length}));
        for (const range of ranges) for (const part of await this.textParts(range.target,range.from,range.to)) {
          const loaded=this.loadedChunk(part.chunkId), origins:WordInlineOrigin[]=[];
          for (const run of part.node.runs ?? []) {
            if (run.embed) continue;
            const a=Math.max(run.from,part.from),b=Math.min(run.to,part.to), spans=[[run.from,Math.min(run.to,a),false],[a,b,true],[Math.max(run.from,b),run.to,false]] as const;
            for(const [from,to,selected] of spans) if(to>from) { const path=selected?[...run.path,{kind:"element" as const,tagName:"span",attributes:{"data-node-id":this.newId("style-run"),"data-word-style":styleId,class:style.cssClass},children:[]}]:run.path; origins.push({start:loaded.index.itemAt(part.node.from!+from),end:loaded.index.itemAt(part.node.from!+to-1),path}); }
          }
          tx.set(part.chunkId,part.node.nodeId,"origins",origins);
        }
      } else for (const {chunkId,node} of await this.paragraphTargets(targets)) {
        let id=node.nodeId;
        if(style.kind==="paragraph")this.trackParagraph(tx,chunkId,node);
        if(style.kind==="table") { const projection=this.loadedChunk(chunkId).projection; let current=projection.nodes.find(n=>n.nodeId===id); while(current && current.nodeKind!=="table") current=projection.nodes.find(n=>n.nodeId===current!.parentId); if(!current) fail("Select a table."); id=current.nodeId; }
        tx.set(chunkId,id,"attr:data-word-style",styleId); tx.set(chunkId,id,"attr:class",style.cssClass);
        if(style.kind==="paragraph") { tx.set(chunkId,id,"tagName",style.outlineLevel!==undefined&&style.outlineLevel<6?"h"+(style.outlineLevel+1):"p"); if(style.outlineLevel!==undefined)tx.set(chunkId,id,"attr:data-word-outline-level",String(style.outlineLevel)); else tx.removeKey(chunkId,id,"attr:data-word-outline-level"); }
        if(options.clearDirectFormatting) for(const key of Object.keys(node.properties))if(key.startsWith("css:"))tx.removeKey(chunkId,id,key);
      }
    });
  }
  defineWordNumbering(input: WordNumberingInput, imageAsset?: {bytes:Uint8Array;mimeType?:string} | ReadonlyMap<number,{bytes:Uint8Array;mimeType?:string}>, targets?: readonly WordNodeTarget[], level=0, options: {includeFollowingGroup?:boolean} = {}): Promise<void> {
    return this.edit(async tx => {
      const chunkId=this.definitionChunk(); await this.ensure(chunkId);
      if (!Number.isInteger(level) || level < 0 || level > 8) fail("List level must be 0–8.");
      compileWordNumbering(input);
      const uploads: ReadonlyMap<number,{bytes:Uint8Array;mimeType?:string}> = imageAsset && "bytes" in imageAsset ? new Map([[level,imageAsset]]) : imageAsset ?? new Map();
      for (const rule of input.levels ?? []) {
        if (rule.pictureBulletAssetPath && !uploads.has(rule.level) && !["image/png","image/jpeg","image/webp"].includes(this.styles.word.assets[rule.pictureBulletAssetPath]?.mimeType ?? "")) fail("Picture bullets require an authorized PNG/JPEG/WebP asset.");
        if (rule.pStyle && !this.styles.word.metadata.word?.styles.some(style=>style.styleId===rule.pStyle&&style.kind==="paragraph")) fail("A numbering style association must reference a paragraph style.");
      }
      const parts = targets ? await this.paragraphTargets(targets) : [], following = options.includeFollowingGroup ? await this.followingListParts(parts) : [];
      const images = new Map<number,{path:string;width:number;height:number}>(), assets: Record<string,import("./types.js").WordCasReference> = {};
      for (const [at, upload] of uploads) {
        if (!Number.isInteger(at) || at<0 || at>8) fail("List level must be 0–8.");
        if(upload.bytes.byteLength>16*1024*1024) throw new DocumentError("ResourceLimitExceeded","Picture bullet exceeds 16MiB.");
        const mime=upload.mimeType??"image/png", extension=({"image/png":"png","image/jpeg":"jpg","image/webp":"webp"} as Record<string,string>)[mime];
        if(!extension) fail("Picture bullets require PNG/JPEG/WebP.");
        validateAssetFormat({path:"assets/pending",mimeType:mime,sha256:""},upload.bytes);
      }
      for (const [at, upload] of uploads) {
        const mime=upload.mimeType??"image/png", extension=({"image/png":"png","image/jpeg":"jpg","image/webp":"webp"} as Record<string,string>)[mime]!, stored=await this.store.putAsset(upload.bytes,mime), path=`assets/${stored.sha256}.${extension}`;
        assets[path]={sha256:stored.sha256,mimeType:mime,byteLength:upload.bytes.byteLength,path}; images.set(at,{path,width:9,height:9});
      }
      if(images.size){this.stylesDirty=true;this.styles=setWordStyles(this.styles.tokens,this.styles.themeCss,{...this.styles.word,assets:{...this.styles.word.assets,...assets}});this.manifest={...this.manifest,assetIndex:{...this.manifest.assetIndex,...Object.fromEntries(Object.values(assets).map(ref=>[ref.sha256,{mimeType:ref.mimeType,byteLength:ref.byteLength}]))}};}
      const definition=compileWordNumbering(input,undefined,images);
      Object.assign(assets, this.numberingAssets(definition.levels));
      tx.set(chunkId,this.root(chunkId),`record:numberingDefinitions:${input.numberingId}`,{field:"numberingDefinitions",versionClock:this.clock+1,versionActor:this.options.actorId,index:1000000,value:{...definition,assets}});
      this.assignList(tx, parts, input.numberingId, level); this.assignList(tx, following, input.numberingId);
    });
  }
  private numberingAssets(levels: WordMetadata["numbering"][number]["levels"]): Record<string, import("./types.js").WordCasReference> {
    const assets: Record<string, import("./types.js").WordCasReference> = {};
    for (const rule of levels) if (rule.pictureBulletAssetPath && this.styles.word.assets[rule.pictureBulletAssetPath]) assets[rule.pictureBulletAssetPath] = this.styles.word.assets[rule.pictureBulletAssetPath]!;
    return assets;
  }
  private assignList(tx: WordTransaction, parts: readonly {chunkId:string;node:WordNodeView}[], numberingId: string | null, level?: number): void {
    for (const {chunkId, node} of parts) {
      if (numberingId === null) {
        tx.removeKey(chunkId, node.nodeId, "attr:data-word-numbering"); tx.removeKey(chunkId, node.nodeId, "attr:data-word-level"); tx.set(chunkId, node.nodeId, "attr:data-word-numbering-off", "true");
      } else {
        const raw = node.attributes["data-word-level"], own = raw !== undefined && /^[0-8]$/.test(raw) ? Number(raw) : 0;
        tx.removeKey(chunkId, node.nodeId, "attr:data-word-numbering-off"); tx.set(chunkId, node.nodeId, "attr:data-word-numbering", numberingId); tx.set(chunkId, node.nodeId, "attr:data-word-level", String(level ?? own));
      }
    }
  }
  private async followingListParts(parts: readonly {chunkId:string;node:WordNodeView}[]): Promise<{chunkId:string;node:WordNodeView}[]> {
    const selected = new Set(parts.map(part => part.chunkId + ":" + part.node.nodeId));
    const last=parts[parts.length-1], result: {chunkId:string;node:WordNodeView}[]=[]; if(!last) return result;
    const id=last.node.attributes["data-word-numbering"], parent=this.loadedChunk(last.chunkId).projection.nodes.find(n=>n.nodeId===last.node.nodeId)?.parentId; if(!id) return result;
    const descriptors=this.styles.word.chunks, start=descriptors.findIndex(d=>d.chunkId===last.chunkId);
    for(let i=start;i<descriptors.length;i++){
      const descriptor=descriptors[i]!; if(i>start && descriptor.sectionIndex!==descriptors[start]!.sectionIndex) break;
      await this.ensure(descriptor.chunkId); const loaded=this.loadedChunk(descriptor.chunkId), parentById=new Map(loaded.projection.nodes.map(n=>[n.nodeId,n.parentId])), nodes=[...loaded.view.nodes.values()].filter(n=>n.text!==undefined), offset=i===start?nodes.findIndex(n=>n.nodeId===last.node.nodeId)+1:0;
      for(const node of nodes.slice(offset)) { const nodeParent=parentById.get(node.nodeId), sameParent=nodeParent===parent || parent===descriptors[start]!.rootNodeId && nodeParent===descriptor.rootNodeId; if(node.attributes["data-word-numbering"]!==id || !sameParent) return result; if (!selected.has(descriptor.chunkId + ":" + node.nodeId)) result.push({chunkId:descriptor.chunkId,node}); }
    }
    return result;
  }
  private paragraph(tx: WordTransaction, chunkId: string, parentId: string, position: string, at: number): string {
    const id = this.newId("p"), op = tx.insert(chunkId, at, WORD_V3_SEPARATOR + WORD_V3_SEPARATOR);
    tx.create(chunkId, id, parentId, position, "paragraph", "p");
    tx.set(chunkId, id, "textRange", { start: op.opId, end: item(op, 1) });
    tx.set(chunkId, id, "origins", []);
    tx.set(chunkId, id, "embeds", []);
    return id;
  }
  private cell(tx: WordTransaction, chunkId: string, rowId: string, position: string, at: number, style?: string): string {
    const id = this.newId("cell");
    tx.create(chunkId, id, rowId, position, "cell", "td");
    for (const [property, value] of Object.entries(wordCssProperties(style ?? ""))) tx.set(chunkId, id, "css:" + property, value);
    this.paragraph(tx, chunkId, id, "00000000", at);
    return id;
  }
  insertTable(after: WordNodeTarget, rows: number, columns: number): Promise<string> {
    return this.edit(async (tx) => {
      if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) || rows < 1 || columns < 1 || rows * columns > 10000)
        fail("Invalid table dimensions.");
      const { chunkId, node } = await this.target(after), parent = this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === node.nodeId)!.parentId, id = this.newId("table"), at = this.loadedChunk(chunkId).index.length;
      tx.create(chunkId, id, parent, this.positionAfter(chunkId, node.nodeId), "table", "table");
      tx.set(chunkId, id, "grid", Array(columns).fill(72));
      tx.set(chunkId, id, "css:width", "100%");
      tx.set(chunkId, id, "css:table-layout", "fixed");
      tx.set(chunkId, id, "css:border-collapse", "collapse");
      const groupId=this.tracking?this.newId("revision-group"):"";
      for (let r = 0; r < rows; r++) {
        const row = this.newId("row");
        this.structuralRevision(tx,chunkId,row,"rowInsert",{groupId});
        tx.create(chunkId, row, id, String(r).padStart(8, "0"), "row", "tr");
        for (let c = 0; c < columns; c++)
          this.cell(tx, chunkId, row, String(c).padStart(8, "0"), at, "border:1px solid #888;padding:4pt");
      }
      return id;
    });
  }
  private textParagraph(tx: WordTransaction, chunkId: string, parentId: string | null, position: string, text: string, pageBreak=false): string {
    if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(text)) fail("Invalid paragraph text.");
    const id=this.newId("p"),op=tx.insert(chunkId,this.loadedChunk(chunkId).index.length,WORD_V3_SEPARATOR+text+(pageBreak?WORD_V3_OBJECT:"")+WORD_V3_SEPARATOR);
    tx.create(chunkId,id,parentId,position,"paragraph","p");tx.set(chunkId,id,"textRange",{start:op.opId,end:item(op,text.length+(pageBreak?2:1))});tx.set(chunkId,id,"origins",[]);tx.set(chunkId,id,"embeds",pageBreak?[{itemId:item(op,text.length+1),kind:"br",source:{kind:"element",tagName:"br",attributes:{"data-node-id":this.newId("break"),"data-word-break":"page",style:"break-after:page"},children:[]},path:[]}]:[]);return id;
  }
  insertCoverPage(input: {readonly title:string;readonly subtitle?:string;readonly author?:string;readonly date?:string;readonly style?:"austin"|"banded"|"facet"|"grid"|"integral"|"slice"|"classic"|"modern"|"minimal"}): Promise<readonly string[]> {
    return this.edit(async tx=>{
      const presets={austin:{accent:"#2f5496",bg:"#eef4fc",color:"#1f3864"},banded:{accent:"#c55a11",bg:"#fff5ee",color:"#833c0c"},facet:{accent:"#548235",bg:"#f3f8ee",color:"#2e541c"},grid:{accent:"#44546a",bg:"#f2f4f7",color:"#222a35"},integral:{accent:"#7030a0",bg:"#f7f1fb",color:"#461b69"},slice:{accent:"#0070c0",bg:"#ecf6fc",color:"#00467a"}};
      const id=input.style==="classic"?"austin":input.style==="modern"?"slice":input.style==="minimal"?"grid":input.style??"austin",preset=presets[id];
      if(!preset||!input.title.trim()||[input.title,input.subtitle??"",input.author??"",input.date??""].some(value=>typeof value!=="string"||value.length>4096))fail("Invalid cover page.");
      const options=validateWordDocumentOptions({title:input.title.trim(),...input.author!==undefined?{properties:{creator:input.author.trim()}}:{}});
      const chunkId=this.definitionChunk();await this.ensure(chunkId);const view=this.loadedChunk(chunkId).view;
      for(const node of view.blocks)if(node.attributes["data-word-cover-page"]==="true")tx.deleted(chunkId,node.nodeId);
      const first=view.blocks.find(node=>node.attributes["data-word-cover-page"]!=="true"),parent=this.root(chunkId),right=first?this.loadedChunk(chunkId).projection.nodes.find(node=>node.nodeId===first.nodeId)!.position:undefined;
      let left:string|undefined;const ids:string[]=[];
      const properties=[{"background-color":preset.bg,"border-top":"6pt solid "+preset.accent,padding:"24pt 24pt 8pt 24pt","margin-bottom":"0pt","font-size":"28pt","font-weight":"700",color:preset.color},{"background-color":preset.bg,padding:"4pt 24pt 36pt 24pt","margin-bottom":"0pt","font-size":"15pt",color:preset.accent},{"background-color":preset.bg,padding:"48pt 24pt 24pt 24pt","margin-bottom":"0pt","font-size":"11pt",color:"#44546a"}];
      for(const[index,text]of[input.title,input.subtitle??"",(input.author??"")+(input.date?"　｜　"+input.date:"")].entries()){const position=this.between(left,right),nodeId=this.textParagraph(tx,chunkId,parent,position,text,index===2);left=position;ids.push(nodeId);tx.set(chunkId,nodeId,"attr:data-word-cover-page","true");for(const[key,value]of Object.entries(properties[index]!))if(value!==undefined)tx.set(chunkId,nodeId,"css:"+key,value);}
      this.documentOptions(tx,chunkId,options);
      return ids;
    });
  }
  removeCoverPage(): Promise<void> { return this.edit(async tx=>{for(const descriptor of this.styles.word.chunks.filter(d=>d.sectionIndex!==undefined)){const view=await this.ensure(descriptor.chunkId);for(const node of view.blocks)if(node.attributes["data-word-cover-page"]==="true")tx.deleted(view.chunkId,node.nodeId);}}); }
  async insertBuildingBlock(target: WordNodeTarget, blockId: string | NonNullable<WordMetadata["buildingBlocks"]>[number]): Promise<void> {
    const definition=typeof blockId==="string"?this.styles.word.metadata.word?.buildingBlocks?.find(block=>block.id===blockId)??fail("Unknown building block."):blockId;
    const content=wordBuildingBlockContent(definition.html),part=await this.target(target);if(part.node.text===undefined)fail("Building blocks require a paragraph insertion point.");
    const point={chunkId:part.chunkId,nodeId:part.node.nodeId,offset:part.node.text.length};await this.pasteContent({anchor:point,focus:point},content);
  }
  private checkRemovalBoundaries(node:WordNodeView):void{
    if(node.text!==undefined)protectInlineBoundaries(node,0,node.text.length);
    for(const child of node.children)this.checkRemovalBoundaries(child);
  }
  removeNode(target:WordNodeTarget):Promise<void>{
    return this.edit(async tx=>{
      const {chunkId,node}=await this.target(target);
      if(node.nodeId===this.root(chunkId))fail("Cannot remove a document chunk root.");
      this.checkRemovalBoundaries(node);
      tx.deleted(chunkId,node.nodeId);
    });
  }
  splitTable(target: WordNodeTarget, atRow: number): Promise<string> {
    return this.edit(async tx => {
      const { chunkId, node } = await this.target(target), layout = wordTableLayout(node);
      if (!Number.isInteger(atRow) || atRow < 1 || atRow >= layout.rows.length)
        fail("Split row must be inside the table.");
      if (layout.cells.some(cell => cell.row < atRow && cell.row + cell.rowSpan > atRow))
        fail("A vertical merge crosses the split row.");

      const { projection } = this.loadedChunk(chunkId), root = this.root(chunkId);
      const tree = new Map(projection.nodes.map(n => [n.nodeId, n]));
      const source = tree.get(node.nodeId)!, id = this.newId("table");
      const position = this.positionAfter(chunkId, node.nodeId);
      // A paragraph separates the two grids. Word joins adjacent tables with the same style.
      this.textParagraph(tx, chunkId, source.parentId, this.between(source.position, position), "");
      tx.create(chunkId, id, source.parentId, position, "table", "table");
      for (const [key, value] of Object.entries(node.properties))
        if (key.startsWith("css:") || key.startsWith("attr:") ||
            ["grid", "lookMask", "rowBandSize", "columnBandSize"].includes(key))
          tx.set(chunkId, id, key, value);

      const tail = layout.rows.slice(atRow);
      for (const row of tail) {
        const previous = tree.get(row.nodeId)!;
        tx.op(chunkId,
          { kind: "tree-move", nodeId: row.nodeId, parentId: id, position: previous.position },
          { kind: "tree-move", nodeId: row.nodeId, parentId: previous.parentId, position: previous.position });
      }

      // Native table styles bind individual rows, cells, paragraphs and inline source IDs.
      for (const [key, raw] of Object.entries(projection.properties[root] ?? {})) {
        if (!key.startsWith("record:tables:")) continue;
        const record = raw as unknown as WordRecord;
        const table = record.value as unknown as WordMetadata["tables"][number];
        if (table.nodeId !== node.nodeId) continue;
        const first = { ...table }, second = { ...table, nodeId: id };
        if (table.styleContexts) {
          const moved = new Set<string>();
          for (const row of tail) reserveNodeIds(row, moved);
          first.styleContexts = table.styleContexts.filter(c => !moved.has(c.nodeId));
          second.styleContexts = table.styleContexts
            .filter(c => c.nodeId === node.nodeId || moved.has(c.nodeId))
            .map(c => c.nodeId === node.nodeId ? { ...c, nodeId: id } : c);
        }
        if (table.continuationFormats) {
          first.continuationFormats = table.continuationFormats.filter(c => c.row < atRow);
          second.continuationFormats = table.continuationFormats
            .filter(c => c.row >= atRow).map(c => ({ ...c, row: c.row - atRow }));
        }
        tx.set(chunkId, root, key, { ...record, value: first });
        tx.set(chunkId, root, "record:tables:" + id, { ...record, index: 1000000 + this.serial, value: second });
        break;
      }
      return id;
    });
  }
  setTableStyleOptions(target:WordNodeTarget,flags:{readonly firstRow?:boolean;readonly lastRow?:boolean;readonly bandedRows?:boolean;readonly firstColumn?:boolean;readonly lastColumn?:boolean;readonly bandedCols?:boolean}):Promise<void>{
    return this.edit(async tx=>{const{chunkId,node}=await this.target(target);wordTableLayout(node);let mask=Number(node.properties.lookMask??0x4a0);const bits={firstRow:0x20,lastRow:0x40,firstColumn:0x80,lastColumn:0x100,bandedRows:0x200,bandedCols:0x400};for(const[key,value]of Object.entries(flags)){if(!(key in bits)||typeof value!=="boolean")fail("Invalid table style option.");const bit=bits[key as keyof typeof bits],enabled=key.startsWith("banded")?!value:value;mask=enabled?mask|bit:mask&~bit;}tx.set(chunkId,node.nodeId,"lookMask",mask);});
  }
  distributeTableColumns(target: WordNodeTarget): Promise<void> {return this.edit(async tx=>{const{chunkId,node}=await this.target(target),layout=wordTableLayout(node),grid=node.properties.grid as readonly number[]|undefined,width=grid?.reduce((a,b)=>a+b,0)??layout.columns*72;tx.set(chunkId,node.nodeId,"grid",Array(layout.columns).fill(width/layout.columns));});}
  distributeTableRows(target: WordNodeTarget): Promise<void> {return this.edit(async tx=>{const{chunkId,node}=await this.target(target),rows=wordTableLayout(node).rows,height=rows.reduce((sum,row)=>sum+(parseFloat(String(row.properties["css:height"]??"24"))||24),0)/rows.length;for(const row of rows){tx.set(chunkId,row.nodeId,"css:height",height+"pt");tx.set(chunkId,row.nodeId,"css:--word-row-height-rule","atLeast");}});}
  sortTable(target: WordNodeTarget, column: number, options:{readonly descending?:boolean;readonly numeric?:boolean;readonly header?:boolean}={}): Promise<void> {
    return this.edit(async tx=>{const{chunkId,node}=await this.target(target),layout=wordTableLayout(node);if(!Number.isInteger(column)||column<0||column>=layout.columns||layout.cells.some(cell=>cell.rowSpan>1))fail("Table sorting requires an unmerged sort column.");const text=(node:WordNodeView):string=>node.text??node.children.map(text).join(" "),rows=layout.rows.slice(options.header===false?0:1).map((row,index)=>({row,index,value:text(layout.cells.find(c=>c.row===layout.rows.indexOf(row)&&c.col===column)?.node??row)}));rows.sort((a,b)=>{const compared=options.numeric?Number(a.value)-Number(b.value):a.value.localeCompare(b.value,"zh-CN");return (options.descending?-1:1)*(Number.isNaN(compared)?0:compared)||a.index-b.index;});for(const[at,{row}]of rows.entries()){const old=this.loadedChunk(chunkId).projection.nodes.find(n=>n.nodeId===row.nodeId)!;tx.op(chunkId,{kind:"tree-move",nodeId:row.nodeId,parentId:old.parentId,position:String(at+(options.header===false?0:1)).padStart(8,"0")},{kind:"tree-move",nodeId:row.nodeId,parentId:old.parentId,position:old.position});}});
  }
  /** Transfer the original item ranges into a new paragraph owner without copying text. */
  private paragraphFromRange(tx:WordTransaction,chunkId:string,parentId:string|null,position:string,source:WordNodeView,start:ItemId,end:ItemId,from:number,to:number,seenIds:Set<string>):string{
    const id=this.newId("p"),index=this.loadedChunk(chunkId).index,aliases=new Map<string,string>();
    const path=(values:readonly WordSourceElement[]):readonly WordSourceElement[]=>values.map(value=>{const old=value.attributes["data-node-id"];if(!old)return value;let alias=aliases.get(old);if(!alias&&seenIds.has(old)){alias=this.newId("inline");aliases.set(old,alias);}return alias?{...value,attributes:{...value.attributes,"data-node-id":alias}}:value;});
    const origins:WordInlineOrigin[]=[];
    for(const origin of source.properties.origins as unknown as readonly WordInlineOrigin[]??[]){const range=index.range(origin.start,origin.end);if(!range)continue;const a=Math.max(from,range.from),b=Math.min(to,range.to);if(b<=a)continue;origins.push({...origin,start:index.itemAt(a),end:index.itemAt(b-1),path:path(origin.path),...origin.hyperlinkNodeId&&aliases.has(origin.hyperlinkNodeId)?{hyperlinkNodeId:aliases.get(origin.hyperlinkNodeId)!}:{}});}
    const embeds=(source.properties.embeds as unknown as readonly WordEmbed[]??[]).filter(embed=>{const at=index.locate(embed.itemId);return at&&!at.deleted&&at.offset>=from&&at.offset<to;}).map(embed=>({...embed,path:path(embed.path)}));
    tx.create(chunkId,id,parentId,position,"paragraph","p");for(const[key,value]of Object.entries(source.properties))if(key.startsWith("attr:")||key.startsWith("css:"))tx.set(chunkId,id,key,value);
    tx.set(chunkId,id,"textRange",{start,end});tx.set(chunkId,id,"origins",origins);tx.set(chunkId,id,"embeds",embeds);
    for(const origin of origins)for(const value of origin.path)if(value.attributes["data-node-id"])seenIds.add(value.attributes["data-node-id"]);
    for(const origin of source.properties.origins as unknown as readonly WordInlineOrigin[]??[]){const range=index.range(origin.start,origin.end);if(range&&range.from<to&&range.to>from)for(const value of origin.path)if(value.attributes["data-node-id"])seenIds.add(value.attributes["data-node-id"]);}
    for(const[key,value]of Object.entries(this.loadedChunk(chunkId).projection.properties[this.root(chunkId)]??{})){
      if(!key.startsWith("record:"))continue;const record=value as unknown as {field:string;index:number;value:Record<string,KernelValue>},original=record.value.nodeId;if(typeof original!=="string"||!aliases.has(original))continue;const alias=aliases.get(original)!,next:Record<string,KernelValue>={...record.value,nodeId:alias};
      if(record.field==="revisions"){const group=record.value.groupId??record.value.revisionId??original;Object.assign(next,{revisionId:this.newId("revision"),groupId:group});tx.set(chunkId,this.root(chunkId),key,{...record,value:{...record.value,groupId:group}});}
      if(record.field==="nativeFragments"&&typeof next.nativeId==="string"){const old=next.nativeId;Object.assign(next,{nativeId:this.newId("native"),...next.fragmentFormat==="json"&&!next.fragmentKey?{fragmentKey:old}:{}});const ref=this.loadedChunk(chunkId).projection.properties[original]?.["nativeResidual:"+old];if(ref&&typeof ref==="object"&&!Array.isArray(ref))tx.set(chunkId,alias,"nativeResidual:"+next.nativeId,{...ref,nativeId:next.nativeId});}
      tx.set(chunkId,this.root(chunkId),`record:${record.field}:${alias}:${this.serial}`,{...record,index:1000000+this.serial,value:next});
    }
    return id;
  }
  textToTable(targets:WordNodeTarget|readonly WordNodeTarget[],separator="\t"):Promise<string>{
    return this.edit(async tx=>{
      if(!["\t",",",";"," "].includes(separator))fail("Invalid table separator.");
      const parts=await this.paragraphTargets(targets);if(!parts.length||new Set(parts.map(p=>p.chunkId)).size!==1)fail("Text conversion requires selected paragraphs in one chunk.");
      const chunkId=parts[0]!.chunkId,index=this.loadedChunk(chunkId).index,projection=this.loadedChunk(chunkId).projection;
      parts.sort((a,b)=>{const x=projection.nodes.find(node=>node.nodeId===a.node.nodeId)!,y=projection.nodes.find(node=>node.nodeId===b.node.nodeId)!;return x.position<y.position?-1:x.position>y.position?1:0;});
      const parents=new Set(parts.map(part=>projection.nodes.find(node=>node.nodeId===part.node.nodeId)!.parentId));if(parents.size!==1)fail("Text conversion requires sibling paragraphs.");
      const lines:{node:WordNodeView;cells:{start:ItemId;end:ItemId;from:number;to:number}[]}[]=[];
      for(const{node}of parts){const text=node.text!,tabs=new Set((node.runs??[]).filter(run=>run.embed?.kind==="tab").map(run=>run.from));let lineStart=0,cellStart=0,cells:{start:ItemId;end:ItemId;from:number;to:number}[]=[];
        for(let at=0;at<=text.length;at++){const end=at===text.length,newline=text[at]==="\n",delimiter=text[at]===separator||separator==="\t"&&tabs.has(at);if(!end&&!newline&&!delimiter)continue;cells.push({start:cellStart===0?node.textRange!.start:index.itemAt(node.from!+cellStart-1),end:end?node.textRange!.end:index.itemAt(node.from!+at),from:node.from!+cellStart,to:node.from!+at});cellStart=at+1;if(end||newline){lines.push({node,cells});cells=[];lineStart=at+1;cellStart=lineStart;}}
      }
      const columns=Math.max(...lines.map(line=>line.cells.length));if(!columns||columns*lines.length>10000)fail("Invalid converted table dimensions.");
      const first=parts[0]!,source=projection.nodes.find(node=>node.nodeId===first.node.nodeId)!,id=this.newId("table"),left=projection.nodes.filter(node=>node.parentId===source.parentId&&!node.deleted&&node.position<source.position).sort((a,b)=>a.position<b.position?1:-1)[0]?.position;
      tx.create(chunkId,id,source.parentId,this.between(left,source.position),"table","table");tx.set(chunkId,id,"grid",Array(columns).fill(72));tx.set(chunkId,id,"css:width","100%");tx.set(chunkId,id,"css:table-layout","fixed");const seen=new Set<string>();
      for(const[rowIndex,line]of lines.entries()){const row=this.newId("row");tx.create(chunkId,row,id,String(rowIndex).padStart(8,"0"),"row","tr");for(let col=0;col<columns;col++){const cell=this.newId("cell");tx.create(chunkId,cell,row,String(col).padStart(8,"0"),"cell","td");tx.set(chunkId,cell,"css:border","1px solid #888");const range=line.cells[col];if(range)this.paragraphFromRange(tx,chunkId,cell,"0",line.node,range.start,range.end,range.from,range.to,seen);else this.textParagraph(tx,chunkId,cell,"0","");}}
      for(const part of parts)tx.deleted(chunkId,part.node.nodeId);return id;
    });
  }
  tableToText(target:WordNodeTarget,separator="\t"):Promise<readonly string[]>{
    return this.edit(async tx=>{
      if(!["\t",",",";"," "].includes(separator))fail("Invalid table separator.");const{chunkId,node}=await this.target(target),layout=wordTableLayout(node),loaded=this.loadedChunk(chunkId),source=loaded.projection.nodes.find(n=>n.nodeId===node.nodeId)!,siblings=loaded.projection.nodes.filter(n=>n.parentId===source.parentId&&n.position>source.position&&!n.deleted).sort((a,b)=>a.position<b.position?-1:1),right=siblings[0]?.position,ids:string[]=[];
      const paragraphs=(node:WordNodeView):WordNodeView[]=>node.text!==undefined?[node]:node.children.flatMap(paragraphs),rows=layout.rows.map((_,row)=>layout.cells.filter(cell=>cell.row===row).sort((a,b)=>a.col-b.col).flatMap(cell=>paragraphs(cell.node).map((paragraph,index)=>({paragraph,separator:index?"\n":separator}))));
      for(const row of rows)for(let at=1;at<row.length;at++)if(row[at-1]!.paragraph.to!>row[at]!.paragraph.from!)fail("Table text conversion requires ordered cell item ranges.");
      let left=source.position;
      for(const row of rows){const first=row[0]?.paragraph,last=row[row.length-1]?.paragraph,position=this.between(left,right);left=position;if(!first||!last){ids.push(this.textParagraph(tx,chunkId,source.parentId,position,""));continue;}
        const id=this.newId("p");tx.create(chunkId,id,source.parentId,position,"paragraph","p");for(const[key,value]of Object.entries(first.properties))if(key.startsWith("attr:")||key.startsWith("css:"))tx.set(chunkId,id,key,value);tx.set(chunkId,id,"textRange",{start:first.textRange!.start,end:last.textRange!.end});
        const origins=row.flatMap(({paragraph})=>paragraph.properties.origins as unknown as readonly WordInlineOrigin[]??[]),embeds=row.flatMap(({paragraph})=>paragraph.properties.embeds as unknown as readonly WordEmbed[]??[]);
        for(let at=1;at<row.length;at++){const previous=row[at-1]!.paragraph,next=row[at]!.paragraph;tx.delete(chunkId,loaded.index.spans(previous.to!,next.from!));tx.insert(chunkId,previous.to!,row[at]!.separator);}
        tx.set(chunkId,id,"origins",origins);tx.set(chunkId,id,"embeds",embeds);ids.push(id);
      }
      tx.deleted(chunkId,node.nodeId);return ids;
    });
  }
  private readonly drawingRecords = new WeakMap<WordChunkView,readonly DeepReadonly<WordDrawing>[]>();
  getDrawings(): readonly DeepReadonly<WordDrawing>[] {
    const result:DeepReadonly<WordDrawing>[]=[...this.styles.word.metadata.word?.drawings??[]];
    for(const loaded of this.loaded.values()){const view=loaded.view;let records=this.drawingRecords.get(view);if(!records){const ids=new Set(view.nodes.keys()),source=(node:import("./types.js").WordSourceNode):void=>{if(node.kind!=="element")return;if(node.attributes["data-node-id"])ids.add(node.attributes["data-node-id"]);for(const child of node.children)source(child);};for(const node of view.nodes.values()){if(node.properties.opaque)source(node.properties.opaque as unknown as WordSourceElement);for(const run of node.runs??[]){for(const path of run.path)source(path);if(run.embed)source(run.embed.source);}}records=view.records.filter(record=>record.field==="drawings"&&ids.has((record.value as unknown as WordDrawing).nodeId)).map(record=>record.value as unknown as WordDrawing);this.drawingRecords.set(view,records);}result.push(...records);}
    return result;
  }
  /** No page reads for a saved document, even if thousands of objects exist. */
  getDrawingDirectory(story?: "main" | { rootNodeId: string }): readonly DrawingEntry[] {
    const entries = (this.styles.word.drawingDirectory ?? []).filter(entry => !this.loaded.has(entry.chunkId));
    for (const { view } of this.loaded.values()) entries.push(...drawingEntries(view));
    return story ? entries.filter(entry => entry.storyRootId === (story === "main" ? undefined : story.rootNodeId)) : entries;
  }
  async prepareDrawingDirectory(): Promise<void> {
    await this.ensureChunksLoaded(this.styles.word.drawingDeltaChunks ?? []);
  }
  async readDrawings(): Promise<readonly DeepReadonly<WordDrawing>[]> {
    await this.prepareDrawingDirectory();
    const owners = new Set(this.getDrawingDirectory().map(entry => entry.chunkId));
    await this.ensureChunksLoaded([...owners]);
    return this.getDrawings();
  }
  private createDrawingStory(tx: WordTransaction, chunkId: string, content: string | DrawingStoryCopy | null, kind: PageStory | "textBox" | "footnote" | "endnote" = "textBox", note?: { noteId:string; type:"normal"|"separator"|"continuationSeparator"|"continuationNotice" }): string {
    const root = this.root(chunkId), storyId = this.newId(kind), rootNodeId = this.newId("story");
    tx.create(chunkId, rootNodeId, root, "z" + storyId, "story", "div");
    tx.set(chunkId, rootNodeId, "attr:data-office-story", kind);
    tx.set(chunkId, rootNodeId, "attr:data-story-id", storyId);
    let paragraphId: string | undefined;
    if (note && typeof content==="string") {
      paragraphId=this.newId("p");
      const isNumber=note.type==="normal",marker = isNumber || !content && note.type!=="continuationNotice";
      const body=(marker?WORD_V3_OBJECT:"")+content;
      tx.create(chunkId,paragraphId,rootNodeId,"0","paragraph","p");
      const op=tx.insert(chunkId,this.loadedChunk(chunkId).index.length,WORD_V3_SEPARATOR+body+WORD_V3_SEPARATOR);
      tx.set(chunkId,paragraphId,"textRange",{start:op.opId,end:item(op,body.length+1)});
      tx.set(chunkId,paragraphId,"origins",[]);
      tx.set(chunkId,paragraphId,"embeds",marker?[{kind:"native-inline",path:[],itemId:item(op,1),source:{
        kind:"element",tagName:"span",attributes:{"data-node-id":this.newId("mark"),...(isNumber?{"data-word-note-number":"true"}:{"data-word-note-separator":note.type})},
        children:isNumber?[{kind:"text",text:WORD_V3_OBJECT}]:[],
      }}]:[]);
    } else if (content===null) {
      paragraphId=this.newId("p");
      tx.create(chunkId,paragraphId,rootNodeId,"0","paragraph","p");
      const op=tx.insert(chunkId,this.loadedChunk(chunkId).index.length,WORD_V3_SEPARATOR+WORD_V3_OBJECT+WORD_V3_SEPARATOR);
      tx.set(chunkId,paragraphId,"textRange",{start:op.opId,end:item(op,2)});
      tx.set(chunkId,paragraphId,"origins",[]);
    } else if (typeof content === "string") paragraphId = this.textParagraph(tx, chunkId, rootNodeId, "0", content);
    else {
      // Clone source identities together with their semantic records. A bookmark
      // link has no URL mark and cannot be reconstructed from formatted text.
      const ids = new Map<string, string>();
      const fresh = (original: string): string => {
        let id = ids.get(original);
        if (!id) ids.set(original, id = this.newId("box"));
        return id;
      };
      const clone = (source: WordSourceElement): WordSourceElement => {
        const attributes = { ...source.attributes };
        for (const key of ["data-node-id", "data-word-field-result"])
          if (attributes[key]) attributes[key] = fresh(attributes[key]);
        return { ...source, attributes, children: source.children.map(child => child.kind === "element" ? clone(child) : child) };
      };
      const append = (parent: string, nodes: readonly WordNodeView[]): void => {
        for (const [index, node] of nodes.entries()) {
          const id = fresh(node.nodeId);
          tx.create(chunkId, id, parent, String(index).padStart(8, "0"), node.kind, node.tagName);
          for (const [key, value] of Object.entries(node.properties))
            if (key.startsWith("css:") || (key.startsWith("attr:") && key !== "attr:data-node-id") || key === "grid" || key === "sourceIdentity" && !value)
              tx.set(chunkId, id, key, value);
          if (node.text === undefined) { append(id, node.children); continue; }
          paragraphId ??= id;
          const op = tx.insert(chunkId, this.loadedChunk(chunkId).index.length, WORD_V3_SEPARATOR + node.text + WORD_V3_SEPARATOR);
          tx.set(chunkId, id, "textRange", { start: op.opId, end: item(op, node.text.length + 1) });
          const origins: WordInlineOrigin[] = [], embeds: WordEmbed[] = [];
          for (const run of node.runs ?? []) {
            const start = item(op, run.from + 1), end = item(op, run.to), path = run.path.map(clone);
            if (run.embed) embeds.push({ ...run.embed, itemId: start, path, source: clone(run.embed.source) });
            else if (path.length) origins.push({ start, end, path,
              ...(run.sourceHyperlinkNodeId ? { hyperlinkNodeId: fresh(run.sourceHyperlinkNodeId) } : {}) });
            for (const [key, value] of Object.entries(run.marks)) tx.op(chunkId, {
              kind: "mark", start, end, key: key as KernelMarkKey, value, expand: "none", context: [],
            });
          }
          tx.set(chunkId, id, "origins", origins);
          tx.set(chunkId, id, "embeds", embeds);
        }
      };
      append(rootNodeId, content.blocks);
      for (const { field, value } of content.records) {
        const record = value as unknown as { nodeId: string; textStoryId?: string; endNodeId?: string; resultNodeIds?: string[]; styleContexts?: { nodeId: string }[] };
        const nodeId = ids.get(record.nodeId);
        if (!nodeId) continue;
        const nested=record.textStoryId && content.children?.get(record.textStoryId);
        tx.set(chunkId, root, "record:" + field + ":" + nodeId, {
          field, index: 1000000 + this.serial, value: { ...record, nodeId,
            ...(nested?{textStoryId:this.createDrawingStory(tx,chunkId,nested)}:{}),
            ...(record.endNodeId ? { endNodeId: fresh(record.endNodeId) } : {}),
            ...(record.resultNodeIds ? { resultNodeIds: record.resultNodeIds.map(fresh) } : {}),
            ...(record.styleContexts ? { styleContexts: record.styleContexts.map(ctx => ({ ...ctx, nodeId: fresh(ctx.nodeId) })) } : {}),
          },
        });
      }
    }
    if (!paragraphId) fail("Missing text box paragraph.");
    tx.set(chunkId, root, "record:storyDefinitions:" + storyId, {
      field: "storyDefinitions", index: 1000000 + this.serial,
      value: { chunkId, story: { storyId, rootNodeId, kind }, ...(note?{note:{...note,kind,storyId}}:{}), source: { kind: "chunks", chunkIds: [chunkId], nodeId: rootNodeId }, paragraphId },
    });
    return storyId;
  }
  /** Attach the first editable paragraph to the existing shape in one undo step. */
  ensureDrawingText(nodeId: string): Promise<void> {
    return this.edit(async tx => {
      const chunkId = await this.drawingOwner(nodeId);
      const entry = this.drawingDefinitions(chunkId).get(nodeId)!, drawing = entry.record.value;
      if (drawing.kind !== "shape" && drawing.kind !== "textBox") return fail("请选择一个形状或文本框。");
      if (drawing.textStoryId) return;
      const textStoryId = this.createDrawingStory(tx, chunkId, "");
      tx.set(chunkId, this.root(chunkId), entry.key, { ...entry.record, value: WordDrawingSchema.parse({ ...drawing, textStoryId }) });
    });
  }
  insertWordDrawing(target:WordNodeTarget,offset:number,input:{readonly geometry:WordDrawing["geometry"];readonly layout:WordDrawingLayout;readonly object:z.infer<typeof WordDrawingInputSchema>;readonly properties?:Readonly<Record<string,string>>}):Promise<string>{
    return this.edit(async tx=>{const geometry=DrawingGeometrySchema.parse(input.geometry),layout=WordDrawingLayoutSchema.parse(input.layout),object=WordDrawingInputSchema.parse(input.object),properties=input.properties??{};validateWordProperties(properties);const part=(await this.textParts(target,offset))[0]!,{chunkId,node}=part,id=this.newId("drawing");
      if(object.kind==="connector"){tx.rerouteChunks.add(chunkId);tx.bindingChanges.add(id);}
      if(object.kind==="image")fail("Use authorized image commands for this object.");
      if(object.kind!=="connector" && (!(geometry.width>0)||!(geometry.height>0)))fail("Word drawings need positive dimensions.");
      const storyId = object.kind === "textBox" || (object.kind === "shape" && object.text !== undefined)
        ? this.createDrawingStory(tx, chunkId, object.text ?? "") : undefined;
      const definition=WordDrawingSchema.parse({nodeId:id,geometry,layout,...(object.kind==="chart"?{kind:"chart",chart:editedChart(object.chart)}:object.kind==="shape"?{kind:"shape",preset:object.preset,...storyId?{textStoryId:storyId}:{}}:object.kind==="textBox"?{kind:"textBox",textStoryId:storyId}:{kind:"connector",connector:object.kind==="connector"?object.connector:{routing:"straight"}})});
      const op=tx.insert(chunkId,node.from!+part.from,WORD_V3_OBJECT),source:WordSourceElement={kind:"element",tagName:"span",attributes:{"data-node-id":id,"data-word-drawing":definition.kind,...Object.keys(properties).length?{style:Object.entries(properties).map(([k,v])=>k+":"+v).join(";")}:{}},children:[{kind:"text",text:WORD_V3_OBJECT}]};tx.set(chunkId,node.nodeId,"embeds",[...(tx.value(chunkId,node.nodeId,"embeds") as unknown as WordEmbed[]??[]),{itemId:op.opId,kind:"drawing",source,path:[]}]);tx.set(chunkId,this.root(chunkId),`record:drawings:${id}`,{field:"drawings",index:1000000+this.serial,value:definition});return id;
    });
  }
  getWordEquation(nodeId:string):DeepReadonly<WordEquationValue>|undefined{
    for(const {view} of this.loaded.values()) {
      const record=view.records.find(record=>record.field==="equations"&&(record.value as {nodeId?:string}).nodeId===nodeId);
      if(record && hasWordObject(view,nodeId)) return record.value as unknown as WordEquationValue;
    }
    return undefined;
  }
  insertWordEquation(target:WordNodeTarget,offset:number,input:EquationInput):Promise<string>{
    const nodeId=this.newId("equation"),value=equationValue(nodeId,input);
    return this.edit(async tx=>{
      const {chunkId,node,from}=(await this.textParts(target,offset))[0]!;
      const op=tx.insert(chunkId,node.from!+from,WORD_V3_OBJECT);
      const source:WordSourceElement={kind:"element",tagName:"span",attributes:{"data-node-id":nodeId,"data-word-equation":"true"},children:[{kind:"text",text:WORD_V3_OBJECT}]};
      const embeds=(node.properties.embeds??[]) as unknown as WordEmbed[];
      tx.set(chunkId,node.nodeId,"embeds",[...embeds,{itemId:op.opId,kind:"equation",source,path:[]}]);
      tx.set(chunkId,this.root(chunkId),"record:equations:"+nodeId,{field:"equations",index:1000000+this.serial,value});
      return nodeId;
    });
  }
  setWordEquation(nodeId:string,input:EquationInput):Promise<void>{
    return this.edit(async tx=>{
      const chunkId=await this.objectOwner(nodeId),root=this.root(chunkId);
      const entry=Object.entries(this.loadedChunk(chunkId).projection.properties[root]??{}).find(([key,raw])=>{
        const record=raw as unknown as WordRecord;
        return key.startsWith("record:")&&record.field==="equations"&&(record.value as {nodeId?:string}).nodeId===nodeId;
      })??fail("请选择有效的公式。");
      const record=entry[1] as unknown as WordRecord;
      tx.set(chunkId,root,entry[0],{...record,value:equationValue(nodeId,input,record.value as unknown as WordEquationValue)});
    });
  }
  private routeConnectors(tx:WordTransaction,chunkId:string):void {
    const root=this.root(chunkId), definitions=this.drawingDefinitions(chunkId),anchors=new Set<string>();
    for(const op of tx.operations) {
      if(op.chunkId!==chunkId || op.payload.kind!=="map-set")continue;
      const {nodeId,key,value}=op.payload;
      if(key==="embeds"||key==="opaque")anchors.add(nodeId);
      if(nodeId!==root||!key.startsWith("record:"))continue;
      const record=value as unknown as DrawingDefinition["record"];
      if(record?.field==="drawings")definitions.set(record.value.nodeId,{key,record});
    }
    const drawings:WordDrawing[]=[];
    for(const {key} of definitions.values()) {
      const record=tx.value(chunkId,root,key) as unknown as DrawingDefinition["record"]|undefined;
      if(!record)continue;
      const drawing=record.value;
      drawings.push(drawing.kind==="connector"?{...drawing,connector:{...drawing.connector}}:drawing);
    }
    const updates=routedConnections({drawings,view:this.loadedChunk(chunkId).view,anchors,strict:tx.bindingChanges,
      value:(id,key)=>tx.value(chunkId,id,key)});
    for(const value of updates) {
      const {record,key}=definitions.get(value.nodeId)!;
      tx.set(chunkId,root,key,{...record,value});
    }
  }
  private async drawingOwner(nodeId: string): Promise<string> {
    const hasDrawing = (view: WordChunkView) => view.records.some(record =>
      record.field === "drawings" && (record.value as unknown as WordDrawing).nodeId === nodeId);
    const known = wordNodeChunk(this.styles.word, nodeId);
    if (known && hasDrawing(await this.ensure(known))) return known;
    for (const { view } of this.loaded.values()) if (hasDrawing(view)) return view.chunkId;
    for (const chunkId of this.styles.word.drawingDeltaChunks ?? [])
      if (!this.loaded.has(chunkId) && hasDrawing(await this.ensure(chunkId))) return chunkId;
    return fail("Unknown Word drawing.");
  }
  private async updateDrawingTransaction(tx: WordTransaction, nodeId: string, changes: WordDrawingChanges): Promise<void> {
    if (changes.name !== undefined && (typeof changes.name !== "string" || changes.name.length > 256)) fail("Invalid drawing name.");
    if (changes.hidden !== undefined && typeof changes.hidden !== "boolean") fail("Invalid drawing visibility.");
    const properties = changes.properties ?? {};
    validateWordProperties(properties);
    const chunkId = await this.drawingOwner(nodeId), root = this.root(chunkId);
    const { key, record } = this.drawingDefinitions(chunkId).get(nodeId)!;
    const current = (tx.value(chunkId, root, key) as unknown as DrawingDefinition["record"]) ?? record;
    const old = current.value, layout = { ...old.layout,
      ...Object.fromEntries(Object.entries(changes.layout ?? {}).filter(([, value]) => value !== undefined)),
      ...changes.hidden === undefined ? {} : { hidden: changes.hidden },
      ...changes.zOrder === undefined ? {} : { zOrder: changes.zOrder } };
    for (const field of ["alignH", "alignV"] as const) if (layout[field] === null) delete layout[field];
    if (changes.crop && (old.kind !== "image" || changes.crop.left + changes.crop.right >= 1 || changes.crop.top + changes.crop.bottom >= 1)) fail("图片裁剪范围无效。");
    if(changes.connector) {
      if(old.kind!=="connector") fail("请选择连接线。");
      tx.bindingChanges.add(nodeId);
    }
    if(changes.geometry||changes.connector||changes.layout) tx.rerouteChunks.add(chunkId);
    if ((changes.chart||changes.replaceChart) && old.kind !== "chart") fail("请选择图表。");
    if (Object.keys(changes).some(field => field !== "properties")) {
      const next = WordDrawingSchema.parse({ ...old,
        ...changes.crop ? { crop: changes.crop } : {},
        ...changes.connector ? { connector: changes.connector } : {},
        ...(changes.replaceChart || changes.chart) && old.kind === "chart" ? {chart:editedChart(changes.replaceChart??changes.chart!,old.chart,!!changes.replaceChart)} : {},
        ...changes.name !== undefined ? { name: changes.name } : {},
        ...changes.geometry ? { geometry: changes.geometry } : {}, layout });
      tx.set(chunkId, root, key, { ...current, value: next });
    }
    const paint=changes.fillColor!==undefined||changes.strokeColor!==undefined||changes.strokeWidth!==undefined;
    if (!Object.keys(properties).length && !paint) return;
    const update = (source: WordSourceElement): WordSourceElement => {
      if (source.attributes["data-node-id"] === nodeId) {
        const style = wordCssProperties(source.attributes.style ?? "");
        for(const [key,value] of [["--office-fill",changes.fillColor],["--office-line",changes.strokeColor]] as const) {
          if(value===undefined) continue;
          if(value!==null && !/^#[a-fA-F0-9]{6}$/.test(value)) fail("Invalid drawing paint.");
          for(const name of Object.keys(style)) if(name.startsWith(key+"-") && name!==key+"-width") delete style[name];
          style[key+"-kind"]=value===null?"none":"solid";
          if(value!==null) style[key+"-color"]=value;
          if(key==="--office-fill") style["background-color"]=value??"transparent";
        }
        if(changes.strokeWidth!==undefined) {
          if(!Number.isFinite(changes.strokeWidth)||changes.strokeWidth<0) fail("Invalid drawing stroke width.");
          style["--office-line-width"]=changes.strokeWidth+"pt";
        }
        for (const [name, value] of Object.entries(properties)) value === null ? delete style[name] : style[name] = value;
        return { ...source, attributes: { ...source.attributes, style: Object.entries(style).map(([k, v]) => k + ":" + v).join(";") } };
      }
      for (const [i, child] of source.children.entries()) if (child.kind === "element") {
        const next = update(child);
        if (next !== child) {
          const children = [...source.children]; children[i] = next;
          return { ...source, children };
        }
      }
      return source;
    };
    for (const node of this.loadedChunk(chunkId).view.nodes.values()) {
      if ((node.properties.embeds as readonly KernelValue[] | undefined)?.length) {
        const embeds = tx.value(chunkId, node.nodeId, "embeds") as unknown as readonly WordEmbed[];
        for (const [i, embed] of embeds.entries()) {
          const source = update(embed.source);
          if (source === embed.source) continue;
          const next = [...embeds]; next[i] = { ...embed, source };
          tx.set(chunkId, node.nodeId, "embeds", next);
          return;
        }
      }
      if (node.properties.opaque) {
        const source = tx.value(chunkId, node.nodeId, "opaque") as unknown as WordSourceElement, next = update(source);
        if (next !== source) { tx.set(chunkId, node.nodeId, "opaque", next); return; }
      }
    }
  }
  updateDrawing(nodeId:string,changes:WordDrawingChanges):Promise<void>{return this.updateDrawings([{nodeId,changes}]);}
  updateDrawings(edits:readonly {readonly nodeId:string;readonly changes:WordDrawingChanges}[]):Promise<void>{return this.edit(async tx=>{if(edits.length>10000)fail("Drawing edit budget exceeded.");for(const edit of edits)await this.updateDrawingTransaction(tx,edit.nodeId,edit.changes);});}
  sortParagraphs(targets:readonly WordNodeTarget[],options:{readonly numeric?:boolean;readonly descending?:boolean;readonly separator?:string;readonly column?:number}={}):Promise<void>{
    return this.edit(async tx=>{const parts=await this.paragraphTargets(targets);if(!parts.length)return;if(new Set(parts.map(part=>part.chunkId)).size!==1)fail("Paragraph sorting requires one source chunk.");const chunkId=parts[0]!.chunkId,source=this.loadedChunk(chunkId).projection.nodes,parents=new Set(parts.map(part=>source.find(node=>node.nodeId===part.node.nodeId)!.parentId));if(parents.size!==1)fail("Paragraph sorting requires sibling paragraphs.");const positions=parts.map(part=>source.find(node=>node.nodeId===part.node.nodeId)!.position).sort(),column=options.column??0;if(!Number.isInteger(column)||column<0)fail("Invalid sort column.");const sorted=parts.map((part,index)=>({...part,index,value:(part.node.text??"").split(options.separator??"\t")[column]??""})).sort((a,b)=>{const compared=options.numeric?Number(a.value)-Number(b.value):a.value.localeCompare(b.value,"zh-CN");return(options.descending?-1:1)*(Number.isNaN(compared)?0:compared)||a.index-b.index;});for(const[index,part]of sorted.entries()){const old=source.find(node=>node.nodeId===part.node.nodeId)!;tx.op(chunkId,{kind:"tree-move",nodeId:old.nodeId,parentId:old.parentId,position:positions[index]!},{kind:"tree-move",nodeId:old.nodeId,parentId:old.parentId,position:old.position});}});
  }
  moveOutlineHeading(target: WordNodeTarget, direction: "up" | "down" | { readonly to: WordNodeTarget }): Promise<void> {
    return this.edit(async tx => {
      const { chunkId, node } = await this.target(target);
      const { projection, view } = this.loadedChunk(chunkId);
      const owner = projection.nodes.find(n => n.nodeId === node.nodeId)!;
      const siblings = projection.nodes.filter(n => n.parentId === owner.parentId && !n.deleted).sort((a, b) => a.position < b.position ? -1 : 1);
      const at = siblings.indexOf(owner);
      const heading = (index: number): number => {
        const n = view.nodes.get(siblings[index]!.nodeId)!;
        return Number(n.attributes["data-word-outline-level"] ?? (/^h[1-6]$/.test(n.tagName) ? Number(n.tagName[1]) - 1 : 9));
      };
      const level = heading(at);
      const after = (index: number): number => {
        let end = index + 1;
        while (end < siblings.length && heading(end) > level) end++;
        return end;
      };
      const end = after(at);
      let insertion: number;
      if (direction === "up") {
        insertion = at - 1;
        while (insertion >= 0 && heading(insertion) > level) insertion--;
        if (insertion < 0) return;
      } else if (direction === "down") {
        if (end === siblings.length) return;
        insertion = after(end);
      } else {
        if (typeof direction !== "object") fail("Unknown outline movement.");
        const dest = await this.target(direction.to);
        const index = siblings.findIndex(n => n.nodeId === dest.node.nodeId);
        if (dest.chunkId !== chunkId || index < 0 || heading(index) !== level) fail("Choose a sibling heading in the same chunk.");
        if (index === at) return;
        insertion = index < at ? index : after(index);
      }
      // Reuse the existing positions in the moved interval, preserving all
      // unrelated sibling positions as well as the subtree identities.
      const positions = siblings.slice(Math.min(at, insertion), Math.max(end, insertion));
      const group = siblings.splice(at, end - at);
      siblings.splice(insertion < at ? insertion : insertion - group.length, 0, ...group);
      for (const [offset, old] of positions.entries()) {
        const item = siblings[Math.min(at, insertion) + offset]!;
        const move = { kind: "tree-move" as const, nodeId: item.nodeId, parentId: item.parentId };
        tx.op(chunkId, { ...move, position: old.position }, { ...move, position: item.position });
      }
    });
  }
  /** Source ownership is available even for hidden and virtualized objects. */
  drawingParents(story?: "main" | { rootNodeId: string }): ReadonlyMap<string, string | undefined> {
    const parents = new Map<string, string | undefined>();
    const visit = (source: WordSourceElement, parent?: string): void => {
      const id = source.attributes["data-word-drawing"] ? source.attributes["data-node-id"] : undefined;
      if (id) parents.set(id, parent);
      for (const child of source.children) if (child.kind === "element") visit(child, id ?? parent);
    };
    const visitNode = (node: WordNodeView): void => {
      for (const embed of node.properties.embeds as unknown as WordEmbed[] ?? []) visit(embed.source);
      if (node.properties.opaque) visit(node.properties.opaque as unknown as WordSourceElement);
      if (story) node.children.forEach(visitNode);
    };
    for (const descriptor of this.styles.word.chunks) {
      const view = this.getChunk(descriptor.chunkId);
      if (!view) continue;
      if (!story) view.nodes.forEach(visitNode);
      else if (story === "main") {
        if (descriptor.sectionIndex !== undefined) view.blocks.forEach(visitNode);
      } else {
        const root = view.nodes.get(story.rootNodeId);
        if (root) visitNode(root);
      }
    }
    return parents;
  }
  private drawingDefinitions(chunkId: string) {
    const records = new Map<string, DrawingDefinition>();
    for (const [key, data] of Object.entries(this.loadedChunk(chunkId).projection.properties[this.root(chunkId)] ?? {})) {
      const record = data as unknown as DrawingDefinition["record"];
      if (key.startsWith("record:") && record.field === "drawings") records.set(record.value.nodeId, { key, record });
    }
    return records;
  }
  private async drawingOwners(ids: ReadonlySet<string>, missing = "Unknown Word drawing."): Promise<Map<string, string>> {
    const owners = new Map<string, string>();
    const collect = (view: WordChunkView): void => {
      for (const record of view.records) if (record.field === "drawings") {
        const id = (record.value as unknown as WordDrawing).nodeId;
        if (ids.has(id)) owners.set(id, view.chunkId);
      }
    };
    const {drawingDeltaChunks} = this.styles.word;
    const known = new Set<string>();
    for (const id of ids) { const owner = wordNodeChunk(this.styles.word, id); if (owner) known.add(owner); }
    for (const chunkId of known) collect(await this.ensure(chunkId));
    // Unflushed objects can exist only in resident projections or journal
    // owners. Inspect each such chunk at most once for the entire selection.
    if (owners.size !== ids.size) for (const {view} of this.loaded.values()) {
      if (!known.has(view.chunkId)) collect(view);
      if (owners.size === ids.size) break;
    }
    if (owners.size !== ids.size) for (const chunkId of drawingDeltaChunks ?? []) {
      if (!this.loaded.has(chunkId)) collect(await this.ensure(chunkId));
      if (owners.size === ids.size) break;
    }
    if (owners.size !== ids.size) fail(missing);
    return owners;
  }
  private *drawingAnchors(owners: ReadonlyMap<string, string>) {
    for (const chunkId of new Set(owners.values())) {
      const loaded = this.loadedChunk(chunkId);
      let records: Map<string, DrawingDefinition> | undefined;
      for (const node of loaded.view.nodes.values()) {
        const embeds = node.properties.embeds as unknown as WordEmbed[] | undefined;
        if (!embeds) continue;
        const selected = embeds.filter(({ source }) => source.attributes["data-word-drawing"] && owners.has(source.attributes["data-node-id"]!));
        if (!selected.length) continue;
        const offset = (embed: WordEmbed): number => loaded.index.locate(embed.itemId)?.offset ?? fail("Missing drawing anchor.");
        selected.sort((a, b) => offset(a) - offset(b));
        const definitions = records ??= this.drawingDefinitions(chunkId);
        const lookup = (id: string) => definitions.get(id) ?? fail("Missing drawing definition.");
        yield { chunkId, root: this.root(chunkId), node, selected, embeds, lookup, offset, at: offset(selected[0]!) };
      }
    }
  }
  private async drawingAnchor(ids: ReadonlySet<string>) {
    for (const anchor of this.drawingAnchors(await this.drawingOwners(ids))) if (anchor.selected.length === ids.size) return anchor;
    return fail("请选择同一段落中的顶层绘图对象。");
  }
  /** A session-local clipboard. Capture immutable source values before a cut.
   * Pasting never accepts external node identities or asset references. */
  async copyDrawings(nodeIds: readonly string[]): Promise<() => Promise<readonly string[]>> {
    if (!nodeIds.length || nodeIds.length > 10000) fail("Invalid drawing selection.");
    const ids = new Set(nodeIds);
    const owners = await this.drawingOwners(ids, "请选择顶层绘图对象。");
    const placements: { chunkId: string; nodeId: string; items: { embed: WordEmbed; offset: number }[] }[] = [];
    const definitions = new Map<string, { chunkId: string; original: WordDrawing }>();
    const stories = new Map<string, DrawingStoryCopy>();
    let storyRoots: Map<string, string> | undefined;
    for (const { chunkId, node, selected, lookup, offset } of this.drawingAnchors(owners)) {
      const preload = async (source: WordSourceElement): Promise<void> => {
        const id = source.attributes["data-node-id"];
        if (id && source.attributes["data-word-drawing"]) {
          const drawing = lookup(id).record.value;
          if ("textStoryId" in drawing && drawing.textStoryId) {
            storyRoots ??= new Map(this.styles.word.metadata.word?.stories.map(s => [s.storyId, s.rootNodeId]));
            const root = storyRoots.get(drawing.textStoryId), owner = root && wordNodeChunk(this.styles.word, root);
            if (owner) await this.ensure(owner);
          }
        }
        for (const child of source.children) if (child.kind === "element") await preload(child);
      };
      for (const embed of selected) await preload(embed.source);
      const capture = (source: WordSourceElement): void => {
        if (source.attributes["data-word-drawing"]) {
          const id = source.attributes["data-node-id"]!, value = lookup(id).record.value;
          definitions.set(id, { chunkId, original: value });
          if ("textStoryId" in value && value.textStoryId) {
            storyRoots ??= new Map(this.styles.word.metadata.word?.stories.map(s => [s.storyId, s.rootNodeId]));
            const root = storyRoots.get(value.textStoryId);
            const owner = root && (wordNodeChunk(this.styles.word, root) ?? chunkId);
            let view = owner ? this.loaded.get(owner)?.view : undefined;
            if (root && !view?.nodes.has(root))
              view = [...this.loaded.values()].find(chunk => chunk.view.nodes.has(root))?.view;
            const blocks = root ? view?.nodes.get(root)?.children : undefined;
            const supported = (node: WordNodeView): boolean =>
              ["paragraph", "table", "container", "row", "cell"].includes(node.kind) &&
              !node.runs?.some(run => run.embed && !["br", "tab", "field", "img"].includes(run.embed.kind)) &&
              node.children.every(supported);
            if (!view || !blocks?.length || !blocks.every(supported)) fail("无法复制文本框中的嵌套对象。");
            stories.set(id, { blocks, records: view.records });
          }
        }
        for (const child of source.children) if (child.kind === "element") capture(child);
      };
      placements.push({ chunkId, nodeId: node.nodeId, items: selected.map(embed => {
        capture(embed.source);
        return { embed, offset: offset(embed) - node.from! };
      }) });
    }
    if (ids.size !== nodeIds.length || placements.reduce((n, p) => n + p.items.length, 0) !== ids.size)
      fail("请选择顶层绘图对象。");
    return () => this.edit(async tx => {
      const aliases = new Map([...definitions.keys()].map(id => [id, this.newId("drawing")]));
      const clone = (source: WordSourceElement): WordSourceElement => {
        const id = source.attributes["data-node-id"];
        return { ...source, attributes: id ? { ...source.attributes, "data-node-id": aliases.get(id) ?? this.newId("inline") } : source.attributes,
          children: source.children.map(child => child.kind === "element" ? clone(child) : child) };
      };
      // Each copy follows its own anchor, even across paragraphs and chunks.
      // After a cut, the original item is gone, so use its captured text offset.
      for (const { chunkId, nodeId, items } of placements) {
        const current = (await this.ensure(chunkId)).nodes.get(nodeId);
        if (current?.from === undefined || current.text === undefined) fail("绘图对象所在段落已删除。");
        const existing = current.properties.embeds as unknown as WordEmbed[] ?? [];
        const live = new Set(existing.map(embed => itemKey(embed.itemId)));
        const copies: WordEmbed[] = [];
        let removed = 0;
        for (const { embed, offset } of items) {
          const anchor = live.has(itemKey(embed.itemId)) ? this.loadedChunk(chunkId).index.locate(embed.itemId) : undefined;
          let insertion: number;
          if (anchor && !anchor.deleted) insertion = anchor.offset + 1 - current.from;
          else {
            insertion = Math.min(current.text.length, offset - removed);
            removed++;
          }
          this.textRange(current, insertion);
          const op = tx.insert(chunkId, current.from + insertion, WORD_V3_OBJECT);
          copies.push({ ...embed, itemId: op.opId, source: clone(embed.source), path: [] });
        }
        tx.set(chunkId, nodeId, "embeds", [...existing, ...copies]);
      }
      for (const [oldId, { chunkId, original }] of definitions) {
        const root = this.root(chunkId);
        const nodeId = aliases.get(oldId)!, drawing = { ...original, nodeId };
        if (ids.has(oldId)) drawing.geometry = { ...original.geometry, x: original.geometry.x + 12, y: original.geometry.y + 12 };
        if (drawing.kind === "connector") {
          drawing.connector = { ...drawing.connector };
          for (const key of ["startNodeId", "endNodeId"] as const) {
            const target = drawing.connector[key];
            if (target && aliases.has(target)) drawing.connector[key] = aliases.get(target)!;
          }
        }
        const paragraphs = stories.get(oldId);
        if (paragraphs && "textStoryId" in drawing) drawing.textStoryId = this.createDrawingStory(tx, chunkId, paragraphs);
        tx.set(chunkId, root, "record:drawings:" + nodeId, { field: "drawings", index: 1000000 + this.serial, value: WordDrawingSchema.parse(drawing) });
      }
      return Array.from(ids, id => aliases.get(id)!);
    });
  }
  groupDrawings(nodeIds: readonly string[], measurements?: WordDrawingMeasurements): Promise<string> {
    return this.edit(async tx => {
      const ids = new Set(nodeIds);
      if (ids.size < 2 || ids.size > 10000 || ids.size !== nodeIds.length) fail("请选择至少两个不同的对象。");
      const { chunkId, root, node, selected, embeds, lookup } = await this.drawingAnchor(ids);
      const id = this.newId("drawing");
      const children = nodeIds.map(child => fixedDrawing(lookup(child).record.value, measurements));
      const group = drawingGroup(id, children);
      for (const child of children) {
        const { key, record } = lookup(child.nodeId), g = child.geometry;
        const geometry = { ...g, x: g.x - group.geometry.x, y: g.y - group.geometry.y };
        tx.set(chunkId, root, key, { ...record, value: { ...record.value, geometry, layout: { mode: "inline" } } });
      }
      // Keep the earliest anchor identity. The rest become children of that embed.
      const first = selected[0]!, source = groupSource(id, selected.map(embed => embed.source));
      tx.delete(chunkId, selected.slice(1).map(embed => ({ start: embed.itemId, length: 1 })));
      tx.set(chunkId, node.nodeId, "embeds", [...embeds.filter(e => !ids.has(e.source.attributes["data-node-id"]!)), { ...first, kind: "drawing", source }]);
      tx.rerouteChunks.add(chunkId);
      tx.set(chunkId, root, "record:drawings:" + id, { field: "drawings", index: 1000000 + this.serial, value: WordDrawingSchema.parse(group) });
      return id;
    }, measurements ? { expectedVersionVector: measurements.expectedVersionVector } : {});
  }
  ungroupDrawing(nodeId: string, measurements?: WordDrawingMeasurements): Promise<readonly string[]> {
    return this.edit(async tx => {
      const { chunkId, root, node, selected, embeds, lookup, at } = await this.drawingAnchor(new Set([nodeId]));
      tx.rerouteChunks.add(chunkId);
      const { key, record } = lookup(nodeId), group = fixedDrawing(record.value, measurements);
      if (group.kind !== "group") return fail("请选择一个组合。");
      const first = selected[0]!, children = first.source.children.filter((child): child is WordSourceElement => child.kind === "element");
      if (!children.length || children.length > 10000) fail("Invalid group size.");
      const insertion = children.length > 1 ? tx.insert(chunkId, at + 1, WORD_V3_OBJECT.repeat(children.length - 1)) : undefined;
      const sources = children.map((source, i) => {
        const child = lookup(source.attributes["data-node-id"]!), value = child.record.value;
        const geometry = ungroupedGeometry(group, value);
        if (geometry) {
          tx.set(chunkId, root, child.key, { ...child.record, value: WordDrawingSchema.parse({ ...value, geometry, layout: group.layout }) });
        } else {
          const id = this.newId("drawing");
          tx.set(chunkId, root, "record:drawings:" + id, { ...record, value: { ...group, nodeId: id } });
          source = groupSource(id, [source]);
        }
        return { ...first, source, itemId: i === 0 ? first.itemId : item(insertion!, i - 1) };
      });
      tx.removeKey(chunkId, root, key);
      tx.set(chunkId, node.nodeId, "embeds", [...embeds.filter(e => e !== first), ...sources]);
      return sources.map(embed => embed.source.attributes["data-node-id"]!);
    }, measurements ? { expectedVersionVector: measurements.expectedVersionVector } : {});
  }
  removeDrawing(nodeId:string):Promise<void>{return this.removeDrawings([nodeId]);}
  removeDrawings(nodeIds:readonly string[]):Promise<void>{return this.edit(tx=>this.removeDrawingSet(tx,nodeIds));}
  private async removeDrawingSet(tx:WordTransaction,nodeIds:readonly string[]):Promise<void> {
    if(nodeIds.length>10000)fail("Drawing deletion budget exceeded.");
    const selected=new Set(nodeIds), owners=await this.drawingOwners(selected), chunks=new Set(owners.values());
    const parents = new Map([...chunks].flatMap(chunk => drawingEntries(this.loadedChunk(chunk).view).map(entry => [entry.nodeId, entry.parentId] as const)));
    const ids=[...selected].filter(id=>{let parent=parents.get(id);while(parent){if(selected.has(parent))return false;parent=parents.get(parent);}return true;});
    for(const nodeId of ids){const chunkId=owners.get(nodeId)!;let found=false;
      const prune=(source:WordSourceElement):WordSourceElement=>({...source,children:source.children.flatMap<import("./types.js").WordSourceNode>(child=>{if(child.kind!=="element")return[child];if(child.attributes["data-node-id"]===nodeId){found=true;return[];}return[prune(child)];})});
      for(const node of this.loadedChunk(chunkId).view.nodes.values()){
        const embeds=tx.value(chunkId,node.nodeId,"embeds") as unknown as WordEmbed[]|undefined;if(embeds){let changed=false;const next=embeds.flatMap(embed=>{if(embed.source.attributes["data-node-id"]===nodeId){tx.delete(chunkId,[{start:embed.itemId,length:1}]);found=true;changed=true;return[];}const before:boolean=found,source=prune(embed.source);if(found!==before)changed=true;return[{...embed,source}];});if(changed)tx.set(chunkId,node.nodeId,"embeds",next);}
        if(node.properties.opaque){const before:boolean=found,source=prune((tx.value(chunkId,node.nodeId,"opaque")??node.properties.opaque) as unknown as WordSourceElement);if(found!==before)tx.set(chunkId,node.nodeId,"opaque",source);}
      }
      if(!found)fail("Unknown Word drawing source.");
    }
    const removed = new Set(ids);
    // drawingParents records the parent before its descendants.
    for (const [id, parent] of parents) if (parent && removed.has(parent)) removed.add(id);
    for (const chunkId of chunks) {
      tx.rerouteChunks.add(chunkId);
      for (const [id, { key, record: { value } }] of this.drawingDefinitions(chunkId)) {
        if (!removed.has(id)) continue;
        tx.removeKey(chunkId, this.root(chunkId), key);
        if (!("textStoryId" in value) || !value.textStoryId) continue;
        const story = this.styles.word.metadata.word?.stories.find(story => story.storyId === value.textStoryId);
        if (!story) continue;
        const owner = this.definitionChunk(), storyOwner = wordNodeChunk(this.styles.word, story.rootNodeId) ?? chunkId;
        await this.ensure(owner);
        await this.ensure(storyOwner);
        tx.set(owner,this.root(owner),`record:storyRemovals:${story.storyId}`,{field:"storyRemovals",index:1000000,value:{storyId:story.storyId}});
        tx.deleted(storyOwner,story.rootNodeId);
      }
    }
  }
  private rows(table: WordNodeView): WordNodeView[] {
    return table.children.flatMap(child => child.kind === "row" ? [child] : child.children.filter(n => n.kind === "row"));
  }
  private cellPosition(chunkId: string, row: WordNodeView, col: number, table: WordNodeView): string {
    const cells = wordTableLayout(table).cells.filter(c => c.row === this.rows(table).findIndex(r => r.nodeId === row.nodeId)).sort((a, b) => a.col - b.col), right = cells.find(c => c.col >= col), left = cells.filter(c => c.col < col).pop(), position = (id: string): string => this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === id)!.position;
    return this.between(left ? position(left.node.nodeId) : undefined, right ? position(right.node.nodeId) : undefined);
  }
  insertTableRow(target: WordNodeTarget, index: number): Promise<string> {
    return this.edit(async (tx) => {
      const { chunkId, node } = await this.target(target), layout = wordTableLayout(node), rows = layout.rows;
      if (!Number.isInteger(index) || index < 0 || index > rows.length)
        fail("Invalid table row index.");
      const parent = rows[0] ? this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === rows[0]!.nodeId)!.parentId : node.nodeId, id = this.newId("row"), position = (row: WordNodeView | undefined): string | undefined => row ? this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === row.nodeId)!.position : undefined;
      tx.create(chunkId, id, parent, this.between(position(rows[index - 1]), position(rows[index])), "row", "tr");
      this.structuralRevision(tx,chunkId,id,"rowInsert");
      const covered = new Set<number>();
      for (const cell of layout.cells)
        if (cell.row < index && cell.row + cell.rowSpan > index) {
          tx.set(chunkId, cell.node.nodeId, "attr:rowspan", String(cell.rowSpan + 1));
          for (let c = cell.col; c < cell.col + cell.colSpan; c++)
            covered.add(c);
        }
      const at = index < rows.length ? Math.min(...layout.cells.filter(c => c.row === index).flatMap(c => c.node.children.filter(n => n.from !== undefined).map(n => n.from! - 1))) : this.loadedChunk(chunkId).index.length;
      for (let c = 0; c < layout.columns; c++)
        if (!covered.has(c))
          this.cell(tx, chunkId, id, String(c).padStart(8, "0"), Number.isFinite(at) ? at : this.loadedChunk(chunkId).index.length, layout.cells[0]?.node.attributes.style);
      return id;
    });
  }
  deleteTableRow(target: WordNodeTarget, index: number): Promise<void> {
    return this.edit(async (tx) => {
      const { chunkId, node } = await this.target(target), layout = wordTableLayout(node), row = layout.rows[index];
      if (!Number.isInteger(index) || !row || layout.rows.length <= 1)
        fail("A table must retain one row.");
      this.checkRemovalBoundaries(row);
      if(this.tracking){
        if(this.loadedChunk(chunkId).view.records.some(r=>r.field==="revisions"&&(r.value as {nodeId:string}).nodeId===row.nodeId&&(r.value as {kind:string}).kind==="rowDelete"))fail("该行已标为删除。");
        this.structuralRevision(tx,chunkId,row.nodeId,"rowDelete");
        return;
      }
      for (const cell of layout.cells) {
        if (cell.row < index && cell.row + cell.rowSpan > index)
          tx.set(chunkId, cell.node.nodeId, "attr:rowspan", String(cell.rowSpan - 1));
        else if (cell.row === index && cell.rowSpan > 1) {
          const old = this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === cell.node.nodeId)!, destination = layout.rows[index + 1]!;
          tx.op(chunkId, { kind: "tree-move", nodeId: cell.node.nodeId, parentId: destination.nodeId, position: this.cellPosition(chunkId, destination, cell.col, node) }, { kind: "tree-move", nodeId: cell.node.nodeId, parentId: old.parentId, position: old.position });
          tx.set(chunkId, cell.node.nodeId, "attr:rowspan", String(cell.rowSpan - 1));
        }
      }
      tx.deleted(chunkId, row.nodeId);
    });
  }
  insertTableColumn(target: WordNodeTarget, index: number, width = 72): Promise<void> {
    return this.edit(async (tx) => {
      finite(width);
      const { chunkId, node } = await this.target(target), layout = wordTableLayout(node), grid = [...(node.properties.grid as number[] ?? [])];
      if (!Number.isInteger(index) || index < 0 || index > grid.length)
        fail("Invalid table column index.");
      const groupId=this.tracking?this.newId("revision-group"):"";
      if(this.tracking){
        if(this.loadedChunk(chunkId).view.records.some(r=>r.field==="revisions"&&(r.value as {nodeId:string}).nodeId===node.nodeId&&(r.value as {property?:string}).property==="tableGrid"))
          fail("请先处理此表尚未审阅的网格修订。");
        this.structuralRevision(tx,chunkId,node.nodeId,"format",{property:"tableGrid",groupId,before:{grid:[...grid]}});
      }
      grid.splice(index, 0, width);
      tx.set(chunkId, node.nodeId, "grid", grid);
      const covered = new Set<number>();
      for (const cell of layout.cells)
        if (index > cell.col && index < cell.col + cell.colSpan) {
          if(this.tracking)this.structuralRevision(tx,chunkId,cell.node.nodeId,"format",{property:"cell",groupId,
            before:{attributes:{colspan:cell.node.attributes.colspan??null}}});
          tx.set(chunkId, cell.node.nodeId, "attr:colspan", String(cell.colSpan + 1));
          for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
            covered.add(r);
        }
      for (const [r, row] of layout.rows.entries())
        if (!covered.has(r)){
          const cell=this.cell(tx, chunkId, row.nodeId, this.cellPosition(chunkId, row, index, node), this.loadedChunk(chunkId).index.length, layout.cells.find(cell => cell.row === r)?.node.attributes.style);
          this.structuralRevision(tx,chunkId,cell,"cellInsert",{groupId});
        }
    });
  }
  deleteTableColumn(target: WordNodeTarget, index: number): Promise<void> {
    return this.edit(async (tx) => {
      const { chunkId, node } = await this.target(target), layout = wordTableLayout(node), grid = [...(node.properties.grid as number[] ?? [])];
      if (grid.length <= 1 || !Number.isInteger(index) || index < 0 || index >= grid.length)
        fail("A table must retain one column.");
      for(const cell of layout.cells)if(cell.col===index&&cell.colSpan===1)this.checkRemovalBoundaries(cell.node);
      if(this.tracking){
        const groupId=this.newId("revision-group");
        const affected=layout.cells.filter(cell=>index>=cell.col&&index<cell.col+cell.colSpan);
        if(affected.some(cell=>cell.colSpan>1))fail("请先拆分该列中的横向合并单元格。");
        const seen=new Set(this.loadedChunk(chunkId).view.records.flatMap(record=>record.field==="revisions"&&(record.value as {kind:string}).kind==="cellDelete"?[(record.value as {nodeId:string}).nodeId]:[]));
        for(const cell of affected){
          if(seen.has(cell.node.nodeId))fail("该列已标为删除。");
          this.structuralRevision(tx,chunkId,cell.node.nodeId,"cellDelete",{groupId});
        }
        return;
      }
      grid.splice(index, 1);
      tx.set(chunkId, node.nodeId, "grid", grid);
      for (const cell of layout.cells)
        if (index >= cell.col && index < cell.col + cell.colSpan) {
          if (cell.colSpan > 1)
            tx.set(chunkId, cell.node.nodeId, "attr:colspan", String(cell.colSpan - 1));
          else
            tx.deleted(chunkId, cell.node.nodeId);
        }
    });
  }
  mergeTableCells(target: WordNodeTarget, fromRow: number, fromCol: number, toRow: number, toCol: number): Promise<void> {
    return this.edit(async (tx) => {
      const { chunkId, node } = await this.target(target), layout = wordTableLayout(node);
      if (![fromRow, fromCol, toRow, toCol].every(Number.isInteger) || fromRow < 0 || fromCol < 0 || toRow < fromRow || toCol < fromCol || !layout.rows[toRow] || toCol >= layout.columns)
        fail("Invalid cell rectangle.");
      const chosen = layout.cells.filter(c => c.row <= toRow && c.row + c.rowSpan > fromRow && c.col <= toCol && c.col + c.colSpan > fromCol).sort((a, b) => a.row - b.row || a.col - b.col);
      for (const cell of chosen)
        if (cell.row < fromRow || cell.col < fromCol || cell.row + cell.rowSpan - 1 > toRow || cell.col + cell.colSpan - 1 > toCol || cell.node.attributes["data-word-grid-gap"])
          fail("The rectangle cuts a merged cell or an omitted Word grid region.");
      const first = chosen[0]?.node ?? fail("Missing table cell.");
      tx.set(chunkId, first.nodeId, "mergeSource", chosen.map(({ node: cell }) => ({ nodeId: cell.nodeId, parentId: this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === cell.nodeId)!.parentId, position: this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === cell.nodeId)!.position, colspan: cell.attributes.colspan ?? null, rowspan: cell.attributes.rowspan ?? null, children: cell.children.map(c => ({ nodeId: c.nodeId, position: this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === c.nodeId)!.position })) })));
      tx.set(chunkId, first.nodeId, "attr:colspan", String(toCol - fromCol + 1));
      tx.set(chunkId, first.nodeId, "attr:rowspan", String(toRow - fromRow + 1));
      let position = first.children[first.children.length - 1] ? this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === first.children[first.children.length - 1]!.nodeId)!.position : "0";
      for (const { node: cell } of chosen.slice(1)) {
        for (const child of cell.children) {
          const old = this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === child.nodeId)!;
          position += "U";
          tx.op(chunkId, { kind: "tree-move", nodeId: child.nodeId, parentId: first.nodeId, position }, { kind: "tree-move", nodeId: child.nodeId, parentId: old.parentId, position: old.position });
        }
        tx.deleted(chunkId, cell.nodeId);
      }
    });
  }
  splitTableCell(target: WordNodeTarget): Promise<void> {
    return this.edit(async (tx) => {
      const { chunkId, node } = await this.target(target), source = node.properties.mergeSource as unknown as {
        nodeId: string;
        parentId: string;
        position: string;
        colspan: string | null;
        rowspan: string | null;
        children: {
          nodeId: string;
          position: string;
        }[];
      }[] | undefined;
      if (source) {
        for (const cell of source) {
          tx.deleted(chunkId, cell.nodeId, false);
          for (const key of ["colspan", "rowspan"] as const)
            cell[key] === null ? tx.removeKey(chunkId, cell.nodeId, `attr:${key}`) : tx.set(chunkId, cell.nodeId, `attr:${key}`, cell[key]);
          for (const child of cell.children) {
            const old = this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === child.nodeId)!;
            tx.op(chunkId, { kind: "tree-move", nodeId: child.nodeId, parentId: cell.nodeId, position: child.position }, { kind: "tree-move", nodeId: child.nodeId, parentId: old.parentId, position: old.position });
          }
        }
        tx.removeKey(chunkId, node.nodeId, "mergeSource");
        return;
      }
      const table = [...this.loadedChunk(chunkId).view.nodes.values()].find(n => n.kind === "table" && wordTableLayout(n).cells.some(c => c.node.nodeId === node.nodeId)) ?? fail("The node is not a table cell."), layout = wordTableLayout(table), cell = layout.cells.find(c => c.node.nodeId === node.nodeId)!;
      if (cell.rowSpan === 1 && cell.colSpan === 1)
        fail("The selected cell is not merged.");
      tx.removeKey(chunkId, node.nodeId, "attr:rowspan");
      tx.removeKey(chunkId, node.nodeId, "attr:colspan");
      for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
        for (let c = cell.col; c < cell.col + cell.colSpan; c++)
          if (r !== cell.row || c !== cell.col) {
            const row = layout.rows[r] ?? fail("The imported merged cell extends beyond its table.");
            this.cell(tx, chunkId, row.nodeId, this.cellPosition(chunkId, row, c, table), this.loadedChunk(chunkId).index.length, cell.node.attributes.style);
          }
    });
  }
  setTableColumnWidths(target: WordNodeTarget, widths: readonly number[]): Promise<void> {
    return this.edit(async (tx) => {
      const { chunkId, node } = await this.target(target);
      if (!widths.length)
        fail("Missing table widths.");
      for (const width of widths)
        finite(width);
      if ((node.properties.grid as readonly KernelValue[] | undefined)?.length !== widths.length)
        fail("Table widths must match its grid.");
      tx.set(chunkId, node.nodeId, "grid", widths);
    });
  }
  setTableRowHeight(target: WordNodeTarget, height: number, rule: "atLeast" | "exact" = "atLeast"): Promise<void> {
    return this.edit(async (tx) => {
      finite(height);
      const { chunkId, node } = await this.target(target);
      if (node.kind !== "row")
        fail("A row height needs a table row.");
      tx.set(chunkId, node.nodeId, "css:height", `${height}pt`);
      tx.set(chunkId, node.nodeId, "css:--word-row-height-rule", rule);
      tx.set(chunkId, node.nodeId, "rowExceptionProperties", { height, rule });
    });
  }
  private noteStory(tx:WordTransaction,kind:"footnote"|"endnote",text:string,type:"normal"|"separator"|"continuationSeparator"|"continuationNotice"="normal"){
    if(!["footnote","endnote"].includes(kind)||typeof text!=="string"||text.length>65536||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(text))fail("脚注或尾注内容无效。");
    const chunkId=this.definitionChunk(),noteId=this.newId("note");
    const storyId=this.createDrawingStory(tx,chunkId,text,kind,{noteId,type});
    const entry=tx.value(chunkId,this.root(chunkId),"record:storyDefinitions:"+storyId) as unknown as {value:{paragraphId:string}};
    return {chunkId,nodeId:entry.value.paragraphId,noteId,storyId};
  }
  private addNoteReference(tx:WordTransaction,chunkId:string,itemId:ItemId,kind:"footnote"|"endnote",noteId:string,customMark?:string):WordEmbed {
    if(customMark!==undefined&&(!customMark.length||customMark.length>64||/[\u0000-\u001f\ud800-\udfff\ufffc]/u.test(customMark)))fail("注释自定义标记无效。");
    const nodeId=this.newId("reference");
    tx.set(chunkId,this.root(chunkId),"record:noteReferences:"+nodeId,{field:"noteReferences",index:1000000+this.serial,value:{nodeId,noteId,...(customMark?{customMark}:{})}});
    return {itemId,kind:"note-ref",path:[],source:{kind:"element",tagName:"span",attributes:{"data-node-id":nodeId,"data-word-note-reference":kind},children:[{kind:"text",text:WORD_V3_OBJECT}]}};
  }
  insertNote(target:WordNodeTarget,offset:number,kind:"footnote"|"endnote",text:string,customMark?:string) {
    return this.edit(async tx=>{
      const {node,chunkId,from}=(await this.textParts(target,offset))[0]!;
      const view=this.loadedChunk(chunkId).view;
      if(this.styles.word.chunks[this.chunkOrder.get(chunkId)!]!.sectionIndex===undefined ||
        !view.blocks.some(function contains(b:WordNodeView):boolean{return b===node||b.children.some(contains);}))fail("脚注和尾注只能插入正文。");
      await this.ensure(this.definitionChunk());
      const story=this.noteStory(tx,kind,text);
      const op=tx.insert(chunkId,node.from!+Math.min(from,wordParagraphContentEnd(node)),WORD_V3_OBJECT);
      const marker=this.addNoteReference(tx,chunkId,op.opId,kind,story.noteId,customMark);
      tx.set(chunkId,node.nodeId,"embeds",[...(node.properties.embeds as unknown as WordEmbed[]??[]),marker]);
      return {...story,referenceId:marker.source.attributes["data-node-id"]!};
    });
  }
  getNotes(){
    const notes=new Map(this.styles.word.metadata.word?.notes?.map(note=>[note.noteId,note]));
    return (this.styles.word.noteTargets??[]).flatMap(target=>{
      const note=notes.get(target.noteId);
      return note?[{...target,kind:note.kind,storyId:note.storyId}]:[];
    });
  }
  async noteReference(noteId:string){
    const ref=this.getNotes().find(item=>item.noteId===noteId)??fail("注释引用不存在。");
    const {chunkId,node,run}=await this.inlineSource(ref.nodeId,ref.chunkId);
    return {chunkId,nodeId:node.nodeId,offset:run.from};
  }
  async readNote(noteId:string){
    const info=this.styles.word.metadata.word?.notes?.find(note=>note.noteId===noteId)??fail("注释不存在。");
    const story=await this.pageStory(info.storyId);
    const node=story.paragraph??fail("注释没有可编辑段落。");
    const from=node.runs?.[0]?.embed?.source.attributes["data-word-note-number"]?1:0;
    return {nodeId:node.nodeId,chunkId:story.chunkId,from,to:wordParagraphContentEnd(node),text:node.text!.slice(from,wordParagraphContentEnd(node))};
  }
  editNote(noteId:string,text:string):Promise<void>{
    return this.edit(async tx=>{
      if(text.length>65536||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(text))fail("注释内容无效。");
      const part=await this.readNote(noteId);
      const {node,chunkId}=await this.target(part);
      if(part.text.includes(WORD_V3_OBJECT))fail("此注释包含其他对象，请在其故事中编辑。");
      this.deletePart(tx,{...part,node});
      this.insertFormatted(tx,chunkId,node,node.from!+part.from,text);
    });
  }
  private async removeNoteStory(tx:WordTransaction,storyId:string){
    const owner=this.definitionChunk();await this.ensure(owner);
    const {chunkId,root}=await this.pageStory(storyId);
    tx.deleted(chunkId,root.nodeId);
    tx.set(owner,this.root(owner),"record:storyRemovals:"+storyId,{field:"storyRemovals",index:1000000,value:{storyId}});
  }
  removeNote(noteId:string):Promise<void>{
    return this.edit(async tx=>{
      const ref=this.getNotes().find(item=>item.noteId===noteId)??fail("注释引用不存在。");
      const {chunkId,node,run}=await this.inlineSource(ref.nodeId,ref.chunkId);
      const start=node.from!+run.from,{root,key}=this.inlineRecord(chunkId,"noteReferences",ref.nodeId);
      await this.removeNoteStory(tx,ref.storyId);
      tx.delete(chunkId,this.loadedChunk(chunkId).index.spans(start,start+1));
      tx.removeKey(chunkId,root,key);
      this.replaceEmbed(tx,chunkId,node,ref.nodeId);
    });
  }
  setNoteOptions(kind:"footnote"|"endnote",options:NonNullable<WordMetadata["footnoteOptions"]>):Promise<void>{
    if(!["footnote","endnote"].includes(kind)||options.position&&!(kind==="footnote"?["pageBottom","beneathText"]:["sectEnd","docEnd"]).includes(options.position))
      return Promise.reject(new DocumentError("InvalidOperation","注释位置与类型不匹配。"));
    return this.setWordOptions(kind==="footnote"?{footnoteOptions:options}:{endnoteOptions:options});
  }
  setNoteSeparator(kind:"footnote"|"endnote",type:"separator"|"continuationSeparator"|"continuationNotice",text=""):Promise<void>{
    return this.edit(async tx=>{
      if(!["separator","continuationSeparator","continuationNotice"].includes(type))fail("分隔线类型无效。");
      const current=this.styles.word.metadata.word?.notes?.find(n=>n.type===type&&n.kind===kind);
      if(current)await this.removeNoteStory(tx,current.storyId);
      await this.ensure(this.definitionChunk());this.noteStory(tx,kind,text,type);
    });
  }
  /** Imported inline markers are found through the persisted owner directory.
   * Newly inserted markers live in a modified projection until the next save. */
  private async inlineSource(nodeId: string, owner?:string) {
    const known = owner??wordNodeChunk(this.styles.word, nodeId);
    if (known) await this.ensure(known);
    const find = (chunkId: string, view: WordChunkView) => {
      for (const node of view.nodes.values()) {
        const run = node.runs?.find(item => item.embed?.source.attributes["data-node-id"] === nodeId);
        if (run?.embed) return { chunkId, node, run, embed: run.embed };
      }
      return undefined;
    };
    if (known) {
      const found = find(known, this.loadedChunk(known).view);
      if (found) return found;
    }
    for (const [chunkId, {view}] of this.loaded) if (chunkId !== known &&
        (view.records.some(record => (record.value as {nodeId?:string})?.nodeId === nodeId) ||
         (!known && nodeId.startsWith("w-bookmark-end-")))) {
      const found = find(chunkId, view);
      if (found) return found;
    }
    return fail("行内对象不存在或已被删除。");
  }
  private replaceEmbed(tx:WordTransaction, chunkId:string, node:WordNodeView, id:string, source?:WordSourceElement):void {
    const prior = tx.value(chunkId,node.nodeId,"embeds") as unknown as readonly WordEmbed[];
    tx.set(chunkId,node.nodeId,"embeds",prior.flatMap(e =>
      e.source.attributes["data-node-id"]!==id ? [e] : source ? [{...e,source}] : []));
  }
  private inlineRecord(chunkId:string, field:string, id:string) {
    const root=this.root(chunkId);
    for (const [key,value] of Object.entries(this.loadedChunk(chunkId).projection.properties[root]??{})) {
      const record = value as unknown as WordRecord;
      if (record?.field===field && (record.value as {nodeId:string}).nodeId===id) return {record,key,root};
    }
    return fail("找不到行内对象的原生属性。");
  }
  getControls(): readonly DeepReadonly<WordControl>[] {
    return [...this.loaded.values()].flatMap(({view}) => view.records.flatMap(record =>
        record.field==="controls" ? [record.value as unknown as DeepReadonly<WordControl>] : []));
  }
  insertControl(target:WordNodeTarget, offset:number, input:WordControlInput, initial?:string|boolean):Promise<string> {
    return this.edit(async tx=>{
      const {node,chunkId,from}=(await this.textParts(target,offset))[0]!;
      const id=this.newId("sdt"), control=controlDefinition({...input,level:"inline",nodeId:id});
      const source=fillControl(control,initial);
      const op=tx.insert(chunkId,node.from!+Math.min(from,wordParagraphContentEnd(node)),WORD_V3_OBJECT);
      const previous=(node.properties.embeds??[]) as unknown as WordEmbed[];
      tx.set(chunkId,node.nodeId,"embeds",[...previous,{itemId:op.opId,kind:"native-inline",source,path:[]}]);
      tx.set(chunkId,this.root(chunkId),"record:controls:"+id,{field:"controls",index:1000000+this.serial,value:control});
      return id;
    });
  }
  setControlProperties(id:string, changes:WordControlChanges):Promise<void> {
    return this.edit(async tx=>{
      const {node,chunkId,embed}=await this.inlineSource(id);
      const {root,record,key}=this.inlineRecord(chunkId,"controls",id);
      const prior=record.value as unknown as WordControl;
      const control=controlDefinition({...prior,...changes,nodeId:id,kind:prior.kind,level:prior.level});
      if (control.kind==="checkBox" || control.kind==="date" || control.kind==="dropDown" || control.showingPlaceholder) {
        const source=fillControl(control,undefined,undefined,embed.source);
        this.replaceEmbed(tx,chunkId,node,id,source);
      }
      tx.set(chunkId,root,key,{...record,value:control});
    });
  }
  setControlValue(id:string,value:string|boolean,format?:WordFormat):Promise<void> {
    return this.edit(async tx=>{
      const {node,chunkId,embed}=await this.inlineSource(id);
      const {root,record,key}=this.inlineRecord(chunkId,"controls",id);
      const control=controlDefinition(record.value);
      if(control.lock==="contentLocked"||control.lock==="sdtContentLocked")fail("控件内容已锁定。");
      const source=fillControl(control,value,format,embed.source);
      this.replaceEmbed(tx,chunkId,node,id,source);
      tx.set(chunkId,root,key,{...record,value:control});
    },{},"form");
  }
  removeControl(id:string,preserveContent=true):Promise<void> {
    return this.edit(async tx=>{
      const {node,run,chunkId,embed}=await this.inlineSource(id);
      const {root,record,key}=this.inlineRecord(chunkId,"controls",id);
      const control=controlDefinition(record.value);
      if(control.lock==="sdtLocked"||control.lock==="sdtContentLocked"||!preserveContent&&control.lock==="contentLocked")fail("控件已锁定。");
      const start=node.from!+run.from;
      tx.delete(chunkId,this.loadedChunk(chunkId).index.spans(start,start+1));
      this.replaceEmbed(tx,chunkId,node,id);
      tx.removeKey(chunkId,root,key);
      if(preserveContent&&!control.showingPlaceholder)this.insertFormatted(tx,chunkId,node,start,controlText(embed.source));
    });
  }
  private embed(target: WordNodeTarget, offset: number, kind: WordEmbed["kind"], source: WordSourceElement, asset?: {
    sha256: string;
    mimeType: string;
    byteLength: number;
  }): Promise<void> {
    return this.edit(async (tx) => {
      const part = (await this.textParts(target, offset))[0]!, { chunkId, node } = part;
      offset = part.from;
      if(kind==="img")source=this.imageDrawing(tx,chunkId,source);
      const op = tx.insert(chunkId, node.from! + offset, WORD_V3_OBJECT), embed: WordEmbed = { itemId: op.opId, kind, source, path: [], ...asset };
      tx.set(chunkId, node.nodeId, "embeds", [...(node.properties.embeds as unknown as WordEmbed[] ?? []), embed]);
    });
  }
  private imageDrawing(tx:WordTransaction,chunkId:string,source:WordSourceElement,placement?:WordClipboardRun["imagePlacement"]):WordSourceElement{
    const a=source.attributes,id=a["data-node-id"]!;
    const geometry={x:0,y:0,width:Number(a.width)*.75,height:Number(a.height)*.75,rotation:0,flipH:false,flipV:false};
    const drawing=WordDrawingSchema.parse({nodeId:id,kind:"image",geometry,layout:{mode:"inline"},...placement});
    tx.set(chunkId,this.root(chunkId),"record:drawings:"+id,{field:"drawings",index:1000000+this.serial,value:drawing});
    return {...source,attributes:{...a,"data-word-drawing":"image"}};
  }
  private async storeImage(bytes:Uint8Array,mimeType:string,dimensions:{width?:number;height?:number}={}) {
    this.ready();
    validateAssetFormat({ path: "assets/pending", mimeType, sha256: "" }, bytes);
    const intrinsic = wordImageSize(bytes, mimeType), width = dimensions.width ?? (dimensions.height && intrinsic ? dimensions.height * intrinsic.width / intrinsic.height : intrinsic?.width), height = dimensions.height ?? (dimensions.width && intrinsic ? dimensions.width * intrinsic.height / intrinsic.width : intrinsic?.height);
    if (width === undefined || height === undefined)
      throw new DocumentError("UnsupportedFeature", "Image dimensions must be supplied when its header has no intrinsic size.");
    finite(width);
    finite(height);
    const asset = await this.store.putAsset(bytes, mimeType), ext = { "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/webp": "webp", "image/svg+xml": "svg" }[mimeType] ?? "bin", path = `assets/${asset.sha256}.${ext}`, ref = { ...asset, mimeType, path };
    this.stylesDirty = true;
    this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, assets: { ...this.styles.word.assets, [path]: ref } });
    if (!this.manifest.assetIndex[asset.sha256] && !this.store.managesAssetIndex) {
      const indexed = decodeChunkManifest(await this.store.readManifest());
      if (!indexed.assetIndex[asset.sha256]) await this.store.writeManifest(encodeChunkManifest({ ...indexed, assetIndex: { ...indexed.assetIndex, [asset.sha256]: { mimeType, byteLength: asset.byteLength } } }));
    }
    this.manifest = { ...this.manifest, assetIndex: { ...this.manifest.assetIndex, [asset.sha256]: { mimeType, byteLength: asset.byteLength } } };
    return {width,height,asset,path};
  }
  async insertImage(target: WordNodeTarget, offset: number, bytes: Uint8Array, mimeType: string, dimensions: {
    readonly width?: number;
    readonly height?: number;
  } = {}): Promise<string> {
    const {width,height,asset,path}=await this.storeImage(bytes,mimeType,dimensions);
    const attributes: Record<string, string> = { "data-node-id": this.newId("image"), src: path, alt: "" };
    attributes.width = String(width);
    attributes.height = String(height);
    await this.embed(target, offset, "img", { kind: "element", tagName: "img", attributes, children: [] }, { ...asset, mimeType });
    return asset.sha256;
  }
  insertBlankPage(target:WordNodeTarget,offset:number):Promise<void>{return this.edit(async tx=>{const part=(await this.textParts(target,offset))[0]!,op=tx.insert(part.chunkId,part.node.from!+part.from,WORD_V3_OBJECT+WORD_V3_OBJECT),embeds=(part.node.properties.embeds??[]) as unknown as WordEmbed[];tx.set(part.chunkId,part.node.nodeId,"embeds",[...embeds,...[0,1].map(index=>({itemId:item(op,index),kind:"br",source:{kind:"element",tagName:"br",attributes:{"data-node-id":this.newId("break"),"data-word-break":"page",style:"break-after:page"},children:[]},path:[]}))]);});}
  insertPageBreak(target: WordNodeTarget, offset: number): Promise<void> {
    return this.embed(target, offset, "br", { kind: "element", tagName: "br", attributes: { "data-node-id": this.newId("break"), style: "break-after:page", "data-word-break": "page" }, children: [] });
  }
  private checkBookmarkName(name:string,except?:string):void{
    if(!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name)||Object.keys(this.styles.word.bookmarkTargets??{}).some(key=>key!==except&&key.toLowerCase()===name.toLowerCase()))
      fail("书签名须以字母或下划线开头，不能重复或超过 40 个字符。");
  }
  insertBookmark(target:WordNodeTarget,from:number,to:number,name:string,endTarget:WordNodeTarget=target):Promise<string>{
    return this.edit(async tx=>{
      this.checkBookmarkName(name);
      const start=(await this.textParts(target,from))[0]!,end=(await this.textParts(endTarget,to))[0]!;
      const a=this.chunkOrder.get(start.chunkId)!,b=this.chunkOrder.get(end.chunkId)!;
      if(a>b||a===b&&start.node.from!+start.from>end.node.from!+end.from||
        [a,b].some(index=>this.styles.word.chunks[index]?.sectionIndex===undefined))
        fail("请选择顺序有效的正文范围。");
      const marker=(part:typeof start,side:"start"|"end")=>{
        const {chunkId,node}=part,nodeId=this.newId("bookmark-"+side);
        const op=tx.insert(chunkId,node.from!+Math.min(part.from,wordParagraphContentEnd(node)),WORD_V3_OBJECT);
        const embeds=(tx.value(chunkId,node.nodeId,"embeds")??[]) as unknown as WordEmbed[];
        tx.set(chunkId,node.nodeId,"embeds",[...embeds,{itemId:op.opId,path:[],kind:"native-inline",
          source:{kind:"element",tagName:"span",attributes:{"data-node-id":nodeId,"data-word-bookmark":side},children:[]}}]);
        return nodeId;
      };
      const bookmarkId=this.newId("bookmark");
      const value={bookmarkId,name,startNodeId:marker(start,"start"),endNodeId:marker(end,"end")};
      tx.set(start.chunkId,this.root(start.chunkId),"record:bookmarks:"+bookmarkId,{field:"bookmarks",index:1000000+this.serial,value});
      return bookmarkId;
    });
  }
  private async bookmark(name:string){
    const targets=this.styles.word.bookmarkTargets;
    const target=targets && Object.hasOwn(targets,name)?targets[name]:undefined;
    if(!target)fail("指定书签不存在。");
    const chunkId=target.chunkId,root=this.root(chunkId);
    await this.ensure(chunkId);
    for(const [key,entry] of Object.entries(this.loadedChunk(chunkId).projection.properties[root]??{})){
      const record=entry as unknown as WordRecord;
      if(record?.field!=="bookmarks")continue;
      const bookmark=record.value as unknown as WordMetadata["bookmarks"][number];
      if(bookmark.name===name)return {chunkId,root,key,record,bookmark};
    }
    return fail("找不到书签元数据。");
  }
  renameBookmark(name:string,next:string):Promise<void>{
    return this.edit(async tx=>{
      this.checkBookmarkName(next,name);
      const {chunkId,root,key,record,bookmark}=await this.bookmark(name);
      tx.set(chunkId,root,key,{...record,value:{...bookmark,name:next}});
    });
  }
  async bookmarkPosition(name:string){
    const {bookmark,chunkId}=await this.bookmark(name);
    const start=await this.inlineSource(bookmark.startNodeId,chunkId);
    return {chunkId,nodeId:start.node.nodeId,offset:start.run.to};
  }
  private async bookmarkText(name:string){
    const {bookmark,chunkId}=await this.bookmark(name);
    const start=await this.inlineSource(bookmark.startNodeId,chunkId),end=await this.inlineSource(bookmark.endNodeId);
    const lines:string[]=[];
    for(let i=this.chunkOrder.get(start.chunkId)!;i<=this.chunkOrder.get(end.chunkId)!;i++){
      const view=await this.ensure(this.styles.word.chunks[i]!.chunkId);
      const walk=(node:WordNodeView):void=>{
        if(node.text!==undefined){
          if(view.chunkId===start.chunkId&&node.to!<=start.node.from!||view.chunkId===end.chunkId&&node.from!>=end.node.to!)return;
          const a=node===start.node?wordNativeOffset(node,start.run.to):0;
          const b=node===end.node?wordNativeOffset(node,end.run.from):undefined;
          lines.push(wordNativeText(node).slice(a,b));
        }else node.children.forEach(walk);
      };
      view.blocks.forEach(walk);
    }
    return lines.join(" ").replace(/\ufffc/g,"").slice(0,32767);
  }
  removeBookmark(name:string):Promise<void>{
    return this.edit(async tx=>{
      const {chunkId,root,key,bookmark}=await this.bookmark(name);
      for(const id of [bookmark.startNodeId,bookmark.endNodeId]){
        const owner=await this.inlineSource(id,id===bookmark.startNodeId?chunkId:undefined);
        const at=owner.node.from!+owner.run.from;
        tx.delete(owner.chunkId,this.loadedChunk(owner.chunkId).index.spans(at,at+1));
        this.replaceEmbed(tx,owner.chunkId,owner.node,id);
      }
      tx.removeKey(chunkId,root,key);
    });
  }
  private fieldEmbed(tx:WordTransaction,chunkId:string,itemId:ItemId,instruction:string,result:string,
    lines?:readonly WordTocEntry[]):WordEmbed{
    const id=this.newId("field"),source:WordSourceElement={kind:"element",tagName:"span",attributes:{"data-node-id":id,"data-word-field":"simple",...(lines?{style:"white-space:pre-wrap"}:{})},children:[{kind:"text",text:result}]};
    tx.set(chunkId,this.root(chunkId),"record:fields:"+id,{field:"fields",index:1000000+this.serial,value:{nodeId:id,instruction,resultState:"cached"}});
    return {itemId,kind:"field",source:lines?createWordTocResult(source,lines):source,path:[]};
  }
  private addField(tx:WordTransaction,chunkId:string,nodeId:string,itemId:ItemId,instruction:string,result:string,
    lines?:readonly WordTocEntry[]){
    const embeds=(tx.value(chunkId,nodeId,"embeds")??[]) as unknown as WordEmbed[];
    const field=this.fieldEmbed(tx,chunkId,itemId,instruction,result,lines);
    tx.set(chunkId,nodeId,"embeds",[...embeds,field]);
    return field.source.attributes["data-node-id"]!;
  }
  insertCrossReference(target:WordNodeTarget,offset:number,bookmark:string,kind:"REF"|"PAGEREF"="REF",pageLabel="1"):Promise<string>{
    return this.edit(async tx=>{
      if(!["REF","PAGEREF"].includes(kind)||!pageLabel||pageLabel.length>64||/[\u0000-\u001f\ud800-\udfff]/u.test(pageLabel)||/["\\\r\n]/.test(bookmark))fail("无效的交叉引用。");
      const result=kind==="REF"?await this.bookmarkText(bookmark):(await this.bookmark(bookmark),pageLabel);
      const {chunkId,node,from}=(await this.textParts(target,offset))[0]!;
      const itemId=tx.insert(chunkId,node.from!+Math.min(from,wordParagraphContentEnd(node)),WORD_V3_OBJECT).opId;
      return this.addField(tx,chunkId,node.nodeId,itemId,kind+' "'+bookmark+'" \\h',result);
    });
  }
  insertCaption(after:WordNodeTarget,label:string,text:string):Promise<string>{
    return this.edit(async tx=>{
      const {chunkId,node}=await this.target(after);
      if(!/^[\p{L}_][\p{L}\p{N}_ -]{0,39}$/u.test(label)||text.length>32767||/[\u0000-\u001f\ud800-\udfff\ufffc]/u.test(text))fail("请检查题注标签与文本。");
      const loaded=this.loadedChunk(chunkId);
      const parent=loaded.projection.nodes.find(n=>n.nodeId===node.nodeId)??fail("题注目标已被删除。");
      const id=this.newId("caption"),prefix=label+" ",value=prefix+WORD_V3_OBJECT+(text?" "+text:"");
      const op=tx.insert(chunkId,loaded.index.length,WORD_V3_SEPARATOR+value+WORD_V3_SEPARATOR);
      tx.create(chunkId,id,parent.parentId,this.positionAfter(chunkId,node.nodeId),"paragraph","p");
      tx.set(chunkId,id,"textRange",{start:op.opId,end:item(op,value.length+1)});
      tx.set(chunkId,id,"origins",[]);
      const input=this.styles.word.chunks[this.chunkOrder.get(chunkId)!]!.seqStart?.[label]??0;
      const count=loaded.view.records.filter(r=>r.field==="fields"&&(r.value as {instruction:string}).instruction.startsWith('SEQ "'+label+'"')).length;
      this.addField(tx,chunkId,id,item(op,prefix.length+1),'SEQ "'+label+'" \\* ARABIC',String(input+count+1));
      return id;
    });
  }
  insertToc(target:WordNodeTarget,offset:number,options:WordTocOptions={},entries?:readonly WordTocEntry[]):Promise<string>{
    return this.edit(async tx=>{
      const instruction=tocInstruction(options), {chunkId,node,from}=(await this.textParts(target,offset))[0]!;
      const itemId=tx.insert(chunkId,node.from!+Math.min(from,wordParagraphContentEnd(node)),WORD_V3_OBJECT).opId;
      const lines=entries??(options.caption?[]:this.readOutline().filter(row=>row.level>=(options.firstLevel??1)&&row.level<=(options.lastLevel??3))
        .map(row=>({targetNodeId:row.nodeId,text:row.title,level:row.level,pageLabel:""})));
      return this.addField(tx,chunkId,node.nodeId,itemId,instruction,"",lines.map(line=>({...line,leader:options.leader??"dots",pageLabel:options.showPageNumbers===false?"":line.pageLabel})));
    });
  }
  removeToc(fieldNodeId:string):Promise<void>{return this.refreshFieldResult(fieldNodeId,[],undefined,true);}
  insertField(target: WordNodeTarget, offset: number, instruction: string, result = ""): Promise<void> {return this.insertFields([{target,offset,instruction,result}]);}
  insertFields(edits:readonly {readonly target:WordNodeTarget;readonly offset:number;readonly instruction:string;readonly result?:string}[],options:{readonly documentOptions?:WordDocumentOptions}={}):Promise<void>{
    const owned=edits.map(edit=>({...edit,...typeof edit.target==="string"?{}:{target:{...edit.target}}})),settings=options.documentOptions===undefined?undefined:validateWordDocumentOptions(options.documentOptions);
    return this.edit(async tx=>{
      if(owned.length>10000)fail("Field insertion exceeds its budget.");
      const parts=[];
      for(const[index,edit]of owned.entries()){
        if(typeof edit.instruction!=="string"||!edit.instruction.trim()||edit.instruction.length>65536||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(edit.instruction)||edit.result!==undefined&&(typeof edit.result!=="string"||edit.result.length>65536||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(edit.result)))fail("Invalid field instruction or cached result.");
        const part=(await this.textParts(edit.target,edit.offset))[0]!;parts.push({...part,instruction:edit.instruction,result:edit.result??"",index});
      }
      if(settings){const chunkId=this.definitionChunk();await this.ensure(chunkId);this.documentOptions(tx,chunkId,settings);}
      parts.sort((a,b)=>a.chunkId.localeCompare(b.chunkId)||(b.node.from!+b.from)-(a.node.from!+a.from)||a.index-b.index);
      for(const {chunkId,node,from,instruction,result}of parts){
        const op=tx.insert(chunkId,node.from!+from,WORD_V3_OBJECT);
        this.addField(tx,chunkId,node.nodeId,op.opId,instruction,result);
      }
    });
  }
  refreshTocField(fieldNodeId: string, entries: readonly WordTocEntry[]): Promise<void> { return this.refreshFieldResult(fieldNodeId, entries); }
  refreshDirectoryField(fieldNodeId: string, lines: readonly WordDirectoryLine[]): Promise<void> { return this.refreshFieldResult(fieldNodeId, undefined, lines); }
  private refreshFieldResult(fieldNodeId: string, entries?: readonly WordTocEntry[], lines?: readonly WordDirectoryLine[], remove=false): Promise<void> {
    return this.edit(async tx => {
      if (entries) createWordTocResult({ kind: "element", tagName: "span", attributes: {}, children: [] }, entries);
      if (entries) { const headings = new Set(this.outline.map(heading => heading.nodeId));
        if (entries.some(entry => !headings.has(entry.targetNodeId))) fail("TOC references an unknown heading."); }
      else {
        createWordFieldLinesResult({ kind: "element", tagName: "span", attributes: {}, children: [] }, lines!);
        if (lines!.some(line => line.targetNodeId && !wordNodeChunk(this.styles.word, line.targetNodeId) && ![...this.loaded.values()].some(loaded => loaded.view.nodes.has(line.targetNodeId!)))) fail("Directory references an unknown target.");
      }
      const known = wordNodeChunk(this.styles.word, fieldNodeId);
      if (known) await this.ensure(known);
      const definitions = (): Map<string, DeepReadonly<WordMetadata["fields"][number]>> => {
        const fields = new Map(this.styles.word.metadata.word?.fields.map(field => [field.nodeId, field]));
        const removed = new Set<string>();
        for (const loaded of this.loaded.values()) for (const record of loaded.view.records) {
          if (record.field === "fields") { const field = record.value as unknown as WordMetadata["fields"][number]; fields.set(field.nodeId, field); }
          if (record.field === "fieldRemovals") for (const id of record.value as readonly string[]) removed.add(id);
        }
        for (const id of removed) fields.delete(id);
        return fields;
      };
      let field = definitions().get(fieldNodeId);
      if (!field || (entries ? !/^TOC(?:\s|$)/i.test(field.instruction.trim()) : !/^(?:INDEX|TOA|BIBLIOGRAPHY)(?:\s|$)/i.test(field.instruction.trim()) && !/^TOC\s[\s\S]*\\c(?:\s|$)/i.test(field.instruction.trim()))) fail("The target is not a supported directory field.");
      const body = this.styles.word.chunks.filter(chunk => chunk.sectionIndex !== undefined), ids = new Set<string>();
      for (const id of [field.nodeId, ...field.resultNodeIds ?? [], ...field.endNodeId ? [field.endNodeId] : []]) {
        const chunkId = wordNodeChunk(this.styles.word, id); if (chunkId) ids.add(chunkId);
      }
      if (field.endNodeId) {
        const begin = body.findIndex(chunk => chunk.chunkId === wordNodeChunk(this.styles.word, fieldNodeId)), end = body.findIndex(chunk => chunk.chunkId === wordNodeChunk(this.styles.word, field!.endNodeId!));
        if (begin < 0 || end < begin) fail("The complete TOC control range is missing from the source index.");
        for (let index = begin; index <= end; index++) ids.add(body[index]!.chunkId);
      }
      await this.ensureChunksLoaded([...ids]); field = definitions().get(fieldNodeId)!;
      const views = body.flatMap(chunk => this.loaded.get(chunk.chunkId)?.view ?? []), plan = entries ? planWordTocRefresh(views, field, entries) : planWordFieldRefresh(views, field, lines!);
      for (const change of plan.changes) {
        const node = this.loadedChunk(change.chunkId).view.nodes.get(change.nodeId) ?? fail("Missing TOC source paragraph.");
        for (const range of change.deleteRanges) this.textRange(node, range.from, range.to);
      }
      let owner: { chunkId: string; nodeId: string } | undefined;
      for (const change of plan.changes) {
        const loaded = this.loadedChunk(change.chunkId), node = loaded.view.nodes.get(change.nodeId)!;
        for (const range of change.deleteRanges) tx.delete(change.chunkId, loaded.index.spans(node.from! + range.from, node.from! + range.to));
        if (change.deleteNode) tx.deleted(change.chunkId, change.nodeId);
        if (change.embeds) {
          tx.set(change.chunkId, change.nodeId, "embeds", change.embeds as unknown as KernelValue);
          const contains = (source: import("./types.js").WordSourceNode): boolean => source.kind === "element" && (source.attributes["data-node-id"] === fieldNodeId || source.children.some(contains));
          if (change.embeds.some(embed => contains(embed.source))) owner = { chunkId: change.chunkId, nodeId: change.nodeId };
        }
      }
      if (!owner) fail("The TOC has no live begin item.");
      const root = this.styles.word.chunks.find(chunk => chunk.chunkId === owner!.chunkId)!.rootNodeId;
      const existing = Object.entries(this.loadedChunk(owner.chunkId).projection.properties[root] ?? {}).find(([, value]) => (value as unknown as { field?: string; value?: { nodeId?: string } })?.field === "fields" && (value as unknown as { value?: { nodeId?: string } }).value?.nodeId === fieldNodeId)?.[0] ?? `record:fields:${fieldNodeId}`;
      if (remove) {
        const marker=await this.inlineSource(fieldNodeId,owner.chunkId);
        const at=marker.node.from!+marker.run.from;
        tx.delete(owner.chunkId,this.loadedChunk(owner.chunkId).index.spans(at,at+1));
        this.replaceEmbed(tx,owner.chunkId,marker.node,fieldNodeId);
        tx.removeKey(owner.chunkId,root,existing);
      } else tx.set(owner.chunkId, root, existing, { field: "fields", index: 1000000 + this.serial, value: plan.field } as unknown as KernelValue);
      const key = `record:fieldRemovals:${fieldNodeId}`, prior = tx.value(owner.chunkId, root, key) as unknown as { value?: readonly string[] } | undefined;
      const removed = [...new Set([...(prior?.value ?? []), ...plan.removedFieldIds,...(remove?[fieldNodeId]:[])])];
      if (removed.length) tx.set(owner.chunkId, root, key, { field: "fieldRemovals", index: 1000000 + this.serial, value: removed });
    });
  }
  /** The shared revision index limits loads to affected chunks, including linked moves. */
  reviewRevisions(revisionIds: readonly string[] | "all", decision: "accept" | "reject"): Promise<void> {
    return this.edit(async (tx) => {
      const protection=this.styles.word.metadata.word?.protection;
      if(protection?.enforcement&&protection.edit==="trackedChanges")fail("强制修订保护下不能接受或拒绝修订。");
      const requested=new Set(revisionIds==="all"?Object.keys(this.styles.word.revisionChunks):revisionIds);
      if(revisionIds==="all")for(const {view} of this.loaded.values())for(const record of view.records)if(record.field==="revisions"){
        const revision=record.value as unknown as WordRevision;
        requested.add(revision.revisionId??revision.nodeId);
      }
      const ids=[...requested];
      const chunkIds = [...new Set([...ids.flatMap(id => this.styles.word.revisionChunks[id] ?? []), ...[...this.loaded].filter(([, loaded]) => loaded.view.records.some(record => record.field === "revisions" && requested.has(String((record.value as Record<string, KernelValue>).revisionId ?? (record.value as Record<string, KernelValue>).nodeId)))).map(([id]) => id)])];
      await this.ensureChunksLoaded(chunkIds);
      const entries = chunkIds.flatMap(chunkId => {
        const loaded = this.loadedChunk(chunkId), root = this.root(chunkId);
        return Object.entries(loaded.projection.properties[root] ?? {}).filter(([key, value]) => key.startsWith("record:revisions:") && (value as unknown as {
          field: string;
        }).field === "revisions").map(([key, value]) => ({ chunkId, root, key, revision: (value as unknown as {
            value: WordRevision;
          }).value }));
      });
      const selected = new Set(expandWordRevisionGroups(entries.map(e => e.revision), ids));
      const revisionsByChunk = new Map<string, WordRevision[]>();
      for (const entry of entries) {
        const all = revisionsByChunk.get(entry.chunkId) ?? [];
        all.push(entry.revision); revisionsByChunk.set(entry.chunkId, all);
      }
      for (const chunkId of chunkIds) {
        const loaded = this.loadedChunk(chunkId), all = revisionsByChunk.get(chunkId) ?? [], chosen = all.filter(r => selected.has(r));
        for (const result of reviewWordTableStructures(loaded.view, all, chosen, decision, () => this.newId("review"))) {
          for (const nodeId of result.removed)
            tx.deleted(chunkId, nodeId);
          for (const node of result.nodes) {
            const old = loaded.view.nodes.get(node.nodeId), parentId = node.nodeId === result.tableId ? loaded.projection.nodes.find(n => n.nodeId === node.nodeId)!.parentId : node.parentId, position = node.nodeId === result.tableId ? loaded.projection.nodes.find(n => n.nodeId === node.nodeId)!.position : node.position;
            if (!old)
              tx.create(chunkId, node.nodeId, parentId, position, ["td", "th"].includes(node.tagName) ? "cell" : node.tagName === "tr" ? "row" : node.tagName === "p" ? "paragraph" : "container", node.tagName);
            else {
              const tree = loaded.projection.nodes.find(n => n.nodeId === node.nodeId)!;
              if (tree.parentId !== parentId || tree.position !== position)
                tx.op(chunkId, { kind: "tree-move", nodeId: node.nodeId, parentId, position }, { kind: "tree-move", nodeId: node.nodeId, parentId: tree.parentId, position: tree.position });
            }
            const next: Record<string, KernelValue> = { ...Object.fromEntries(Object.entries(node.attributes).filter(([key]) => key !== "data-node-id" && key !== "style").map(([key, value]) => [`attr:${key}`, value])), ...Object.fromEntries(Object.entries(wordCssProperties(node.attributes.style ?? "")).map(([key, value]) => [`css:${key}`, value])) };
            for (const [key, value] of Object.entries(next))
              if (tx.value(chunkId, node.nodeId, key) !== value)
                tx.set(chunkId, node.nodeId, key, value);
            for (const key of Object.keys(old?.properties ?? {}))
              if ((key.startsWith("css:") || key.startsWith("attr:")) && !Object.prototype.hasOwnProperty.call(next, key))
                tx.removeKey(chunkId, node.nodeId, key);
          }
          tx.set(chunkId, result.tableId, "grid", result.table.grid);
          const root = this.root(chunkId);
          for (const [key, value] of Object.entries(loaded.projection.properties[root] ?? {}))
            if (key.startsWith("record:tables:") && ((value as unknown as {
              value: {
                nodeId: string;
              };
            }).value.nodeId === result.tableId)) {
              const record = value as unknown as {
                field: string;
                index: number;
                value: KernelValue;
              };
              tx.set(chunkId, root, key, { ...record, value: result.table });
            }
        }
      }
      const revisionNodes = new Map<string, Map<string, WordNodeView[]>>();
      for (const chunkId of chunkIds) {
        const index = new Map<string, WordNodeView[]>();
        for (const node of this.loadedChunk(chunkId).view.nodes.values()) {
          if (!node.textRange) continue;
          const ids = new Set<string>();
          const origins = (tx.value(chunkId, node.nodeId, "origins") ?? []) as unknown as WordInlineOrigin[], embeds = (tx.value(chunkId, node.nodeId, "embeds") ?? []) as unknown as WordEmbed[];
          for (const origin of origins) for (const path of origin.path) if (path.attributes["data-node-id"]) ids.add(path.attributes["data-node-id"]!);
          for (const embed of embeds) for (const path of [embed.source, ...embed.path]) if (path.attributes["data-node-id"]) ids.add(path.attributes["data-node-id"]!);
          for (const id of ids) { const nodes = index.get(id) ?? []; nodes.push(node); index.set(id, nodes); }
        }
        revisionNodes.set(chunkId, index);
      }
      for (const entry of entries) {
        const { chunkId, root, key, revision } = entry;
        if (!selected.has(revision))
          continue;
        const loaded = this.loadedChunk(chunkId), structural = loaded.view.nodes.get(revision.nodeId), insertion = ["insert", "moveTo", "paragraphInsert", "paragraphMoveTo", "rowInsert", "cellInsert", "nativeInsert"].includes(revision.kind), remove = decision === "accept" ? !insertion : insertion;
        tx.removeKey(chunkId, root, key);
        tx.set(chunkId, root, `record:review:${revision.revisionId ?? revision.nodeId}`, { field: "review", index: 1000000, value: { revision, decision } });
        if (revision.kind === "format") {
          if (decision === "reject") {
            const before = revision.before ?? fail("A format revision has no previous properties.");
            if (structural) {
              if (before.attributes?.style !== undefined) {
                for (const name of Object.keys(structural.properties))
                  if (name.startsWith("css:"))
                    tx.removeKey(chunkId, structural.nodeId, name);
                for (const [name, value] of Object.entries(wordCssProperties(before.attributes.style ?? "")))
                  tx.set(chunkId, structural.nodeId, `css:${name}`, value);
              }
              for (const [name, value] of Object.entries(before.attributes ?? {}))
                if (name !== "style")
                  value === null ? tx.removeKey(chunkId, structural.nodeId, `attr:${name}`) : tx.set(chunkId, structural.nodeId, `attr:${name}`, value);
              if (before.tagName)
                tx.set(chunkId, structural.nodeId, "tagName", before.tagName);
              for (const [name, value] of Object.entries(before.properties ?? {}))
                tx.set(chunkId, structural.nodeId, `css:${name}`, value);
              if (before.grid)
                tx.set(chunkId, structural.nodeId, "grid", before.grid);
              for (const name of ["lookMask", "rowBandSize", "columnBandSize"] as const)
                if (before.tableStyleOptions)
                  before.tableStyleOptions[name] === undefined ? tx.removeKey(chunkId, structural.nodeId, name) : tx.set(chunkId, structural.nodeId, name, before.tableStyleOptions[name]);
            }
            if (before.section) {
              const sectionIndex = this.styles.word.metadata.sections.findIndex(s => s.rootNodeId === revision.nodeId);
              if (sectionIndex >= 0)
                tx.set(chunkId, root, `record:section-review:${revision.nodeId}`, { field: "section-review", index: 1000000, value: { sectionIndex, before: before.section } });
            }
            for (const node of revisionNodes.get(chunkId)!.get(revision.nodeId) ?? [])
              if (node.textRange) {
                const origins = (tx.value(chunkId, node.nodeId, "origins") ?? []) as unknown as WordInlineOrigin[], changed = origins.map(origin => ({ ...origin, path: origin.path.map(path => {
                    if (path.attributes["data-node-id"] !== revision.nodeId)
                      return path;
                    const attributes = { ...path.attributes, ...Object.fromEntries(Object.entries(before.attributes ?? {}).filter(([, v]) => v !== null)) } as Record<string, string>;
                    for (const [name, value] of Object.entries(before.attributes ?? {}))
                      if (value === null)
                        delete attributes[name];
                    const css = { ...wordCssProperties(attributes.style ?? ""), ...before.properties };
                    attributes.style = Object.entries(css).map(([name, value]) => `${name}:${value}`).join(";");
                    return { ...path, tagName: before.tagName ?? path.tagName, attributes };
                  }) }));
                const element = origins.flatMap(origin => origin.path).find(path => path.attributes["data-node-id"] === revision.nodeId);
                if (element) {
                  const replacement = changed.flatMap(origin => origin.path).find(path => path.attributes["data-node-id"] === revision.nodeId);
                  if (replacement)
                    tx.set(chunkId, root, `inline-format:${revision.nodeId}`, replacement);
                  const values = priorRunMarks(before, element);
                  for (const origin of origins.filter(o => o.path.some(p => p.attributes["data-node-id"] === revision.nodeId))) {
                    const range = loaded.index.range(origin.start, origin.end);
                    if (range)
                      for (const [name, value] of Object.entries(values))
                        tx.mark(chunkId, range.from, range.to, name as KernelMarkKey, value === null ? wordMarkResetValue(name) : value);
                  }
                }
              }
          }
          continue;
        }
        if (["rowInsert", "rowDelete", "cellInsert", "cellDelete"].includes(revision.kind))
          continue;
        if (structural) {
          if (revision.kind.startsWith("paragraph")) {
            if (remove) {
              const source = loaded.projection.nodes.find(n => n.nodeId === structural.nodeId)!, siblings = loaded.view.nodes.get(source.parentId ?? "")?.children ?? loaded.view.blocks, at = siblings.findIndex(n => n.nodeId === structural.nodeId), next = siblings[at + 1];
              if (next?.textRange && structural.textRange) {
                tx.delete(chunkId, [{ start: structural.textRange.end, length: 1 }, { start: next.textRange.start, length: 1 }]);
                tx.set(chunkId, structural.nodeId, "textRange", { start: structural.textRange.start, end: next.textRange.end });
                tx.set(chunkId, structural.nodeId, "origins", [...(tx.value(chunkId, structural.nodeId, "origins") as unknown as WordInlineOrigin[] ?? []), ...(tx.value(chunkId, next.nodeId, "origins") as unknown as WordInlineOrigin[] ?? [])]);
                tx.set(chunkId, structural.nodeId, "embeds", [...(tx.value(chunkId, structural.nodeId, "embeds") as unknown as WordEmbed[] ?? []), ...(tx.value(chunkId, next.nodeId, "embeds") as unknown as WordEmbed[] ?? [])]);
                tx.deleted(chunkId, next.nodeId);
              }
            }
          }
          else if (remove)
            tx.deleted(chunkId, structural.nodeId);
          continue;
        }
        for (const node of revisionNodes.get(chunkId)!.get(revision.nodeId) ?? [])
          if (node.textRange) {
            const origins = (tx.value(chunkId, node.nodeId, "origins") ?? []) as unknown as WordInlineOrigin[], embeds = (tx.value(chunkId, node.nodeId, "embeds") ?? []) as unknown as WordEmbed[];
            const affected = origins.filter(origin => origin.path.some(path => path.attributes["data-node-id"] === revision.nodeId));
            if (remove) {
              for (const origin of affected) {
                const range = loaded.index.range(origin.start, origin.end);
                if (range && range.to > range.from)
                  tx.delete(chunkId, loaded.index.spans(range.from, range.to));
              }
              for (const embed of embeds)
                if (embed.source.attributes["data-node-id"] === revision.nodeId || embed.path.some(path => path.attributes["data-node-id"] === revision.nodeId))
                  tx.delete(chunkId, [{ start: embed.itemId, length: 1 }]);
            }
          }
      }
    });
  }
  createTextAnchor(target: WordNodeTarget, from: number, to: number, options:{readonly bias?:"after"|"before"}={}): Promise<ItemRangeAnchor> {
    return this.enqueue(async () => {
      const parts = await this.textParts(target, from, to);
      if (parts.length !== 1)
        throw new DocumentError("UnsupportedFeature", "A permanent item anchor belongs to one chunk; use separate anchors across a chunk join.");
      const { chunkId, node } = parts[0]!;
      from = parts[0]!.from;
      to = parts[0]!.to;
      const index = this.loadedChunk(chunkId).index;
      if(options.bias!==undefined&&!["before","after"].includes(options.bias))fail("Invalid point anchor bias.");
      if(to===from)return{kind:"item-range",chunkId,start:index.itemAt(node.from!+from-1),end:index.itemAt(node.from!+from),bias:options.bias??"after",quoteFallback:"",collapsed:true};
      return { kind: "item-range", chunkId, start: index.itemAt(node.from! + from), end: index.itemAt(node.from! + to - 1), bias: "after", quoteFallback: node.text!.slice(from, to), originalSpans: index.spans(node.from! + from, node.from! + to) };
    });
  }
  private async objectOwner(id:string):Promise<string>{
    const owner=wordNodeChunk(this.styles.word, id)??this.getDrawingDirectory().find(entry=>entry.nodeId===id)?.chunkId;
    if(owner && hasWordObject(await this.ensure(owner),id))return owner;
    for(const [chunkId,{view}] of this.loaded) if(hasWordObject(view,id))return chunkId;
    return fail("请选择有效的 Word 对象。");
  }
  private checkRegion(region:WordAnnotation["region"],anchor:WordAnnotation["anchor"]):void {
    if(region===undefined)return;
    AnchorSchema.parse(region);
    if(region.kind!=="region"||anchor.kind!=="node-item"||region.nodeIds[0]!==anchor.nodeId||
       !this.styles.word.metadata.sections.some(section=>section.rootNodeId===region.surfaceId))
       fail("请选择当前页面内的有效区域。");
  }
  addAnnotation(anchor: ItemRangeAnchor | MovableContainerAnchor, body: string, options: { readonly replyTo?: string; readonly region?:WordAnnotation["region"] } = {}): Promise<string> {
    return this.edit(async (tx) => {
      this.checkRegion(options.region,anchor);
      if(anchor.kind==="item-range")ItemRangeAnchorSchema.parse(anchor);
      if (!body.trim())
        fail("An annotation needs a body.");
      const chunkId = anchor.kind==="item-range"?anchor.chunkId:await this.objectOwner(anchor.nodeId);
      await this.ensure(chunkId);
      if (options.replyTo !== undefined) {
        const parents = await this.annotationParts(options.replyTo);
        if (!parents.some(parent => parent.chunkId === chunkId) || parents.some(parent => parent.value.replyTo)) fail("A reply must refer to a root comment in the same chunk.");
      }
      const annotationId = this.newId("comment"), value: WordAnnotation = { annotationId, chunkId, anchor, body, status: "open", ...(options.region?{region:options.region}:{}), ...(options.replyTo === undefined ? {} : { replyTo: options.replyTo }) };
      tx.set(chunkId, `annotation:${annotationId}`, "annotation", value);
      return annotationId;
    }, {}, "comment");
  }
  private async annotationParts(annotationId: string): Promise<{
    chunkId: string;
    value: WordAnnotation;
  }[]> {
    const ids = this.styles.word.annotationFragments?.[annotationId] ?? (this.styles.word.annotationChunks[annotationId] ? [this.styles.word.annotationChunks[annotationId]!] : []);
    await this.ensureChunksLoaded(ids);
    const parts = [...this.loaded].flatMap(([chunkId, loaded]) => {
      const value = loaded.projection.properties[`annotation:${annotationId}`]?.annotation as unknown as WordAnnotation | undefined;
      return value ? [{ chunkId, value }] : [];
    });
    if (!parts.length)
      fail("The annotation is missing.");
    return parts;
  }
  /** A deliberate user action transfers the thread and its replies together.
   * Deleted source positions are never guessed from a quoted string. */
  reanchorAnnotation(annotationId:string,anchor:WordAnnotation["anchor"],region?:WordAnnotation["region"]):Promise<void>{
    return this.edit(async tx=>{
      const parts=await this.annotationParts(annotationId);
      const root=parts[0]!.value;
      if(root.replyTo||this.getAnnotations().find(a=>a.annotationId===annotationId)?.status!=="needs_reanchor")
        fail("请选择需要重新定位的批注。");
      this.checkRegion(region,anchor);
      const chunkId=anchor.kind==="node-item"?await this.objectOwner(anchor.nodeId):anchor.chunkId;
      await this.ensure(chunkId);
      if(anchor.kind==="item-range"){
        ItemRangeAnchorSchema.parse(anchor);
        const index=this.loadedChunk(chunkId).index;
        const range=index.range(anchor.start,anchor.end);
        if(!range||(!anchor.collapsed&&(range.to<=range.from||anchor.originalSpans&&!index.surviving(anchor.originalSpans))))
          fail("所选文字已被删除。");
      }
      const destination=new Map<string,WordAnnotation>([[annotationId,root]]);
      for(const part of parts)for(const entry of this.loadedChunk(part.chunkId).view.annotations){
        if(entry.annotationId!==annotationId&&entry.replyTo!==annotationId)continue;
        const key="annotation:"+entry.annotationId;
        const value=this.loadedChunk(part.chunkId).projection.properties[key]?.annotation as unknown as WordAnnotation;
        if(value.replyTo)destination.set(entry.annotationId,value);
        if(part.chunkId!==chunkId)tx.removeKey(part.chunkId,key,"annotation");
      }
      for(const [id,value] of destination){
        const {region:_prior,...base}=value;
        tx.set(chunkId,"annotation:"+id,"annotation",{...base,chunkId,anchor,...(region?{region}:{}),status:"open"});
      }
    },{},"comment");
  }
  resolveAnnotation(annotationId: string, resolved = true): Promise<void> {
    return this.edit(async (tx) => {
      for (const { chunkId, value } of await this.annotationParts(annotationId))
        tx.set(chunkId, `annotation:${annotationId}`, "annotation", { ...value, status: resolved ? "resolved" : "open" });
    }, {}, "comment");
  }
  updateAnnotation(annotationId: string, changes: { readonly body?: string; readonly status?: WordAnnotation["status"] }): Promise<void> {
    return this.edit(async tx => {
      if (changes.body !== undefined && (typeof changes.body !== "string" || !changes.body.trim()))
        fail("An annotation needs a body.");
      if (changes.status !== undefined && !["open", "resolved", "closed", "needs_reanchor"].includes(changes.status))
        fail("Invalid annotation status.");
      const editedBodies = new Set<string>();
      for (const { chunkId, value } of await this.annotationParts(annotationId)) {
        if (changes.body !== undefined && value.original && "bodyNodeId" in value.original && value.original.bodyNodeId && !editedBodies.has(value.original.bodyNodeId)) {
          const body = await this.target(value.original.bodyNodeId), paragraphs: WordNodeView[] = [], visit = (node: WordNodeView): void => {
            if (node.text !== undefined) paragraphs.push(node); else for (const child of node.children) visit(child);
          };
          visit(body.node);
          if (!paragraphs.length) fail("The stored annotation body has no editable paragraph.");
          if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc]/u.test(changes.body))
            fail("Annotation text contains unsupported control characters.");
          for (const paragraph of paragraphs) {
            this.textRange(paragraph, 0, paragraph.text!.length);
            tx.delete(body.chunkId, this.loadedChunk(body.chunkId).index.spans(paragraph.from!, paragraph.to!));
          }
          tx.insert(body.chunkId, paragraphs[0]!.from!, changes.body);
          editedBodies.add(value.original.bodyNodeId);
        }
        tx.set(chunkId, `annotation:${annotationId}`, "annotation", { ...value, ...(changes.body === undefined ? {} : { body: changes.body }), ...(changes.status === undefined ? {} : { status: changes.status }) });
      }
    }, {}, "comment");
  }
  removeAnnotation(annotationId: string): Promise<void> {
    return this.edit(async (tx) => {
      for (const { chunkId } of await this.annotationParts(annotationId)){
        tx.removeKey(chunkId, "annotation:"+annotationId, "annotation");
        for(const entry of this.loadedChunk(chunkId).view.annotations)if(entry.replyTo===annotationId)
          tx.removeKey(chunkId,"annotation:"+entry.annotationId,"annotation");
      }
    }, {}, "comment");
  }
  getAnnotations(chunkId?: string): readonly WordAnnotationView[] {
    const values = chunkId ? this.loaded.get(chunkId)?.view.annotations ?? [] : [...this.loaded.values()].flatMap(c => c.view.annotations);
    const projected = values.map(annotation => {
      if (!annotation.range)
        return annotation;
      let range = { ...annotation.range }, node = this.loaded.get(annotation.chunkId)?.view.nodes.get(range.nodeId), visited = new Set<string>();
      while (node?.properties.continuationOf) {
        const ref = node.properties.continuationOf as unknown as {
          chunkId: string;
          nodeId: string;
        };
        if (visited.has(ref.nodeId))
          break;
        visited.add(ref.nodeId);
        const previous = this.loaded.get(ref.chunkId)?.view.nodes.get(ref.nodeId);
        if (!previous)
          break;
        range = { nodeId: previous.nodeId, from: range.from + (previous.text?.length ?? 0), to: range.to + (previous.text?.length ?? 0) };
        node = previous;
      }
      return { ...annotation, range };
    });
    if (chunkId)
      return projected;
    const groups = new Map<string, WordAnnotationView[]>();
    for (const annotation of projected) {
      const parts = groups.get(annotation.annotationId) ?? [];
      parts.push(annotation);
      groups.set(annotation.annotationId, parts);
    }
    return [...groups.values()].map(parts => {
      const alive = parts.filter(p => p.status !== "needs_reanchor"), first = alive[0] ?? parts[0]!, ranges = alive.flatMap(p => p.range ? [p.range] : p.ranges ?? []);
      if (ranges.length <= 1)
        return first;
      const { range: _range, ...rest } = first;
      return { ...rest, ranges };
    });
  }
  private history(source: History[], destination: History[]): Promise<boolean> {
    return this.enqueue(async () => {
      const protection = this.styles.word.metadata.word?.protection;
      // A standalone lock cannot be undone. Keep a combined page setup
      // command atomic, including the settings it originally applied.
      const permission = source[source.length-1]?.permission;
      if (protection?.enforcement && (protection.edit==="readOnly" ||
          protection.edit==="forms" && permission!=="form" ||
          protection.edit==="comments" && permission!=="comment" ||
          protection.edit==="trackedChanges" && permission==="protection")) return false;
      const history = source.pop();
      if (!history)
        return false;
      await this.ensureChunksLoaded(history.chunks);
      const tx = new WordTransaction(this, { branchId: history.branchId });
      for (const { chunkId, payload } of history.payloads) {
        if (payload.kind === "map-set")
          tx.set(chunkId, payload.nodeId, payload.key, payload.value);
        else if (payload.kind === "map-delete")
          tx.removeKey(chunkId, payload.nodeId, payload.key);
        else if (payload.kind === "text-delete")
          tx.delete(chunkId, payload.spans);
        else if (payload.kind === "text-restore") {
          tx.op(chunkId, payload, { kind: "text-delete", spans: payload.spans });
        }
        else if (payload.kind === "tree-delete")
          tx.deleted(chunkId, payload.nodeId, payload.deleted);
        else if (payload.kind === "tree-move") {
          const old = this.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === payload.nodeId)!;
          tx.op(chunkId, payload, { kind: "tree-move", nodeId: payload.nodeId, parentId: old.parentId, position: old.position });
        }
        else if (payload.kind === "mark") {
          const loaded = this.loadedChunk(chunkId), range = loaded.index.range(payload.start, payload.end);
          if (range && range.to > range.from)
            tx.mark(chunkId, range.from, range.to, payload.key, payload.value);
        }
      }
      await this.finish(await this.client.applyLocalOps(tx.operations));
      destination.push({ ...(history.permission ? {permission:history.permission}:{}), branchId: history.branchId, chunks: history.chunks, payloads: tx.inverse });
      return true;
    });
  }
  undo(): Promise<boolean> {
    return this.history(this.undoStack, this.redoStack);
  }
  redo(): Promise<boolean> {
    return this.history(this.redoStack, this.undoStack);
  }
  private manage(kind: "acceptHunk" | "rejectHunk" | "acceptBranch" | "rejectBranch", branchId: `sug:${string}`, hunkId?: string): Promise<void> {
    return this.reviewSuggestions(branchId, kind === "acceptHunk" || kind === "acceptBranch", hunkId === undefined ? undefined : [hunkId]);
  }
  reviewSuggestions(branchId: `sug:${string}`, accept: boolean, ids?: readonly string[]): Promise<void> {
    return this.enqueue(async () => {
      const known = this.branchChunks.get(branchId);
      // Old single-owner directories can be upgraded without a branch scan.
      if (ids && known?.size === 1 && ids.some(id => !this.reviews.has(id))) await this.ensureChunksLoaded([...known]);
      const selection = ids ? this.reviews.select(branchId, ids) : undefined;
      const chunks = selection?.chunkIds ?? (this.styles.word.collaboration?.pendingHunks === undefined && known
        ? [...known] : this.reviews.chunks(branchId, known));
      if (!chunks.length) return;
      await this.ensureChunksLoaded(chunks);
      const itemAliases = { prefix: "word" as const, roots: Object.fromEntries(chunks.map(id => [id, this.root(id)])) };
      const result = await this.client.manageSuggestionBranch(selection
        ? { kind: accept ? "acceptHunk" : "rejectHunk", branchId, hunkIds: selection.hunkIds, itemAliases }
        : { kind: accept ? "acceptBranch" : "rejectBranch", branchId, itemAliases });
      await this.finish(result);
    });
  }
  acceptHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> {
    return this.manage("acceptHunk", branchId, hunkId);
  }
  rejectHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> {
    return this.manage("rejectHunk", branchId, hunkId);
  }
  acceptBranch(branchId: `sug:${string}`): Promise<void> {
    return this.manage("acceptBranch", branchId);
  }
  rejectBranch(branchId: `sug:${string}`): Promise<void> {
    return this.manage("rejectBranch", branchId);
  }
  revertAgentRun(agentRunId: string): Promise<void> {
    return this.enqueue(async () => {
      await this.ensureChunksLoaded([...(this.agentRunChunks.get(agentRunId) ?? [])]);
      await this.finish(await this.client.revertAgentRun(agentRunId));
    });
  }
  sendPresence(presence: Omit<ActorPresence, "actorId" | "actorKind">): void {
    this.options.transport?.sendPresence({ ...presence, actorId: this.options.actorId, actorKind: this.options.actorKind ?? "human" });
  }
  getPresence(): readonly ActorPresence[] {
    return [...this.peers.values()];
  }
  async connect(): Promise<void> {
    this.ready();
    if (!this.options.transport)
      return;
    await this.options.transport.connect(this.manifest.documentId);
    this.connected = true;
    this.options.transport.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: this.syncHistory.vector() }));
  }
  disconnect(): void {
    this.connected = false;
    this.options.transport?.disconnect();
  }
  /** The provider supplies a globally stable vector. Keep undo and redo
   * payloads and live annotation identities across tombstone reclamation. */
  compact(confirmedVector: VersionVector): Promise<CompactionStats> {
    return this.enqueue(async () => {
      this.ready();
      const activeAnchors: ItemRangeAnchor[] = [], protectedSpans: ItemSpan[] = [];
      for (const { view } of this.loaded.values()) for (const { anchor } of view.annotations)
        if (anchor.kind === "item-range") activeAnchors.push(anchor);
      for (const stack of [this.undoStack, this.redoStack]) for (const entry of stack)
        for (const { payload } of entry.payloads) {
          if (payload.kind === "text-delete" || payload.kind === "text-restore")
            for (const span of payload.spans) protectedSpans.push(span);
          else if (payload.kind === "mark") {
            protectedSpans.push({ start: payload.start, length: 1 }, { start: payload.end, length: 1 });
          }
        }
      const stats = await this.client.compact({ confirmedVector, activeAnchors, protectedSpans });
      for (const id of this.loaded.keys()) {
        this.dirtySnapshotChunks.add(id);
        this.unflushedCheckpoints.add(id);
      }
      return stats;
    });
  }
  private async receiveSnapshot(snapshot: KernelChunkSnapshot, bytes: Uint8Array): Promise<void> {
    const id = snapshot.chunkId;
    await this.pendingLoads.get(id);
    const latest = decodeChunkManifest(await this.store.readManifest());
    if (!this.chunkOrder.has(id) || !Object.prototype.hasOwnProperty.call(latest.chunkIndex, id))
      fail("A remote Word snapshot must belong to a declared chunk.");
    const hot = this.loaded.has(id);
    let saved: Uint8Array, received = snapshot, result: KernelApplyResult;
    if (hot) {
      result = await this.client.applyRemoteFrame(bytes);
      this.dirtySnapshotChunks.add(id);
      this.unflushedCheckpoints.add(id);
      saved = await this.client.exportChunkSnapshot(id);
    } else {
      // No main-client registration or projection of an offscreen chunk.
      const temporary = createDocumentKernel({ actorId: this.options.actorId, allowDirectCommit: this.options.allowDirectCommit === true });
      temporary.loadDecodedChunk(await readIndexedChunk(this.store, latest, id));
      result = temporary.rehydrateDecodedCompactedChunk(snapshot);
      received = temporary.exportChunkForCodec(id);
      saved = encodeChunkSnapshot(received);
    }
    const base = snapshot.stateCheckpoint;
    let clock = Math.max(this.clock, latest.chunkIndex[id]!.compactedClock ?? 0, base?.clock ?? 0);
    for (const op of hot ? result.operations : received.operations) clock = Math.max(clock, op.clock);
    await this.store.commitChunkSnapshot(id, saved, clock);
    this.manifest = decodeChunkManifest(await this.store.readManifest());
    this.dirtySnapshotChunks.delete(id);
    this.unflushedCheckpoints.delete(id);
    observeSnapshot(this.syncHistory, received);
    this.observe(result.operations);
    for (const { payload } of result.operations) if (payload.kind === "suggestion-status")
      for (const hunk of payload.hunkIds) this.pendingOperations.delete(hunk);
    this.clock = Math.max(clock, this.manifest.allocationHighWater?.clock ?? 0);
    const actor = this.options.actorId;
    this.sequence = Math.max(this.sequence, wordVectorSeq(snapshot.versionVector, actor),
      wordVectorSeq(this.manifest.allocationHighWater?.actors ?? {}, actor));
    if (base) for (const [i, start, length] of base.seen) if (base.actors[i] === actor)
      this.sequence = Math.max(this.sequence, start + length - 1);
    if (hot) {
      await this.refresh([id], true, true, new Map(), false);
      this.notifyChanges([id]);
    } else this.markMetadata(id);
  }
  private async receive(bytes: Uint8Array): Promise<void> {
    const frame = decodeSyncFrame(bytes);
    if (frame.kind === "stateVector") {
      if (this.connected) await respondToStateVector({
        store: this.store, history: this.syncHistory, peer: frame.versionVector, importPrefix: "word-import:",
        unflushed: this.unflushedCheckpoints,
        loadedSnapshot: id => this.loaded.has(id) ? this.client.exportChunkSnapshot(id) : undefined,
        send: data => this.options.transport?.sendSyncFrame(data),
      });
      return;
    }
    if (frame.kind === "resyncRequired")
      throw new DocumentError("RevisionConflict", "Word requires a full resynchronization for " + frame.chunkIds.join(", "));
    if (frame.kind === "chunkSnapshot") {
      const id = frame.snapshot.chunkId;
      const incoming = this.receiveSnapshot(frame.snapshot, bytes);
      this.incomingSnapshots.set(id, incoming);
      try { await incoming; } finally { this.incomingSnapshots.delete(id); }
      return;
    }
    if (frame.kind !== "opBatch") {
      if (frame.kind === "presence")
        this.peers.set(frame.presence.actorId, frame.presence);
      return;
    }
    await Promise.all([...new Set(frame.operations.map(op => op.chunkId))].map(id => this.pendingLoads.get(id)));
    const fresh = frame.operations.filter(op => !this.syncHistory.contains(op));
    this.observe(fresh);
    const loaded = fresh.filter(op => this.loaded.has(op.chunkId)), cold = fresh.filter(op => !this.loaded.has(op.chunkId));
    if (cold.length)
      await this.persist(cold);
    if (loaded.length)
      await this.finish(await this.client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: loaded })), false);
    for (const op of fresh) this.syncHistory.observe(op);
  }
  async idle(): Promise<void> {
    await this.queue;
    if (this.syncError !== undefined)
      throw this.syncError;
  }
  async loadAsset(sha256: string): Promise<CachedAsset> {
    this.ready();
    const ref = Object.values(this.styles.word.assets).find(a => a.sha256 === sha256), info = ref ?? this.manifest.assetIndex[sha256];
    if (!info)
      throw new DocumentError("AssetUnavailable", "Unknown Word asset.");
    return this.assetCache.load(sha256, info.mimeType, info.byteLength, this.store);
  }
  private updateChunkDirectories(main: readonly WordChunkView[], active: ReadonlySet<string>): void {
    const shared = this.styles.word, nodeChunkIndex = { ...shared.nodeChunkIndex };
    const firstOwnerChunk = new Map<string, string>();
    for (const { ownerNodeId, chunkId } of shared.chunks)
      if (!firstOwnerChunk.has(ownerNodeId)) firstOwnerChunk.set(ownerNodeId, chunkId);
    const sourceIds = (source: import("./types.js").WordSourceNode, ids: Set<string>): void => {
      if (source.kind !== "element") return;
      const id = source.attributes["data-node-id"];
      if (id) ids.add(id);
      for (const child of source.children) sourceIds(child, ids);
    };
    for (const view of main) {
      const ids = new Set<string>(), owner = shared.chunks[this.chunkOrder.get(view.chunkId)!]!.ownerNodeId;
      for (const node of view.nodes.values()) {
        ids.add(node.nodeId);
        if (node.properties.opaque) sourceIds(node.properties.opaque as unknown as WordSourceElement, ids);
        for (const run of node.runs ?? []) {
          for (const path of run.path) sourceIds(path, ids);
          if (run.embed) sourceIds(run.embed.source, ids);
        }
      }
      // A section root belongs only to the first descriptor in document order.
      if (firstOwnerChunk.get(owner) === view.chunkId) ids.add(owner);
      else ids.delete(owner);
      nodeChunkIndex[view.chunkId] = wordChunkNodeBucket(ids);
    }
    const touches = (ids: readonly string[]) => ids.some(id => active.has(id));
    const updates: {
      annotationChunks?: Record<string, string>;
      annotationFragments?: Record<string, string[]>;
      revisionChunks?: Record<string, string[]>;
    } = {};
    if (main.some(view => view.annotations.length) || Object.values(shared.annotationChunks).some(id => active.has(id))
        || Object.values(shared.annotationFragments ?? {}).some(touches)) {
      const annotationChunks = Object.fromEntries(Object.entries(shared.annotationChunks).filter(([, id]) => !active.has(id)));
      const annotationFragments: Record<string, string[]> = Object.fromEntries(Object.entries(shared.annotationFragments ?? {})
        .map(([id, chunks]) => [id, chunks.filter(chunk => !active.has(chunk))]));
      for (const view of main) for (const { annotationId } of view.annotations) {
        annotationChunks[annotationId] ??= view.chunkId;
        (annotationFragments[annotationId] ??= []).push(view.chunkId);
      }
      // Removing one fragment must keep surviving cold owners addressable.
      for (const [id, chunks] of Object.entries(annotationFragments)) {
        if (!chunks.length) delete annotationFragments[id];
        else {
          const prior = shared.annotationChunks[id];
          if (prior && chunks.includes(prior)) annotationChunks[id] = prior;
          else annotationChunks[id] ??= chunks[0]!;
        }
      }
      updates.annotationChunks = annotationChunks;
      updates.annotationFragments = annotationFragments;
    }
    if (main.some(view => view.records.some(r => r.field === "revisions")) || Object.values(shared.revisionChunks).some(touches)) {
      const revisionChunks: Record<string, string[]> = Object.fromEntries(Object.entries(shared.revisionChunks)
        .map(([id, chunks]) => [id, chunks.filter(chunk => !active.has(chunk))]));
      for (const view of main) for (const record of view.records) if (record.field === "revisions") {
        const revision = record.value as unknown as WordRevision;
        (revisionChunks[revision.revisionId ?? revision.nodeId] ??= []).push(view.chunkId);
      }
      for (const [id, chunks] of Object.entries(revisionChunks)) if (!chunks.length) delete revisionChunks[id];
      updates.revisionChunks = revisionChunks;
    }
    const mainById = new Map(main.map(view => [view.chunkId, view]));
    const chunks = this.styles.word.chunks.map(descriptor => {
      const view = mainById.get(descriptor.chunkId);
      if (!view)
        return descriptor;
      const table = descriptor.tableRows ? view.nodes.get(descriptor.tableRows.tableId) : undefined;
      return { ...descriptor, mayHaveTables: view.blocks.some(wordTablePresence), topNodeIds: view.blocks.map(n => n.nodeId), ...(table && descriptor.tableRows ? { tableRows: { ...descriptor.tableRows, to: wordTableLayout(table).rows.length, total: wordTableLayout(table).rows.length } } : {}) };
    });
    const drawingDirectory = [...(this.styles.word.drawingDirectory ?? []).filter(entry => !active.has(entry.chunkId)), ...main.flatMap(drawingEntries)];
    const drawingDeltaChunks = this.styles.word.drawingDeltaChunks?.filter(id => !active.has(id)) ?? [];
    this.styles = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...shared, chunks, nodeChunkIndex,
      drawingDirectory, drawingDeltaChunks, ...updates });
  }
  /** A continuation edit can change the title of a clean, even cold, parent.
   * Resolve only these chains, using main projections also for an Agent save. */
  private async continuationTitle(node: WordNodeView, view: WordChunkView, titles: Map<string, string>,
    read: (id: string) => Promise<WordChunkView>): Promise<void> {
    const seen = new Set<string>();
    const step = async (link: KernelValue): Promise<void> => {
      const { chunkId, nodeId } = link as unknown as { chunkId: string; nodeId: string };
      if (seen.has(nodeId)) fail("A paragraph continuation has a cycle.");
      seen.add(nodeId);
      view = await read(chunkId);
      node = view.nodes.get(nodeId) ?? fail("The Word node is deleted or missing.");
    };
    while (node.properties.continuationOf) await step(node.properties.continuationOf);
    const root = node.nodeId;
    if (titles.has(root) || !view.headings.some(entry => entry.nodeId === root)) return;
    seen.clear();
    let title = node.text ?? "";
    while (node.properties.continuationNext) {
      await step(node.properties.continuationNext);
      title += node.text ?? "";
    }
    titles.set(root, title);
  }
  /** Explicit save boundary: snapshot hashes and shared metadata serialization happen here. */
  flush(): Promise<void> {
    return this.enqueue(async () => {
      this.ready();
      if (!this.dirtySnapshotChunks.size && !this.dirtyMetadataChunks.size && !this.stylesDirty && !this.outlineDirty) return;
      for (const id of this.dirtySnapshotChunks) {
        const loaded = this.loaded.get(id);
        if (!loaded || this.dirtyMetadataChunks.has(id)) continue;
        for (const node of loaded.view.nodes.values()) if (node.properties.continuationOf) {
          this.markMetadata(id);
          break;
        }
      }
      const branch = this.ownBranch(), views = new Map<string, WordChunkView>();
      const readMain = async (id: string): Promise<WordChunkView> => {
        const prior = views.get(id);
        if (prior) return prior;
        await this.pendingLoads.get(id);
        const loaded = this.loaded.get(id);
        let view: WordChunkView;
        if (loaded) {
          view = branch === "main" ? loaded.view : projectWordChunk(
            (await this.client.querySemanticSlice({ chunkIds: [id], branchId: "main" })).chunks[0]!, this.styles);
        } else {
          const kernel = createDocumentKernel({ actorId: this.options.actorId, allowDirectCommit: this.options.allowDirectCommit === true });
          kernel.loadDecodedChunk(await readIndexedChunk(this.store, this.manifest, id));
          view = projectWordChunk(kernel.projectChunk(id), this.styles);
        }
        views.set(id, view);
        return view;
      };
      const main: WordChunkView[] = [], titles = new Map<string, string>();
      for (const id of this.dirtyMetadataChunks) {
        const view = await readMain(id);
        main.push(view);
        for (const node of view.nodes.values()) if (node.properties.continuationOf || node.properties.continuationNext)
          await this.continuationTitle(node, view, titles, readMain);
      }
      for (const id of this.dirtySnapshotChunks) if (this.loaded.has(id)) {
        await this.store.commitChunkSnapshot(id, await this.client.exportChunkSnapshot(id), this.clock);
        this.dirtySnapshotChunks.delete(id);
        this.unflushedCheckpoints.delete(id);
      }
      if (!this.stylesDirty && !this.outlineDirty) return;

      const active = new Set(main.map(view => view.chunkId));
      if (this.stylesDirty) {
        // updateChunkDirectories rebuilds table presence and drawings from the
        // same main views. Cold views have not passed through cache().
        for (const view of main) if (!this.loaded.has(view.chunkId)) {
          this.registerViewAssets(view);
          const records = view.records.filter(wordDefinitionRecord);
          const keep = records.length > 0 || view.chunkId === this.definitionChunk();
          if (keep || this.definitionRecords.has(view.chunkId)) {
            if (keep) this.definitionRecords.set(view.chunkId, records);
            else this.definitionRecords.delete(view.chunkId);
            this.definitionsDirty = true;
          }
        }
        if (this.definitionsDirty || branch !== "main") {
          // A clean definition owner still contributes to the complete overlay.
          const owners = new Set(this.definitionRecords.keys());
          if (branch !== "main") for (const id of this.loaded.keys()) owners.add(id);
          const owner = this.definitionChunk();
          if (this.loaded.has(owner)) owners.add(owner);
          const definitions: WordChunkView[] = [];
          // Match updateDefinitions when records tie on version and index.
          for (const id of [...owners].sort((a, b) => this.chunkOrder.get(a)! - this.chunkOrder.get(b)!))
            definitions.push(await readMain(id));
          this.styles = overlayWordDefinitions(this.baseStyles, this.styles, definitions);
        }
        for (const view of main) this.updateFieldIndices(view);
        this.derivedChangedChunks.clear();
        if (active.size) this.updateChunkDirectories(main, active);
        const saved = setWordStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.word, collaboration: {
          pendingHunks: this.reviews.directory(),
          agentRunChunks: Object.fromEntries([...this.agentRunChunks].map(([id, chunks]) => [id, [...chunks]])),
          branchChunks: Object.fromEntries([...this.branchChunks].map(([id, chunks]) => [id, [...chunks]])),
        } });
        this.styles = saved;
        await this.store.writeStyles(saved.tokens, saved.themeCss);
        if (this.styles === saved && this.dirtyMetadataChunks.size === active.size) this.stylesDirty = this.definitionsDirty = false;
      }
      if (this.outlineDirty) {
        const latest = decodeChunkManifest(await this.store.readManifest());
        const outline = [...latest.outline.filter(entry => !active.has(entry.chunkId)), ...main.flatMap(view => view.headings)]
          .map(entry => titles.has(entry.nodeId) ? { ...entry, title: titles.get(entry.nodeId)! } : entry)
          .sort((a, b) => this.chunkOrder.get(a.chunkId)! - this.chunkOrder.get(b.chunkId)!);
        await this.store.writeManifest(encodeChunkManifest({ ...latest, outline }));
        this.manifest = { ...latest, outline };
        for (const id of active) this.dirtyMetadataChunks.delete(id);
        this.outlineDirty = this.dirtyMetadataChunks.size > 0;
        if (!this.outlineDirty) this.outline = outline;
      }
    });
  }
  async dispose(): Promise<void> {
    await this.queue;
    this.disconnect();
    for (const unsubscribe of this.unsubs)
      unsubscribe();
    await this.client.dispose();
    this.assetCache.dispose();
    this.loaded.clear();
    this.dirtySnapshotChunks.clear();
    this.unflushedCheckpoints.clear();
    this.incomingSnapshots.clear();
    this.dirtyMetadataChunks.clear();
    this.readPins.clear();
    this.reviewSources.clear();
    this.definitionRecords.clear();
    this.chunkOrder.clear();
    this.pendingLoads.clear();
    this.syncHistory.clear();
    this.chunkHeadings.clear();
    this.peers.clear();
    this.changeListeners.clear();
    this.agentRunChunks.clear(); this.reviews.clear(); this.pendingOperations.clear();
    this.branchChunks.clear();
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.unsubs.length = 0;
    this.outline = [];
    delete this.formattingResolver;
    this.disposed = true;
    if (this.syncError !== undefined) throw this.syncError;
  }
}
export function createWordKernelSession(options: WordKernelSessionOptions): WordKernelSession {
  return new WordKernelSession(options);
}
