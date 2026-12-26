import { wordNodeChunk } from "@doffi/core";
import { presentationDefinition, type PresentationDefinitionKind } from "./presentation-definitions.js";
import { attachConditions, cellTarget, nodeTargets, rebaseChanges } from "./agent-scope.js";
import type { AgentReadScope, AgentReadTarget } from "./agent-scope.js";
import { DocumentError, decodeChunkManifest, readWordStyles, readPresentationStyles, readWorkbookStyles, workbookSemanticDefinition, readIndexedChunk, createDocumentKernel, projectWordChunk, projectSlideChunk, createWorkbookKernelSession, createWordKernelSession, createPresentationKernelSession, encodeOpLogFrame, encodeSyncFrame, checkWorkbookCoordinate, workbookTileId, validateKernelValue, parseWorkbookFormula, printWorkbookFormula, CellValueType } from "@doffi/core";
import { createWorkbookReferenceResolver } from "@doffi/core/internal";
import type { ChunkPackageStore, ChunkManifest, KernelValue, OpEnvelope, VersionVector, WordNodeView, WordAnnotationView, WordFormat, WordParagraphProperties, PresentationTextFormat, SlideNodeView, SlideAnnotation, WorkbookCell, ItemId, KernelTextRun, WorkbookFormulaExpression, WordInlineRun, KernelMarkProjection } from "@doffi/core";
import { DetachedChunkStore, assertPackageVersion, sameVector } from "./detached-store.js";
export { readDocumentOutline } from "./outline.js";
export type { DocumentOutlineResult, DocumentChunkSummary, DocumentOutlineNode } from "./outline.js";
export interface ExactPageMapping {
    readonly documentId: string;
    readonly versionVector: VersionVector;
    readonly pages: readonly {
        readonly pageIndex: number;
        readonly chunkIds: readonly string[];
    }[];
}
export type SemanticChunkSelector = {
    readonly objects: { readonly chunkId: string; readonly nodeIds: readonly string[] };
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly definition: { readonly kind: import("@doffi/core").SemanticDefinitionKind | PresentationDefinitionKind; readonly id: string; readonly sheetId?: string };
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly chunkIds: readonly string[];
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly nodeIds: readonly string[];
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly sectionRange: {
        readonly from: number;
        readonly to: number;
    };
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly pageRange: {
        readonly from: number;
        readonly to: number;
    };
    readonly layout?: ExactPageMapping;
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly slideRange: {
        readonly from: number;
        readonly to: number;
    };
    readonly maxChunks?: number;
    readonly maxBytes?: number;
} | {
    readonly cells: {
        readonly sheetId: string;
        readonly row: number;
        readonly column: number;
        readonly rows: number;
        readonly columns: number;
    };
    readonly maxChunks?: number;
    readonly maxBytes?: number;
};
export interface SemanticNode {
    readonly nodeId: string;
    readonly text?: string;
    readonly itemIds?: readonly {
        readonly start: ItemId;
        readonly text: string;
        readonly deleted: boolean;
        readonly length?: number;
    }[];
    readonly attributes: Readonly<Record<string, string>>;
    readonly properties: Readonly<Record<string, KernelValue>>;
    readonly marks?: readonly KernelMarkProjection[];
    readonly runs?: readonly WordInlineRun[];
    readonly children: readonly SemanticNode[];
}
export interface SemanticChunkResult {
    readonly scope?: AgentReadScope;
    readonly definition?: KernelValue;
    readonly documentId: string;
    readonly kind: ChunkManifest["kind"];
    readonly versionVector: VersionVector;
    readonly chunks: readonly {
        readonly chunkId: string;
        readonly nodes: readonly SemanticNode[];
        readonly annotations: readonly (WordAnnotationView | SlideAnnotation)[];
    }[];
    readonly cells?: readonly {
        readonly sheetId: string;
        readonly row: number;
        readonly column: number;
        readonly cell: WorkbookCell;
    }[];
}
const fail = (message: string): never => { throw new DocumentError("InvalidOperation", message); };
function exactKeys(value: object, allowed: readonly string[]): void {
    if (!value || typeof value !== "object" || Array.isArray(value) || Object.keys(value).some(key => !allowed.includes(key)))
        fail("The document input contains unknown or invalid fields.");
}
function validatePatchOperation(change: AgentPatchOperation): void {
    if (!change || typeof change !== "object")
        fail("A patch operation must be structured data.");
    const allowed: Record<string, readonly string[]> = {
        wordControl: ["op", "chunkId", "nodeId", "value"],
        wordComment: ["op", "nodeId", "from", "to", "body"],
        wordDrawing: ["op", "chunkId", "nodeId", "changes"],
        replaceText: ["op", "nodeId", "chunkId", "from", "to", "text"],
        formatText: ["op", "nodeId", "chunkId", "from", "to", "format"],
        paragraph: ["op", "nodeId", "properties"],
        style: ["op", "nodeId", "styleId"],
        structure: ["op", "command"],
        cell: ["op", "sheetId", "row", "column", "cell"],
        object: ["op", "chunkId", "nodeId", "properties"],
        definition: ["op", "chunkId", "definition"],
        notes: ["op", "chunkId", "text"],
    };
    if (!Object.prototype.hasOwnProperty.call(allowed, change.op))
        fail("Unknown Agent patch command.");
    exactKeys(change, allowed[change.op]!);
    if (change.op === "wordDrawing")
        exactKeys(change.changes, ["name","geometry","layout","chart","crop","hidden","zOrder"]);
    if (change.op === "formatText")
        exactKeys(change.format, ["bold", "italic", "underline", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs", "hyperlink", "revision"]);
}
function validateReferences(resolve: ReturnType<typeof createWorkbookReferenceResolver>, sheetId: string, row: number, column: number, formula: string): void {
    const origin = { sheetId, row, column }, ast = parseWorkbookFormula(formula, origin), pending: WorkbookFormulaExpression[] = [ast];
    while (pending.length) {
        const expression = pending.pop()!;
        if (["cell", "range", "axisRange", "structured", "name"].includes(expression.kind)) {
            const result = resolve(printWorkbookFormula(expression, origin), origin);
            if (result.kind !== "ranges")
                fail("An Agent formula refers to an invalid sheet, name or coordinate.");
        }
        else if (expression.kind === "call")
            for (const argument of expression.arguments) {
                if (argument)
                    pending.push(argument);
            }
        else if (expression.kind === "unary")
            pending.push(expression.operand);
        else if (expression.kind === "binary")
            pending.push(expression.left, expression.right);
    }
}
function range(input: {
    from: number;
    to: number;
}, count: number): number[] {
    if (!input || !Number.isSafeInteger(input.from) || !Number.isSafeInteger(input.to) || input.from < 0 || input.to < input.from || input.to >= count)
        fail("Semantic range is outside the document.");
    return Array.from({ length: input.to - input.from + 1 }, (_, i) => input.from + i);
}
function sliceRuns(runs: readonly KernelTextRun[], from: number, to: number): readonly KernelTextRun[] {
    const result: KernelTextRun[] = [];
    let offset = 0;
    for (const run of runs) {
        if (run.deleted)
            continue;
        const end = offset + run.text.length, a = Math.max(offset, from), b = Math.min(end, to);
        if (b > a)
            result.push({ start: { actor: run.start.actor, seq: run.start.seq + a - offset }, text: run.text.slice(a - offset, b - offset), deleted: false });
        offset = end;
    }
    return result;
}
class SemanticReadStore extends DetachedChunkStore {
    private readonly readIds = new Set<string>();
    private usedBytes = 0;
    constructor(source: ChunkPackageStore, private readonly maximum: number, private readonly maximumBytes: number) { super(source); }
    override async readChunk(id: string): Promise<{
        snapshot?: Uint8Array;
        opLog?: Uint8Array;
    }> {
        if (!this.readIds.has(id) && this.readIds.size >= this.maximum)
            throw new DocumentError("ResourceLimitExceeded", "Semantic dependencies exceed the chunk-read budget.");
        this.readIds.add(id);
        const value = await this.source.readChunk(id);
        this.usedBytes += (value.snapshot?.byteLength ?? 0) + (value.opLog?.byteLength ?? 0);
        if (this.usedBytes > this.maximumBytes)
            throw new DocumentError("ResourceLimitExceeded", "Semantic chunks exceed their byte budget.");
        return { ...(value.snapshot ? { snapshot: new Uint8Array(value.snapshot) } : {}), ...(value.opLog ? { opLog: new Uint8Array(value.opLog) } : {}) };
    }
}
export function readSemanticChunk(store: ChunkPackageStore, selector: SemanticChunkSelector, options: { concurrency: "scoped" }): Promise<SemanticChunkResult & { readonly scope: AgentReadScope }>;
export function readSemanticChunk(store: ChunkPackageStore, selector: SemanticChunkSelector, options?: { concurrency?: "strict" | "scoped" }): Promise<SemanticChunkResult>;
export async function readSemanticChunk(store: ChunkPackageStore, selector: SemanticChunkSelector, options: { concurrency?: "strict" | "scoped" } = {}): Promise<SemanticChunkResult> {
    if (!selector || typeof selector !== "object")
        fail("A semantic selector is required.");
    exactKeys(selector, "definition" in selector ? ["definition", "maxChunks", "maxBytes"] : "objects" in selector ? ["objects", "maxChunks", "maxBytes"] : "pageRange" in selector ? ["pageRange", "layout", "maxChunks", "maxBytes"] : "chunkIds" in selector ? ["chunkIds", "maxChunks", "maxBytes"] : "nodeIds" in selector ? ["nodeIds", "maxChunks", "maxBytes"] : "sectionRange" in selector ? ["sectionRange", "maxChunks", "maxBytes"] : "slideRange" in selector ? ["slideRange", "maxChunks", "maxBytes"] : ["cells", "maxChunks", "maxBytes"]);
    if ("chunkIds" in selector && (!Array.isArray(selector.chunkIds) || selector.chunkIds.some(id => typeof id !== "string")) || "nodeIds" in selector && (!Array.isArray(selector.nodeIds) || selector.nodeIds.some(id => typeof id !== "string")))
        fail("Semantic identities must be string arrays.");
    const manifest = decodeChunkManifest(await store.readManifest()), shared = await store.readStyles(), maximum = selector.maxChunks ?? 32, maximumBytes = selector.maxBytes ?? 64 * 1024 * 1024;
    if (!Number.isSafeInteger(maximum) || maximum < 1 || maximum > 256)
        fail("Invalid semantic chunk budget.");
    if (!Number.isSafeInteger(maximumBytes) || maximumBytes < 1 || maximumBytes > 512 * 1024 * 1024)
        fail("Invalid semantic byte budget.");
    const targets: AgentReadTarget[] = [];
    const scope = options.concurrency === "scoped" ? { documentId: manifest.documentId, versionVector: manifest.versionVector, targets, selector } : undefined;
    const common = { documentId: manifest.documentId, kind: manifest.kind, versionVector: manifest.versionVector, ...(scope ? { scope } : {}) }, reader = new SemanticReadStore(store, maximum, maximumBytes);
    if ("definition" in selector) {
        const request = selector.definition;
        exactKeys(request, ["kind", "id", "sheetId"]);
        if (typeof request.id !== "string" || !request.id || request.id.length > 1024) fail("Invalid definition identity.");
        const { id, kind } = request;
        let value: unknown;
        if (manifest.kind === "document" && kind === "style")
            value = readWordStyles(shared.tokens, shared.themeCss).word.metadata.word?.styles.find(style => style.styleId === id);
        if (manifest.kind === "presentation") {
            const result = presentationDefinition(readPresentationStyles(shared.tokens,shared.themeCss),kind,id);
            if (!result) return fail("Unknown presentation definition.");
            return {...common,chunks:[],definition:result.value,...(scope ? {scope:{...scope,definition:result.scope}} : {})};
        }
        if (manifest.kind === "workbook" && (kind === "name" || kind === "table" || kind === "rule" || kind === "style"))
            value = workbookSemanticDefinition(readWorkbookStyles(shared.tokens), kind, id, request.sheetId);
        if (value === undefined) fail("Unknown definition in the requested scope.");
        return { ...common, chunks: [], definition: value as KernelValue };
    }
    if ("cells" in selector) {
        if (manifest.kind !== "workbook")
            fail("A cell selector requires a workbook.");
        const query = selector.cells;
        exactKeys(query, ["sheetId", "row", "column", "rows", "columns"]);
        const data = readWorkbookStyles(shared.tokens), sheet = data.sheets.find(s => s.sheetId === query.sheetId);
        try {
            checkWorkbookCoordinate(query.row, query.column);
        }
        catch {
            fail("Cell window has invalid coordinates.");
        }
        if (!sheet || !Number.isSafeInteger(query.rows) || !Number.isSafeInteger(query.columns) || query.rows < 1 || query.columns < 1 || query.rows * query.columns > 25000 || query.row + query.rows > 1048576 || query.column + query.columns > 16384)
            fail("Cell window is outside its supported budget.");
        const ids = new Set<string>();
        for (let r = query.row >>> 8; r <= (query.row + query.rows - 1) >>> 8; r++)
            for (let c = query.column >>> 5; c <= (query.column + query.columns - 1) >>> 5; c++) {
                const id = workbookTileId(query.sheetId, r, c);
                if (manifest.chunkIndex[id])
                    ids.add(id);
            }
        if (ids.size > maximum)
            fail("Cell window exceeds its chunk budget.");
        const session = createWorkbookKernelSession({ actorId: "node-read", store: reader, allowDirectCommit: true, clientOptions: { inlineFallback: true } });
        try {
            await session.open(query);
            const cells = [];
            for (let row = query.row; row < query.row + query.rows; row++)
                for (let column = query.column; column < query.column + query.columns; column++) {
                    cells.push({ sheetId: query.sheetId, row, column, cell: await session.getCell(query.sheetId, row, column) });
                    if (scope) targets.push(cellTarget(session, query.sheetId, row, column));
                }
            return { ...common, chunks: [], cells };
        }
        finally {
            await session.dispose();
        }
    }
    let ids: readonly string[];
    if ("chunkIds" in selector)
        ids = selector.chunkIds;
    else if ("objects" in selector) {
        exactKeys(selector.objects, ["chunkId", "nodeIds"]);
        if (manifest.kind === "workbook" || !Array.isArray(selector.objects.nodeIds) || !selector.objects.nodeIds.length
            || selector.objects.nodeIds.length > 256 || selector.objects.nodeIds.some(id => typeof id !== "string" || !id))
            fail("An object selector needs owner and node identities.");
        ids = [selector.objects.chunkId];
    }
    else if ("nodeIds" in selector) {
        if (manifest.kind !== "document")
            fail("Node selectors currently require Word's permanent node catalog.");
        if (!Array.isArray(selector.nodeIds) || selector.nodeIds.length > 256 || selector.nodeIds.some(id => typeof id !== "string" || !id))
            fail("Invalid Word node selection.");
        const word = readWordStyles(shared.tokens, shared.themeCss).word;
        ids = selector.nodeIds.map(id => wordNodeChunk(word, id) ?? fail("Unknown Word node identity."));
    }
    else if ("sectionRange" in selector) {
        if (manifest.kind !== "document")
            fail("A section selector requires Word.");
        const word = readWordStyles(shared.tokens, shared.themeCss).word, selected = new Set(range(selector.sectionRange, word.metadata.sections.length));
        ids = word.chunks.filter(chunk => chunk.sectionIndex !== undefined && selected.has(chunk.sectionIndex)).map(chunk => chunk.chunkId);
    }
    else if ("slideRange" in selector) {
        if (manifest.kind !== "presentation")
            fail("A slide selector requires a presentation.");
        const slides = readPresentationStyles(shared.tokens, shared.themeCss).presentation.slides.filter(slide => !slide.deleted).sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.chunkId < b.chunkId ? -1 : a.chunkId > b.chunkId ? 1 : 0);
        ids = range(selector.slideRange, slides.length).map(i => slides[i]!.chunkId);
    }
    else {
        if (manifest.kind !== "document" || !selector.layout)
            throw new DocumentError("UnsupportedFeature", "Exact Word page selection needs a measured page mapping; body-prefix scans and estimates are disabled.");
        const layout = selector.layout;
        if (layout.documentId !== manifest.documentId || !sameVector(layout.versionVector, manifest.versionVector))
            throw new DocumentError("RevisionConflict", "The exact page mapping belongs to another document version.");
        const selected = range(selector.pageRange, layout.pages.length);
        ids = selected.flatMap(i => { const page = layout.pages.find(page => page.pageIndex === i); return page?.chunkIds ?? fail("The exact page mapping is incomplete."); });
    }
    if (!Array.isArray(ids))
        fail("Chunk selection must be an array.");
    ids = [...new Set(ids)];
    if (scope && "pageRange" in selector) scope.selector = { chunkIds: ids, maxChunks: maximum, maxBytes: maximumBytes };
    if (ids.length > maximum)
        fail("Semantic selection exceeds its chunk budget.");
    for (const id of ids)
        if (!Object.prototype.hasOwnProperty.call(manifest.chunkIndex, id))
            fail("The selected chunk is not indexed by this package.");
    if (manifest.kind === "workbook") {
        if (!ids.length)
            return { ...common, chunks: [], cells: [] };
        const data = readWorkbookStyles(shared.tokens), locations = ids.map(id => { const sheet = data.sheets.find(sheet => sheet.tileIds.includes(id)), match = /\.t([0-9]+)\.([0-9]+)$/.exec(id); if (!sheet || !match)
            fail("A workbook block is outside its sheet catalog."); return { id, sheetId: sheet!.sheetId, row: Number(match![1]) * 256, column: Number(match![2]) * 32 }; });
        const session = createWorkbookKernelSession({ actorId: "node-read", store: reader, allowDirectCommit: true, clientOptions: { inlineFallback: true } }), first = locations[0]!, cells: NonNullable<SemanticChunkResult["cells"]>[number][] = [];
        try {
            await session.open({ sheetId: first.sheetId, row: first.row, column: first.column, rows: 256, columns: 32 });
            for (const location of locations) {
                await session.ensureChunksLoaded([location.id]);
                const tile = session.store.tiles.get(location.id)!;
                for (let at = 0; at < tile.types.length; at++)
                    if (tile.types[at] !== CellValueType.Blank || tile.styleIds[at]) {
                        if (cells.length >= 25000)
                            throw new DocumentError("ResourceLimitExceeded", "Semantic blocks exceed their cell budget.");
                        const row = tile.tileRow * 256 + at % 256, column = tile.tileCol * 32 + Math.floor(at / 256);
                        if (scope) targets.push(cellTarget(session, location.sheetId, row, column));
                        cells.push({ sheetId: location.sheetId, row, column, cell: await session.getCell(location.sheetId, row, column) });
                    }
            }
            return { ...common, chunks: [], cells };
        }
        finally {
            await session.dispose();
        }
    }
    const chunks: {
        chunkId: string;
        nodes: SemanticNode[];
        annotations: readonly (WordAnnotationView | SlideAnnotation)[];
    }[] = [];
    const wordStyles = manifest.kind === "document" ? readWordStyles(shared.tokens, shared.themeCss) : undefined;
    const presentationStyles = manifest.kind === "presentation" ? readPresentationStyles(shared.tokens, shared.themeCss) : undefined;
    for (const id of ids) {
        const snapshot = await readIndexedChunk(reader, manifest, id), kernel = createDocumentKernel({ actorId: "node-read", allowDirectCommit: true });
        kernel.loadDecodedChunk(snapshot);
        const projection = kernel.projectChunk(id);
        const node = (value: WordNodeView | SlideNodeView): SemanticNode => ({ nodeId: value.nodeId, ...(value.text === undefined ? {} : { text: value.text, itemIds: sliceRuns(projection.runs, value.from ?? 0, value.to ?? 0) }), attributes: { ...value.attributes }, properties: value.properties, ...(value.from === undefined || value.to === undefined ? {} : { marks: projection.marks.filter(mark => mark.from < value.to! && mark.to > value.from!).map(mark => ({ ...mark, from: Math.max(mark.from, value.from!) - value.from!, to: Math.min(mark.to, value.to!) - value.from! })) }), ...("runs" in value && value.runs ? { runs: value.runs } : {}), children: value.children.map(node) });
        if (wordStyles) {
            const view = projectWordChunk(projection, wordStyles);
            let selected: SemanticNode[];
            if ("objects" in selector) {
                // Inline controls and drawings have stable IDs but are stored
                // on their owning root, outside the paragraph tree.
                const root = wordStyles.word.chunks.find(chunk => chunk.chunkId === id)!.rootNodeId;
                const records = new Map<string, SemanticNode>();
                const wanted = new Set(selector.objects.nodeIds);
                const versions = scope && kernel.registerVersions(id, root);
                for (const [key, raw] of Object.entries(projection.properties[root] ?? {})) {
                    if (!key.startsWith("record:drawings:") && !key.startsWith("record:controls:")) continue;
                    const record = raw as {field:string;value:{nodeId:string}};
                    const nodeId = record.value.nodeId;
                    if (!wanted.has(nodeId)) continue;
                    const properties: Record<string,KernelValue> = {};
                    const registers: Record<string,ItemId> = {};
                    if (versions?.[key]) registers[key] = versions[key]!;
                    if (record.field === "controls") {
                        properties.control = record.value;
                        for (const owner of view.nodes.values()) {
                            const embed = owner.runs?.find(r => r.embed?.source.attributes["data-node-id"] === nodeId)?.embed;
                            if (!embed) continue;
                            properties.content = embed.source as unknown as KernelValue;
                            const stamp = scope && kernel.registerVersions(id, owner.nodeId).embeds;
                            if (stamp) registers.embeds = stamp;
                            break;
                        }
                    } else properties.drawing = record.value;
                    if (scope) targets.push({chunkId:id, nodeId, text:[], registers});
                    records.set(nodeId, {nodeId, attributes:{}, properties, children:[]});
                }
                selected = selector.objects.nodeIds.map(nodeId => {
                    const record = records.get(nodeId);
                    if (record) return record;
                    return node(view.nodes.get(nodeId) ?? fail("Unknown Word object."));
                });
            } else if ("nodeIds" in selector) {
                selected = selector.nodeIds.flatMap(id => {
                    const value = view.nodes.get(id);
                    return value ? [node(value)] : [];
                });
            } else selected = view.blocks.map(node);
            chunks.push({ chunkId: id, nodes: selected, annotations: view.annotations });
        }
        else {
            const view = projectSlideChunk(projection, presentationStyles!);
            const selected = "objects" in selector ? selector.objects.nodeIds.map(nodeId => view.nodes.get(nodeId) ?? fail("Unknown slide object.")) : view.roots;
            chunks.push({ chunkId: id, nodes: selected.map(node), annotations: view.annotations });
        }
        if (scope) {
            const nodes = chunks[chunks.length - 1]!.nodes;
            nodeTargets(kernel, id, wordStyles && "objects" in selector ? nodes.filter(n => !n.properties.drawing && !n.properties.control) : nodes, targets);
        }
    }
    return { ...common, chunks };
}
export type AgentPatchOperation = {
    readonly op: "wordControl";
    readonly chunkId: string;
    readonly nodeId: string;
    readonly value: string | boolean;
} | {
    readonly op: "wordComment";
    readonly nodeId: string;
    readonly from: number;
    readonly to: number;
    readonly body: string;
} | {
    readonly op: "wordDrawing";
    readonly chunkId: string;
    readonly nodeId: string;
    readonly changes: Pick<import("@doffi/core").WordDrawingChanges, "name" | "geometry" | "layout" | "chart" | "crop" | "hidden" | "zOrder">;
} | {
    readonly op: "replaceText";
    readonly nodeId: string;
    readonly chunkId?: string;
    readonly from: number;
    readonly to: number;
    readonly text: string;
} | {
    readonly op: "formatText";
    readonly nodeId: string;
    readonly chunkId?: string;
    readonly from: number;
    readonly to: number;
    readonly format: WordFormat | PresentationTextFormat;
} | {
    readonly op: "paragraph";
    readonly nodeId: string;
    readonly properties: WordParagraphProperties;
} | {
    readonly op: "style";
    readonly nodeId: string;
    readonly styleId: string;
} | {
    readonly op: "structure";
    readonly command: import("@doffi/core").WorkbookStructureCommand;
} | {
    readonly op: "cell";
    readonly sheetId: string;
    readonly row: number;
    readonly column: number;
    readonly cell: WorkbookCell;
} | {
    readonly op: "object";
    readonly chunkId: string;
    readonly nodeId: string;
    readonly properties: Readonly<Record<string, KernelValue>>;
} | {
    readonly op: "definition";
    readonly chunkId: string;
    readonly definition: import("@doffi/core").PresentationDefinitionEdit;
} | {
    readonly op: "notes";
    readonly chunkId: string;
    readonly text: string;
};
export interface AgentPatch {
    readonly documentId: string;
    readonly versionVector: VersionVector;
    /** Apply in order. Text offsets are UTF-16 positions after earlier edits to the same target. */
    readonly operations: readonly AgentPatchOperation[];
}
export interface AgentPatchOptions {
    readonly actorId: string;
    readonly agentRunId: string;
    readonly mode?: "suggestion_overlay" | "direct_commit";
    readonly allowDirectCommit?: boolean;
    /** Separate host grant. Structural operations always require human review. */
    readonly allowStructureProposals?: boolean;
    /** A host grant for shared presentation definitions, independent of direct writes. */
    readonly allowDefinitionEdits?: boolean;
    readonly maxOperations?: number;
    readonly concurrency?: "strict" | "scoped";
    /** Supplied by the authorized host, never taken from a model command. */
    readonly scope?: AgentReadScope;
    readonly frames?: "both" | "opLog" | "sync" | "none";
}
export interface AgentPatchResult {
    readonly scope?: AgentReadScope;
    readonly operations: readonly OpEnvelope[];
    readonly opLogFrame: Uint8Array;
    readonly syncFrame: Uint8Array;
    readonly branchId: "main" | `sug:${string}`;
    readonly versionVector: VersionVector;
}
export type AgentPatchFrames<F extends AgentPatchOptions["frames"]> =
    Omit<AgentPatchResult, "syncFrame" | "opLogFrame"> &
    (F extends "both" | "sync" | undefined ? Pick<AgentPatchResult, "syncFrame"> : {}) &
    (F extends "both" | "opLog" | undefined ? Pick<AgentPatchResult, "opLogFrame"> : {});

/** Recheck inside the host's authorized transaction before appending. No
 * mutable store capability, model command or principal is granted by a scope. */
export async function validateAgentPatchForCommit(store: ChunkPackageStore, patch: AgentPatch, options: Pick<AgentPatchOptions, "scope" | "concurrency" | "allowStructureProposals" | "allowDefinitionEdits"> = {}): Promise<void> {
    if (options.allowStructureProposals !== true && patch.operations.some(change => change.op === "structure"))
        fail("Workbook structure proposals require host authorization.");
    if (options.allowDefinitionEdits !== true && patch.operations.some(op=>op.op==="definition"))
        fail("Shared presentation definitions require host authorization.");
    if (options.concurrency !== "scoped") return assertPackageVersion(store, patch.documentId, patch.versionVector);
    await resolveScope(store, patch, options.scope);
}
async function resolveScope(store: ChunkPackageStore, patch: AgentPatch, scope?: AgentReadScope) {
    if (!scope || scope.documentId !== patch.documentId || !sameVector(scope.versionVector, patch.versionVector))
        throw new DocumentError("RevisionConflict", "Missing or mismatched semantic read scope.");
    const latest = await readSemanticChunk(store, scope.selector, { concurrency: "scoped" });
    return { changes: rebaseChanges(scope, latest.scope, patch.operations), current: latest.scope };
}

/** A detached Session produces exactly the same first-party commands as a human
 * editor. Host persistence and transport are never invoked for candidate edits. */
export function buildOpsFromAgentPatch<F extends AgentPatchOptions["frames"] = "both">(store: ChunkPackageStore, patch: AgentPatch, options: AgentPatchOptions & { readonly frames?: F }): Promise<AgentPatchFrames<F>>;
export async function buildOpsFromAgentPatch(store: ChunkPackageStore, patch: AgentPatch, options: AgentPatchOptions): Promise<AgentPatchFrames<"none"> & Partial<AgentPatchResult>> {
    if (!options?.actorId || !options.agentRunId || !/^[A-Za-z0-9._:-]+$/.test(options.agentRunId))
        fail("Agent actor and a safe run identity are required.");
    if (options.maxOperations !== undefined && (!Number.isSafeInteger(options.maxOperations) || options.maxOperations < 1 || options.maxOperations > 1000000))
        fail("Invalid Agent operation budget.");
    if (!patch || !Array.isArray(patch.operations) || patch.operations.length > (options.maxOperations ?? 10000))
        fail("Agent patch exceeds its operation budget.");
    exactKeys(patch, ["documentId", "versionVector", "operations"]);
    exactKeys(options, ["actorId", "agentRunId", "mode", "allowDirectCommit", "allowStructureProposals", "allowDefinitionEdits", "maxOperations", "frames", "concurrency", "scope"]);
    if (!["strict", "scoped"].includes(options.concurrency ?? "strict") || !["both", "opLog", "sync", "none"].includes(options.frames ?? "both"))
        fail("Unknown concurrency or frame selection.");
    for (const change of patch.operations)
        validatePatchOperation(change);
    if (options.allowDefinitionEdits !== true && patch.operations.some(op=>op.op==="definition"))
        fail("Shared presentation definitions require host authorization.");
    validateKernelValue(patch as unknown as KernelValue);
    const detached = new DetachedChunkStore(store), manifest = decodeChunkManifest(await detached.readManifest());
    if (patch.documentId !== manifest.documentId || (options.concurrency !== "scoped" && !sameVector(patch.versionVector, manifest.versionVector)))
        throw new DocumentError("RevisionConflict", "Agent patch targets a stale package version.");
    const mode = options.mode ?? "suggestion_overlay", branchId = mode === "direct_commit" ? "main" : `sug:${options.agentRunId}` as const;
    if (!["suggestion_overlay", "direct_commit"].includes(mode) || mode === "direct_commit" && options.allowDirectCommit !== true)
        fail("Agent direct commit requires explicit host authorization.");
    if (patch.operations.some(change => change.op === "structure") &&
        (manifest.kind !== "workbook" || options.allowStructureProposals !== true || mode !== "suggestion_overlay"))
        fail("Workbook structure changes require a host-authorized proposal.");
    const scoped = options.concurrency === "scoped" ? await resolveScope(detached, patch, options.scope) : undefined;
    const changes = scoped?.changes ?? patch.operations;
    const captured: OpEnvelope[] = [];
    const common = { actorId: options.actorId, actorKind: "agent" as const, allowDirectCommit: true, store: detached, clientOptions: { inlineFallback: true } };
    const session = manifest.kind === "document" ? createWordKernelSession({ ...common, collaborationMode: mode, agentRunId: options.agentRunId }) : manifest.kind === "presentation" ? createPresentationKernelSession({ ...common, allowDefinitionEdits: options.allowDefinitionEdits === true, collaborationMode: mode, agentRunId: options.agentRunId }) : createWorkbookKernelSession({ ...common, onLocalOperations(ops) { for (const op of ops) captured.push(op); } });
    try {
        if ("connect" in session) await session.open({ initialChunkIds: [] });
        else {
            const cell = changes.find(change => change.op === "cell");
            await session.open(cell ? { sheetId: cell.sheetId, row: cell.row, column: cell.column, rows: 1, columns: 1 } : undefined);
        }
        const references = manifest.kind === "workbook" ? createWorkbookReferenceResolver((session as ReturnType<typeof createWorkbookKernelSession>).store) : undefined;
        const emitted = manifest.kind === "workbook" ? captured : detached.operations;
        const sources: AgentPatchOperation[] = [];
        for (const change of changes) {
            if (manifest.kind === "document") {
                const word = session as ReturnType<typeof createWordKernelSession>;
                if ((change.op === "replaceText" || change.op === "formatText") && change.chunkId && wordNodeChunk(word.getStyles().word, change.nodeId) !== change.chunkId)
                    fail("The Word patch node belongs to another chunk.");
                if (change.op === "replaceText")
                    await word.replaceTextRanges([{ target: change.nodeId, from: change.from, to: change.to, text: change.text }]);
                else if (change.op === "formatText")
                    await word.formatText(change.nodeId, change.from, change.to, change.format as WordFormat);
                else if (change.op === "wordComment")
                    await word.addAnnotation(await word.createTextAnchor(change.nodeId, change.from, change.to), change.body);
                else if (change.op === "wordDrawing" || change.op === "wordControl") {
                    const field = change.op === "wordDrawing" ? "drawings" : "controls";
                    await word.ensureChunksLoaded([change.chunkId]);
                    if (!word.getChunk(change.chunkId)!.records.some(r => r.field === field && (r.value as {nodeId:string}).nodeId === change.nodeId))
                        fail("Unknown Word object in the selected chunk.");
                    if (change.op === "wordControl") await word.setControlValue(change.nodeId, change.value);
                    else await word.updateDrawing(change.nodeId, change.changes);
                }
                else if (change.op === "paragraph")
                    await word.setParagraphProperties(change.nodeId, change.properties);
                else if (change.op === "style")
                    await word.setParagraphStyle(change.nodeId, change.styleId);
                else
                    fail("The patch command is invalid for Word.");
            }
            else if (manifest.kind === "presentation") {
                const ppt = session as ReturnType<typeof createPresentationKernelSession>;
                if (change.op === "replaceText" && change.chunkId)
                    await ppt.replaceText({ chunkId: change.chunkId, nodeId: change.nodeId }, change.from, change.to, change.text);
                else if (change.op === "formatText" && change.chunkId)
                    await ppt.formatText({ chunkId: change.chunkId, nodeId: change.nodeId }, change.from, change.to, change.format as PresentationTextFormat);
                else if (change.op === "object")
                    await ppt.setObjectProperties({ chunkId: change.chunkId, nodeId: change.nodeId }, change.properties);
                else if (change.op === "definition") {
                    const scope = scoped?.current.definition;
                    await ppt.editDefinition(change.chunkId,change.definition,scope ? {expectedDefinitionVersion:scope.versions[scope.target] ?? null} : {});
                }
                else if (change.op === "notes")
                    await ppt.setNotes(change.chunkId, change.text);
                else
                    fail("The patch command is invalid for Presentation.");
            }
            else if (change.op === "structure") {
                if (branchId === "main") throw new DocumentError("InvalidOperation", "A structure proposal cannot bypass review.");
                await (session as ReturnType<typeof createWorkbookKernelSession>).proposeStructure(change.command, {branchId, agentRunId:options.agentRunId});
            }
            else if (change.op === "cell") {
                if (change.cell.formula)
                    validateReferences(references!, change.sheetId, change.row, change.column, change.cell.formula);
                await (session as ReturnType<typeof createWorkbookKernelSession>).setCell(change.sheetId, change.row, change.column, change.cell, { branchId, agentRunId: options.agentRunId });
            }
            else
                fail("The patch command is invalid for Workbook.");
            if (scoped) while (sources.length < emitted.length) sources.push(change);
        }
        await validateAgentPatchForCommit(store, patch, options);
        const operations = scoped ? attachConditions(scoped.current, emitted, sources) : emitted;
        if (operations.some(op => op.branchId !== branchId || op.actorKind !== "agent" || op.agentRunId !== options.agentRunId))
            fail("Generated operations lost their Agent attribution.");
        const frames = options.frames ?? "both";
        return { operations, branchId, versionVector: manifest.versionVector, ...(scoped ? { scope: scoped.current } : {}),
            ...(frames === "both" || frames === "opLog" ? { opLogFrame: encodeOpLogFrame(operations) } : {}),
            ...(frames === "both" || frames === "sync" ? { syncFrame: encodeSyncFrame({ kind: "opBatch", operations }) } : {}) };
    }
    catch (error) {
        if (error instanceof DocumentError)
            throw error;
        throw new DocumentError("InvalidOperation", error instanceof Error ? error.message : "The Agent patch is invalid.");
    }
    finally {
        await session.dispose();
    }
}
