import { chunkedXlsxLimits } from "../../native-limits.js";
import { nativeCommentThreads, patchWorkbookComments } from "./comments-patch.js";
import { WorkbookRuleWriter } from "./rules-patch.js";
import { patchWorkbookStyles } from "./styles-patch.js";
import { patchWorkbookStructure, pruneUnchangedStructuralCells, readStructuralSharedStrings, refreshStructuralSharedStringCount } from "./structural-patch.js";
import { readNativeVisualRules } from "./visual-rules.js";
import { patchWorksheetAxisSizes } from "./axis-patch.js";
import { richString, spreadsheetStringText } from "../strings.js";
import { refreshNativeChartCaches } from "./chart-cache.js";
import { readWorkbookProperties } from "../properties.js";
import { patchWorksheetFilter, patchWorkbookFilterNames } from "./filter-patch.js";
import type { WorkbookFilterState, WorkbookRichTextCell, WorkbookNativeVisualRule } from "@doffi/core";
import { workbookShiftIndex, CellValueType, createColumnarTile, ColumnarWorkbookStore, createSharedWorkbookFormulas, decodeChunkManifest, encodeChunkManifest, createWorkbookKernelSession, PackagePathSchema, validateAssetFormat, DocumentError } from "@doffi/core";
import type { ChunkManifest, ChunkStyleTokens, KernelValue, WorkbookSharedData, WorkbookCell, WorkbookPackageStore, WorkbookAssetReference, WorkbookSheet } from "@doffi/core";
import { TileWriter, localScratch, streamPatchedSheet, WorksheetWindows, type StreamingSheet, type TileScratch } from "./stream-sheet.js";
import { inflatePart, type DeferredZipPart, readDocumentZipAsync, writeOpcZipAsync } from "../../document-zip.js";
import { openOpcFiles } from "../../ooxml/package.js";
import { text, child, elements, S, validateXml, xml as readXml } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { streamXml } from "../../ooxml/xml-stream.js";
import { serializeXml } from "../../ooxml/serialize.js";
import { readWorkbook } from "../workbook.js";
import { XlsxStyles } from "../styles.js";
import { scanWorksheet, type DenseRowReader } from "../scan.js";
import { cellFormulaSinglePass, cellFormula } from "../cell.js";
import { readSheet, rowDimension } from "../sheet.js";
import { value, spreadsheetDate, spreadsheetText, integer } from "../values.js";
import { xlsxLimits } from "../options.js";
import type { XlsxReadOptions } from "../options.js";
import { ImportControl } from "../../import-control.js";
import { decodeUtf8, encodeUtf8 } from "../../ooxml/codecs.js";
import { patchWorksheetCells } from "./patch.js";
import { auditXlsxPackage, auditXlsxPartCoverage } from "../package.js";
import { readConditionalRules, readDataValidations } from "../rules.js";
import { readTableStyles, readTables } from "../tables.js";
import { readAutoFilter } from "../filter.js";
import { readClassicComments } from "../classic-comments.js";
import { readThreadedComments } from "../threaded-comments.js";
import { readNoteBoxes } from "../note-boxes.js";
import { mapWorkbookComments } from "../comment-mapping.js";
import { WorkbookContent } from "../content.js";
import { WorkbookDrawings } from "../drawing.js";
import { NativeCalculationChain } from "../calc-chain.js";
export interface XlsxChunkImportOptions extends XlsxReadOptions {
    readonly documentId: string;
}
export interface XlsxChunkImportResult {
    readonly manifest: ChunkManifest;
    readonly chunkIds: readonly string[];
    readonly cells: number;
    readonly formulas: number;
}
function richRuns(node: XmlNode, styles: XlsxStyles): WorkbookRichTextCell["runs"] | undefined {
    const runs = elements(node, "r", S);
    if (!runs.length) return undefined;
    richString(node, styles); // Admit the same native text/style contract once.
    return runs.map(run => {
        const source = child(run, "t", S)!, properties = child(run, "rPr", S), cssClass = properties ? styles.run(properties) : undefined;
        return { text: spreadsheetStringText(source), ...(cssClass === undefined ? {} : { cssClass }) };
    });
}
function literal(node: XmlNode): string { return node.name === "t" ? spreadsheetText(text(node), node) : elements(node, undefined, S).map(literal).join(""); }
/** SAX emits one cell record directly into a typed Tile. Existing native style,
 * coordinate, shared-formula, ZIP/XML and worksheet readers remain read-only reuse. */
function chunkLimits(options: XlsxReadOptions) {
    // Validate explicit options before applying the chunk codec defaults.
    xlsxLimits(options);
    return xlsxLimits({ ...options,
        nativeLimits: { ...chunkedXlsxLimits.nativeLimits, ...options.nativeLimits },
        workbookLimits: { ...chunkedXlsxLimits.workbookLimits, ...options.workbookLimits },
    });
}
export async function importXlsxToChunkedPackage(bytes: Uint8Array, store: WorkbookPackageStore, options: XlsxChunkImportOptions): Promise<XlsxChunkImportResult> {
    return importWithScratch(bytes, store, options, localScratch(store));
}
export async function importWithScratch(bytes: Uint8Array, store: WorkbookPackageStore, options: XlsxChunkImportOptions, scratch: TileScratch, ownedInput = false): Promise<XlsxChunkImportResult> {
    if (!options || typeof options.documentId !== "string" || !options.documentId)
        throw new DocumentError("InvalidDocument", "XLSX chunk import requires host identity.");
    const limits = chunkLimits(options), control = new ImportControl(options), budget = { nodes: 0 };
    const deferred = new Map<string, DeferredZipPart>(), indexes = new Map<string, WorksheetWindows["index"]>();
    const files = new Map(await readDocumentZipAsync(bytes, { limits: limits.xml, maxZipBytes: limits.native.maxZipBytes }, control, part => {
        if (part.entry.size < 4*1024*1024) return false;
        if (!/(?:^|\/)worksheets\/[^/]+\.xml$/i.test(part.entry.path)) {
            if (!options.nativeLimits?.maxPartBytes && part.entry.size > 256*1024*1024)
                throw new DocumentError("ResourceLimitExceeded","Non-worksheet parts exceed the native byte budget.");
            return false;
        }
        deferred.set(part.entry.path, part);
        return true;
    }, ownedInput)), opc = openOpcFiles(files, { limits: { ...limits.xml, maxFileBytes: limits.native.maxMetadataBytes } }, budget, limits.native.maxRetainedNodes), native = readWorkbook(opc), styles = new XlsxStyles(opc, native.part, limits.native.maxCssCodeUnits);
    for (const part of deferred.keys()) if (!native.sheets.some(sheet => sheet.part === part))
        throw new DocumentError("InvalidDocument", "Unreferenced worksheet stream.");
    const properties = readWorkbookProperties(opc);
    auditXlsxPackage(opc);
    const tableStyles = readTableStyles(styles), calculationChain = new NativeCalculationChain(opc, native, limits.workbook.maxFormulas), sheetRecords: {
        source: typeof native.sheets[number];
        root: XmlNode;
    }[] = [];
    const streamedParts = new Set<string>(), strings: string[] = [], stringPart = opc.related(native.part, "sharedStrings");
    const sharedRichText = new Map<number, WorkbookRichTextCell["runs"]>(), richTextCells: WorkbookRichTextCell[] = [];
    let units = 0, sharedReferences = 0, declaredReferences: number | undefined;
    if (stringPart) {
        const raw = files.get(stringPart);
        if (!raw)
            throw new Error("Missing shared strings.");
        let root: XmlNode | undefined;
        const stringRoot = await streamXml(raw, stringPart, { limits: limits.xml, budget, maxRetainedNodes: limits.native.maxRetainedNodes, maxTextCodeUnits: 32767 * 7, control, progress: (completed, total) => ({ phase: "metadata", completed, total }), open(node, parent) {
                if (!parent)
                    root = node;
            }, complete(node, parent) {
                if (parent === root && node.uri === S && node.name === "si") {
                    const source = literal(node);
                    units += source.length;
                    if (strings.length >= limits.native.maxSharedStrings || units > limits.native.maxSharedStringCodeUnits)
                        throw new DocumentError("ResourceLimitExceeded", "Shared string budget exceeded.");
                    const rich = richRuns(node, styles);
                    if (rich) sharedRichText.set(strings.length, rich);
                    strings.push(source);
                    return false;
                }
                return true;
            } });
        streamedParts.add(stringPart);
        if (value(stringRoot, "uniqueCount") !== undefined && integer(stringRoot, "uniqueCount") !== strings.length)
            throw new DocumentError("InvalidDocument", "Shared string unique count is inconsistent.");
        if (value(stringRoot, "count") !== undefined)
            declaredReferences = integer(stringRoot, "count");
    }
    const sheetPlans: StreamingSheet[] = native.sheets.map(s => ({ sheetId: s.sheetId, name: s.name, rowCount: 1048576, columnCount: 16384, tileIds: [], nativePart: s.part }));
    const shared: WorkbookSharedData = { sheets: sheetPlans, strings: [""], styles: styles.cellFormats.map((format, index) => ({ nativeStyleIndex: index, ...format }) as unknown as KernelValue), dateSystem: native.dateSystem, ...(native.iterationEnabled ? { iterationEnabled: true } : {}), ...properties.locale ? { locale: properties.locale } : {}, definedNames: native.names as unknown as KernelValue };
    const engine = new ColumnarWorkbookStore(shared), formulaIndex = new Map<string, {
        sheetId: string;
        row: number;
        column: number;
        expression: string;
    }>();
    const visualRules: WorkbookNativeVisualRule[] = [];
    let cells = 0, formulaCount = 0;
    const chunkIds: string[] = [];
    for (const [index, sheet] of native.sheets.entries()) {
        const writer = new TileWriter(engine, scratch), zip = deferred.get(sheet.part);
        const windows = zip ? new WorksheetWindows(writer, limits.native.maxMetadataBytes) : undefined;
        const source = zip ? {byteLength: zip.entry.size, chunks: () => inflatePart(zip, limits.xml)} : files.get(sheet.part);
        if (!source)
            throw new Error("Missing worksheet.");
        const filteredRowRanges: {
            from: number;
            to: number;
        }[] = [];
        const sharedGroups = new Map<string, number[]>();
        const sharedFormulas = createSharedWorkbookFormulas(limits.workbook.maxFormulas), defined = new Set<number>(), rows: WorkbookSheet["rowDimensions"] = [];
        const unresolved = new Map<string, {node: XmlNode; at: {row:number;column:number}}[]>();
        let maxRow = -1, maxCol = -1;
        const consume = (node: XmlNode, at: {
            row: number;
            column: number;
        }, second: boolean): void => {
            if (!second) {
                writer.visit(at.row);
                if (++cells > limits.workbook.maxCells) throw new DocumentError("ResourceLimitExceeded", "Cell budget exceeded.");
                const f = child(node, "f", S);
                if (f && value(f, "t") === "shared") {
                    const key = value(f, "si")!;
                    const members = sharedGroups.get(key) ?? [];
                    members.push(at.row * 16384 + at.column);
                    sharedGroups.set(key, members);
                }
                if (f && ++formulaCount > limits.workbook.maxFormulas) throw new DocumentError("ResourceLimitExceeded", "Formula budget exceeded.");
            }
            const raw = child(node, "v", S), inline = child(node, "is", S), kind = value(node, "t") ?? "n", rawValue = text(raw), formula = second ? { expression: cellFormula(node, at, sharedFormulas, 1), needsSecondPass: false } : cellFormulaSinglePass(node, at, sharedFormulas, defined);
            if (!second && kind === "s")
                sharedReferences++;
            if (child(node, "f", S) && !second)
                calculationChain.formula(sheet.nativeId, at);
            if (formula.needsSecondPass) {
                const id = engine.tileId(sheet.sheetId, at.row, at.column);
                if (!unresolved.has(id)) unresolved.set(id, []);
                unresolved.get(id)!.push({node, at});
                return;
            }
            let v: WorkbookCell["value"] = null, error = false, rich: WorkbookRichTextCell["runs"] | undefined;
            if (kind === "s") {
                const id = Number(rawValue);
                if (!/^\d+$/.test(rawValue) || !Number.isSafeInteger(id) || id < 0 || id >= strings.length)
                    throw new Error("Unknown shared string.");
                v = strings[id]!; rich = sharedRichText.get(id);
            }
            else if (kind === "inlineStr") {
                v = inline ? literal(inline) : ""; rich = inline ? richRuns(inline, styles) : undefined;
            }
            else if (kind === "str")
                v = spreadsheetText(rawValue, node);
            else if (kind === "b") {
                if (!["0", "1"].includes(rawValue))
                    throw new Error("Invalid boolean.");
                v = rawValue === "1";
            }
            else if (kind === "e") {
                v = rawValue;
                error = true;
            }
            else if (kind === "d")
                v = spreadsheetDate(rawValue, node, native.dateSystem);
            else if (kind === "n") {
                if (raw && rawValue.trim()) {
                    v = Number(rawValue);
                    if (!Number.isFinite(v))
                        throw new Error("Invalid numeric value.");
                }
            }
            else
                throw new Error("Unsupported native cell type.");
            if (rich && !formula.expression && typeof v === "string") richTextCells.push({ sheetId: sheet.sheetId, row: at.row, column: at.column, text: v, runs: rich });
            if (formula.expression)
                formulaIndex.set(`${sheet.sheetId}.${at.row}.${at.column}`, { sheetId: sheet.sheetId, row: at.row, column: at.column, expression: formula.expression });
            const nativeStyle = value(node, "s") === undefined ? 0 : integer(node, "s");
            styles.cell(nativeStyle, node);
            engine.setCell(sheet.sheetId, at.row, at.column, { value: v, ...formula.expression ? { formula: formula.expression } : {}, ...error ? { error: true } : {}, styleId: nativeStyle });
            maxRow = Math.max(maxRow, at.row);
            maxCol = Math.max(maxCol, at.column);
        };
        const denseRow = ({ row, values, count, formula, shared, styles: formats }: DenseRowReader): void => {
            writer.visit(row);
            if ((cells += count) > limits.workbook.maxCells) throw new DocumentError("ResourceLimitExceeded", "Cell budget exceeded.");
            const length = formula ? count - 1 : count;
            for (let first = 0; first < length; first += 32) {
                const id = engine.tileId(sheet.sheetId, row, first);
                let tile = engine.tiles.get(id);
                if (!tile) {
                    tile = createColumnarTile(row >>> 8, first >>> 5);
                    engine.tiles.set(id, tile);
                }
                const last = Math.min(first + 32, length);
                for (let i = first, at = row % 256; i < last; i++, at += 256) {
                    if (formats[i]! >= styles.cellFormats.length) throw new DocumentError("InvalidDocument", "A cell references an unknown format.");
                    tile.styleIds[at] = formats[i]!;
                    if (shared[i]) {
                        const index = values[i]!;
                        if (index >= strings.length) throw new Error("Unknown shared string.");
                        sharedReferences++;
                        tile.types[at] = CellValueType.String;
                        tile.stringIds[at] = engine.strings.intern(strings[index]!);
                    } else {
                        tile.types[at] = CellValueType.Number;
                        tile.numbers[at] = values[i]!;
                    }
                }
            }
            if (formula) {
                if (++formulaCount > limits.workbook.maxFormulas) throw new DocumentError("ResourceLimitExceeded", "Formula budget exceeded.");
                const column = count - 1;
                calculationChain.formula(sheet.nativeId, {row,column});
                formulaIndex.set(sheet.sheetId + "." + row + "." + column, {sheetId:sheet.sheetId,row,column,expression:formula});
                if (formats[column]! >= styles.cellFormats.length) throw new DocumentError("InvalidDocument", "A cell references an unknown format.");
                engine.setCell(sheet.sheetId,row,column,{value:values[column]!,formula,styleId:formats[column]!});
            }
            maxRow = row;
            maxCol = Math.max(maxCol, count-1);
        };
        const root = await scanWorksheet(source, sheet.part, { limits: limits.xml, budget, maxRetainedNodes: limits.native.maxRetainedNodes, control, sheetId: sheet.sheetId, pass: 0, drain: () => windows ? windows.drain() : writer.drain(), ...(windows ? {windows, denseRow, richStrings: sharedRichText} : {}), cell: (node, at) => consume(node, at, false), row: (node, row, filterHidden) => {
                if (filterHidden) {
                    const previous = filteredRowRanges[filteredRowRanges.length - 1];
                    if (previous && previous.to === row - 1)
                        previous.to = row;
                    else
                        filteredRowRanges.push({ from: row, to: row });
                }
                const dimension = rowDimension(node, row, styles);
                if (dimension) {
                    if (filterHidden)
                        dimension.hidden = false;
                    rows.push(dimension);
                }
            } });
        writer.seal();
        await writer.drain();
        // Forward shared formulas require only their unresolved cells. Never
        // decode all other rows a second time or count references twice.
        for (const [id, records] of unresolved) {
            await writer.restore(id);
            for (const {node, at} of records) consume(node, at, true);
            writer.seal();
            await writer.drain();
        }
        if (windows) {
            files.set(sheet.part, windows.skeleton());
            if (windows.index.bands.length) indexes.set(sheet.part, windows.index);
        }
        streamedParts.add(sheet.part);
        const metadata = readSheet(root, sheet, rows, opc, styles);
        const visuals = readNativeVisualRules(root, sheet.sheetId, styles);
        visualRules.push(...visuals.visualRules);
        metadata.conditionalRules = readConditionalRules(visuals.scalarRoot, sheet.sheetId, styles);
        Object.assign(metadata, readDataValidations(root, sheet.sheetId));
        metadata.tables = readTables(root, opc, styles, tableStyles);
        const autoFilter = readAutoFilter(child(root, "autoFilter", S));
        if (autoFilter)
            metadata.autoFilter = autoFilter;
        sheetRecords.push({ source: sheet, root });
        const tileIds = [...writer.ids];
        chunkIds.push(...tileIds);
        for (const merge of metadata.merges) { maxRow = Math.max(maxRow, merge.to.row); maxCol = Math.max(maxCol, merge.to.column); }
        sheetPlans[index] = { ...(sharedGroups.size ? { sharedFormulaGroups: [...sharedGroups.values()] } : {}), sheetId: sheet.sheetId, name: sheet.name, rowCount: Math.max(maxRow + 1, 1), columnCount: Math.max(maxCol + 1, 1), tileIds, nativePart: sheet.part, filteredRowRanges, defaultRowHeight: metadata.defaultRowHeightPt / .75, metadata: metadata as unknown as KernelValue };
    }
    if (declaredReferences !== undefined && sharedReferences !== declaredReferences)
        throw new DocumentError("InvalidDocument", "Shared string reference count is inconsistent.");
    calculationChain.finish();
    const notes = readClassicComments(opc, native.sheets, styles, limits.source.maxNodes, limits.source.maxFileBytes), boxes = readNoteBoxes(opc, sheetRecords.map(record => ({ sheetId: record.source.sheetId, root: record.root })), notes, styles, limits.source.maxNodes), threads = readThreadedComments(opc, native.part, native.sheets, limits.source.maxNodes), content = new WorkbookContent(limits.source), comments = mapWorkbookComments(threads, threads.threads, notes, boxes, content, options.documentId), drawings = new WorkbookDrawings(opc, styles, content);
    for (const record of sheetRecords)
        drawings.sheet(record.source.sheetId, record.root);
    auditXlsxPartCoverage({ opc, native, sheets: sheetRecords, limits }, drawings);
    const commentIndex=nativeCommentThreads(notes,threads,comments);
    for (const [index,sheet] of sheetPlans.entries()) {
        const commentThreads=commentIndex.get(sheet.sheetId);
        if (commentThreads) sheetPlans[index]={...sheet,commentThreads};
    }
    // Table and rule references register differential number formats lazily.
    const numberFormats = styles.numberFormats();
    const nativeMetadata = JSON.parse(JSON.stringify({ themeCssClass: "xlsx-theme", calculationMode: native.calculationMode, activeSheetId: native.activeSheetId, dateSystem: native.dateSystem, names: native.names, cellStyles: styles.cellStyles(), numberFormats, columnWidthFontCssClass: styles.columnWidthFontCssClass(), objects: drawings.objects, objectHyperlinks: drawings.hyperlinks, charts: drawings.charts.definitions, tableStyles: tableStyles.definitions, defaultTableStyle: tableStyles.defaultStyle, stories: content.stories, comments: comments.comments, commentAuthors: comments.authors, annotations: comments.annotations })) as KernelValue;
    // Strip local save locations before the first content-addressed write.
    const filteredWorkbook = native.filteredRoot && encodeUtf8(serializeXml(native.filteredRoot, undefined, S));
    // Validate all retained XML before storing bytes. Native residuals preserve every
    // table/rule/chart/vector/drawing/comment and unmodeled extension verbatim.
    const nativeParts: Record<string, WorkbookAssetReference> = Object.create(null) as Record<string, WorkbookAssetReference>, assetIndex: ChunkManifest["assetIndex"] = {};
    for (const [path, data] of files) {
        if (!streamedParts.has(path) && (/\.(xml|rels|vml)$/.test(path) || path === "[Content_Types].xml"))
            validateXml(data, path, limits.xml, { nodes: 0 });
        const mimeType = opc.contentType(path) ?? "application/octet-stream";
        if (mimeType.startsWith("image/"))
            validateRaster(data, mimeType);
    }
    control.check();
    for (const [path, data] of files) {
        const mimeType = opc.contentType(path) ?? "application/octet-stream";
        const asset = await store.putAsset(path === native.part && filteredWorkbook ? filteredWorkbook : data, mimeType);
        nativeParts[path] = { ...asset, mimeType };
        assetIndex[asset.sha256] = { mimeType, byteLength: asset.byteLength };
    }
    for (const [i, sheet] of sheetPlans.entries()) {
        const index = indexes.get(sheet.nativePart!);
        if (!index) continue;
        const {compressed, entry} = deferred.get(sheet.nativePart!)!;
        const mimeType = "application/octet-stream";
        // Keep each host-side CAS admission short enough to yield to input.
        const segments = [];
        for (let start = 0; start < compressed.length; start += 1024 * 1024) {
            control.check();
            const asset = await store.putAsset(compressed.subarray(start, start + 1024 * 1024), mimeType);
            assetIndex[asset.sha256] = {mimeType, byteLength: asset.byteLength};
            segments.push(asset);
        }
        sheetPlans[i] = {...sheet, nativeRows: {...index, segments, byteLength: compressed.length, method: entry.method, size: entry.size, crc: entry.crc}};
    }
    const workbook: WorkbookSharedData = { ...shared, numberFormats: numberFormats as unknown as KernelValue, cellStyles: styles.cellStyles(), ...(visualRules.length ? { visualRules } : {}), ...(richTextCells.length ? { richTextCells } : {}), sheets: sheetPlans, sourceSheets: native.sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name })), strings: engine.strings.snapshot(), formulaIndex: [...formulaIndex.values()], nativeParts, nativeWorkbookPart: native.part, nativeMetadata, assets: Object.fromEntries(drawings.assets.map(asset => [asset.path, { sha256: asset.sha256, mimeType: asset.mimeType, byteLength: drawings.files.get(asset.path)!.length }])), ...content.html() ? { auxiliaryContent: content.html()! } : {} }, chunkIndex: ChunkManifest["chunkIndex"] = {};
    for (const id of chunkIds)
        chunkIndex[id] = { snapshotPath: `chunks/${id}.snap.bin` };
    const manifest: ChunkManifest = { formatVersion: 2, documentId: options.documentId, kind: "workbook", outline: sheetPlans.filter(s => s.tileIds[0]).map(s => ({ nodeId: s.sheetId, chunkId: s.tileIds[0]!, title: s.name, level: 0 })), chunkIndex, assetIndex, versionVector: {} };
    const tokens: ChunkStyleTokens = { colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: workbook as unknown as KernelValue } };
    await store.writeManifest(encodeChunkManifest(manifest));
    await store.writeStyles(tokens, styles.stylesheet());
    for (const id of chunkIds) await scratch.commit(id);
    return { manifest: decodeChunkManifest(await store.readManifest()), chunkIds, cells, formulas: formulaCount };
}
function validateRaster(bytes: Uint8Array, mimeType: string): void { validateAssetFormat({ path: "assets/native", sha256: "0".repeat(64), mimeType }, bytes); }
export interface XlsxChunkExportOptions extends XlsxReadOptions {
    /** Also rebuild missing Excel fallback parts on a lossless, unedited source. */
    readonly repairThreadPlaceholders?: boolean;
}
export async function exportChunkedPackageToXlsx(store: WorkbookPackageStore, options: XlsxChunkExportOptions = {}): Promise<{
    readonly bytes: Uint8Array;
    readonly report: {
        readonly editedCells: number;
        readonly preservedNativeParts: number;
        readonly chartCachesRequireRecalculation: boolean;
        readonly updatedChartReferences: number;
        readonly updatedChartPoints: number;
    };
}> {
    const session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "xlsx-chunk-export", store });
    await session.open();
    try {
        let shared = session.getStyles().workbook;
        if (!shared.nativeParts)
            throw new Error("Native XLSX residuals required.");
        const files = new Map<string, Uint8Array>();
        for (const [path, ref] of Object.entries(shared.nativeParts)) {
            PackagePathSchema.parse(path);
            const bytes = await store.readRange(ref.sha256, 0, ref.byteLength);
            if (bytes.length !== ref.byteLength)
                throw new Error("Incomplete native part.");
            files.set(path, bytes);
        }
        const control = new ImportControl(options), streams = new Map<string, AsyncIterable<Uint8Array>>();
        const limits = chunkLimits(options), ruleStyles=new Map<string,number>();
        const changedRules=shared.sheets.some(s=>s.rulesChanged);
        const patchedStyles=changedRules ? patchWorkbookStyles(files,shared,session.getStyles().themeCss,limits.xml,ruleStyles) : undefined;
        const writer=changedRules?new WorkbookRuleWriter(shared,session.getStyles().themeCss,limits.xml,ruleStyles):undefined;
        const structure = patchWorkbookStructure(files, shared, limits.xml,writer);
        shared = structure.workbook;
        let editedCells = 0;
        const changedIds = await store.changedChunkIds?.(), touchedIds = changedIds && new Set(changedIds), touched = touchedIds && new Set(touchedIds);
        const rangeTiles = new Set(session.changedRangeTileIds());
        const changedShared = new Set<readonly number[]>();
        const indexedGroups = new Map<string, Map<number, readonly number[]>>();
        const trackShared = (ids: readonly string[]) => {
            for (const id of ids) {
                const group = indexedGroups.get(id);
                if (!group) continue;
                for (const offset of session.changedTileCells(id)) {
                    const members = group.get(offset);
                    if (members) changedShared.add(members);
                }
            }
        };
        if (touched) for (const id of rangeTiles) touched.add(id);
        let streamedChanges = rangeTiles.size > 0;
        for (const sheet of shared.sheets) {
            const groups = (sheet as StreamingSheet).sharedFormulaGroups;
            if (groups) for (const members of groups) {
                if (shared.axisEdits?.some(edit => edit.sheetId === sheet.sheetId)) { changedShared.add(members); continue; }
                for (const at of members) {
                    const row = Math.floor(at / 16384), column = at % 16384;
                    const id = session.store.tileId(sheet.sheetId, row, column);
                    const group = indexedGroups.get(id) ?? new Map<number, readonly number[]>();
                    group.set((row % 256) + (column % 32) * 256, members);
                    indexedGroups.set(id, group);
                }
            }
            if (!(sheet as StreamingSheet).nativeRows || sheet.sourceNativePart) {
                await session.ensureChunksLoaded(sheet.tileIds);
                if (groups) trackShared(sheet.tileIds);
                continue;
            }
            // Range destinations are already known to be dirty. Only physical
            // changes and shared-formula groups need inspection before streaming.
            const candidates = sheet.tileIds.filter(id => rangeTiles.has(id)
                ? touchedIds?.has(id) || indexedGroups.has(id)
                : !touchedIds || touchedIds.has(id));
            for (let offset = 0; offset < candidates.length; offset += 8) {
                const ids = candidates.slice(offset, offset + 8);
                await session.ensureChunksLoaded(ids);
                if (groups) trackShared(ids);
                if (ids.some(id => !session.changedTileCells(id)[Symbol.iterator]().next().done)) streamedChanges = true;
                session.releaseCleanTiles();
            }
        }
        const priorCalculated = await session.readCalculatedCells(), filterStates = new Map<string, WorkbookFilterState>();
        for (const sheet of shared.sheets) {
            const state = await session.readFilterState(sheet.sheetId);
            if (state)
                filterStates.set(sheet.sheetId, state.state);
        }
        const stylesChanged = patchedStyles ?? patchWorkbookStyles(files, shared, session.getStyles().themeCss, limits.xml);
        const changed = streamedChanges || stylesChanged || structure.changed || priorCalculated.length > 0 || filterStates.size > 0 || [...session.store.tiles.values()].some(tile => tile.clocks.size > 0);
        if (changed || options.repairThreadPlaceholders) patchWorkbookComments(files,shared,limits.xml);
        const chartUpdates = changed ? await refreshNativeChartCaches(files, shared, session, filterStates, limits) : { references: 0, points: 0, calculatedCells: [] };
        const calculated = [...priorCalculated, ...chartUpdates.calculatedCells];
        // Replacing a shared origin leaves empty <f si="..."/> followers dangling.
        // Emit only the affected groups as independent live formulas, including
        // followers in later stream windows, even after an origin is deleted.
        if (indexedGroups.size) for (const { sheetId, row, column } of calculated) {
            const group = indexedGroups.get(session.store.tileId(sheetId, row, column))?.get((row % 256) + (column % 32) * 256);
            if (group) changedShared.add(group);
        }
        if (changedShared.size) for (const sheet of shared.sheets as readonly StreamingSheet[]) {
            const edits = shared.axisEdits?.filter(edit => edit.sheetId === sheet.sheetId) ?? [];
            for (const members of sheet.sharedFormulaGroups ?? []) {
                if (!changedShared.has(members)) continue;
                for (const address of members) {
                    const point = { sheetId: sheet.sheetId, row: Math.floor(address / 16384), column: address % 16384 };
                    let removed = false;
                    for (const edit of edits) {
                        const index = workbookShiftIndex(point[edit.axis], edit);
                        if (index === undefined) { removed = true; break; }
                        point[edit.axis] = index;
                    }
                    if (!removed) calculated.push(point);
                }
            }
        }
        if (touched) for (const cell of calculated) touched.add(session.store.tileId(cell.sheetId, cell.row, cell.column));
        // Reuse plain entries of small native dictionaries during streamed
        // range exports. Never assign rich/phonetic runs by text equality.
        const plainStrings = new Map<string, number>();
        if (rangeTiles.size && shared.nativeWorkbookPart) {
            const part = openOpcFiles(files, { limits: limits.xml }, { nodes: 0 }).related(shared.nativeWorkbookPart, "sharedStrings");
            const bytes = part && files.get(part);
            if (part && bytes && bytes.length <= 64 * 1024) {
                const root = readXml(bytes, part, limits.xml, { nodes: 0 });
                elements(root, "si", S).forEach((item, index) => {
                    const children = elements(item, undefined, S);
                    if (children.length === 1 && children[0]!.name === "t") plainStrings.set(literal(item), index);
                });
            }
        }
        let structuralStrings: readonly string[] | undefined;
        for (const sheet of shared.sheets) {
            const index = (sheet as StreamingSheet).nativeRows;
            const sizes = shared.axisSizes?.filter(size => size.sheetId === sheet.sheetId && (size.pixels !== null || size.hidden !== undefined)) ?? [];
            if (index && sheet.nativePart && !sheet.sourceNativePart) {
                const part = sheet.nativePart;
                if (!files.has(part)) throw new Error("Missing native sheet.");
                streams.set(part, streamPatchedSheet({store, touched, index, sheet, session, plainStrings, source: decodeUtf8(files.get(part)!), limits:limits.xml,
                    maxZipBytes:limits.native.maxZipBytes, sizes:[...structure.insertedRows?.get(part) ?? [],...sizes],
                    rewriteRows:structure.rewriteRows, calculated:calculated.filter(cell=>cell.sheetId===sheet.sheetId), filter:filterStates.get(sheet.sheetId),
                    check: () => control.check(), onEdits: count => { editedCells += count; }}));
                continue;
            }
            await session.ensureChunksLoaded(sheet.tileIds);
            const edits = new Map<string, WorkbookCell>();
            for (const id of sheet.tileIds) {
                const tile = session.store.tiles.get(id)!;
                for (const index of session.changedTileCells(id)) {
                    const row = tile.tileRow * 256 + index % 256, column = tile.tileCol * 32 + Math.floor(index / 256);
                    edits.set(`${row}.${column}`, session.store.getCell(sheet.sheetId, row, column));
                    editedCells++;
                }
            }
            for (const at of calculated)
                if (at.sheetId === sheet.sheetId)
                    edits.set(`${at.row}.${at.column}`, session.store.getCell(sheet.sheetId, at.row, at.column));
            const filter = await session.readFilterState(sheet.sheetId);
            if (filter)
                filterStates.set(sheet.sheetId, filter.state);
            if ((edits.size || filter || sizes.length) && sheet.nativePart) {
                const source = files.get(sheet.nativePart);
                if (!source)
                    throw new Error("Missing native sheet.");
                if (structure.changed && edits.size) {
                    structuralStrings ??= readStructuralSharedStrings(files, shared, limits.xml);
                    pruneUnchangedStructuralCells(decodeUtf8(source), edits, structuralStrings, sheet, limits.xml);
                }
                let xml = edits.size ? patchWorksheetCells(decodeUtf8(source), edits) : decodeUtf8(source);
                if (filter)
                    xml = patchWorksheetFilter(xml, filter.state, row => session.store.filteredRows.get(sheet.sheetId)!.get(row), row => session.store.hiddenRows.get(sheet.sheetId)!.get(row), sheet.rowCount);
                if (sizes.length) xml = patchWorksheetAxisSizes(xml, sizes, index => session.store.measurementColumnWidths.get(sheet.sheetId)!.get(index));
                files.set(sheet.nativePart, encodeUtf8(xml));
            }
        }
        if (streamedChanges || structure.sheetOrAxisChanged || editedCells > 0) refreshStructuralSharedStringCount(files, shared, limits.xml, streams.size > 0);
        const needsRecalculation = streamedChanges || structure.changed || editedCells > 0 || filterStates.size > 0 || calculated.length > 0;
        patchWorkbookFilterNames(files, shared, filterStates, limits.xml, needsRecalculation);
        return { bytes: await writeOpcZipAsync(files, { limits: limits.xml, maxZipBytes: limits.native.maxZipBytes }, async () => { control.check(); }, streams), report: { editedCells, preservedNativeParts: files.size, chartCachesRequireRecalculation: false, updatedChartReferences: chartUpdates.references, updatedChartPoints: chartUpdates.points } };
    }
    finally {
        await session.dispose();
    }
}
