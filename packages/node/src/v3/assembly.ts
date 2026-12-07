import { DetachedChunkStore } from "./detached-store.js";
import { DocumentError, createPresentationKernelSession, assemblePresentationPackage, createWorkbookKernelSession, assetDigest, CellValueType } from "@doffi/core";
import type { ChunkPackageStore, DocumentPackage, WorkbookDocumentMetadata, WorkbookSheet, WorkbookV3SharedData, KernelValue, WorkbookV3Cell, AssetDescriptor, WorkbookChunkDescriptor } from "@doffi/core";
const bytes = (value: string): Uint8Array => new TextEncoder().encode(value);
const escape = (value: string): string => value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/\r/g, "&#13;");
export interface AssemblyOptions {
    readonly maxBytes?: number;
    readonly signal?: AbortSignal;
}
function cancelled(options: AssemblyOptions): void {
    if (options.signal?.aborted)
        throw new DocumentError("OperationCancelled", "Document source assembly was cancelled.");
}
function total(files: DocumentPackage, maximum: number): number {
    let used = 0;
    for (const [path, data] of files) {
        used += bytes(path).length + data.length;
        if (used > maximum)
            throw new DocumentError("ResourceLimitExceeded", "Full render source exceeds its byte budget.");
    }
    return used;
}
function budgetedAssetReader(store: ChunkPackageStore, options: AssemblyOptions, files: DocumentPackage) {
    const maximum = options.maxBytes ?? 64 * 1024 * 1024;
    let reserved = total(files, maximum);
    return async (path: string, ref: { readonly sha256: string; readonly byteLength: number }): Promise<Uint8Array> => {
        cancelled(options);
        if (!Number.isSafeInteger(ref.byteLength) || ref.byteLength < 0)
            throw new DocumentError("InvalidDocument", "A render asset has an invalid byte length.");
        reserved += bytes(path).length + ref.byteLength;
        if (reserved > maximum)
            throw new DocumentError("ResourceLimitExceeded", "Render media exceeds the remaining full-source budget.");
        const data = await store.readRange(ref.sha256, 0, ref.byteLength);
        if (data.byteLength !== ref.byteLength)
            throw new DocumentError("AssetUnavailable", "The host returned a different render media length.");
        return data;
    };
}
export async function assemblePresentationForRender(store: ChunkPackageStore, options: AssemblyOptions = {}): Promise<DocumentPackage> {
    const session = createPresentationKernelSession({ actorId: "node-print", store: new DetachedChunkStore(store), allowDirectCommit: true, clientOptions: { inlineFallback: true } });
    await session.open({ initialChunkIds: [] });
    try {
        cancelled(options);
        const views = await session.ensureChunksLoaded(session.getSlides().map(slide => slide.chunkId)), styles = session.getStyles(), assets = new Map<string, Uint8Array>();
        const files = new Map(assemblePresentationPackage((await import("@doffi/core")).decodeChunkManifest(await store.readManifest()).documentId, styles, views));
        const readAsset = budgetedAssetReader(store, options, files);
        const declared = JSON.parse(new TextDecoder().decode(files.get("manifest.json")!)) as {
            assets: AssetDescriptor[];
        };
        for (const asset of declared.assets) {
            cancelled(options);
            const ref = styles.presentation.assets[asset.path];
            if (!ref)
                throw new DocumentError("AssetUnavailable", "A render asset is missing its CAS reference.");
            assets.set(asset.path, await readAsset(asset.path, ref));
        }
        for (const [path, data] of assets)
            files.set(path, data);
        total(files, options.maxBytes ?? 64 * 1024 * 1024);
        return files;
    }
    finally {
        await session.dispose();
    }
}
function replaceDimension<T extends { from: number; to: number }>(runs: readonly T[], value: T): T[] {
    const output: T[] = []; let cursor = value.from;
    for (const run of runs) {
        if (run.to < value.from || run.from > value.to) { output.push(run); continue; }
        if (run.from < value.from) output.push({ ...run, to: value.from - 1 });
        const from = Math.max(run.from, value.from), to = Math.min(run.to, value.to);
        if (cursor < from) output.push({ ...value, from: cursor, to: from - 1 });
        output.push({ ...run, ...value, from, to }); cursor = to + 1;
        if (run.to > value.to) output.push({ ...run, from: value.to + 1 });
    }
    if (cursor <= value.to) output.push({ ...value, from: cursor });
    return output.sort((a, b) => a.from - b.from);
}
function cellHtml(column: number, cell: WorkbookV3Cell, shared: WorkbookV3SharedData, rich?: readonly {
    text: string;
    cssClass?: string;
}[]): string {
    const style = (shared.styles[cell.styleId ?? 0] ?? {}) as Readonly<Record<string, KernelValue>>, type = cell.value === null ? "blank" : cell.error ? "error" : typeof cell.value === "number" ? "number" : typeof cell.value === "boolean" ? "boolean" : "text";
    const value = type === "number" || type === "boolean" || type === "error" ? ' data-value="' + escape(String(cell.value)) + '"' : "", formula = cell.formula ? ' data-formula="' + escape(cell.formula) + '" data-cache-state="valid"' : "", css = typeof style.cssClass === "string" ? ' class="' + escape(style.cssClass) + '"' : "", format = typeof style.numberFormatId === "string" ? ' data-format-id="' + escape(style.numberFormatId) + '"' : "";
    return `<td data-column="${column}" data-value-type="${type}"${value}${formula}${css}${format}>${cell.value === null ? "" : (rich ? rich.map(run => run.cssClass ? `<span class="${escape(run.cssClass)}">${escape(run.text)}</span>` : escape(run.text)).join("") : escape(String(cell.value)))}</td>`;
}
/** Materialize current columnar values exactly once at the full-output boundary.
 * This is an HTML projection, never an Office export followed by native import. */
export async function assembleWorkbookForRenderSession(store: ChunkPackageStore, options: AssemblyOptions = {}): Promise<{
    readonly files: DocumentPackage;
    readonly session: ReturnType<typeof createWorkbookKernelSession>;
    readonly hasVisualRules: boolean;
}> {
    const session = createWorkbookKernelSession({ actorId: "node-print", store: new DetachedChunkStore(store), allowDirectCommit: true, clientOptions: { inlineFallback: true } });
    await session.open();
    try {
        const shared = session.getStyles().workbook;
        for (const sheet of shared.sheets) {
            cancelled(options);
            await session.ensureChunksLoaded(sheet.tileIds);
        }
        const manifest = (await import("@doffi/core")).decodeChunkManifest(await store.readManifest()), files = new Map<string, Uint8Array>(), descriptors: WorkbookChunkDescriptor[] = [];
        const native = (shared.nativeMetadata ?? {}) as Record<string, KernelValue>, annotations = native.annotations ?? [];
        const extra = { ...native };
        delete extra.annotations;
        const sheets = shared.sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name, visibility: "visible", defaultRowHeightPt: (sheet.defaultRowHeight ?? 20) * .75, defaultColumnWidth: 8.43, defaultCssClass: "cell-default", rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false, ...(sheet.metadata ?? {}) as Partial<WorkbookSheet> })) as WorkbookSheet[];
        const sizes = (shared as unknown as {
            axisSizes?: readonly {
                sheetId: string;
                axis: "row" | "column";
                index: number;
                pixels: number | null;
            }[];
        }).axisSizes ?? [];
        for (const size of sizes) {
            const sheet = sheets.find(sheet => sheet.sheetId === size.sheetId);
            if (!sheet || size.pixels === null)
                continue;
            if (size.axis === "row")
                sheet.rowDimensions = replaceDimension(sheet.rowDimensions, { from: size.index, to: size.index, heightPt: size.pixels * .75, autoHeight: false, hidden: size.pixels === 0 });
            else
                sheet.columnDimensions = replaceDimension(sheet.columnDimensions, { unit: "characters", from: size.index, to: size.index, width: Math.round((size.pixels === 0 ? session.store.measurementColumnWidths.get(size.sheetId)!.get(size.index) : size.pixels) / 7 * 256) / 256, hidden: size.pixels === 0 });
        }
        const metadata: WorkbookDocumentMetadata = { ...(shared.locale ? { locale: shared.locale } : {}), workbook: { ...extra, ...typeof extra.themeCssClass === "string" ? { themeCssClass: extra.themeCssClass } : /\.xlsx-theme\s*\{/.test(session.getStyles().themeCss) ? { themeCssClass: "xlsx-theme" } : {}, dateSystem: shared.dateSystem, calculationMode: extra.calculationMode === "manual" ? "manual" : "auto", activeSheetId: typeof extra.activeSheetId === "string" && sheets.some(sheet => sheet.sheetId === extra.activeSheetId) ? extra.activeSheetId : sheets[0]?.sheetId ?? "sheet-1", numberFormats: (shared.numberFormats ?? [{ formatId: "general", code: "General" }]) as unknown as WorkbookDocumentMetadata["workbook"]["numberFormats"], sheets, ...shared.definedNames ? { names: shared.definedNames as unknown as NonNullable<WorkbookDocumentMetadata["workbook"]["names"]> } : {} } };
        const richText = (shared as WorkbookV3SharedData & {
            richTextCells?: readonly {
                sheetId: string;
                row: number;
                column: number;
                text: string;
                runs: readonly {
                    text: string;
                    cssClass?: string;
                }[];
            }[];
        }).richTextCells ?? [], richByCell = new Map(richText.map(cell => [`${cell.sheetId}\0${cell.row}\0${cell.column}`, cell]));
        const hasRichText = richByCell.size > 0;
        for (const cell of richText)
            if (!Array.isArray(cell.runs) || cell.runs.map(run => run.text).join("") !== cell.text)
                throw new DocumentError("InvalidDocument", "A rich cell projection disagrees with its text source.");
        for (const sheet of shared.sheets) {
            const target = sheets.find(target => target.sheetId === sheet.sheetId)!;
            let first = -1;
            for (let row = 0; row <= sheet.rowCount; row++) {
                const hidden = row < sheet.rowCount && session.store.filteredRows.get(sheet.sheetId)!.get(row);
                if (hidden && first < 0)
                    first = row;
                if (!hidden && first >= 0) {
                    target.rowDimensions = replaceDimension(target.rowDimensions, { from: first, to: row - 1, hidden: true });
                    first = -1;
                }
            }
            const state = await session.readFilterState(sheet.sheetId);
            if (state?.state.autoFilter)
                target.autoFilter = state.state.autoFilter;
        }
        const assets: AssetDescriptor[] = [];
        const readAsset = budgetedAssetReader(store, options, files);
        for (const [path, ref] of Object.entries(shared.assets ?? {})) {
            cancelled(options);
            files.set(path, await readAsset(path, ref));
            assets.push({ path, sha256: ref.sha256, mimeType: ref.mimeType });
        }
        const maximum = options.maxBytes ?? 64 * 1024 * 1024;
        let usedBytes = total(files, maximum);
        for (const sheet of shared.sheets)
            for (const id of sheet.tileIds) {
                cancelled(options);
                const tile = session.store.tiles.get(id);
                if (!tile)
                    throw new DocumentError("InvalidDocument", "A render Tile was not loaded.");
                const rows: string[] = [];
                for (let r = 0; r < 256; r++) {
                    const cells: string[] = [];
                    for (let c = 0; c < 32; c++) {
                        const at = c * 256 + r;
                        if (tile.types[at] === CellValueType.Blank && !tile.styleIds[at])
                            continue;
                        const cell = session.store.getCell(sheet.sheetId, tile.tileRow * 256 + r, tile.tileCol * 32 + c), rich = hasRichText ? richByCell.get(`${sheet.sheetId}\0${tile.tileRow * 256 + r}\0${tile.tileCol * 32 + c}`) : undefined;
                        cells.push(cellHtml(tile.tileCol * 32 + c, cell, shared, !tile.clocks.has(at) && rich?.text === cell.value ? rich.runs : undefined));
                    }
                    if (cells.length)
                        rows.push(`<tr data-row="${tile.tileRow * 256 + r}">${cells.join("")}</tr>`);
                }
                if (!rows.length)
                    continue;
                const source = bytes(`<!doctype html><html><head></head><body><table data-sheet-id="${escape(sheet.sheetId)}" data-row="${tile.tileRow * 256}" data-column="${tile.tileCol * 32}"><tbody>${rows.join("")}</tbody></table></body></html>`), path = `chunks/${id}.html`;
                usedBytes += bytes(path).length + source.length;
                if (usedBytes > maximum)
                    throw new DocumentError("ResourceLimitExceeded", "Full render source exceeds its byte budget.");
                files.set(path, source);
                descriptors.push({ sheetId: sheet.sheetId, row: tile.tileRow * 256, column: tile.tileCol * 32, path, sha256: assetDigest(source) });
            }
        files.set("styles.css", bytes(session.getStyles().themeCss || '.cell-default{font-family:serif;font-size:11pt}'));
        files.set("metadata.json", bytes(JSON.stringify(metadata)));
        files.set("annotations.json", bytes(JSON.stringify(annotations)));
        if (shared.auxiliaryContent)
            files.set("content.html", bytes(shared.auxiliaryContent));
        files.set("manifest.json", bytes(JSON.stringify({ format: "doffi", formatVersion: 1, documentId: manifest.documentId, kind: "workbook", revision: 0, chunks: descriptors, styles: ["styles.css"], metadata: "metadata.json", annotations: "annotations.json", assets, ...shared.auxiliaryContent ? { content: "content.html" } : {} })));
        total(files, maximum);
        const visualRules = (shared as unknown as { readonly visualRules?: readonly unknown[] }).visualRules;
        return { files, session, hasVisualRules: !!visualRules?.length };
    }
    catch (error) {
        await session.dispose();
        throw error;
    }
}
export async function assembleWorkbookForRender(store: ChunkPackageStore, options: AssemblyOptions = {}): Promise<DocumentPackage> {
    const assembled = await assembleWorkbookForRenderSession(store, options);
    try {
        return assembled.files;
    }
    finally {
        await assembled.session.dispose();
    }
}
