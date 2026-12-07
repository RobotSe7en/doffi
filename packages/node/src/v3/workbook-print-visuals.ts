import { createWorkbookKernelSession, DocumentError } from "@doffi/core";
import type { ChunkPackageStore } from "@doffi/core";
import { DetachedChunkStore } from "./detached-store.js";

/** Opaque resolved paint fields are passed directly from the canonical core RPC
 * to the browser compositor. Source thresholds are never resolved a second time
 * here and the Node adapter does not implement an icon or data-bar painter. */
interface ResolvedVisualRule { readonly ruleId: string }
interface VisualIssue { readonly ruleId: string; readonly reason: string; readonly row?: number; readonly column?: number }
interface VisualReadResponse {
    readonly rules: readonly ResolvedVisualRule[];
    readonly cells: readonly { readonly row: number; readonly column: number; readonly ruleIds: readonly string[] }[];
    readonly issues: readonly VisualIssue[];
}
export interface PrintedWorkbookCoordinates {
    readonly sheetId: string;
    readonly coordinates: readonly { readonly row: number; readonly column: number }[];
}
export interface NodeWorkbookPrintVisualPayload {
    readonly themeCss: string;
    readonly sheets: readonly {
        readonly sheetId: string;
        readonly rules: readonly ResolvedVisualRule[];
        readonly cells: readonly { readonly row: number; readonly column: number; readonly value: number; readonly ruleIds: readonly string[] }[];
        readonly issues: readonly VisualIssue[];
    }[];
    readonly maxPixels: number;
    readonly maxNodes: number;
    readonly scale: number;
}
/** Only printed coordinates are projected; repeated print headings are deduped
 * for the RPC and painted once per actual DOM instance by the browser bridge. */
export async function prepareWorkbookPrintVisuals(store: ChunkPackageStore, printed: readonly PrintedWorkbookCoordinates[], options: {
    readonly maxPixels: number;
    readonly maxNodes: number;
    readonly scale: number;
    readonly signal?: AbortSignal;
    readonly session?: ReturnType<typeof createWorkbookKernelSession>;
}): Promise<NodeWorkbookPrintVisualPayload> {
    const check = (): void => { if (options.signal?.aborted) throw new DocumentError("OperationCancelled", "Workbook print projection was cancelled."); };
    const ownSession = !options.session;
    const session = options.session ?? createWorkbookKernelSession({ actorId: "node-print-rules", store: new DetachedChunkStore(store), allowDirectCommit: true, clientOptions: { inlineFallback: true } });
    if (ownSession) await session.open();
    try {
        const native = (session.getStyles().workbook as unknown as { readonly visualRules?: readonly { readonly sheetId: string }[] }).visualRules ?? [];
        const sheets: NodeWorkbookPrintVisualPayload["sheets"][number][] = [];
        if (!native.length) return { sheets, themeCss: session.getStyles().themeCss, maxPixels: options.maxPixels, maxNodes: options.maxNodes, scale: options.scale };
        const read = (session as unknown as { readVisualRules?: (sheetId: string, coordinates: PrintedWorkbookCoordinates["coordinates"]) => Promise<VisualReadResponse> }).readVisualRules;
        if (!read) throw new DocumentError("UnsupportedFeature", "Workbook visual rules require the v3 readVisualRules contract.");
        const known = new Set(session.getStyles().workbook.sheets.map(sheet => sheet.sheetId));
        let total = 0;
        for (const sheet of printed) {
            check();
            if (!known.has(sheet.sheetId)) throw new DocumentError("InvalidDocument", "A printed workbook sheet is absent from its source.");
            if (!native.some(rule => rule.sheetId === sheet.sheetId)) continue;
            const coordinates = [...new Map(sheet.coordinates.map(point => [point.row + "." + point.column, point])).values()];
            total += coordinates.length;
            if (total > options.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Workbook visual projection exceeds its coordinate budget.");
            const rules = new Map<string, ResolvedVisualRule>(), cells: NodeWorkbookPrintVisualPayload["sheets"][number]["cells"][number][] = [], issues = new Map<string, VisualIssue>();
            for (let offset = 0; offset < coordinates.length; offset += 4096) {
                check();
                const result = await read.call(session, sheet.sheetId, coordinates.slice(offset, offset + 4096));
                for (const rule of result.rules) rules.set(rule.ruleId, rule);
                for (const issue of result.issues) issues.set(JSON.stringify(issue), issue);
                for (const cell of result.cells) {
                    const value = (await session.getCell(sheet.sheetId, cell.row, cell.column)).value;
                    if (typeof value !== "number" || !Number.isFinite(value)) throw new DocumentError("InvalidDocument", "Resolved workbook paint points require finite current numeric values.");
                    cells.push({ ...cell, value });
                }
            }
            sheets.push({ sheetId: sheet.sheetId, rules: [...rules.values()], cells, issues: [...issues.values()] });
        }
        check();
        return { sheets, themeCss: session.getStyles().themeCss, maxPixels: options.maxPixels, maxNodes: options.maxNodes, scale: options.scale };
    }
    finally { if (ownSession) await session.dispose(); }
}
