import { z } from "zod";
import { WorkbookHyperlinkSchema, WorkbookObjectHyperlinkSchema, WorkbookRangeSchema } from "../contracts/workbook.js";
import type { WorkbookHyperlink, WorkbookMetadata, WorkbookObjectHyperlink } from "../contracts/workbook.js";
import { DocumentError } from "../errors.js";
import type { KernelValue } from "../kernel/types.js";
import { validateWorkbookHyperlink } from "../workbook/hyperlinks.js";
import { WorkbookReferences } from "../workbook/reference.js";
import { containsPoint, subtract } from "./range-content.js";
import { workbookV3SheetMetadata } from "./structure.js";
import type { WorkbookV3Catalog } from "./structure.js";
import type { WorkbookSheetRange, WorkbookSharedData, WorkbookSheetDescriptor } from "./types.js";

const cell = WorkbookHyperlinkSchema.omit({ range: true });
const object = WorkbookObjectHyperlinkSchema.omit({ nodeId: true });
export const hyperlinkEditSchema = z.discriminatedUnion("kind", [
    z.strictObject({ kind: z.literal("cell"), range: WorkbookRangeSchema, link: cell.optional(), previous: cell.nullable().optional() }),
    z.strictObject({ kind: z.literal("object"), nodeId: WorkbookObjectHyperlinkSchema.shape.nodeId,
        link: object.optional(), previous: object.nullable().optional() }),
]);
export type WorkbookHyperlinkEdit = z.infer<typeof hyperlinkEditSchema>;
export type WorkbookLink = WorkbookHyperlink | WorkbookObjectHyperlink;

export function workbookObjectLinks(shared: WorkbookSharedData, sheet: WorkbookSheetDescriptor): readonly WorkbookObjectHyperlink[] {
    if (sheet.objectHyperlinks) return sheet.objectHyperlinks;
    const native = shared.nativeMetadata as unknown as Partial<WorkbookMetadata> | undefined;
    const ids = new Set(native?.objects?.filter(o => o.sheetId === sheet.sheetId).map(o => o.nodeId));
    return native?.objectHyperlinks?.filter(link => ids.has(link.nodeId)) ?? [];
}
export function workbookLinkAt(shared: WorkbookSharedData, sheetId: string,
    target: { readonly row: number; readonly column: number } | { readonly nodeId: string }): WorkbookLink | undefined {
    const sheet = shared.sheets.find(item => item.sheetId === sheetId);
    if (!sheet) return;
    const link = "nodeId" in target ? workbookObjectLinks(shared, sheet).find(link => link.nodeId === target.nodeId) :
        workbookV3SheetMetadata(sheet).hyperlinks?.find(link => containsPoint(link.range, target));
    if (link) validateWorkbookHyperlink(link);
    return link;
}
export function workbookLinkTarget(shared: WorkbookSharedData, sheetId: string, location: string): WorkbookSheetRange | undefined {
    const references = new WorkbookReferences({ sheets: shared.sheets.map(workbookV3SheetMetadata), names: shared.definedNames } as unknown as WorkbookMetadata);
    const target = references.resolve("=" + location, { sheetId, row: 0, column: 0 });
    return target.kind === "ranges" ? target.areas[0] : undefined;
}
export function editWorkbookLink(catalog: WorkbookV3Catalog, shared: WorkbookSharedData, sheetId: string, edit: WorkbookHyperlinkEdit): WorkbookV3Catalog {
    const sheet = catalog.sheets.find(item => item.sheetId === sheetId);
    if (!sheet) throw new DocumentError("RevisionConflict", "超链接的工作表已删除。");
    const link = edit.link;
    if (link) validateWorkbookHyperlink(link);
    const check = (current: WorkbookLink | undefined) => {
        const expected = edit.previous;
        if (expected !== undefined && (expected === null ? !!current : !current || current.url !== expected.url ||
            current.location !== expected.location || current.tooltip !== expected.tooltip ||
            ("display" in current ? current.display : undefined) !== ("display" in expected ? expected.display : undefined)))
            throw new DocumentError("RevisionConflict", "该位置的超链接已更改。");
    };
    if (edit.kind === "object") {
        const source = shared.nativeMetadata as unknown as Partial<WorkbookMetadata> | undefined;
        if (!sheet.drawingCopies?.some(copy => copy.nodeId === edit.nodeId) && (sheet.drawingRemovals?.includes(edit.nodeId) || !source?.objects?.some(item => item.sheetId === sheetId && item.nodeId === edit.nodeId)))
            throw new DocumentError("RevisionConflict", "绘图已被删除。");
        const links = workbookObjectLinks(shared, sheet);
        check(links.find(entry => entry.nodeId === edit.nodeId));
        const objectHyperlinks = links.filter(entry => entry.nodeId !== edit.nodeId);
        if (edit.link) objectHyperlinks.push({ ...edit.link, nodeId: edit.nodeId });
        return { ...catalog, sheets: catalog.sheets.map(item => item !== sheet ? item : { ...item, objectHyperlinks }) };
    }
    const metadata = workbookV3SheetMetadata(sheet), range = edit.range;
    if (range.from.row > range.to.row || range.from.column > range.to.column || range.to.row >= sheet.rowCount || range.to.column >= sheet.columnCount)
        throw new DocumentError("InvalidOperation", "超链接区域超出工作表。");
    check(metadata.hyperlinks?.find(entry => containsPoint(entry.range, range.from)));
    metadata.hyperlinks = (metadata.hyperlinks ?? []).flatMap(item => subtract(item.range, range).map(rest => ({ ...item, range: rest })));
    if (edit.link) metadata.hyperlinks.push({ range, ...edit.link });
    return { ...catalog, sheets: catalog.sheets.map(item => item !== sheet ? item :
        { ...sheet, hyperlinksChanged: true, metadata: metadata as unknown as KernelValue }) };
}
