import type { OpEnvelope } from "../../kernel/types.js";
import type { CatalogChange, CatalogPart, WorkbookV3Catalog, WorkbookV3CatalogStamp } from "./structure.js";
import { winsCell } from "./tile-replay.js";

/** A style edit and a sheet rename/freeze can commute. Moves, axis edits
 * and edits to both domains still require a single catalog winner. */
export function catalogPart(before: WorkbookV3Catalog, next: WorkbookV3Catalog): CatalogPart | undefined {
    const appearance = before.styles !== next.styles || before.numberFormats !== next.numberFormats ||
        before.cellStyles !== next.cellStyles || before.themeCss !== next.themeCss;
    if (appearance) return before.sheets === next.sheets ? "appearance" : undefined;
    if (before.axisEdits === next.axisEdits && next.sheets.length === before.sheets.length &&
        next.sheets.every((sheet, i) => sheet.sheetId === before.sheets[i]!.sheetId)) return "structure";
    return undefined;
}

export function partStamp(stamp: WorkbookV3CatalogStamp | undefined, part?: CatalogPart): WorkbookV3CatalogStamp | undefined {
    return part && stamp?.parts ? stamp.parts[part] : stamp;
}

export function advanceCatalog(stamp: WorkbookV3CatalogStamp | undefined, op: OpEnvelope, part?: CatalogPart): WorkbookV3CatalogStamp | undefined {
    const previous = partStamp(stamp, part);
    if (previous && !winsCell(op, { clock: previous.clock, ...previous.opId })) return;
    const version = { opId: op.opId, clock: op.clock };
    if (!part) return version;
    const other = part === "appearance" ? "structure" : "appearance", retained = partStamp(stamp, other);
    const latest = retained && !winsCell(op, { clock: retained.clock, ...retained.opId }) ? retained : version;
    return { ...latest, parts: { [part]: version, ...(retained ? { [other]: retained } : {}) } };
}

export function composeCatalog(current: WorkbookV3Catalog, change: CatalogChange): WorkbookV3Catalog {
    const appearance = change.part === "appearance";
    const { part: _, writeCount: __, axisBase: ___, ...result }: CatalogChange = appearance ? current : change;
    if (!change.part) return result;
    const other = appearance ? change : current;
    result.styles = other.styles!; result.numberFormats = other.numberFormats!;
    result.cellStyles = other.cellStyles!; result.themeCss = other.themeCss!;
    // Formatting can materialize an empty tile. Only copy the sheet list
    // when a concurrent edit introduced a tile outside this snapshot.
    let sheets: WorkbookV3Catalog["sheets"][number][] | undefined;
    for (const [i, sheet] of result.sheets.entries()) {
        const extra = other.sheets[i];
        if (extra?.sheetId !== sheet.sheetId || extra.tileIds === sheet.tileIds ||
            extra.tileIds.every((id, at) => sheet.tileIds[at] === id)) continue;
        const ids = new Set(sheet.tileIds);
        for (const id of extra.tileIds) ids.add(id);
        if (ids.size > sheet.tileIds.length) (sheets ??= result.sheets.slice())[i] = { ...sheet, tileIds: [...ids] };
    }
    if (sheets) result.sheets = sheets;
    return result;
}

/** The 256-op paging target must not split a catalog from its compensating
 * writes. Keep the original message bounds even for stored, older catalogs. */
export function* catchUpBatches(ops: readonly OpEnvelope[]): Generator<readonly OpEnvelope[]> {
    for (let from = 0; from < ops.length;) {
        let end = from;
        while (end < ops.length && end - from < 256) {
            const op = ops[end]!;
            // A range envelope can contain a whole-sheet permutation. Keep
            // it self-contained even when catching up several saved sorts.
            if (op.payload.kind === "map-set" && op.payload.key === "range") {
                if (end === from) end++;
                break;
            }
            let size = 1;
            if (op.payload.kind === "map-set" && op.payload.key === "catalog") {
                const { writeCount } = op.payload.value as unknown as CatalogChange;
                if (writeCount === undefined) {
                    // Legacy saves have no count. A following contiguous run
                    // of same-author cell writes may contain the compensation.
                    while (size < 100_000) {
                        const next = ops[end + size];
                        if (!next || next.opId.actor !== op.opId.actor || next.opId.seq !== op.opId.seq + size ||
                            next.branchId !== "main" || next.payload.kind !== "map-set" ||
                            (next.payload.key !== "cell" && next.payload.key !== "cells")) break;
                        size++;
                    }
                } else if (writeCount) {
                    const last = ops[end + writeCount];
                    if (last?.opId.actor === op.opId.actor && last.opId.seq === op.opId.seq + writeCount) size += writeCount;
                }
            }
            if (end > from && end + size - from > 256) break;
            end += size;
        }
        yield ops.slice(from, end);
        from = end;
    }
}

/** Keep each winning catalog independently decodable. One sheet ID per run,
 * two scalars per formula, no repeated object keys or per-cell envelopes. */
export function packCatalog(change: CatalogChange) {
    if (change.formulaIndex.length < 256) return change;
    const runs: { sheetId: string; cells: (number | string)[] }[] = [];
    for (const { sheetId, row, column, expression } of change.formulaIndex) {
        let run = runs[runs.length - 1];
        if (run?.sheetId !== sheetId) runs.push(run = { sheetId, cells: [] });
        run.cells.push(row * 16384 + column, expression);
    }
    return { ...change, formulaIndex: { runs } };
}

export function unpackCatalog(change: CatalogChange): CatalogChange {
    if (Array.isArray(change.formulaIndex)) return change;
    const packed = change.formulaIndex as unknown as { runs: { sheetId: string; cells: (number | string)[] }[] };
    if (!Array.isArray(packed?.runs) || Object.keys(packed).length !== 1) throw new Error("Invalid packed formula index.");
    const formulaIndex = [];
    for (const { sheetId, cells } of packed.runs) {
        if (!Array.isArray(cells) || cells.length % 2) throw new Error("Invalid formula run.");
        for (let i = 0; i < cells.length; i += 2) {
            const at = cells[i], expression = cells[i + 1];
            if (typeof at !== "number" || !Number.isSafeInteger(at) || typeof expression !== "string")
                throw new Error("Invalid packed formula.");
            formulaIndex.push({ sheetId, row: Math.floor(at / 16384), column: at % 16384, expression });
        }
    }
    return { ...change, formulaIndex };
}
