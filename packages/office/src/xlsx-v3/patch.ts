import { SaxesParser } from "saxes";
import { parseWorkbookFormula, printWorkbookFormula } from "@doffi/core";
import type { WorkbookV3Cell } from "@doffi/core";
const escape = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
function address(row: number, column: number): string {
    let name = "";
    for (let n = column + 1; n; n = Math.floor((n - 1) / 26))
        name = String.fromCharCode(65 + (n - 1) % 26) + name;
    return name + (row + 1);
}
// Excel's editable shorthand is not a stored current-row selector. Use the
// formula parser to leave literal text, quoted names and escapes intact.
export function nativeFormula(expression:string,row:number,column:number):string {
    if (!expression.includes("[@")) return expression.slice(1);
    const origin={row,column};
    return printWorkbookFormula(parseWorkbookFormula(expression,origin),origin).slice(1);
}
function cellXml(row: number, column: number, cell: WorkbookV3Cell, prefix: string): string { const q = (name: string) => prefix + name, v = cell.value, formula = cell.formula ? `<${q("f")}>${escape(nativeFormula(cell.formula,row,column))}</${q("f")}>` : "", type = cell.error ? ' t="e"' : typeof v === "string" ? cell.formula ? ' t="str"' : ' t="inlineStr"' : typeof v === "boolean" ? ' t="b"' : "", style = cell.styleId ? ` s="${cell.styleId}"` : ""; return `<${q("c")} r="${address(row, column)}"${type}${style}>${formula}${typeof v === "string" && !cell.formula ? `<${q("is")}><${q("t")} xml:space="preserve">${escape(v)}</${q("t")}></${q("is")}>` : v === null ? "" : `<${q("v")}>${escape(typeof v === "boolean" ? v ? "1" : "0" : String(v))}</${q("v")}>`}</${q("c")}>`; }
function preserveCellResidual(original: string, replacement: string): string {
    const parser = new SaxesParser({ xmlns: false, position: true });
    let depth = 0, openEnd = 0, start = -1;
    const residual: string[] = [];
    parser.on("opentag", tag => {
        depth++;
        if (depth === 1)
            openEnd = parser.position;
        else if (depth === 2 && !["f", "v", "is"].includes(tag.name.split(":").pop()!))
            start = original.lastIndexOf("<", parser.position - 1);
    });
    parser.on("closetag", () => {
        if (depth === 2 && start >= 0) {
            residual.push(original.slice(start, parser.position));
            start = -1;
        }
        depth--;
    });
    parser.write(original).close();
    const opening = original.slice(0, openEnd), attributes: string[] = [];
    for (const match of opening.matchAll(/\s+([A-Za-z_][\w:.-]*)\s*=\s*(["'])([\s\S]*?)\2/g))
        if (!["r", "s", "t"].includes(match[1]!))
            attributes.push(match[0]);
    const end = replacement.indexOf(">"), close = replacement.lastIndexOf("</");
    return replacement.slice(0, end) + attributes.join("") + replacement.slice(end, close) + residual.join("") + replacement.slice(close);
}
/** Patch only changed cell records. Native row attributes, namespaces, rich strings,
 * tables, rules, extensions and drawing/comment links remain byte-for-byte. */
export function patchWorksheetCells(source: string, edits: ReadonlyMap<string, WorkbookV3Cell>, firstRow = 0): string {
    const byRow = new Map<number, Map<number, WorkbookV3Cell>>();
    for (const [id, cell] of edits) {
        const [r, c] = id.split(".").map(Number), row = byRow.get(r!) ?? new Map();
        row.set(c!, cell);
        byRow.set(r!, row);
    }
    const desiredRows = [...byRow.keys()].sort((a, b) => a - b), anchors = new Map<number, number>();
    let nextDesired = 0;
    const parser = new SaxesParser({ xmlns: true, position: true }), patches: {
        start: number;
        end: number;
        text: string;
    }[] = [], rows: {
        row: number;
        start: number;
        openEnd: number;
        end: number;
        closeStart: number;
        cells: {
            column: number;
            start: number;
            end: number;
        }[];
        prefix: string;
        selfClosing: boolean;
    }[] = [];
    let rowNumber = firstRow - 1, current: typeof rows[number] | undefined, cellStart = 0, cellColumn = -1, dataEnd = -1, dataPrefix = "", dataSelfClosing = false, dataStart = 0, dataOpenEnd = 0;
    parser.on("doctype", () => { throw new Error("DTD forbidden."); });
    parser.on("error", error => { throw error; });
    parser.on("opentag", tag => {
        const start = source.lastIndexOf("<", parser.position - 1), prefix = tag.prefix ? tag.prefix + ":" : "";
        if (tag.local === "sheetData") {
            dataStart = start;
            dataOpenEnd = parser.position;
            dataPrefix = prefix;
            dataSelfClosing = tag.isSelfClosing;
        }
        else if (tag.local === "row") {
            const raw = tag.attributes.r;
            rowNumber = raw ? Number(raw.value) - 1 : rowNumber + 1;
            while (nextDesired < desiredRows.length && desiredRows[nextDesired]! < rowNumber)
                anchors.set(desiredRows[nextDesired++]!, start);
            if (desiredRows[nextDesired] === rowNumber)
                nextDesired++;
            current = byRow.has(rowNumber) ? { row: rowNumber, start, openEnd: parser.position, end: 0, closeStart: 0, cells: [], prefix, selfClosing: tag.isSelfClosing } : undefined;
            if (current)
                rows.push(current);
            cellColumn = -1;
        }
        else if (tag.local === "c" && current) {
            cellStart = start;
            const r = tag.attributes.r?.value, match = r ? /^([A-Z]+)[1-9]\d*$/.exec(r) : undefined;
            if (match) {
                let c = 0;
                for (const letter of match[1]!)
                    c = c * 26 + letter.charCodeAt(0) - 64;
                cellColumn = c - 1;
            }
            else
                cellColumn++;
        }
    });
    parser.on("closetag", tag => {
        if (tag.local === "c" && current)
            current.cells.push({ column: cellColumn, start: cellStart, end: parser.position });
        else if (tag.local === "row" && current) {
            current.end = parser.position;
            current.closeStart = current.selfClosing ? current.openEnd : source.lastIndexOf("</", parser.position - 1);
            current = undefined;
        }
        else if (tag.local === "sheetData")
            dataEnd = tag.isSelfClosing ? dataOpenEnd : source.lastIndexOf("</", parser.position - 1);
    });
    parser.write(source).close();
    for (const row of rows) {
        const changes = byRow.get(row.row);
        if (!changes)
            continue;
        byRow.delete(row.row);
        const existing = new Map(row.cells.map(c => [c.column, c]));
        const inserts: {
            column: number;
            text: string;
        }[] = [];
        for (const [column, value] of changes) {
            const old = existing.get(column);
            if (old)
                patches.push({ start: old.start, end: old.end, text: preserveCellResidual(source.slice(old.start, old.end), cellXml(row.row, column, value, row.prefix)) });
            else
                inserts.push({ column, text: cellXml(row.row, column, value, row.prefix) });
        }
        if (row.selfClosing && inserts.length) {
            const head = source.slice(row.start, row.openEnd).replace(/\/\s*>$/, " >");
            patches.push({ start: row.start, end: row.end, text: head + inserts.sort((a, b) => a.column - b.column).map(i => i.text).join("") + `</${row.prefix}row>` });
        }
        else
            for (const insert of inserts.sort((a, b) => b.column - a.column)) {
                const next = row.cells.find(c => c.column > insert.column);
                patches.push({ start: next?.start ?? row.closeStart, end: next?.start ?? row.closeStart, text: insert.text });
            }
    }
    const additions = [...byRow].sort(([a], [b]) => a - b);
    if (dataEnd < 0)
        throw new Error("Worksheet has no cell table.");
    if (dataSelfClosing && additions.length) {
        patches.push({ start: dataStart, end: dataOpenEnd, text: source.slice(dataStart, dataOpenEnd).replace(/\/\s*>$/, " >") + additions.map(([row, cells]) => `<${dataPrefix}row r="${row + 1}">${[...cells].sort(([a], [b]) => a - b).map(([column, cell]) => cellXml(row, column, cell, dataPrefix)).join("")}</${dataPrefix}row>`).join("") + `</${dataPrefix}sheetData>` });
    }
    else
        for (const [row, cells] of [...additions].reverse()) {
            const pos = anchors.get(row) ?? dataEnd;
            patches.push({ start: pos, end: pos, text: `<${dataPrefix}row r="${row + 1}">${[...cells].sort(([a], [b]) => a - b).map(([column, cell]) => cellXml(row, column, cell, dataPrefix)).join("")}</${dataPrefix}row>` });
        }
    patches.sort((a, b) => b.start - a.start || b.end - a.end);
    // Repeated slicing of the progressively patched worksheet is quadratic
    // for a whole range. Preserve same-position insertion order in one pass.
    const parts: string[] = [];
    let offset = 0;
    for (let i = patches.length - 1; i >= 0; i--) {
        const patch = patches[i]!;
        if (patch.start < offset) throw new Error("Overlapping cell patches.");
        parts.push(source.slice(offset, patch.start), patch.text);
        offset = patch.end;
    }
    parts.push(source.slice(offset));
    return parts.join("");
}
