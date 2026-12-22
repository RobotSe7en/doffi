import { SaxesParser } from "saxes";
import type { WorkbookFilterState, WorkbookSharedData, DocumentReadLimits } from "@doffi/core";
import { autoFilter } from "../../xlsx-export/tables.js";
import { FILTER_HIDDEN_NAMESPACE } from "../row-filter-extension.js";
import { openOpcFiles } from "../../ooxml/package.js";
import { attr, child, S, setXmlAttr } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { serializeXml } from "../../ooxml/serialize.js";
import { encodeUtf8 } from "../../ooxml/codecs.js";
export function patchWorksheetFilter(source: string, state: WorkbookFilterState, filtered: (row: number) => boolean, manual: (row: number) => boolean, rowCount: number, startRow = 0, firstRow = 0): string {
    const parser = new SaxesParser({ xmlns: true, position: true }), patches: {
        start: number;
        end: number;
        text: string;
    }[] = [], hiddenIndices: number[] = [];
    for (let i = startRow; i < rowCount; i++)
        if (filtered(i))
            hiddenIndices.push(i);
    let hiddenCursor = 0, afterData = -1;
    let depth = 0, prefix = "", autoStart = -1, autoEnd = -1, dataEnd = -1, row = firstRow - 1, rowOpen = 0, rowSelf = false, rowPrefix = "", extStart = -1;
    const q = (name: string) => prefix + name, marker = (p: string) => `<${p}extLst><${p}ext uri="${FILTER_HIDDEN_NAMESPACE}"><doffi:filterHidden xmlns:doffi="${FILTER_HIDDEN_NAMESPACE}"/></${p}ext></${p}extLst>`;
    parser.on("doctype", () => { throw new Error("DTD forbidden."); });
    parser.on("opentag", tag => {
        depth++;
        const start = source.lastIndexOf("<", parser.position - 1);
        if (depth === 1)
            prefix = tag.prefix ? tag.prefix + ":" : "";
        if (depth === 2 && tag.local === "autoFilter")
            autoStart = start;
        if (depth === 3 && tag.local === "row") {
            row = tag.attributes.r ? Number(tag.attributes.r.value) - 1 : row + 1;
            while (hiddenCursor < hiddenIndices.length && hiddenIndices[hiddenCursor]! < row) {
                const next = hiddenIndices[hiddenCursor++]!;
                patches.push({ start, end: start, text: `<${q("row")} r="${next + 1}" hidden="1">${marker(prefix)}</${q("row")}>` });
            }
            if (hiddenIndices[hiddenCursor] === row)
                hiddenCursor++;
            rowOpen = start;
            rowSelf = tag.isSelfClosing;
            rowPrefix = tag.prefix ? tag.prefix + ":" : "";
            const hidden = row < rowCount && (filtered(row) || manual(row)), head = source.slice(start, parser.position).replace(/\s+hidden\s*=\s*(["'])[\s\S]*?\1/g, "").replace(/\s*\/?>$/, end => (hidden ? ' hidden="1"' : "") + end);
            patches.push({ start, end: parser.position, text: head });
        }
        if (depth === 4 && tag.local === "extLst")
            extStart = start;
    });
    parser.on("closetag", tag => {
        if (depth === 2 && tag.local === "autoFilter")
            autoEnd = parser.position;
        if (depth === 2 && ["sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios"].includes(tag.local))
            afterData = parser.position;
        if (depth === 2 && tag.local === "sheetData")
            dataEnd = tag.isSelfClosing ? parser.position : source.lastIndexOf("</", parser.position - 1);
        if (depth === 4 && tag.local === "extLst" && extStart >= 0) {
            patches.push({ start: extStart, end: parser.position, text: "" });
            extStart = -1;
        }
        if (depth === 3 && tag.local === "row" && row < rowCount && filtered(row) && !manual(row)) {
            if (rowSelf) {
                const patch = patches.find(value => value.start === rowOpen)!;
                patch.text = patch.text.replace(/\/\s*>$/, ">") + marker(rowPrefix) + `</${rowPrefix}row>`;
            }
            else {
                const pos = source.lastIndexOf("</", parser.position - 1);
                patches.push({ start: pos, end: pos, text: marker(rowPrefix) });
            }
        }
        depth--;
    });
    parser.write(source).close();
    const written = state.autoFilter ? autoFilter(state.autoFilter).replace(/<(\/?)([A-Za-z][\w.-]*)/g, (_all, slash: string, name: string) => `<${slash}${q(name)}`) : "";
    if (autoStart >= 0)
        patches.push({ start: autoStart, end: autoEnd, text: written });
    else if (written) {
        const end = afterData >= 0 ? afterData : source.lastIndexOf("</");
        patches.push({ start: end, end, text: written });
    }
    // Implicit empty rows need native hidden records only when the criterion hides them.
    if (hiddenCursor < hiddenIndices.length) {
        if (dataEnd < 0)
            throw new Error("Missing sheetData.");
        const text = hiddenIndices.slice(hiddenCursor).map(row => `<${q("row")} r="${row + 1}" hidden="1">${marker(prefix)}</${q("row")}>`).join("");
        patches.push({ start: dataEnd, end: dataEnd, text });
    }
    patches.sort((a, b) => b.start - a.start || b.end - a.end);
    let result = source;
    for (const patch of patches)
        result = result.slice(0, patch.start) + patch.text + result.slice(patch.end);
    return result;
}
/** Built-in filter names and recalc flags are metadata; literals and unrelated XML survive. */
export function patchWorkbookFilterNames(files: Map<string, Uint8Array>, shared: WorkbookSharedData, states: ReadonlyMap<string, WorkbookFilterState>, limits: DocumentReadLimits, forceRecalculate: boolean): void {
    if (!states.size && !forceRecalculate)
        return;
    const opc = openOpcFiles(files, { limits }, { nodes: 0 }), part = shared.nativeWorkbookPart ?? opc.related("", "officeDocument");
    if (!part)
        throw new Error("Missing workbook.");
    const root = opc.read(part), names = child(root, "definedNames", S);
    let list = names;
    if (states.size && !list) {
        list = { name: "definedNames", uri: S, attrs: new Map(), namespaces: root.namespaces, content: [], part };
        const calculation = root.content.findIndex(item => typeof item !== "string" && item.name === "calcPr");
        root.content.splice(calculation < 0 ? root.content.length : calculation, 0, list);
    }
    for (const [sheetId, state] of states) {
        const index = shared.sheets.findIndex(sheet => sheet.sheetId === sheetId);
        if (index < 0)
            throw new Error("Unknown filter sheet.");
        list!.content.splice(0, list!.content.length, ...list!.content.filter(item => typeof item === "string" || item.name !== "definedName" || attr(item, "name", "") !== "_xlnm._FilterDatabase" || Number(attr(item, "localSheetId", "")) !== index));
        if (state.autoFilter) {
            const col = (index: number) => {
                let value = "";
                for (let n = index + 1; n; n = Math.floor((n - 1) / 26))
                    value = String.fromCharCode(65 + (n - 1) % 26) + value;
                return "$" + value;
            }, range = state.autoFilter.range, name = shared.sheets[index]!.name.replace(/'/g, "''"), expression = `'${name}'!${col(range.from.column)}$${range.from.row + 1}:${col(range.to.column)}$${range.to.row + 1}`;
            const node: XmlNode = { name: "definedName", uri: S, attrs: new Map([[" name", "_xlnm._FilterDatabase"], [" localSheetId", String(index)], [" hidden", "1"]]), namespaces: root.namespaces, content: [expression], part };
            list!.content.push(node);
        }
    }
    if (forceRecalculate) {
        let calc = child(root, "calcPr", S);
        if (!calc) {
            calc = { name: "calcPr", uri: S, attrs: new Map(), namespaces: root.namespaces, content: [], part };
            root.content.push(calc);
        }
        if (attr(calc, "calcMode", "") !== "autoNoTable") setXmlAttr(calc, " calcMode", "auto");
        setXmlAttr(calc, " fullCalcOnLoad", "1");
        setXmlAttr(calc, " forceFullCalc", "1");
    }
    files.set(part, encodeUtf8(serializeXml(root)));
}
