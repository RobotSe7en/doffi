import { SaxesParser } from "saxes";
import type { WorkbookV3AxisSize } from "@doffi/core";
/** Surgical dimension edits retain unrelated worksheet bytes and native cell
 * records. Column runs are expanded only into 16,384 shared references. */
export function patchWorksheetAxisSizes(source: string, sizes: readonly WorkbookV3AxisSize[], measurementWidth?: (index: number) => number, firstRow = 0): string {
  if (!sizes.length) return source;
  const rows = new Map<number, WorkbookV3AxisSize>(sizes.flatMap(size => size.axis === "row" && (size.pixels !== null || size.hidden !== undefined) ? [[size.index, size] as const] : []));
  const columns = sizes.filter(size => size.axis === "column" && (size.pixels !== null || size.hidden !== undefined)), planes: (string | undefined)[] = Array(16384);
  const parser = new SaxesParser({ xmlns: true, position: true }), patches: { start: number; end: number; text: string }[] = [];
  let prefix = "", depth = 0, colsStart = -1, colsEnd = -1, dataStart = -1, dataEnd = -1, dataOpen = "", dataName = "", colsOpen = "", colsName = "", dataSelf = false, rowIndex = firstRow - 1;
  const q = (name: string) => prefix + name;
  const strip = (head: string, keys: readonly string[]): string => {
    for (const key of keys) head = head.replace(new RegExp("\\s+" + key + "\\s*=\\s*([\"'])[\\s\\S]*?\\1", "g"), "");
    return head;
  };
  const apply = (head: string, size: WorkbookV3AxisSize, row: boolean): string => {
    let output = head;
    if (size.pixels !== null) { output = strip(output, row ? ["ht", "customHeight"] : ["width", "customWidth", "bestFit"]); const pixels = size.pixels; const width = pixels === 0 ? measurementWidth ? Math.round(measurementWidth(size.index) / 7 * 256) / 256 : Number(/\bwidth\s*=\s*["']([^"']+)/.exec(head)?.[1] ?? 8.43) : Math.round(pixels / 7 * 256) / 256; output = output.replace(/\s*\/?>$/, end => (row ? ` ht="${pixels * .75}" customHeight="1"` : ` width="${width}" customWidth="1"`) + end); }
    const hidden = size.hidden ?? (size.pixels !== null ? size.pixels === 0 : undefined);
    if (hidden !== undefined) { output = strip(output, ["hidden"]); if (hidden) output = output.replace(/\s*\/?>$/, end => ' hidden="1"' + end); }
    return output;
  };
  const rowXml = (index: number, size: WorkbookV3AxisSize) => apply(`<${q("row")} r="${index + 1}"/>`, size, true);
  parser.on("doctype", () => { throw new Error("DTD forbidden."); });
  parser.on("opentag", tag => {
    depth++; const start = source.lastIndexOf("<", parser.position - 1), head = source.slice(start, parser.position);
    if (depth === 1) prefix = tag.prefix ? tag.prefix + ":" : "";
    if (depth === 2 && tag.local === "cols") { colsStart = start; colsOpen = head; colsName = tag.name; }
    if (depth === 3 && tag.local === "col") {
      const from = Number(tag.attributes.min?.value), to = Number(tag.attributes.max?.value);
      if (!Number.isInteger(from) || !Number.isInteger(to) || from < 1 || to < from || to > 16384) throw new Error("Invalid native column run.");
      for (let index = from - 1; index < to; index++) planes[index] = head;
    }
    if (depth === 2 && tag.local === "sheetData") { dataStart = start; dataOpen = head; dataName = tag.name; dataSelf = tag.isSelfClosing; }
    if (depth === 3 && tag.local === "row") {
      rowIndex = tag.attributes.r ? Number(tag.attributes.r.value) - 1 : rowIndex + 1;
      const before = [...rows.keys()].filter(index => index < rowIndex).sort((a, b) => a - b);
      if (before.length) patches.push({ start, end: start, text: before.map(index => { const xml = rowXml(index, rows.get(index)!); rows.delete(index); return xml; }).join("") });
      const size = rows.get(rowIndex);
      if (size !== undefined) {
        const text = apply(head, size, true);
        patches.push({ start, end: parser.position, text }); rows.delete(rowIndex);
      }
    }
  });
  parser.on("closetag", tag => {
    if (depth === 2 && tag.local === "cols") colsEnd = parser.position;
    if (depth === 2 && tag.local === "sheetData") dataEnd = dataSelf ? parser.position : source.lastIndexOf("<", parser.position - 1);
    depth--;
  });
  parser.write(source).close();
  if (dataStart < 0 || dataEnd < 0) throw new Error("Missing native worksheet data.");
  const pending = [...rows].sort(([a], [b]) => a - b).map(([index, pixels]) => rowXml(index, pixels)).join("");
  if (pending) patches.push(dataSelf ? { start: dataStart, end: dataEnd, text: dataOpen.replace(/\s*\/>$/, ">") + pending + `</${dataName}>` } : { start: dataEnd, end: dataEnd, text: pending });
  if (columns.length) {
    for (const size of columns) {
      const head = strip(planes[size.index] ?? `<${q("col")}/>`, ["min", "max"]);
      planes[size.index] = apply(head, size, false);
    }
    const runs: string[] = [];
    for (let index = 0; index < planes.length;) {
      const head = planes[index]; if (!head) { index++; continue; }
      const from = index; while (index + 1 < planes.length && planes[index + 1] === head) index++;
      runs.push(strip(head, ["min", "max"]).replace(/\s*\/?>$/, ` min="${from + 1}" max="${index + 1}"/>`)); index++;
    }
    const text = (colsStart >= 0 ? colsOpen.replace(/\s*\/>$/, ">") : `<${q("cols")}>`) + runs.join("") + `</${colsStart >= 0 ? colsName : q("cols")}>`;
    patches.push(colsStart >= 0 ? { start: colsStart, end: colsEnd, text } : { start: dataStart, end: dataStart, text });
  }
  let output = source;
  for (const patch of patches.sort((a, b) => b.start - a.start || b.end - a.end)) output = output.slice(0, patch.start) + patch.text + output.slice(patch.end);
  return output;
}
