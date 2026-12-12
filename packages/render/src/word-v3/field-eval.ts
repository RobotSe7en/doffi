import { DocumentError, wordSequenceInstruction } from "@doffi/core";
import type { DeepReadonly, WordChunkDescriptor, WordChunkView, WordDocumentMetadata, WordMetadata, WordNodeView, WordSourceNode, WordStyles } from "@doffi/core";
import { applyWordFieldSwitches, evaluateBibliographyField, evaluateCitationField, evaluateIfOrCompare, evaluateSymbolField, formatIndexField, formatToaField, parseXeInstruction, parseTaInstruction, tokenizeWordFieldArgs } from "../word-fields-eval.js";
import { evaluateWordExpression, evaluateWordTableFormula, evaluateWordTableFormulaFromNode, formatWordDatePicture } from "../word-table-formulas.js";
import { DEFAULT_RENDER_LIMITS } from "../contracts.js";
import { markViewNode, ownViewStyle, hideFromViewSelection } from "../view-nodes.js";
import { wordV3FieldsFromRecords } from "./field-records.js";

type WordV3Field = DeepReadonly<WordMetadata["fields"][number]>;
export interface WordV3FieldContext {
  readonly metadata?: DeepReadonly<WordDocumentMetadata>;
  readonly word?: DeepReadonly<WordMetadata> | undefined;
  readonly now?: Date;
  readonly fields?: readonly WordV3Field[];
  readonly fieldMap?: ReadonlyMap<string, WordV3Field>;
  readonly citationOrder?: { readonly tags: readonly string[]; readonly order: ReadonlyMap<string, number> };
  readonly fieldId?: string;
  readonly pageForField?: (fieldId: string) => { readonly number: number; readonly label: string };
  readonly documentText?: string;
  readonly seqValues?: ReadonlyMap<string, number>;
  readonly tableNode?: WordNodeView;
  readonly cellNodeId?: string;
  readonly tableElement?: HTMLElement;
  readonly resolve?: (kind: string, instruction: string, fieldId?: string) => string | undefined;
}
export function buildWordV3CitationOrder(fields: readonly WordV3Field[]): NonNullable<WordV3FieldContext["citationOrder"]> {
  const tags: string[] = [], order = new Map<string, number>();
  for (const item of fields) {
    const match = /^\s*CITATION\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(item.instruction), tag = match?.[1] ?? match?.[2];
    if (tag && !order.has(tag)) { tags.push(tag); order.set(tag, order.size + 1); }
  }
  return { tags, order };
}
/** One bounded evaluator serves chunk text and page/story projections. An
 * unresolved or over-deep instruction retains its native cached result. */
export function evaluateWordV3FieldInstruction(instruction: string, context: WordV3FieldContext = {}): string | undefined {
  const fields = context.fields ?? context.word?.fields ?? context.metadata?.word?.fields ?? [], byId = context.fieldMap ?? new Map(fields.map(field => [field.nodeId, field]));
  let citationOrder: WordV3FieldContext["citationOrder"];
  const substitution = (before: string, value: string, parent: string): string => {
    if (!/^\s*(?:IF|COMPARE)\b/i.test(parent)) return value;
    let quoted = false;
    for (let i = 0; i < before.length; i++) { if (before[i] === "\\") i++; else if (before[i] === '"') quoted = !quoted; }
    const escaped = value.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
    return quoted ? escaped : '"' + escaped + '"';
  };
  const evaluate = (raw: string, fieldId: string | undefined, depth: number): string | undefined => {
    if (depth >= 8 || raw.length > 65536) return undefined;
    let resolved = raw;
    const field = fieldId ? byId.get(fieldId) : undefined;
    for (const nested of [...field?.instructionFields ?? []].sort((a, b) => b.offset - a.offset)) {
      const child = byId.get(nested.fieldNodeId); if (!child) return undefined;
      const value = evaluate(child.instruction, child.nodeId, depth + 1); if (value === undefined) return undefined;
      resolved = resolved.slice(0, nested.offset) + substitution(resolved.slice(0, nested.offset), value, raw) + resolved.slice(nested.offset);
    }
    // Parse outer braces recursively, so the depth budget counts actual
    // nesting rather than merely the number of sibling substitutions.
    for (let count = 0; resolved.includes("{") && count < 64; count++) {
      const start = resolved.indexOf("{"); let nesting = 1, end = start + 1;
      for (; end < resolved.length && nesting; end++) { if (resolved[end] === "{") nesting++; else if (resolved[end] === "}") nesting--; }
      if (nesting) return undefined;
      const value = evaluate(resolved.slice(start + 1, end - 1).trim(), undefined, depth + 1); if (value === undefined) return undefined;
      resolved = resolved.slice(0, start) + substitution(resolved.slice(0, start), value, raw) + resolved.slice(end);
    }
    if (resolved.includes("{")) return undefined;
    const kind = resolved.trim().startsWith("=") ? "=" : resolved.trim().split(/\s+/)[0]?.toUpperCase() ?? "", word = context.word ?? context.metadata?.word;
    if (kind === "=") {
      // The table evaluator owns numeric pictures; applying \# a second time
      // changes percentages and literal prefixes.
      const value = context.tableNode && context.cellNodeId ? evaluateWordTableFormulaFromNode(resolved, context.tableNode, context.cellNodeId)
        : context.tableElement ? evaluateWordTableFormula(resolved, context.tableElement) : evaluateWordExpression(resolved);
      return value === undefined ? undefined : applyWordFieldSwitches(value, resolved.replace(/\\#\s+(?:"[^"]*"|[^\s\\]+)/g, ""));
    }
    let value: string | undefined;
    if (kind === "IF" || kind === "COMPARE") value = evaluateIfOrCompare(resolved, kind === "COMPARE");
    else if (kind === "QUOTE") {
      const args = tokenizeWordFieldArgs(resolved.replace(/^\s*QUOTE\s*/i, "")), parts: string[] = [];
      for (let i = 0; i < args.length; i++) { if (/^\\[a-z*#@]$/i.test(args[i]!)) i++; else parts.push(args[i]!); }
      value = parts.join(" ");
    } else if (kind === "SYMBOL") value = evaluateSymbolField(resolved);
    else if (kind === "DATE" || kind === "TIME") return applyWordFieldSwitches(formatWordDatePicture(context.now ?? new Date(), resolved, kind === "TIME"), resolved.replace(/\\@\s+(?:"[^"]*"|[^\s\\]+)/g, ""));
    else if (kind === "TITLE") value = context.metadata?.title ?? "";
    else if (kind === "AUTHOR" || kind === "LASTSAVEDBY") value = word?.properties?.creator ?? "";
    else if (kind === "SUBJECT") value = word?.properties?.subject ?? "";
    else if (kind === "KEYWORDS") value = word?.properties?.keywords ?? "";
    else if (kind === "DOCPROPERTY") {
      const name = (tokenizeWordFieldArgs(resolved.replace(/^\s*DOCPROPERTY\s*/i, ""))[0] ?? "").toLowerCase();
      const properties: Readonly<Record<string, string | undefined>> = { title: context.metadata?.title, author: word?.properties?.creator, creator: word?.properties?.creator, lastsavedby: word?.properties?.creator, subject: word?.properties?.subject, keywords: word?.properties?.keywords, comments: word?.properties?.description, description: word?.properties?.description, category: word?.properties?.category };
      value = (Object.prototype.hasOwnProperty.call(properties, name) ? properties[name] : undefined) ?? context.resolve?.("DOCPROPERTY", resolved, fieldId);
    } else if (kind === "SEQ") {
      if (/\\h\b/i.test(resolved) && !/\\\*\s+/i.test(resolved)) return "";
      const number = fieldId ? context.seqValues?.get(fieldId) : undefined;
      if (number !== undefined) value = String(number);
    } else if (kind === "CITATION" || kind === "BIBLIOGRAPHY") {
      const { tags, order } = citationOrder ?? (citationOrder = context.citationOrder ?? buildWordV3CitationOrder(fields));
      value = kind === "CITATION" ? evaluateCitationField(resolved, word, order) : evaluateBibliographyField(word, tags);
    } else if (kind === "INDEX") {
      value = formatIndexField(fields.flatMap(item => {
        if (!/^\s*XE\s+/i.test(item.instruction)) return [];
        const parsed = parseXeInstruction(item.instruction), page = context.pageForField?.(item.nodeId) ?? { number: 1, label: "1" };
        return parsed ? [{ ...parsed, pageNumber: page.number, pageLabel: page.label }] : [];
      }), resolved);
    } else if (kind === "TOA") {
      value = formatToaField(fields.flatMap(item => {
        if (!/^\s*TA\s+/i.test(item.instruction)) return [];
        const parsed = parseTaInstruction(item.instruction), page = context.pageForField?.(item.nodeId) ?? { number: 1, label: "1" };
        return parsed ? [{ ...parsed, pageNumber: page.number, pageLabel: page.label }] : [];
      }), resolved);
    } else if (kind === "FILENAME") value = (context.metadata?.title?.trim() || "文档") + ".docx";
    else if (kind === "TEMPLATE") value = word?.template?.name || word?.template?.target || "Normal.dotm";
    else if ((kind === "NUMWORDS" || kind === "NUMCHARS") && context.documentText !== undefined) value = String(kind === "NUMCHARS" ? context.documentText.replace(/\s/g, "").length : (context.documentText.match(/[\p{Script=Han}]|[\p{L}\p{N}]+(?:['’][\p{L}\p{N}]+)*/gu) ?? []).length);
    else if (kind === "XE" || kind === "TA" || kind === "SET" || kind === "TC") return "";
    else value = context.resolve?.(kind, resolved, fieldId);
    return value === undefined ? undefined : applyWordFieldSwitches(value, resolved);
  };
  return evaluate(instruction, context.fieldId, 0);
}

/** Keep every result owner and source identity. A multi-run field paints once. */
export function paintWordV3FieldResult(scope: HTMLElement, field: WordV3Field, value: string, maxNodes: number = DEFAULT_RENDER_LIMITS.maxNodes): void {
  const ids = field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId];
  for (let index = 0; index < ids.length; index++) {
    for (const target of scope.querySelectorAll<HTMLElement>('[data-node-id="' + CSS.escape(ids[index]!) + '"]')) {
      // Explicitly refreshed directories own line identities and pagination.
      // Preserve that committed structure instead of flattening its labels.
      if (!target.hasAttribute("data-word-auto-field") && (target.matches(".sdk-field-lines") || target.querySelector(".sdk-field-lines"))) continue;
      const kind = field.instruction.trim().split(/\s+/)[0]?.toUpperCase();
      if (!index && kind && ["INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind)) {
        paintWordV3Directory(scope, target, value, kind, field.instruction, maxNodes); continue;
      }
      const text = index ? "" : value;
      if (target.textContent === text) continue;
      const source = target.querySelector<HTMLElement>("[data-word-source-node]");
      if (!source) { target.textContent = text; continue; }
      // Retain every source/run/script element and its exact UTF-16 identity,
      // including an emptied multi-run suffix. Only derived text changes.
      const walker = target.ownerDocument.createTreeWalker(target, 4);
      let first = true;
      for (let child = walker.nextNode(); child; child = walker.nextNode()) {
        child.nodeValue = first ? text : ""; first = false;
      }
      if (first) source.appendChild(target.ownerDocument.createTextNode(text));
    }
  }
}
/** Directory rows are derived view content. Their source field remains one
 * current Kernel item; no generated row or leader is serialized as source. */
function paintWordV3Directory(scope: HTMLElement, target: HTMLElement, value: string, kind: string, instruction: string, maxNodes: number): void {
  if (target.dataset.wordAutoField === value) return;
  const document = target.ownerDocument, lines = value.split("\n");
  const cost = lines.reduce((total, line) => total + (kind === "TOA" && line.includes("\t") ? 4 : 1), 0);
  if (scope.querySelectorAll("*").length - target.querySelectorAll("*").length + cost > maxNodes) throw new DocumentError("ResourceLimitExceeded", "Derived Word directory exceeds the measurement node budget.");
  target.dataset.wordAutoField = value; target.classList.add("sdk-field-display", "sdk-field-lines");
  ownViewStyle(target, "display", "width", "column-count", "white-space"); target.style.display = "block"; target.style.width = "100%";
  const columns = kind === "INDEX" ? /\\c\s+(?:"(\d+)"|(\d+))/i.exec(instruction) : undefined;
  target.style.columnCount = columns ? String(Math.min(4, Math.max(1, Number(columns[1] ?? columns[2])))) : "";
  const rows = lines.map(line => {
    const row = markViewNode(document.createElement("div")); row.className = "sdk-field-line";
    row.style.cssText = "display:block;width:100%;min-height:1em;break-inside:avoid";
    const tab = line.lastIndexOf("\t");
    if (kind === "TOA" && tab >= 0) {
      row.classList.add("sdk-toa-entry"); row.style.display = "flex"; row.style.alignItems = "baseline"; row.style.paddingLeft = "18pt";
      const label = document.createElement("span"), leader = document.createElement("span"), page = document.createElement("span");
      label.className = "sdk-toa-label"; label.textContent = line.slice(0, tab);
      leader.className = "sdk-field-line-leader sdk-toa-leader"; leader.setAttribute("aria-hidden", "true"); hideFromViewSelection(leader);
      leader.style.cssText = "flex:1;min-width:12pt;border-bottom:1pt dotted currentColor;margin:0 4pt;opacity:.75;height:0;align-self:baseline";
      page.className = "sdk-toa-pages"; page.textContent = line.slice(tab + 1); page.style.whiteSpace = "nowrap"; row.append(label, leader, page);
    } else { if (kind === "TOA") row.classList.add("sdk-toa-heading"); row.textContent = line; }
    return row;
  });
  target.replaceChildren(...rows);
}
/** Field ordering is derived from the complete loaded data chunk, including
 * preceding bounded batches and omitted rows. No earlier chunk is read. */
export function composeWordV3ChunkFields(document: Document, scope: HTMLElement, view: WordChunkView, styles: WordStyles, descriptor: WordChunkDescriptor, maxNodes: number = DEFAULT_RENDER_LIMITS.maxNodes): void {
  const fields = wordV3FieldsFromRecords(styles.word.metadata.word?.fields ?? [], view.records), order = new Map<string, number>();
  const source = (node: WordSourceNode): void => {
    if (node.kind !== "element") return;
    const id = node.attributes["data-node-id"]; if (id && !order.has(id)) order.set(id, order.size);
    node.children.forEach(source);
  };
  const walk = (node: WordNodeView): void => {
    if (!order.has(node.nodeId)) order.set(node.nodeId, order.size);
    for (const run of node.runs ?? []) { run.path.forEach(source); if (run.embed) source(run.embed.source); }
    node.children.forEach(walk);
  }; view.blocks.forEach(walk);
  const fieldMap = new Map(fields.map(field => [field.nodeId, field]));
  const instructionOnly = new Set(fields.flatMap(field => field.instructionFields?.map(item => item.fieldNodeId) ?? []));
  const local = fields.filter(field => order.has(field.nodeId)).sort((a, b) => order.get(a.nodeId)! - order.get(b.nodeId)!);
  const counters = new Map(Object.entries(descriptor.seqStart ?? {})), seqValues = new Map<string, number>();
  for (const field of local) {
    const seq = wordSequenceInstruction(field.instruction); if (!seq) continue;
    const previous = counters.get(seq.key) ?? 0, next = seq.repeat ? previous : seq.reset ?? previous + 1;
    counters.set(seq.key, next); seqValues.set(field.nodeId, next);
  }
  let citationOrder: WordV3FieldContext["citationOrder"];
  for (const field of local) {
    // Instruction subfields are operands, never a second visible result.
    // Keep their source owners; the evaluator reads definitions, not this DOM.
    if (instructionOnly.has(field.nodeId)) { paintWordV3FieldResult(scope, field, "", maxNodes); continue; }
    if (field.locked) continue;
    const ids = field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId];
    const target = ids.map(id => scope.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(id) + '"]')).find(Boolean);
    if (!target) continue;
    const cell = target.closest<HTMLTableCellElement>("td[data-node-id],th[data-node-id]"), table = cell?.closest<HTMLTableElement>("table[data-node-id]");
    const tableNode = table?.dataset.nodeId ? view.nodes.get(table.dataset.nodeId) : undefined;
    const value = evaluateWordV3FieldInstruction(field.instruction, { metadata: styles.word.metadata, word: styles.word.metadata.word, fields, fieldMap, get citationOrder() { return citationOrder ?? (citationOrder = buildWordV3CitationOrder(fields)); }, fieldId: field.nodeId, seqValues, ...(tableNode && cell?.dataset.nodeId ? { tableNode, cellNodeId: cell.dataset.nodeId } : table ? { tableElement: target } : {}) });
    if (value !== undefined) paintWordV3FieldResult(scope, field, value, maxNodes);
  }
  // DOMParser and element creation always belong to the host realm. Keeping
  // document in this signature makes the composer usable with scoped facades.
  void document;
}
