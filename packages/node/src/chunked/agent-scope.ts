import { presentationDefinitionScope, DocumentError, WorkbookKernelSession, workbookTileId } from "@doffi/core";
import type { DocumentKernelState, ItemId, ItemSpan, OpEnvelope, VersionVector } from "@doffi/core";
import type { AgentPatchOperation, SemanticChunkSelector, SemanticNode } from "./agent-bridge.js";

export interface AgentReadTarget {
    readonly chunkId: string;
    readonly nodeId: string;
    readonly marks?: ReturnType<DocumentKernelState["markVersions"]>;
    readonly registers: Readonly<Record<string, ItemId>>;
    readonly text: readonly ItemSpan[];
}
export interface AgentReadScope {
    readonly documentId: string;
    readonly versionVector: VersionVector;
    readonly selector: SemanticChunkSelector;
    readonly targets: readonly AgentReadTarget[];
    readonly definition?: import("./presentation-definitions.js").PresentationDefinitionScope;
}
export function cellTarget(session: WorkbookKernelSession, sheetId: string, row: number, column: number): AgentReadTarget {
    const chunkId = workbookTileId(sheetId, row >>> 8, column >>> 5);
    const stamp = WorkbookKernelSession.loadedCellVersion(session, chunkId, row, column);
    const structure = session.getStyles().workbook.catalogStamp?.parts?.structure;
    return { chunkId, nodeId: row + "." + column, text: [], registers: {
        ...(stamp ? { cell: { actor: stamp.actor, seq: stamp.seq } } : {}),
        ...(structure ? { structure: structure.opId } : {}),
    } };
}
export function nodeTargets(kernel: DocumentKernelState, chunkId: string, nodes: readonly SemanticNode[], out: AgentReadTarget[]): void {
    function visit(node: SemanticNode): ItemSpan[] {
        const children = node.children.flatMap(visit);
        const text = node.itemIds?.length ? node.itemIds.map(run => ({ start: run.start, length: run.text.length })) : children;
        const last = text[text.length - 1];
        const marks = last ? kernel.markVersions(chunkId, text[0]!.start,
            { actor: last.start.actor, seq: last.start.seq + last.length - 1 }) : [];
        out.push({ chunkId, nodeId: node.nodeId, registers: kernel.registerVersions(chunkId, node.nodeId), text, ...(marks.length ? { marks } : {}) });
        return text;
    }
    for (const node of nodes) visit(node);
}
function conflict(): never { throw new DocumentError("RevisionConflict", "The scoped target or one of its dependencies changed. Regenerate the proposal."); }
function same(a?: ItemId, b?: ItemId): boolean { return a === b || !!a && !!b && a.actor === b.actor && a.seq === b.seq; }
function key(chunkId: string, nodeId: string): string { return chunkId.length + ":" + chunkId + nodeId; }
function index(scope: AgentReadScope): Map<string, AgentReadTarget> {
    return new Map(scope.targets.map(t => {
        if (t.text.some(span => !Number.isSafeInteger(span.length) || span.length < 1)) conflict();
        return [key(t.chunkId, t.nodeId), t];
    }));
}
function anchor(spans: readonly ItemSpan[], offset: number): ItemId | undefined {
    if (!Number.isSafeInteger(offset) || offset < 0) return undefined;
    for (const span of spans) {
        if (offset < span.length) return { actor: span.start.actor, seq: span.start.seq + offset };
        offset -= span.length;
    }
    return undefined;
}
function position(spans: readonly ItemSpan[], id: ItemId, cursor = { index: 0, offset: 0 }): number {
    while (cursor.index < spans.length) {
        const span = spans[cursor.index]!;
        if (span.start.actor === id.actor && id.seq >= span.start.seq && id.seq - span.start.seq < span.length)
            return cursor.offset + id.seq - span.start.seq;
        cursor.offset += span.length;
        cursor.index++;
    }
    return conflict();
}
/** Compare identities over the requested interval, independently of run splits. */
function rebase(old: readonly ItemSpan[], current: readonly ItemSpan[], from: number, to: number): number {
    if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || from > to) conflict();
    const first = anchor(old, from);
    if (from === to) {
        if (first) return position(current, first);
        if (from === 0 && !old.length && !current.length) return 0;
        return position(current, anchor(old, from - 1) ?? conflict()) + 1;
    }
    if (!first || from > to || !anchor(old, to - 1)) return conflict();
    const start = position(current, first);
    let a = from, b = start, i = 0, j = 0;
    for (let rest = to - from; rest > 0;) {
        while (old[i] && a >= old[i]!.length) a -= old[i++]!.length;
        while (current[j] && b >= current[j]!.length) b -= current[j++]!.length;
        const x = old[i], y = current[j];
        if (!x || !y || x.start.actor !== y.start.actor || x.start.seq + a !== y.start.seq + b) conflict();
        const n = Math.min(rest, x.length - a, y.length - b);
        a += n; b += n; rest -= n;
    }
    return start;
}
function sliceSpans(text: readonly ItemSpan[], from: number, to: number): ItemSpan[] {
    const spans: ItemSpan[] = [];
    let offset = 0;
    for (const span of text) {
        if (offset >= to) break;
        const a = Math.max(offset, from), b = Math.min(offset + span.length, to);
        if (b > a) spans.push({ start: { actor: span.start.actor, seq: span.start.seq + a - offset }, length: b - a });
        offset += span.length;
    }
    return spans;
}
function replaceSpans(text: readonly ItemSpan[], from: number, to: number, inserted: ItemSpan): ItemSpan[] {
    const result = sliceSpans(text, 0, from);
    if (inserted.length) result.push(inserted);
    return result.concat(sliceSpans(text, to, Infinity));
}
export function rebaseChanges(scope: AgentReadScope, current: AgentReadScope, changes: readonly AgentPatchOperation[]): AgentPatchOperation[] {
    if (scope.documentId !== current.documentId) conflict();
    const before = index(scope), after = index(current);
    const owners = new Map(scope.targets.map(t => [t.nodeId, t.chunkId]));
    const editing = new Set<string>(), fields = new Map<string, Set<string>>();
    // Offsets are sequential within a patch. The same temporary identities on
    // both sides let later operations straddle a replacement and original text.
    // Empty actor names are outside the ItemId domain and never leave this pass.
    const drafts = new Map<string, { old: readonly ItemSpan[]; now: readonly ItemSpan[] }>();
    let sequence = 1;
    const result = changes.map(change => {
        if (change.op === "structure") {
            // The scope establishes the source sheet and its structure clock.
            // Structural authority is independently granted by the host.
            if (!("cells" in scope.selector) || scope.selector.cells.sheetId !== change.command?.sheetId || !scope.targets.length)
                conflict();
            return change;
        }
        if (change.op === "definition") {
            const previous = scope.definition, latest = current.definition;
            if (!previous || !latest || previous.target !== presentationDefinitionScope(change.definition)
                || previous.target !== latest.target || Object.keys(previous.versions).some(key => previous.versions[key] !== latest.versions[key]))
                conflict();
            return change;
        }
        if (change.op === "notes") {
            if ("objects" in scope.selector || !scope.targets.some(t => t.chunkId === change.chunkId)) conflict();
            return change;
        }
        const nodeId = change.op === "cell" ? change.row + "." + change.column : change.nodeId;
        const owner = change.op === "cell" ? workbookTileId(change.sheetId, change.row >>> 8, change.column >>> 5)
            : ("chunkId" in change && change.chunkId) || owners.get(nodeId) || conflict();
        const id = key(owner, nodeId), previous = before.get(id), latest = after.get(id);
        if (!previous || !latest) conflict();
        if (change.op === "object") {
            const keys = fields.get(id) ?? new Set<string>();
            for (const field of Object.keys(change.properties)) keys.add(["fillColor","strokeColor","fillOpacity","strokeWidth"].includes(field) ? "attr:style" : field);
            fields.set(id, keys);
        }
        if (change.op !== "replaceText" && change.op !== "formatText" && change.op !== "wordComment") return change;
        const draft = drafts.get(id), oldText = draft?.old ?? previous.text, nowText = draft?.now ?? latest.text;
        const from = rebase(oldText, nowText, change.from, change.to), to = from + change.to - change.from;
        if (change.op === "replaceText") {
            const inserted = { start: { actor: "", seq: sequence }, length: change.text.length };
            sequence += inserted.length;
            drafts.set(id, { old: replaceSpans(oldText, change.from, change.to, inserted), now: replaceSpans(nowText, from, to, inserted) });
        } else if (change.op === "formatText") {
            const original = sliceSpans(oldText, change.from, change.to).filter(span => span.start.actor !== "");
            for (const name of Object.keys(change.format)) {
                const old = markIds(previous, name, original), now = markIds(latest, name, original);
                if (old.length !== now.length || old.some((op, i) => !same(op, now[i]))) conflict();
            }
        }
        editing.add(id);
        return { ...change, from, to };
    });
    for (const [id, old] of before) {
        const now = after.get(id) ?? conflict();
        for (const name of fields.get(id) ?? new Set([...Object.keys(old.registers), ...Object.keys(now.registers)]))
            if (!same(old.registers[name], now.registers[name])) conflict();
        if (!editing.has(id) && !fields.has(id)) {
            const count = old.text.reduce((n, span) => n + span.length, 0);
            if (count !== now.text.reduce((n, span) => n + span.length, 0) || (count && rebase(old.text, now.text, 0, count) !== 0)) conflict();
        }
    }
    return result;
}
/** Look up only surviving original intervals. A mark crossing multiple text
 * runs contributes once, just as it does in the Kernel's segment projection. */
function markIds(target: AgentReadTarget, name: string, spans: readonly ItemSpan[]): ItemId[] {
    if (!target.marks?.length || !spans.length) return [];
    const cursor = { index: 0, offset: 0 };
    const intervals = spans.map(span => {
        const from = position(target.text, span.start, cursor);
        return { from, to: from + span.length };
    });
    const result: ItemId[] = [];
    let i = 0;
    for (const mark of target.marks) {
        if (mark.key !== name) continue;
        while (i < intervals.length && intervals[i]!.to <= mark.from) i++;
        if (i < intervals.length && intervals[i]!.from < mark.to) result.push(mark.opId);
    }
    return result;
}
export function attachConditions(scope: AgentReadScope, operations: readonly OpEnvelope[], sources: readonly AgentPatchOperation[]): OpEnvelope[] {
    const targets = index(scope);
    // Each actor allocates in increasing sequence order. Earlier writes by
    // that same actor are still part of the committed read scope.
    const inserted = new Map<string, ItemSpan[]>();
    function original(span: ItemSpan): ItemSpan[] {
        const { actor, seq } = span.start, list = inserted.get(actor);
        if (!list) return [span];
        let lo = 0, hi = list.length;
        while (lo < hi) {
            const mid = (lo + hi) >>> 1, item = list[mid]!;
            if (item.start.seq + item.length <= seq) lo = mid + 1;
            else hi = mid;
        }
        const parts: ItemSpan[] = [], end = seq + span.length;
        let at = seq;
        for (let i = lo; i < list.length && list[i]!.start.seq < end; i++) {
            const { start, length } = list[i]!;
            if (start.seq > at) parts.push({ start: { actor, seq: at }, length: start.seq - at });
            at = start.seq + length;
        }
        if (at < end) parts.push({ start: { actor, seq: at }, length: end - at });
        return parts;
    }
    return operations.map((op, i) => {
        const p = op.payload, source = sources[i]!;
        const node = "nodeId" in source ? targets.get(key(op.chunkId, source.nodeId)) : undefined;
        const owner = node ? { nodeId: node.nodeId } : {};
        if (p.kind === "map-set" || p.kind === "map-delete") {
            const target = (source.op === "wordDrawing" || source.op === "wordControl") && node?.registers[p.key] ? node : targets.get(key(op.chunkId, p.nodeId));
            if (target) return { ...op, condition: { nodeId: p.nodeId, previous: target.registers[p.key] ?? null } };
        }
        if (p.kind === "text-delete") return { ...op, condition: { ...owner, spans: p.spans.flatMap(original) } };
        if (p.kind === "mark" && node && source.op === "formatText") {
            // Word and PPT record the visible interval plus its neighbours in
            // context. Its endpoints can both be absent from the old node.
            const text = p.context ?? node.text;
            const spans = sliceSpans(text, position(text, p.start), position(text, p.end) + 1).flatMap(original);
            return { ...op, condition: { ...owner, ...(spans.length ? { spans, marks: markIds(node, p.key, spans) } : {}) } };
        }
        if (p.kind === "text-insert") {
            const list = inserted.get(op.opId.actor) ?? [];
            list.push({ start: op.opId, length: p.text.length });
            inserted.set(op.opId.actor, list);
            const neighbor = p.right ?? p.left;
            if (neighbor) return { ...op, condition: { ...owner, spans: original({ start: neighbor, length: 1 }) } };
        }
        return op;
    });
}
