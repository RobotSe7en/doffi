import { createWordV3ChunkLayer, instantiateWordDomData, projectWordTablePageSlice } from "@doffi/render";
import type { WordV3Point } from "./selection.js";
import type { VirtualizedWordCanvas } from "@doffi/render";
/** Keyed, in-place morph. Protected elements and their ancestor chain are never
 * removed or reinserted. Only unprotected siblings move around that chain. */
function key(node: Node): string | undefined {
  if (node.nodeType !== 1) return undefined;
  const e = node as HTMLElement;
  // Page notes share a measurement anchor with a body block. Matching the
  // body against its notes wrapper would strand a protected story subtree.
  if (e.dataset.wordBlockId && e.firstElementChild?.classList.contains("sdk-page-notes")) {
    return "notes:" + e.dataset.wordBlockId + ":" + e.firstElementChild.getAttribute("data-note-placement");
  }
  return e.dataset.nodeId ? "node:" + e.dataset.nodeId : e.dataset.wordBlockId ? "block:" + (e.dataset.wordLayer ?? "body") + ":" + e.dataset.wordBlockId : e.dataset.wordSourceNode ? "run:" + e.dataset.wordSourceNode + ":" + e.dataset.wordFrom : undefined;
}
function morph(current: Node, next: Node, protectedNodes: ReadonlySet<Node>): void {
  if (current.nodeType === 3 && next.nodeType === 3) { if (current.nodeValue !== next.nodeValue) current.nodeValue = next.nodeValue; return; }
  if (current.nodeType !== 1 || next.nodeType !== 1) return;
  const old = current as HTMLElement, fresh = next as HTMLElement;
  const keepImageUrl = old.localName === "img" && old.dataset.wordAssetSha256 === fresh.dataset.wordAssetSha256 ? old.getAttribute("src") : null;
  const storyChunk = old.matches('.sdk-word-drawing-text[contenteditable="true"]') ? old.dataset.wordChunkId : undefined;
  for (const attr of [...old.attributes]) if (!fresh.hasAttribute(attr.name) && attr.name !== "contenteditable") old.removeAttribute(attr.name);
  for (const attr of [...fresh.attributes]) if (old.getAttribute(attr.name) !== attr.value) old.setAttribute(attr.name, attr.value);
  if (keepImageUrl) old.setAttribute("src", keepImageUrl);
  if (storyChunk) old.dataset.wordChunkId = storyChunk;
  const available = [...old.childNodes], keyed = new Map(available.map(child => [key(child), child]).filter((entry): entry is [string, ChildNode] => entry[0] !== undefined));
  const used = new Set<Node>(), desired: Node[] = [];
  for (let i = 0; i < fresh.childNodes.length; i++) {
    const child = fresh.childNodes[i]!, id = key(child), same = id ? keyed.get(id) : available[i];
    const match = same && !used.has(same) && (id !== undefined || key(same) === undefined) && same.nodeType === child.nodeType && (same.nodeType !== 1 || (same as Element).localName === (child as Element).localName || protectedNodes.has(same)) ? same : undefined;
    if (match) { used.add(match); morph(match, child, protectedNodes); desired.push(match); } else desired.push(child);
  }
  for (let i = 0; i < desired.length; i++) {
    const child = desired[i]!;
    if (old.childNodes[i] === child) continue;
    if (protectedNodes.has(child)) {
      while (old.childNodes[i] !== child && old.childNodes[i] && !protectedNodes.has(old.childNodes[i]!)) old.appendChild(old.childNodes[i]!);
    } else old.insertBefore(child, old.childNodes[i] ?? null);
  }
  const retained = new Set(desired);
  for (const child of [...old.childNodes]) if (!retained.has(child) && !protectedNodes.has(child)) old.removeChild(child);
}
/** Consume the exact clipped/typographic renderer projection, including the
 * shared huge-table row placeholders. No second layout or HTML parser runs. */
export function reconcileWordV3Fragments(canvas: VirtualizedWordCanvas, chunkIds: readonly string[], retainedPages: ReadonlySet<HTMLElement>, focus?: WordV3Point, focusPage?: number): void {
  const changed = new Set(chunkIds), protectedNodes = new Set<Node>();
  const selector = focus && '[data-word-source-node="' + CSS.escape(focus.nodeId) + '"]';
  let focusedTable: HTMLTableElement | null = null;
  for (const source of selector ? canvas.stage.querySelectorAll<HTMLElement>(selector) : []) {
    if (source.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId !== focus!.chunkId) continue;
    if (focusPage !== undefined && Number(source.closest<HTMLElement>("[data-word-page-index]")?.dataset.wordPageIndex) !== focusPage) continue;
    const block = source.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li");
    if (!block) continue;
    focusedTable = block.closest("table");
    // Preserve the focused paragraph and every element on its mounted chain.
    for (let node: Node | null = block; node && node !== canvas.stage; node = node.parentNode) protectedNodes.add(node);
  }
  for (const chunk of canvas.stage.querySelectorAll<HTMLElement>('[data-word-chunk-id][data-word-layer="body"]')) {
    // Header/footer projections can share the body owner's chunk. Their
    // dedicated painter owns this subtree; body fragments must never morph it.
    if (chunk.dataset.wordStoryId || chunk.closest(".sdk-page-story")) continue;
    const id = chunk.dataset.wordChunkId!; if (!changed.has(id)) continue;
    const page = chunk.closest<HTMLElement>("[data-word-page-index]"), flow = chunk.querySelector<HTMLElement>("article>[data-office-story]>section");
    // Fresh pages were already instantiated from these measurements by the
    // renderer. Only retained input/buffer pages need an in-place projection.
    if (!page || !retainedPages.has(page) || !flow) continue;
    const measured = canvas.measurePool.get(id); if (!measured) continue;
    const local = Number(page.dataset.wordPageIndex) - canvas.layout.firstPageForChunk(id), fragments = measured.fragments.filter(fragment => fragment.page === local);
    const bodyFragments = fragments.filter(fragment => !fragment.layer || fragment.layer === "body"), descriptor = canvas.layout.descriptor(id);
    const projected = descriptor.tableRows && bodyFragments.length ? [projectWordTablePageSlice(bodyFragments, canvas.layout.getChunk(id).heightPx), ...fragments.filter(fragment => fragment.layer && fragment.layer !== "body")] : fragments;
    const update = (flow: HTMLElement, layer: "body" | "behind" | "front"): void => {
      const next = flow.cloneNode(false) as HTMLElement;
      for (const fragment of projected) {
        if ((fragment.layer ?? "body") !== layer) continue;
        const wrapper = flow.ownerDocument.createElement("div"); wrapper.className = "word-v3-fragment"; wrapper.dataset.wordBlockId = fragment.blockId; wrapper.dataset.wordLayer = layer;
        wrapper.style.cssText = `top:${fragment.topPx}px;left:${fragment.leftPx}px;width:${fragment.widthPx}px`;
        wrapper.append(instantiateWordDomData(flow.ownerDocument, fragment.data)); next.append(wrapper);
      }
      // Splitting a table (or undoing a split) reparents the focused row.
      // Keeping its obsolete chain would leave a second copy over the new
      // table. Selection is suspended here and restored on the moved source.
      if (focusedTable && selector && protectedNodes.has(flow)) {
        const owner = next.querySelector(selector)?.closest("table");
        if (owner && owner.dataset.nodeId !== focusedTable.dataset.nodeId) {
          morph(flow, next, new Set());
          return;
        }
      }
      morph(flow, next, protectedNodes);
    };
    update(flow, "body");
    for (const layer of ["behind", "front"] as const) {
      const parent = page.querySelector<HTMLElement>(".word-v3-" + layer)!;
      let existingChunk = parent.querySelector<HTMLElement>('[data-word-chunk-id="' + CSS.escape(id) + '"][data-word-layer="' + layer + '"]');
      if (projected.some(fragment => fragment.layer === layer)) {
        if (!existingChunk) {
          const created = createWordV3ChunkLayer(flow.ownerDocument, id, layer, canvas.session.getChunk(id), descriptor, canvas.session.getStyles());
          const bodies = [...page.querySelectorAll<HTMLElement>('[data-word-chunk-id][data-word-layer="body"]')], order = new Map(bodies.map((body, index) => [body.dataset.wordChunkId!, index]));
          const next = [...parent.children].find(sibling => (order.get((sibling as HTMLElement).dataset.wordChunkId!) ?? Infinity) > order.get(id)!);
          parent.insertBefore(created.chunk, next ?? null); existingChunk = created.chunk;
        }
        const existingFlow = existingChunk.querySelector<HTMLElement>("article>[data-office-story]>section");
        if (existingFlow) update(existingFlow, layer);
      } else if (existingChunk) {
        if (!protectedNodes.has(existingChunk)) existingChunk.remove();
        else { const existingFlow = existingChunk.querySelector<HTMLElement>("article>[data-office-story]>section"); if (existingFlow) morph(existingFlow, existingFlow.cloneNode(false), protectedNodes); }
      }
    }
  }
}
