import type { Annotation } from "../contracts/annotations.js";
import type { DocumentContentOperation } from "../contracts/operations.js";
import type { ContentDocumentMetadata } from "../contracts/document.js";
import type { DocumentState } from "../document/state.js";
import type { ParsedHtml } from "../document/html.js";
import type { DocumentEdit } from "../document/edit.js";
import { invalid, isDeeplyFrozen } from "../document/validation.js";
import { presentationStyleImpact } from "./presentation-style-impact.js";

export function guardPresentationContent(base: DocumentState, op: DocumentContentOperation): void {
  const p = base.snapshot.metadata.presentation;
  if (!p) return;
  const object = p.objects.find(o => o.nodeId === op.nodeId), node = base.html.peekNode(op.nodeId)!;
  if (op.op === "setStyle" && node.attributes["data-office-kind"] !== undefined && /^(?:(?:(?:min|max)-)?(?:width|height)|margin(?:-(?:top|right|bottom|left))?)$/i.test(op.property)) invalid("Presentation object coordinates and dimensions require a typed geometry operation.");
  if (op.op === "removeNode" && ["presentation", "slide", "master", "layout", "notes-master", "notes", "comment"].includes(node.attributes["data-office-kind"] ?? "")) invalid("Presentation surfaces require a format management operation.");
  if (["replaceText", "replaceFragment", "insertFragment", "reconcileFragment"].includes(op.op) && node.attributes["data-office-kind"] !== undefined
    && (!object || !["text", "geometry", "table", "chart"].includes(object.kind)) && !["notes", "comment"].includes(node.attributes["data-office-kind"]!)) invalid("Content operations require a presentation text content domain.");
}

/** Only complete deleted objects are reconciled; damaged required references still fail. */
export function updatePresentationMetadata(metadata: ContentDocumentMetadata, before: DocumentState, after: ParsedHtml, annotations: Annotation[]): void {
  const p = metadata.presentation;
  if (!p) return;
  p.objects = p.objects.filter(item => after.hasNode(item.nodeId));
  const imageSource = (tree: ParsedHtml, owner: string): string | undefined => {
    const node = tree.peekNode(owner);
    if (node?.tagName === "img") return node.attributes.src;
    return node?.childNodeIds.map(id => tree.peekNode(id)).find(child => child?.tagName === "img")?.attributes.src;
  };
  if (p.nativePreview) p.nativePreview = p.nativePreview.filter(item => {
    if (!["tags", "transition", "table-style", "emf-image"].includes(item.feature)) return true;
    if (!after.hasNode(item.ownerId)) return false;
    if (item.feature !== "emf-image" || !before.html.hasNode(item.ownerId)) return true;
    return imageSource(before.html, item.ownerId) === imageSource(after, item.ownerId);
  });
  const objects = new Set(p.objects.map(o => o.nodeId));
  for (const object of p.objects) if (object.kind === "connector") {
    if (object.startNodeId && !objects.has(object.startNodeId)) { delete object.startNodeId; delete object.startSite; }
    if (object.endNodeId && !objects.has(object.endNodeId)) { delete object.endNodeId; delete object.endSite; }
  }
  p.charts = p.charts.filter(item => after.hasNode(item.nodeId));
  const usedData = new Set(p.charts.map(c => c.dataSetId)), previousData = new Set(before.snapshot.metadata.presentation?.charts.map(c => c.dataSetId));
  p.dataSets = p.dataSets.filter(item => usedData.has(item.dataSetId) || !previousData.has(item.dataSetId));
  p.hyperlinks = p.hyperlinks.filter(item => after.hasNode(item.nodeId));
  p.stories = p.stories.filter(item => item.kind !== "comment" || after.hasNode(item.rootNodeId));
  const byId = new Map(annotations.map(a => [a.annotationId, a]));
  p.comments = p.comments.filter(item => byId.has(item.annotationId));
  const existing = new Set(p.comments.map(c => c.annotationId));
  const previousAnnotations = new Set(before.snapshot.annotations.map(a => a.annotationId));
  for (const annotation of annotations) if (!existing.has(annotation.annotationId) && !previousAnnotations.has(annotation.annotationId)) p.comments.push({ annotationId: annotation.annotationId, format: "modern" });
}

export function removeDeletedCommentBodies(before: DocumentState, annotations: readonly Annotation[], edit: DocumentEdit | (() => DocumentEdit),metadata:ContentDocumentMetadata): void {
  if (!before.snapshot.metadata.presentation) return;
  const kept = new Set(annotations.flatMap(a => [a.bodyNodeId, ...(a.replies ?? []).map(r => r.bodyNodeId)]).filter(id => id !== undefined));
  const originals=new Set(before.snapshot.metadata.presentation.stories.map(s=>s.rootNodeId));
  const roots=new Set([...before.snapshot.annotations.flatMap(a=>[a,...a.replies??[]]).flatMap(b=>b.bodyNodeId?[b.bodyNodeId]:[]),...metadata.presentation!.stories.filter(s=>s.kind==="comment"&&!originals.has(s.rootNodeId)).map(s=>s.rootNodeId)]);
  for(const root of roots)if(!kept.has(root))(typeof edit === "function" ? edit() : edit).removeSource(root);
}

export function updatePresentationRecovery(metadata: ContentDocumentMetadata, before: DocumentState, annotations: readonly Annotation[],workflows:ReadonlyMap<string,Annotation["status"]>): void {
  const p = metadata.presentation;
  if (!p) return;
  const originals = new Map(before.snapshot.annotations.map(a => [a.annotationId, a]));
  for (const comment of p.comments) {
    const annotation = annotations.find(a => a.annotationId === comment.annotationId)!;
    const original = originals.get(comment.annotationId);
    if (annotation.status === "needs_reanchor") {
      const workflow=workflows.get(comment.annotationId);
      if(workflow&&workflow!=="needs_reanchor")comment.recoveryStatus=workflow;
      else if (original && original.status !== "needs_reanchor") comment.recoveryStatus = original.status;
    } else delete comment.recoveryStatus;
  }
}

interface SlideFingerprintEntry {
  readonly slideMeta: string;
  readonly surface: string;
  readonly layoutMeta: string | null;
  readonly layoutSurface: string | null;
  readonly masterMeta: string | null;
  readonly masterSurface: string | null;
  readonly themeMeta: string | null;
  readonly classes: ReadonlySet<string>;
  readonly ids: ReadonlySet<string>;
  readonly symbolKey: string;
  css?: string;
}

interface DeckSummary {
  readonly shared: string;
  readonly slides: ReadonlyMap<string, SlideFingerprintEntry>;
  readonly cssImpact: (classes: ReadonlySet<string>, ids: ReadonlySet<string>) => string;
}

interface CachedDeckEntry {
  readonly metadata: unknown;
  readonly styles: unknown;
  readonly layoutOnly: boolean;
  readonly summary: DeckSummary;
}

const deckSummaryCache = new WeakMap<ParsedHtml, CachedDeckEntry[]>();

function getDeckSummary(
  state: Pick<DocumentState, "snapshot" | "html">,
  layoutOnly: boolean,
): DeckSummary | undefined {
  const { snapshot, html } = state;
  const p = snapshot.metadata.presentation;
  if (!p) return undefined;
  const cacheable = isDeeplyFrozen(snapshot.metadata) && isDeeplyFrozen(snapshot.styles);
  const cachedList = cacheable ? deckSummaryCache.get(html) : undefined;
  if (cachedList) {
    for (let i = 0; i < cachedList.length; i++) {
      const entry = cachedList[i]!;
      if (
        entry.layoutOnly === layoutOnly &&
        entry.metadata === snapshot.metadata &&
        entry.styles === snapshot.styles
      )
        return entry.summary;
    }
  }
  const roots = new Set([
    ...p.slides.map((s) => s.rootNodeId),
    ...p.masters.map((s) => s.rootNodeId),
    ...p.layouts.map((s) => s.rootNodeId),
    ...p.notesMasters.map((s) => s.rootNodeId),
    ...p.stories.map((s) => s.rootNodeId),
  ]);
  const bySurface = new Map<string, unknown[]>();
  const chartClassesBySurface = new Map<string, string[]>();
  const owners = new Map<string, string | undefined>();
  const owner = (id: string): string | undefined => {
    if (owners.has(id)) return owners.get(id);
    const node = html.peekNode(id),
      parent = node?.parentNodeId;
    const value = roots.has(id) ? id : parent ? owner(parent) : undefined;
    owners.set(id, value);
    return value;
  };
  const charts = new Map(p.charts.map((c) => [c.chartId, c]));
  const data = new Map(p.dataSets.map((d) => [d.dataSetId, d]));
  const sortedObjects = [...p.objects].sort((a, b) => a.nodeId.localeCompare(b.nodeId));
  for (let i = 0; i < sortedObjects.length; i++) {
    const object = sortedObjects[i]!;
    const surface = owner(object.nodeId);
    if (!surface) continue;
    let items = bySurface.get(surface);
    if (!items) {
      items = [];
      bySurface.set(surface, items);
    }
    const chart = object.kind === "chart" ? charts.get(object.chartId) : undefined;
    items.push([object, chart, chart ? data.get(chart.dataSetId) : undefined]);
    if (chart) {
      let cls = chartClassesBySurface.get(surface);
      if (!cls) {
        cls = [];
        chartClassesBySurface.set(surface, cls);
      }
      for (const [key, value] of Object.entries(chart)) {
        if (key.endsWith("CssClass") && typeof value === "string") cls.push(value);
      }
      for (const style of chart.seriesStyles ?? []) {
        cls.push(style.cssClass);
        if (style.labelCssClass) cls.push(style.labelCssClass);
      }
      for (const style of chart.pointStyles ?? []) {
        cls.push(style.cssClass);
        if (style.labelCssClass) cls.push(style.labelCssClass);
      }
    }
  }
  const sortedLinks = [...p.hyperlinks].sort((a, b) => a.nodeId.localeCompare(b.nodeId));
  for (let i = 0; i < sortedLinks.length; i++) {
    const link = sortedLinks[i]!;
    const surface = owner(link.nodeId);
    if (surface) {
      let items = bySurface.get(surface);
      if (!items) {
        items = [];
        bySurface.set(surface, items);
      }
      items.push({ hyperlink: link });
    }
  }
  const surfaceCache = new Map<string, string>();
  const surfaceFingerprint = (id: string): string => {
    let known = surfaceCache.get(id);
    if (known !== undefined) return known;
    const node = html.getNode(id);
    const meta = bySurface.get(id);
    known = node
      ? (node.parentNodeId ?? "") + "\0" + node.html + (meta ? "\0" + JSON.stringify(meta) : "")
      : "missing" + (meta ? "\0" + JSON.stringify(meta) : "");
    surfaceCache.set(id, known);
    return known;
  };
  let rootNode: ReturnType<ParsedHtml["peekNode"]>;
  for (const id of html.nodeIds()) {
    const candidate = html.peekNode(id);
    if (candidate?.attributes["data-office-kind"] === "presentation") {
      rootNode = candidate;
      break;
    }
  }
  const root = rootNode!;
  const shared = JSON.stringify([p.size, root.attributes]);
  const cssImpact = presentationStyleImpact(snapshot.styles);
  const symbols = new Map<string, { classes: string[]; ids: string[] }>();
  const collect = (id: string): { classes: string[]; ids: string[] } => {
    const previous = symbols.get(id);
    if (previous) return previous;
    const classSet = new Set<string>();
    const idSet = new Set<string>();
    const stack = [id];
    while (stack.length) {
      const current = html.peekNode(stack.pop()!)!;
      const cls = current.attributes.class;
      if (cls) {
        for (const name of cls.split(/\s+/)) if (name) classSet.add(name);
      }
      if (current.attributes.id) idSet.add(current.attributes.id);
      for (let i = current.childNodeIds.length - 1; i >= 0; i--)
        stack.push(current.childNodeIds[i]!);
    }
    const value = { classes: [...classSet], ids: [...idSet] };
    symbols.set(id, value);
    return value;
  };
  const rootClasses = (root.attributes.class ?? "").split(/\s+/).filter(Boolean);
  const rootId = root.attributes.id;
  const layouts = new Map(p.layouts.map((l) => [l.layoutId, l]));
  const masters = new Map(p.masters.map((m) => [m.masterId, m]));
  const themes = new Map(p.themes.map((t) => [t.themeId, t]));
  const layoutMetaCache = new Map<string, string>();
  const masterMetaCache = new Map<string, string>();
  const themeMetaCache = new Map<string, string>();
  const slides = new Map<string, SlideFingerprintEntry>();
  for (let i = 0; i < p.slides.length; i++) {
    const slide = p.slides[i]!;
    const layout = layouts.get(slide.layoutId);
    const master = layout ? masters.get(layout.masterId) : undefined;
    const theme = master ? themes.get(master.themeId) : undefined;
    const classes = new Set<string>(rootClasses);
    const ids = new Set<string>();
    if (rootId) ids.add(rootId);
    const depSurfaces = [slide.rootNodeId, layout?.rootNodeId, master?.rootNodeId];
    for (let j = 0; j < depSurfaces.length; j++) {
      const surfaceId = depSurfaces[j];
      if (!surfaceId) continue;
      const value = collect(surfaceId);
      for (let k = 0; k < value.classes.length; k++) classes.add(value.classes[k]!);
      for (let k = 0; k < value.ids.length; k++) ids.add(value.ids[k]!);
      const chartClasses = chartClassesBySurface.get(surfaceId);
      if (chartClasses) {
        for (let k = 0; k < chartClasses.length; k++) classes.add(chartClasses[k]!);
      }
    }
    if (theme) classes.add(theme.cssClass);
    if (master) {
      for (const key of [master.titleStyle, master.bodyStyle, master.otherStyle]) {
        if (key) {
          classes.add(key);
          for (let level = 0; level < 9; level++) classes.add(key + "-level-" + level);
        }
      }
    }
    let layoutMeta: string | null = null;
    if (layout) {
      let cached = layoutMetaCache.get(layout.layoutId);
      if (cached === undefined) {
        if (layoutOnly) {
          const { name: _layoutName, ...layoutGeometry } = layout;
          cached = JSON.stringify(layoutGeometry);
        } else {
          cached = JSON.stringify(layout);
        }
        layoutMetaCache.set(layout.layoutId, cached);
      }
      layoutMeta = cached;
    }
    let masterMeta: string | null = null;
    if (master) {
      let cached = masterMetaCache.get(master.masterId);
      if (cached === undefined) {
        cached = JSON.stringify(master);
        masterMetaCache.set(master.masterId, cached);
      }
      masterMeta = cached;
    }
    let themeMeta: string | null = null;
    if (theme) {
      let cached = themeMetaCache.get(theme.themeId);
      if (cached === undefined) {
        cached = JSON.stringify(theme);
        themeMetaCache.set(theme.themeId, cached);
      }
      themeMeta = cached;
    }
    let slideMeta: string;
    if (layoutOnly) {
      const { name: _slideName, ...slideLayout } = slide;
      slideMeta = JSON.stringify(slideLayout);
    } else {
      slideMeta = JSON.stringify(slide);
    }
    const symbolKey =
      [...classes].sort().join("\x1f") + "\x1e" + (ids.size ? [...ids].sort().join("\x1f") : "");
    slides.set(slide.slideId, {
      slideMeta,
      surface: surfaceFingerprint(slide.rootNodeId),
      layoutMeta,
      layoutSurface: layout ? surfaceFingerprint(layout.rootNodeId) : null,
      masterMeta,
      masterSurface: master ? surfaceFingerprint(master.rootNodeId) : null,
      themeMeta,
      classes,
      ids,
      symbolKey,
    });
  }
  const summary: DeckSummary = { shared, slides, cssImpact };
  if (cacheable) {
    const entry: CachedDeckEntry = {
      metadata: snapshot.metadata,
      styles: snapshot.styles,
      layoutOnly,
      summary,
    };
    if (cachedList) {
      if (cachedList.length >= 4) cachedList.shift();
      cachedList.push(entry);
    } else {
      deckSummaryCache.set(html, [entry]);
    }
  }
  return summary;
}

/** A derived fingerprint of each slide and its transitive source/data dependencies. */
export function presentationSlideFingerprints(
  state: Pick<DocumentState, "snapshot" | "html">,
  layoutOnly = false,
): Map<string, string> {
  const summary = getDeckSummary(state, layoutOnly);
  const result = new Map<string, string>();
  if (!summary) return result;
  for (const [slideId, entry] of summary.slides) {
    const css = (entry.css ??= summary.cssImpact(entry.classes, entry.ids));
    result.set(
      slideId,
      JSON.stringify([
        summary.shared,
        css,
        entry.slideMeta,
        entry.surface,
        entry.layoutMeta,
        entry.layoutSurface,
        entry.masterMeta,
        entry.masterSurface,
        entry.themeMeta,
      ]),
    );
  }
  return result;
}

export function affectedPresentationSlides(
  before: Pick<DocumentState, "snapshot" | "html">,
  after: Pick<DocumentState, "snapshot" | "html">,
  layoutOnly = false,
): string[] {
  if (
    before.html === after.html &&
    before.snapshot.metadata === after.snapshot.metadata &&
    before.snapshot.styles === after.snapshot.styles
  )
    return [];
  const a = getDeckSummary(before, layoutOnly);
  const b = getDeckSummary(after, layoutOnly);
  if (!a && !b) return [];
  const sameStyles =
    before.snapshot.styles === after.snapshot.styles ||
    (before.snapshot.styles.length === after.snapshot.styles.length &&
      before.snapshot.styles.every(
        (style, i) =>
          style.path === after.snapshot.styles[i]!.path &&
          style.css === after.snapshot.styles[i]!.css,
      ));
  const ids = new Set<string>([...(a?.slides.keys() ?? []), ...(b?.slides.keys() ?? [])]);
  const changed: string[] = [];
  for (const id of ids) {
    const left = a?.slides.get(id);
    const right = b?.slides.get(id);
    if (!left || !right || a!.shared !== b!.shared) {
      changed.push(id);
      continue;
    }
    if (
      left.slideMeta !== right.slideMeta ||
      left.surface !== right.surface ||
      left.layoutMeta !== right.layoutMeta ||
      left.layoutSurface !== right.layoutSurface ||
      left.masterMeta !== right.masterMeta ||
      left.masterSurface !== right.masterSurface ||
      left.themeMeta !== right.themeMeta
    ) {
      changed.push(id);
      continue;
    }
    if (sameStyles && left.symbolKey === right.symbolKey) continue;
    const leftCss = (left.css ??= a!.cssImpact(left.classes, left.ids));
    const rightCss = (right.css ??= b!.cssImpact(right.classes, right.ids));
    if (leftCss !== rightCss) changed.push(id);
  }
  return changed;
}
