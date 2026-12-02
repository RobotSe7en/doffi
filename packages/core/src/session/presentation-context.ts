import type { Annotation } from "../contracts/annotations.js";
import type { PresentationMetadata } from "../contracts/presentation.js";
import type { DocumentEdit } from "../document/edit.js";
import type { ParsedHtml } from "../document/html.js";
import type { DocumentState } from "../document/state.js";
import { clonePlain } from "../internal/plain.js";
import type { DocumentReadLimits } from "../runtime.js";
import { geometryAttributes, presentationTransforms } from "./presentation-geometry.js";
import type { SourceStyleEdit } from "./source-styles.js";

export interface PresentationEditContext {
  readonly base: DocumentState;
  readonly p: PresentationMetadata;
  readonly edit: DocumentEdit;
  readonly parse: () => ParsedHtml;
  readonly allocate: () => string;
  readonly limits: DocumentReadLimits;
  readonly styles: SourceStyleEdit;
  readonly annotations: Annotation[];
  readonly explicit: Set<string>;
}

export function registerCopies(
  ctx: PresentationEditContext,
  identities: ReadonlyMap<string, string>,
  detachPlaceholders: boolean,
  slides?: ReadonlyMap<string, string>,
): void {
  const html = ctx.parse();
  for (const item of [...(ctx.p.nativePreview ?? [])]) {
    const ownerId = identities.get(item.ownerId);
    if (["tags", "transition", "table-style", "emf-image"].includes(item.feature) && ownerId)
      ctx.p.nativePreview!.push({ ...item, ownerId });
  }
  const copiedTransforms = presentationTransforms(ctx.p, html);
  for (const original of [...ctx.p.objects]) {
    const id = identities.get(original.nodeId);
    if (!id) continue;
    const object = clonePlain(original);
    object.nodeId = id;
    delete object.nativeId;
    delete object.creationId;
    if (detachPlaceholders && object.placeholder) {
      ctx.edit.attributes(id, geometryAttributes(copiedTransforms.geometry(original.nodeId)));
      delete object.placeholder;
    }
    if (object.kind === "connector")
      for (const end of ["start", "end"] as const) {
        const key = end === "start" ? "startNodeId" : "endNodeId",
          target = object[key];
        if (target && identities.has(target)) object[key] = identities.get(target)!;
        else if (target && copiedTransforms.owner(target) !== copiedTransforms.owner(id)) {
          delete object[key];
          delete object[end === "start" ? "startSite" : "endSite"];
        }
      }
    if (object.kind === "chart") {
      const source = ctx.p.charts.find((c) => c.chartId === object.chartId)!;
      const chart = clonePlain(source),
        data = clonePlain(ctx.p.dataSets.find((d) => d.dataSetId === source.dataSetId)!);
      chart.chartId = ctx.allocate();
      chart.nodeId = id;
      data.dataSetId = ctx.allocate();
      chart.dataSetId = data.dataSetId;
      const series = new Map(data.series.map((s) => [s.seriesId, ctx.allocate()]));
      for (const item of data.series) item.seriesId = series.get(item.seriesId)!;
      for (const item of [...(chart.seriesStyles ?? []), ...(chart.pointStyles ?? [])])
        item.seriesId = series.get(item.seriesId)!;
      if (chart.titleNodeId) chart.titleNodeId = identities.get(chart.titleNodeId)!;
      object.chartId = chart.chartId;
      ctx.p.charts.push(chart);
      ctx.p.dataSets.push(data);
    }
    ctx.p.objects.push(object);
  }
  for (const original of [...ctx.p.hyperlinks])
    if (identities.has(original.nodeId))
      ctx.p.hyperlinks.push({
        ...clonePlain(original),
        nodeId: identities.get(original.nodeId)!,
        ...(original.slideId && slides?.has(original.slideId)
          ? { slideId: slides.get(original.slideId)! }
          : {}),
      });
}
