import type { DeepReadonly } from "../runtime.js";
import type { PresentationGeometry, PresentationMetadata, PresentationObject } from "../contracts/presentation.js";
import type { DocumentNode } from "../runtime.js";
import { readPresentationGeometry, matchPresentationPlaceholder } from "../document/presentation.js";
import { evaluatePresentationPreset } from "../presentation-geometry.js";
import { evaluatePresentationCustomGeometry } from "../presentation-custom-geometry.js";
import { invalid } from "../document/validation.js";
export type Matrix = readonly [number, number, number, number, number, number];
const identity: Matrix = [1, 0, 0, 1, 0, 0];
export function multiply(a: Matrix, b: Matrix): Matrix {
  return [a[0]*b[0]+a[2]*b[1], a[1]*b[0]+a[3]*b[1], a[0]*b[2]+a[2]*b[3], a[1]*b[2]+a[3]*b[3], a[0]*b[4]+a[2]*b[5]+a[4], a[1]*b[4]+a[3]*b[5]+a[5]];
}
export function point(m: Matrix, p: { x: number; y: number }): { x: number; y: number } { return { x: m[0]*p.x+m[2]*p.y+m[4], y: m[1]*p.x+m[3]*p.y+m[5] }; }
export function inverse(m: Matrix): Matrix {
  const determinant = m[0]*m[3]-m[1]*m[2];
  if (!Number.isFinite(determinant) || determinant === 0) invalid("A group transform is not invertible.");
  return [m[3]/determinant, -m[1]/determinant, -m[2]/determinant, m[0]/determinant, (m[2]*m[5]-m[3]*m[4])/determinant, (m[1]*m[4]-m[0]*m[5])/determinant];
}
export function local(g: PresentationGeometry): Matrix {
  const angle = g.rotation*Math.PI/180, c = Math.cos(angle), s = Math.sin(angle), x = g.flipH ? -1 : 1, y = g.flipV ? -1 : 1;
  return [c*x, s*x, -s*y, c*y, g.x+g.width/2-c*x*g.width/2+s*y*g.height/2, g.y+g.height/2-s*x*g.width/2-c*y*g.height/2];
}
/** Private derived geometry; no mutable transform tree is retained between transactions. */
export function presentationTransforms(p: DeepReadonly<PresentationMetadata>, html: { peekNode(id: string): DocumentNode | undefined }) {
  const objects = new Map(p.objects.map(o => [o.nodeId, o])), surfaces = new Set([...p.slides, ...p.layouts, ...p.masters, ...p.notesMasters, ...p.stories].map(s => s.rootNodeId));
  const owners = new Map<string, string>(), geometryCache = new Map<string, PresentationGeometry>(), worldCache = new Map<string, Matrix>();
  const owner = (id: string): string => {
    const previous = owners.get(id); if (previous) return previous;
    let current: string | null = id;
    while (current !== null && !surfaces.has(current)) current = html.peekNode(current)?.parentNodeId ?? null;
    if (current === null) return invalid("A presentation object has no source surface.");
    owners.set(id, current); return current;
  };
  const bySurface = new Map<string, Map<string, DeepReadonly<PresentationObject>>>();
  for (const object of p.objects) if (object.placeholder) {
    const surface = owner(object.nodeId), entries = bySurface.get(surface) ?? new Map();
    entries.set(object.placeholder.type + ":" + object.placeholder.index, object); bySurface.set(surface, entries);
  }
  const geometry = (id: string): PresentationGeometry => {
    const cached = geometryCache.get(id); if (cached) return cached;
    const source = html.peekNode(id); if (!source) return invalid("A geometry target is missing.");
    let result = readPresentationGeometry(source.attributes);
    if (!result) {
      const object = objects.get(id), surface = owner(id), slide = p.slides.find(s => s.rootNodeId === surface);
      const layout = slide ? p.layouts.find(l => l.layoutId === slide.layoutId) : p.layouts.find(l => l.rootNodeId === surface);
      const master = layout ? p.masters.find(m => m.masterId === layout.masterId) : undefined;
      const notes = p.stories.find(s => s.kind === "notes" && s.rootNodeId === surface);
      const notesMaster = notes?.kind === "notes" ? p.notesMasters.find(m => m.notesMasterId === notes.notesMasterId) : undefined;
      for (const parent of [layout?.rootNodeId, master?.rootNodeId, notesMaster?.rootNodeId]) {
        if (!parent || parent === surface || !object?.placeholder) continue;
        const inherited = matchPresentationPlaceholder(
          bySurface.get(parent)?.values() ?? [], object.placeholder, candidate => candidate.placeholder,
          parent === layout?.rootNodeId ? "layout" : "master",
        );
        if (inherited) { result = readPresentationGeometry(html.peekNode(inherited.nodeId)!.attributes); if (result) break; }
      }
    }
    if (!result) return invalid("A presentation transform cannot be resolved.");
    geometryCache.set(id, result); return result;
  };
  const parent = (id: string): Matrix => {
    const parentId = html.peekNode(id)?.parentNodeId, object = parentId ? objects.get(parentId) : undefined;
    if (object?.kind !== "group") return identity;
    const g = geometry(object.nodeId), a = html.peekNode(object.nodeId)!.attributes;
    const sx = g.width / Number(a["data-office-child-width"]), sy = g.height / Number(a["data-office-child-height"]);
    return multiply(world(object.nodeId), [sx, 0, 0, sy, -Number(a["data-office-child-x"])*sx, -Number(a["data-office-child-y"])*sy]);
  };
  const world = (id: string): Matrix => {
    let result = worldCache.get(id); if (result) return result;
    result = multiply(parent(id), local(geometry(id))); worldCache.set(id, result); return result;
  };
  const endpoint = (id: string, site: number): { x: number; y: number } => {
    const object = objects.get(id); if (!object) return invalid("A connector target is missing.");
    const g = geometry(id), adjustments = Object.fromEntries(Object.entries(html.peekNode(id)!.attributes).filter(([key]) => key.startsWith("data-office-adjust-")).map(([key, value]) => [key.slice(19), Number(value)]));
    const custom = object.kind === "geometry" || object.kind === "image" ? object.customGeometry : undefined;
    const connection = (custom ? evaluatePresentationCustomGeometry(custom, g.width, g.height) :
      evaluatePresentationPreset(object.kind === "geometry" ? object.preset : "rect", g.width, g.height, object.kind === "geometry" ? adjustments : {})).connections[site];
    if (!connection) return invalid("A connector site does not exist on its target preset.");
    return point(world(id), connection);
  };
  return { owner, geometry, world, parent, endpoint };
}
