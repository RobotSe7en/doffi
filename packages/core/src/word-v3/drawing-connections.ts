import { wordDrawingTransforms } from "../word-drawing.js";
import type { WordDrawing } from "../contracts/word-drawing.js";
import type { WordChunkView, WordEmbed, WordSourceNode } from "./types.js";
import { DocumentError } from "../errors.js";

export interface ConnectionSource {
  readonly view: WordChunkView;
  readonly drawings: readonly WordDrawing[];
  readonly value: (id: string, key: string) => unknown;
  readonly anchors: ReadonlySet<string>;
  readonly strict: ReadonlySet<string>;
}

/** Word binds connectors inside a shared paragraph canvas. Walk the affected
 * owner only, using pending sources so group/un-group and endpoint deletion
 * resolve against the same geometry that will be committed. */
export function routedConnections(source: ConnectionSource): WordDrawing[] {
  const connectors = source.drawings.filter((d) => d.kind === "connector");
  if (!connectors.length) return [];
  const nodes = new Map<string, { parentNodeId: string | null; tagName: string }>();
  const visit = (node: WordSourceNode, parent: string) => {
    if (node.kind !== "element") return;
    const id = node.attributes["data-node-id"];
    if (id) nodes.set(id, { parentNodeId: parent, tagName: node.tagName });
    for (const child of node.children) visit(child, id ?? parent);
  };
  for (const id of new Set([...source.view.nodes.keys(), ...source.anchors])) {
    const tag = source.view.nodes.get(id)?.tagName ?? source.value(id, "tagName");
    if (typeof tag === "string") nodes.set(id, { parentNodeId: null, tagName: tag });
    for (const item of (source.value(id, "embeds") as readonly WordEmbed[]) ?? []) visit(item.source, id);
    const opaque = source.value(id, "opaque") as WordSourceNode | undefined;
    if (opaque) visit(opaque, id);
  }
  const transforms = wordDrawingTransforms({ drawings: source.drawings }, { getNode: (id) => nodes.get(id) });
  const ids = new Set(source.drawings.map((d) => d.nodeId));
  const result: WordDrawing[] = [];
  for (const connector of connectors) {
    if (!nodes.has(connector.nodeId)) continue;
    const binding = connector.connector;
    let changed = false;
    for (const side of ["start", "end"] as const) {
      const key = side === "start" ? "startNodeId" : "endNodeId";
      const target = binding[key];
      if (!target) continue;
      if (ids.has(target) && nodes.has(target) && transforms.sameCanvas(connector.nodeId, target)) continue;
      if (source.strict.has(connector.nodeId))
        throw new DocumentError("InvalidOperation", "连接线端点必须绑定到同一段落、同一参考系的浮动对象。");
      delete binding[key];
      delete binding[side === "start" ? "startSite" : "endSite"];
      changed = true;
    }
    const geometry = transforms.connectorGeometry(connector.nodeId);
    if (
      changed ||
      (Object.keys(geometry) as (keyof typeof geometry)[]).some((key) => geometry[key] !== connector.geometry[key])
    )
      result.push({ ...connector, geometry });
  }
  return result;
}

export function wordObjectInNode(source: WordSourceNode, id: string): boolean {
  return (
    source.kind === "element" &&
    (source.attributes["data-node-id"] === id || source.children.some((child) => wordObjectInNode(child, id)))
  );
}
export function hasWordObject(view: Pick<WordChunkView, "nodes">, id: string): boolean {
  if (view.nodes.has(id)) return true;
  for (const node of view.nodes.values()) {
    if (node.properties.opaque && wordObjectInNode(node.properties.opaque as unknown as WordSourceNode, id))
      return true;
    for (const run of node.runs ?? [])
      if (
        run.path.some((p) => p.attributes["data-node-id"] === id) ||
        (run.embed && wordObjectInNode(run.embed.source, id))
      )
        return true;
  }
  return false;
}
