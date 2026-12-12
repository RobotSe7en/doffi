import { z } from "zod";
import type { PresentationMetadata } from "../contracts/presentation.js";
import type { DeepReadonly } from "../runtime.js";
import type { PresentationSourceNode, PresentationStyles } from "./types.js";

const identifier = z
  .string()
  .min(1)
  .max(256)
  .regex(/^[A-Za-z0-9_.:-]+$/);
const text = z
  .string()
  .max(32767)
  .regex(/^[^\x00-\x08\x0b\x0c\x0e-\x1f]*$/u);
const target = { surface: z.enum(["layout", "master", "notes-master"]), id: identifier };
export const templateSchema = z.strictObject({
  kind: z.literal("template"),
  ...target,
  action: z.enum(["create", "delete", "clone", "rename"]),
  sourceId: identifier.optional(),
  parentId: identifier.optional(),
  name: text.optional(),
});
export const placeholderSchema = z.strictObject({
  kind: z.literal("placeholder"),
  ...target,
  index: z.number().int().min(0).max(65535),
  type: z.enum(["title", "body", "ctrTitle", "subTitle", "obj", "pic", "dt", "hdr", "ftr", "sldNum"]),
  text,
  visible: z.boolean(),
  x: z.number(),
  y: z.number(),
  width: z.number().positive(),
  height: z.number().positive(),
});
type Element = Extract<PresentationSourceNode, { kind: "element" }>;
function map(
  node: PresentationSourceNode,
  visit: (node: Element) => Element | null,
): PresentationSourceNode | null {
  if (node.kind !== "element") return node;
  let changed = false;
  const children = node.children.flatMap((child) => {
    const next = map(child, visit);
    changed ||= child !== next;
    return next ? [next] : [];
  });
  return visit(changed ? { ...node, children } : node);
}
type Model = DeepReadonly<PresentationMetadata>;
export function applyTemplate(
  styles: PresentationStyles,
  edit: z.infer<typeof templateSchema> | z.infer<typeof placeholderSchema>,
  reject: () => PresentationStyles,
): PresentationStyles {
  const shared = styles.presentation,
    metadata = shared.metadata,
    p = metadata.presentation;
  const { surface, id } = edit;
  const byId = (key: string) =>
    surface === "layout"
      ? p.layouts.find((l) => l.layoutId === key)
      : surface === "master"
        ? p.masters.find((m) => m.masterId === key)
        : p.notesMasters.find((n) => n.notesMasterId === key);
  const current = byId(id),
    elements = new Map<string, Element>();
  map(shared.shell, (n) => {
    if (n.attributes["data-node-id"]) elements.set(n.attributes["data-node-id"], n);
    return n;
  });
  const update = (shell: PresentationSourceNode, presentation: Model) => ({
    ...styles,
    presentation: { ...shared, shell, metadata: { ...metadata, presentation } },
  });
  const replace = (root: string, next: Element | null) =>
    map(shared.shell, (n) => (n.attributes["data-node-id"] === root ? next : n))!;
  if (edit.kind === "placeholder") {
    if (!current) return reject();
    const root = elements.get(current.rootNodeId);
    if (!root) return reject();
    const candidates = new Map(p.objects.map((o) => [o.nodeId, o]));
    const found = root.children.find((n): n is Element => {
      if (n.kind !== "element") return false;
      const ph = candidates.get(n.attributes["data-node-id"]!)?.placeholder;
      return ph?.type === edit.type && ph.index === edit.index;
    });
    const key = found?.attributes["data-node-id"] ?? current.rootNodeId + "-ph-" + edit.type + "-" + edit.index;
    if (!found && elements.has(key)) return reject();
    const flag = ({ hdr: "header", ftr: "footer", dt: "date", sldNum: "slide-number" } as Record<string, string>)[
      edit.type
    ];
    const attrs = flag
      ? { ...root.attributes, ["data-office-show-" + flag]: String(edit.visible) }
      : root.attributes;
    const value: Element = {
      kind: "element",
      tagName: "div",
      attributes: {
        ...found?.attributes,
        "data-node-id": key,
        "data-office-kind": "text",
        "data-office-hidden": String(!edit.visible),
        "data-office-x": String(edit.x),
        "data-office-y": String(edit.y),
        "data-office-width": String(edit.width),
        "data-office-height": String(edit.height),
      },
      children: [
        {
          kind: "element",
          tagName: "p",
          attributes: { "data-node-id": key + "-p" },
          children: [
            {
              kind: "element",
              tagName: "span",
              attributes: {
                "data-node-id": key + "-run",
                ...(edit.type === "sldNum"
                  ? { "data-office-field": "slidenum" }
                  : edit.type === "dt"
                    ? { "data-office-field": "datetime1" }
                    : {}),
              },
              children: [{ kind: "text", text: edit.text || (edit.type === "sldNum" ? "1" : "") }],
            },
          ],
        },
      ],
    };
    const children = found
      ? root.children.map((child) => (child === found ? value : child))
      : [...root.children, value];
    if (found && candidates.get(key)?.kind !== "text") return reject();
    const objects: Model["objects"] = found
      ? p.objects
      : [...p.objects, { kind: "text", nodeId: key, placeholder: { type: edit.type, index: edit.index } }];
    return update(replace(current.rootNodeId, { ...root, attributes: attrs, children }), { ...p, objects });
  }
  if (edit.action === "rename" || edit.action === "delete") {
    if (!current) return reject();
    const root = elements.get(current.rootNodeId);
    if (!root) return reject();
    if (edit.action === "rename") {
      const name = edit.name?.trim();
      if (!name) return reject();
      const layouts = p.layouts.map((l) => (l.rootNodeId === current.rootNodeId ? { ...l, name } : l));
      return update(
        replace(current.rootNodeId, { ...root, attributes: { ...root.attributes, "data-office-name": name } }),
        { ...p, layouts },
      );
    }
    if (
      (surface === "layout" && (p.layouts.length <= 1 || shared.slides.some((s) => s.slide.layoutId === id))) ||
      (surface === "master" && (p.masters.length <= 1 || p.layouts.some((l) => l.masterId === id))) ||
      (surface === "notes-master" && shared.slides.some((s) => s.notesMasterId === id))
    )
      return reject();
    const gone = new Set<string>();
    map(root, (n) => {
      gone.add(n.attributes["data-node-id"]!);
      return n;
    });
    return update(replace(current.rootNodeId, null), {
      ...p,
      masters: p.masters.filter((m) => !gone.has(m.rootNodeId)),
      layouts: p.layouts.filter((l) => !gone.has(l.rootNodeId)),
      notesMasters: p.notesMasters.filter((n) => !gone.has(n.rootNodeId)),
      objects: p.objects.filter((o) => !gone.has(o.nodeId)),
      charts: p.charts.filter((c) => !gone.has(c.nodeId)),
      hyperlinks: p.hyperlinks.filter((h) => !gone.has(h.nodeId)),
      ...(p.nativePreview ? { nativePreview: p.nativePreview.filter((item) => !gone.has(item.ownerId)) } : {}),
    });
  }
  const original = edit.action === "clone" && edit.sourceId ? byId(edit.sourceId) : undefined;
  if (current || (edit.action === "clone" && !original)) return reject();
  const rootNodeId = "definition-" + id;
  if (elements.has(rootNodeId) || shared.slides.some((s) => s.rootNodeId === rootNodeId)) return reject();
  const ids = new Map<string, string>();
  const source = original && elements.get(original.rootNodeId);
  if (original && !source) return reject();
  const mapped = source
    ? (map(source, (node) => {
        const key = node.attributes["data-node-id"];
        if (!key) return node;
        const next = key === original!.rootNodeId ? rootNodeId : rootNodeId + "-" + ids.size;
        ids.set(key, next);
        return { ...node, attributes: { ...node.attributes, "data-node-id": next } };
      }) as Element)
    : undefined;
  const name = edit.name?.trim() || id;
  const root: Element = {
    kind: "element",
    tagName: "section",
    attributes: {
      ...mapped?.attributes,
      "data-node-id": rootNodeId,
      "data-office-kind": surface,
      "data-office-story": surface,
      "data-office-name": name,
    },
    children: mapped?.children ?? [],
  };
  const shell = map(shared.shell, (n) =>
    n.attributes["data-office-kind"] === "presentation" ? { ...n, children: [...n.children, root] } : n,
  )!;
  const clones = p.objects
    .filter((o) => ids.has(o.nodeId))
    .map(({ nativeId, creationId, ...o }) => ({
      ...o,
      nodeId: ids.get(o.nodeId)!,
      ...(o.kind === "connector" && o.startNodeId ? { startNodeId: ids.get(o.startNodeId)! } : {}),
      ...(o.kind === "connector" && o.endNodeId ? { endNodeId: ids.get(o.endNodeId)! } : {}),
      ...(o.kind === "chart" ? { chartId: rootNodeId + "-" + o.chartId } : {}),
    }));
  const charts = p.charts
    .filter((c) => ids.has(c.nodeId))
    .map((c) => ({
      ...c,
      chartId: rootNodeId + "-" + c.chartId,
      nodeId: ids.get(c.nodeId)!,
      ...(c.titleNodeId ? { titleNodeId: ids.get(c.titleNodeId)! } : {}),
    }));
  const common = { ...p, objects: [...p.objects, ...clones], charts: [...p.charts, ...charts] };
  if (surface === "layout") {
    const parent =
      edit.parentId ?? (original && "masterId" in original ? original.masterId : p.masters[0]?.masterId);
    if (!parent || !p.masters.some((m) => m.masterId === parent)) return reject();
    return update(shell, {
      ...common,
      layouts: [...p.layouts, { ...original, layoutId: id, rootNodeId, masterId: parent, name }],
    });
  }
  const themeId = edit.parentId ?? (original && "themeId" in original ? original.themeId : p.themes[0]?.themeId);
  if (!themeId || !p.themes.some((t) => t.themeId === themeId)) return reject();
  return surface === "master"
    ? update(shell, { ...common, masters: [...p.masters, { ...original, masterId: id, rootNodeId, themeId }] })
    : update(shell, {
        ...common,
        notesMasters: [...p.notesMasters, { ...original, notesMasterId: id, rootNodeId, themeId }],
      });
}
