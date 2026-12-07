import { describe, expect, test, vi } from "vitest";
import { readFileSync } from "node:fs";
import {
  createAssetDescriptor, createDocumentSession, createWordDocument,
  DEFAULT_DOCUMENT_READ_LIMITS, openDocument,
} from "../src/index.js";
import type { Annotation, DocumentOperation, DocumentPackage, DocumentSession } from "../src/index.js";
import { applyByteDelta, computeByteDelta } from "../src/document/history-delta.js";
import { contentSource } from "../src/document/model-source.js";
import { buildDocumentState, materializeDocumentFiles } from "../src/document/state.js";
import { replaceTextLeaf, setStyleLeaf } from "../src/document/text-revision.js";
import { retainedBytes } from "../src/session/changes.js";

const encode = (value: string) => new TextEncoder().encode(value);
const decode = (value: Uint8Array) => new TextDecoder().decode(value);
const limits = DEFAULT_DOCUMENT_READ_LIMITS;
const note: Annotation = {
  annotationId: "note", documentId: "compact-history", baseRevision: 0,
  status: "open", instruction: "Review", anchor: { kind: "node", nodeId: "q" },
};

function fixture(content = '<p data-node-id="p">Alpha</p><p data-node-id="q">Other</p>' +
  `<p data-node-id="padding">${"padding ".repeat(1000)}</p>`, annotations: Annotation[] = []) {
  const files = new Map(createWordDocument({ documentId: "compact-history" }));
  files.set("content.html", encode(decode(files.get("content.html")!).replace(
    /<p data-node-id="paragraph-1"[^>]*><\/p>/, content,
  )));
  files.set("annotations.json", encode(JSON.stringify(annotations)));
  return files;
}

function prepare(session: DocumentSession, ...operations: DocumentOperation[]) {
  return session.prepare({ protocolVersion: 1, documentId: "compact-history",
    baseRevision: session.snapshot().manifest.revision, operations });
}

function insert(session: DocumentSession, text: string) {
  return prepare(session, { op: "insertFragment", nodeId: "p", position: "after", html: `<p>${text}</p>` });
}

/** Undo/redo restore every byte except the deliberately monotonic revision bindings. */
function expectPackage(session: DocumentSession, saved: DocumentPackage) {
  const expected = new Map(saved), revision = session.snapshot().manifest.revision;
  const manifest = JSON.parse(decode(saved.get("manifest.json")!));
  manifest.revision = revision;
  expected.set("manifest.json", encode(JSON.stringify(manifest, null, 2) + "\n"));
  const annotations = JSON.parse(decode(saved.get(manifest.annotations)!)) as Annotation[];
  if (annotations.some(annotation => annotation.status !== "needs_reanchor"))
    expected.set(manifest.annotations, encode(JSON.stringify(annotations.map(annotation =>
      annotation.status === "needs_reanchor" ? annotation : { ...annotation, baseRevision: revision }), null, 2) + "\n"));
  const actual = session.serialize();
  expect([...actual.keys()]).toEqual([...expected.keys()]);
  for (const [path, bytes] of expected)
    expect(Buffer.from(actual.get(path)!).equals(Buffer.from(bytes)), path).toBe(true);
  expect(session.snapshot().html).toBe(decode(actual.get("content.html")!));
}

describe("keyframe prefix/suffix byte deltas", () => {
  test.each([
    ["empty", "", ""],
    ["empty target", "a".repeat(2048), ""],
    ["empty base", "", "a".repeat(2048)],
    ["small identical", "a".repeat(1023), "a".repeat(1023)],
    ["small target", "a".repeat(2048), "a".repeat(1023)],
    ["unrelated", "a".repeat(2048), "b".repeat(2048)],
    ["exactly half changed", "a".repeat(2048), "a".repeat(512) + "b".repeat(1024) + "a".repeat(512)],
    ["distant edits", "a".repeat(2048), "a".repeat(100) + "b" + "a".repeat(1846) + "b" + "a".repeat(100)],
  ])("keeps full bytes for %s", (_name, base, target) => {
    expect(computeByteDelta(encode(base!), encode(target!))).toBeUndefined();
  });

  const base = "a".repeat(1200) + "é中😀" + "z".repeat(1200);
  test.each([
    ["identical", base, base],
    ["1024-byte threshold", "a".repeat(1024), "a".repeat(1024)],
    ["insert at start", base, "开始😀" + base],
    ["insert in middle", base, base.slice(0, 1200) + "新增" + base.slice(1200)],
    ["insert at end", base, base + "结束😀"],
    ["delete at start", base, base.slice(100)],
    ["delete in middle", base, base.slice(0, 1200) + base.slice(1205)],
    ["delete at end", base, base.slice(0, -100)],
    ["UTF-8 interior boundary", base, base.replace("é中😀", "ê中😁")],
    ["non-overlapping repeated bytes", "a".repeat(4096), "a".repeat(1024)],
  ])("restores %s exactly", (_name, source, target) => {
    const sourceBytes = encode(source!), targetBytes = encode(target!);
    const delta = computeByteDelta(sourceBytes, targetBytes)!;
    expect(delta).toBeDefined();
    expect(delta.base).toBe(sourceBytes);
    expect(delta.byteLength).toBe(targetBytes.byteLength);
    expect(delta.prefix + delta.suffix).toBeLessThanOrEqual(Math.min(sourceBytes.length, targetBytes.length));
    expect(delta.middle.buffer).not.toBe(targetBytes.buffer);
    const restored = applyByteDelta(delta);
    expect(restored).toEqual(targetBytes);
    expect(restored).not.toBe(sourceBytes);
    expect(restored).not.toBe(targetBytes);
  });

  test("can split a UTF-8 code point while restoring its exact bytes", () => {
    const delta = computeByteDelta(encode("a".repeat(1200) + "é"), encode("a".repeat(1200) + "ê"))!;
    expect(delta.prefix).toBe(1201);
    expect(delta.middle).toEqual(new Uint8Array([0xaa]));
    expect(decode(applyByteDelta(delta))).toBe("a".repeat(1200) + "ê");
  });
});

test("36 mixed structural, text, style and annotation edits restore every serialized state", () => {
  const session = createDocumentSession(openDocument(fixture(undefined, [note]), { kind: "document" }));
  const saved = [session.serialize()];
  for (let round = 0; round < 6; round++) {
    const added = insert(session, `Inserted ${round} 中文😀`);
    const insertedId = added.changes.find(change => change.kind === "added")!.nodeId;
    session.commit(added); saved.push(session.serialize());
    const operations: DocumentOperation[] = [
      { op: "reconcileFragment", nodeId: "p", html: `<strong>Round ${round} 😀</strong>`, textEdits: [] },
      { op: "removeNode", nodeId: insertedId },
      { op: "setStyle", nodeId: "p", property: "color", value: round % 2 ? "blue" : "red" },
      { op: "replaceText", nodeId: "q", from: 0, to: session.getNode("q")!.text.length,
        expectedText: session.getNode("q")!.text, text: `Other ${round}` },
      { op: "updateAnnotation", annotationId: "note", changes: { instruction: `Review ${round}` } },
    ];
    for (const operation of operations) {
      const candidate = prepare(session, operation);
      expect(candidate.preview.html).toBe(decode(candidate.model.serialize().get("content.html")!));
      expect(session.commit(candidate).changed).toBe(true);
      saved.push(session.serialize());
    }
  }
  expect(session.history().undoSteps).toBe(36);
  for (let index = saved.length - 2; index >= 0; index--) {
    session.undo(); expectPackage(session, saved[index]!);
  }
  for (let index = 1; index < saved.length; index++) {
    session.redo(); expectPackage(session, saved[index]!);
  }
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
  session.dispose();
});

test("15 structural edits in a roughly 1 MB Word source retain less than 30% of full copies", () => {
  const paragraphs = Array.from({ length: 1000 }, (_, index) =>
    `<p data-node-id="${index === 0 ? "p" : `paragraph-${index}`}">${"Word text ".repeat(100)}</p>`).join("");
  const session = createDocumentSession(openDocument(fixture(paragraphs), { kind: "document" }));
  const saved = [session.serialize()], originalBytes = saved[0]!.get("content.html")!.byteLength;
  expect(originalBytes).toBeGreaterThan(1_000_000);
  for (let index = 0; index < 15; index++) {
    session.commit(insert(session, `Structural edit ${index} 😀`));
    saved.push(session.serialize());
  }
  expect(session.history().retainedBytes).toBeLessThan(originalBytes * 15 * 0.3);
  for (let index = 14; index >= 0; index--) {
    session.undo(); expectPackage(session, saved[index]!);
  }
  for (let index = 1; index <= 15; index++) {
    session.redo(); expectPackage(session, saved[index]!);
  }
  session.dispose();
});

test("restored deltas stay compact through rebase, no-ops, text/style edits and a structural branch", () => {
  const session = createDocumentSession(openDocument(fixture(), { kind: "document" }));
  session.commit(insert(session, "First"));
  const first = session.serialize();
  session.commit(insert(session, "Second"));
  session.undo();
  const restored = contentSource(session)!;
  expect(restored.htmlDelta).toBeDefined();
  expect(restored.files.get("content.html")).toBe(restored.htmlDelta!.base);
  expect(restored.files.get("content.html")!.byteLength).not.toBe(restored.htmlDelta!.byteLength);
  expectPackage(session, first);
  const history = session.history();
  expect(session.commit(prepare(session, { op: "replaceText", nodeId: "q", from: 0, to: 5,
    expectedText: "Other", text: "Other" })).changed).toBe(false);
  expect(session.history()).toEqual(history);
  session.commit(prepare(session, { op: "replaceText", nodeId: "q", from: 0, to: 5,
    expectedText: "Other", text: "Changed" }));
  expect(contentSource(session)!.textEntry).toBeDefined();
  expect(contentSource(session)!.htmlDelta).toBe(restored.htmlDelta);
  session.commit(prepare(session, { op: "setStyle", nodeId: "q", property: "color", value: "red" }));
  const overlay = session.serialize();
  expect(session.history().redoSteps).toBe(0);
  session.commit(insert(session, "Branch"));
  const branch = session.serialize();
  session.undo(); expectPackage(session, overlay);
  session.redo(); expectPackage(session, branch);
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
  session.dispose();
});

test("large distant edits promote a full keyframe and following deltas use that buffer directly", () => {
  const session = createDocumentSession(openDocument(fixture(), { kind: "document" }));
  session.commit(insert(session, "Small"));
  const before = session.serialize();
  session.commit(prepare(session, { op: "replaceFragment", nodeId: "padding", html: "new ".repeat(2000) }));
  const promoted = contentSource(session)!, promotedBytes = promoted.files.get("content.html")!;
  expect(promoted.htmlDelta).toBeUndefined();
  expect(computeByteDelta(before.get("content.html")!, promotedBytes)).toBeUndefined();
  const full = session.serialize();
  session.commit(insert(session, "After promotion"));
  const small = session.serialize();
  session.commit(insert(session, "Another edit"));
  session.undo();
  expect(contentSource(session)!.htmlDelta!.base).toBe(promotedBytes);
  expectPackage(session, small);
  session.undo(); expectPackage(session, full);
  session.undo(); expectPackage(session, before);
  session.dispose();
});

test.each([false, true])("delta-based leaf edits enforce exact file/package sizes (shorter target: %s)", shorter => {
  const files = fixture(), base = buildDocumentState(files, limits), baseBytes = base.files.get("content.html")!;
  const source = base.snapshot.html.replace("Alpha", shorter ? "A" : "Alpha" + "x".repeat(1000));
  const target = buildDocumentState(new Map(base.files).set("content.html", encode(source)), limits);
  const htmlDelta = computeByteDelta(baseBytes, target.files.get("content.html")!)!;
  const compact = { ...target, files: new Map(target.files).set("content.html", baseBytes), htmlDelta };
  const operations = [
    { op: "replaceText", nodeId: "q", from: 0, to: 5, expectedText: "Other", text: "Other extra" },
    { op: "setStyle", nodeId: "q", property: "color", value: "red" },
  ] as const;
  for (const operation of operations) {
    const edit = (state: typeof compact) => operation.op === "replaceText"
      ? replaceTextLeaf(state, operation)!.state : setStyleLeaf(state, operation)!;
    const edited = edit(compact), materialized = materializeDocumentFiles(edited);
    const htmlBytes = materialized.get("content.html")!.byteLength;
    const packageBytes = [...materialized.values()].reduce((sum, bytes) => sum + bytes.byteLength, 0);
    expect(edited.textEntry!.byteLength).toBe(htmlBytes);
    expect(decode(materialized.get("content.html")!)).toBe(edited.snapshot.html);
    expect(() => edit({ ...compact, limits: { ...limits, maxFileBytes: htmlBytes - 1 } }))
      .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    expect(() => edit({ ...compact, limits: { ...limits, maxPackageBytes: packageBytes - 1 } }))
      .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    expect(edit({ ...compact, limits: { ...limits, maxFileBytes: htmlBytes, maxPackageBytes: packageBytes } }).textEntry!.byteLength)
      .toBe(htmlBytes);
  }
});

test("retained bytes deduplicate keyframes, middles, text patches and asset buffers by identity", () => {
  const state = buildDocumentState(fixture(), limits), base = state.files.get("content.html")!;
  const htmlDelta = computeByteDelta(base, encode(state.snapshot.html.replace("Alpha", "Changed")))!;
  const asset = new Uint8Array(4096), files = new Map(state.files).set("assets/a.bin", asset).set("assets/b.bin", asset);
  const compact = { ...state, files, htmlDelta, textEntry: { byteLength: htmlDelta.byteLength,
    patches: [htmlDelta.middle, asset, base] } };
  const originalSize = [...state.files.values()].reduce((sum, bytes) => sum + bytes.byteLength, 0);
  expect(retainedBytes([compact, compact, state])).toBe(originalSize + asset.byteLength + htmlDelta.middle.byteLength);
  const copiedAsset = new Uint8Array(asset);
  expect(retainedBytes([compact, { ...compact, files: new Map(files).set("assets/a.bin", copiedAsset) }]))
    .toBe(originalSize + 2 * asset.byteLength + htmlDelta.middle.byteLength);
});

test("history byte limits apply after compaction and failures keep the candidate and history atomic", () => {
  const model = openDocument(fixture(), { kind: "document" });
  const probe = createDocumentSession(model);
  probe.commit(insert(probe, "First"));
  const exactBudget = probe.history().retainedBytes, budget = exactBudget + 128;
  probe.commit(insert(probe, "Second"));
  expect(probe.history().retainedBytes).toBeGreaterThan(budget);
  const strict = createDocumentSession(model, { sessionLimits: { maxHistoryBytes: exactBudget - 1 } });
  expect(() => strict.commit(insert(strict, "First")))
    .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  const session = createDocumentSession(model, { sessionLimits: { maxHistoryBytes: budget } });
  session.commit(insert(session, "First"));
  const saved = session.serialize(), history = session.history(), candidate = insert(session, "Second");
  expect(() => session.commit(candidate)).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(session.history()).toEqual(history);
  expectPackage(session, saved);
  session.clearHistory();
  expect(session.history().retainedBytes).toBe(0);
  expect(session.commit(candidate).changed).toBe(true);
  session.undo(); expectPackage(session, saved);
  session.dispose(); probe.dispose(); strict.dispose();
});

test("assets still consume the history budget and staged assets work after restoring a delta", () => {
  const model = openDocument(fixture(), { kind: "document" });
  const session = createDocumentSession(model);
  session.commit(insert(session, "First"));
  session.commit(insert(session, "Second"));
  session.undo();
  const before = session.serialize();
  const bytes = new Uint8Array(readFileSync(new URL("../../../examples/fidelity/assets/sample.png", import.meta.url)));
  const descriptor = createAssetDescriptor("assets/picture.png", "image/png", bytes);
  const candidate = session.prepare({ protocolVersion: 1, documentId: "compact-history",
    baseRevision: session.snapshot().manifest.revision,
    operations: [{ op: "insertFragment", nodeId: "p", position: "after", html: '<p><img src="assets/picture.png"></p>' }],
  }, { assets: [{ descriptor, bytes }] });
  expect(candidate.preview.html).toContain("First");
  session.commit(candidate);
  const withAsset = session.serialize();
  expect(withAsset.get(descriptor.path)).toEqual(bytes);
  const assetCost = session.history().retainedBytes;
  const bounded = createDocumentSession(model, { sessionLimits: { maxHistoryBytes: bytes.byteLength } });
  const resourceCandidate = bounded.prepare({ protocolVersion: 1, documentId: "compact-history", baseRevision: 0,
    operations: [{ op: "insertFragment", nodeId: "p", position: "after", html: '<p><img src="assets/picture.png"></p>' }],
  }, { assets: [{ descriptor, bytes }] });
  expect(assetCost).toBeGreaterThan(bytes.byteLength);
  expect(() => bounded.commit(resourceCandidate)).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(bounded.history().undoSteps).toBe(0);
  session.undo(); expectPackage(session, before);
  session.redo(); expectPackage(session, withAsset);
  session.dispose(); bounded.dispose();
});

test("parking large structural states releases old trees beyond budget while the active structure stays warm", () => {
  const session = createDocumentSession(
    openDocument(
      fixture(`<p data-node-id="p">Alpha</p><p data-node-id="q">Other</p><p data-node-id="padding">${"x".repeat(2_150_000)}</p>`),
      { kind: "document" },
    ),
  );
  const initial = contentSource(session)!, release = vi.spyOn(initial.html as { releaseTree: () => void }, "releaseTree");
  session.commit(insert(session, "First"));
  expect(release).toHaveBeenCalledOnce();
  const first = contentSource(session)!, firstRelease = vi.spyOn(first.html as { releaseTree: () => void }, "releaseTree");
  const untouched = session.getNode("q");
  session.commit(prepare(session, { op: "setStyle", nodeId: "p", property: "color", value: "red" }));
  expect(firstRelease).not.toHaveBeenCalled();
  expect(session.getNode("q")).toBe(untouched);
  session.commit(insert(session, "Second"));
  expect(firstRelease).toHaveBeenCalledOnce();
  session.dispose(); release.mockRestore(); firstRelease.mockRestore();
});
