import { readFileSync } from "node:fs";
import { describe, expect, test } from "vitest";
import {
  captureContentModel,
  captureWorkbookModel,
  contractSchemas,
  createAssetDescriptor,
  createDocumentSession,
  createPresentation,
  createWorkbook,
  createWorkbookCalculator,
  createWordDocument,
  DEFAULT_DOCUMENT_READ_LIMITS,
  DocumentError,
  openDocument,
  parseContract,
} from "../src/index.js";
import type { DocumentOperation } from "../src/index.js";
import { setInlineStyles, setInlineStyle } from "../src/document/css.js";
import { parseHtml } from "../src/document/html.js";
import { freeze, isDeeplyFrozen } from "../src/document/validation.js";
import { clonePlain } from "../src/internal/plain.js";
import { presentationStyleImpact } from "../src/session/presentation-style-impact.js";
import { presentationSlideFingerprints } from "../src/session/presentation.js";
import { SourceStyleEdit } from "../src/session/source-styles.js";
import { parseWorkbookCellAttrs } from "../src/workbook/chunk-index.js";

const encode = (value: string) => new TextEncoder().encode(value);

describe("core performance & architecture regressions", () => {
  test("peekNode returns cached frozen attribute maps without materializing text or html", () => {
    const html =
      '<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="styles.css"></head>' +
      '<body><article data-node-id="root" data-office-kind="document">' +
      '<p data-node-id="p1" class="lead" data-test="ok"><span data-node-id="s1">Hello <strong data-node-id="s2">world</strong></span></p>' +
      "</article></body></html>";
    const parsed = parseHtml(
      html,
      { kind: "document", entrypoint: "content.html", styles: ["styles.css"], assets: [] },
      new Map([["styles.css", encode(".lead{color:#112233}")]]),
      DEFAULT_DOCUMENT_READ_LIMITS,
      { nodes: 0 },
    );

    const firstPeek = parsed.peekNode("p1");
    const secondPeek = parsed.peekNode("p1");
    expect(firstPeek).toBeDefined();
    expect(secondPeek).toBe(firstPeek);
    expect(Object.isFrozen(firstPeek)).toBe(true);
    expect(Object.isFrozen(firstPeek!.attributes)).toBe(true);
    expect(Object.isFrozen(firstPeek!.childNodeIds)).toBe(true);
    expect("text" in firstPeek!).toBe(false);
    expect("html" in firstPeek!).toBe(false);

    const fullNode = parsed.getNode("p1")!;
    expect(fullNode.attributes).toBe(firstPeek!.attributes);
    expect(fullNode.childNodeIds).toBe(firstPeek!.childNodeIds);
    expect(fullNode.text).toBe("Hello world");
    expect(fullNode.html).toContain('data-test="ok"');
    expect(parsed.getNode("p1")).toBe(fullNode);
  });

  test("releaseTree lazily re-parses released history HTML on undo, redo, and captured model reads while enforcing maxHistoryBytes", () => {
    // 1) Direct releaseTree() drops cached AST/node views and lazily re-parses on subsequent reads.
    const directParsed = parseHtml(
      '<!doctype html><html><head><meta charset="utf-8"></head><body><article data-node-id="root" data-office-kind="document"><p data-node-id="p1">Hello</p></article></body></html>',
      { kind: "document", entrypoint: "content.html", styles: [], assets: [] },
      new Map(),
      DEFAULT_DOCUMENT_READ_LIMITS,
      { nodes: 0 },
    );
    const firstView = directParsed.getNode("p1")!;
    const firstSig = directParsed.signature("p1");
    expect(directParsed.getNode("p1")).toBe(firstView);
    directParsed.releaseTree?.();
    const rebuiltView = directParsed.getNode("p1")!;
    expect(rebuiltView).not.toBe(firstView);
    expect(rebuiltView.html).toBe(firstView.html);
    expect(directParsed.signature("p1")).toBe(firstSig);

    // 2) Sessions retain a bounded warm window (WARM_HISTORY_TREES = 24), releasing older trees while keeping recent undo/redo warm.
    const doc = createWordDocument({ documentId: "lazy-history" });
    const session = createDocumentSession(openDocument(doc, { kind: "document" }), {
      sessionLimits: { maxHistoryBytes: 2 * 1024 * 1024 },
    });

    const p0 = captureContentModel(session);
    const p0View = p0.getNode("paragraph-1")!;
    const rev0Html = p0View.html;

    const apply = (operations: DocumentOperation[]) =>
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: "lazy-history",
          baseRevision: session.snapshot().manifest.revision,
          operations,
        }),
      );

    apply([{ op: "insertFragment", nodeId: "paragraph-1", position: "after", html: "<p>第二段😀</p>" }]);
    const secondId = session
      .snapshot()
      .html.match(/data-node-id="(edit-[^"]+)"[^>]*>第二段/)?.[1];
    expect(secondId).toBeDefined();
    const p1 = captureContentModel(session);
    const p1View = p1.getNode(secondId!)!;
    apply([{ op: "replaceText", nodeId: secondId!, from: 0, to: 3, expectedText: "第二段", text: "第三段" }]);
    const p2 = captureContentModel(session);

    // Within the warm window, recent trees remain cached across undo/redo without re-parsing.
    expect(p1.getNode(secondId!)).toBe(p1View);
    session.undo();
    expect(session.getNode(secondId!)!.text).toBe("第二段😀");
    expect(p1.getNode(secondId!)).toBe(p1View);
    session.redo();
    expect(session.getNode(secondId!)!.text).toBe("第三段😀");
    expect(p2.getNode(secondId!)!.text).toBe("第三段😀");

    // Exceeding the 24-tree warm window releases the oldest history states while keeping recent undo/redo warm.
    for (let step = 0; step < 25; step++) {
      apply([{ op: "insertFragment", nodeId: "paragraph-1", position: "after", html: `<p>step-${step}</p>` }]);
    }
    const pRecent = captureContentModel(session);
    const recentView = pRecent.getNode("paragraph-1")!;
    // p0 was evicted past the warm window, so reading it lazily re-parses a fresh view matching rev0Html.
    const p0Rebuilt = p0.getNode("paragraph-1")!;
    expect(p0Rebuilt).not.toBe(p0View);
    expect(p0Rebuilt.html).toBe(rev0Html);
    // Recent undo/redo stays warm without evicting or re-parsing pRecent.
    session.undo();
    session.redo();
    expect(pRecent.getNode("paragraph-1")).toBe(recentView);
    // Undoing all 27 steps restores rev 0 accurately even across evicted states.
    for (let step = 0; step < 27; step++) session.undo();
    expect(session.getNode("paragraph-1")!.html).toBe(rev0Html);
    expect(session.getNode(secondId!)).toBeUndefined();
    session.redo();
    expect(session.getNode(secondId!)!.text).toBe("第二段😀");
    session.redo();
    expect(session.getNode(secondId!)!.text).toBe("第三段😀");

    // Releasing trees never relaxes maxHistoryBytes.
    const initialSize = [...session.serialize().values()].reduce((acc, b) => acc + b.byteLength, 0);
    const strictSession = createDocumentSession(openDocument(doc, { kind: "document" }), {
      sessionLimits: { maxHistoryBytes: initialSize + 16 },
    });
    expect(() =>
      strictSession.commit(
        strictSession.prepare({
          protocolVersion: 1,
          documentId: "lazy-history",
          baseRevision: strictSession.snapshot().manifest.revision,
          operations: [
            {
              op: "replaceText",
              nodeId: "paragraph-1",
              from: 0,
              to: 0,
              expectedText: "",
              text: "x".repeat(512),
            },
          ],
        }),
      ),
    ).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));

    session.dispose();
    strictSession.dispose();
  });

  test("replaceTextLeaf commits incrementally, detects no-ops via same(), and round-trips through undo/redo/serialize", () => {
    const doc = createWordDocument({ documentId: "leaf-commit" });
    const session = createDocumentSession(openDocument(doc, { kind: "document" }));

    const prep1 = session.prepare({
      protocolVersion: 1,
      documentId: "leaf-commit",
      baseRevision: 0,
      operations: [
        { op: "replaceText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "Alpha" },
      ],
    });
    expect(session.commit(prep1)).toMatchObject({ revision: 1, changed: true });

    const prep2 = session.prepare({
      protocolVersion: 1,
      documentId: "leaf-commit",
      baseRevision: 1,
      operations: [
        { op: "replaceText", nodeId: "paragraph-1", from: 5, to: 5, expectedText: "", text: " Beta" },
      ],
    });
    expect(session.commit(prep2)).toMatchObject({ revision: 2, changed: true });

    // Multi-op no-op reverting back to base state detects unchanged snapshot cleanly.
    const noopCandidate = session.prepare({
      protocolVersion: 1,
      documentId: "leaf-commit",
      baseRevision: 2,
      operations: [
        { op: "replaceText", nodeId: "paragraph-1", from: 10, to: 10, expectedText: "", text: "!" },
        { op: "replaceText", nodeId: "paragraph-1", from: 10, to: 11, expectedText: "!", text: "" },
      ],
    });
    expect(session.commit(noopCandidate)).toMatchObject({ changed: false });

    expect(session.getNode("paragraph-1")!.text).toBe("Alpha Beta");
    const reopened = openDocument(session.serialize(), { kind: "document" });
    expect(reopened.getNode("paragraph-1")!.text).toBe("Alpha Beta");

    session.undo();
    expect(session.getNode("paragraph-1")!.text).toBe("Alpha");
    session.redo();
    expect(session.getNode("paragraph-1")!.text).toBe("Alpha Beta");
    session.dispose();
  });

  test("freeze() short-circuits already-frozen subtrees and deeply freezes mutable ones", () => {
    const preFrozen = Object.freeze({ nested: Object.freeze({ x: 1 }), list: Object.freeze([2, 3]) });
    expect(freeze(preFrozen)).toBe(preFrozen);

    const mixed = {
      already: preFrozen,
      fresh: { inner: [10, { deep: "ok" }] },
    };
    const result = freeze(mixed);
    expect(result).toBe(mixed);
    expect(result.already).toBe(preFrozen);
    expect(Object.isFrozen(result)).toBe(true);
    expect(Object.isFrozen(result.fresh)).toBe(true);
    expect(Object.isFrozen(result.fresh.inner)).toBe(true);
    expect(Object.isFrozen(result.fresh.inner[1])).toBe(true);
    expect(() => {
      (result.fresh.inner as number[])[0] = 99;
    }).toThrow(TypeError);
  });

  test("single-pass parseContract preserves discriminated union validation, error paths, and fail-fast array bounds", () => {
    const valid = {
      protocolVersion: 1,
      documentId: "doc-1",
      baseRevision: 0,
      operations: [
        { op: "replaceText", nodeId: "p-1", from: 0, to: 1, expectedText: "a", text: "b" },
        { op: "setWorkbookSettings", changes: { calculationMode: "manual" } },
      ],
    };
    expect(parseContract("document-transaction", valid)).toEqual(valid);

    try {
      parseContract("document-transaction", {
        protocolVersion: 1,
        documentId: "doc-1",
        baseRevision: 0,
        operations: [
          {
            op: "setPresentationGeometry",
            nodeId: "shape-1",
            geometry: { x: 0, y: 0, width: -1, height: 10, rotation: 0, flipH: false, flipV: false },
          },
        ],
      });
      throw new Error("Expected invalid geometry rejection");
    } catch (error) {
      expect(error).toBeInstanceOf(DocumentError);
      const err = error as DocumentError;
      expect(err.code).toBe("InvalidOperation");
      expect(err.details.some((d) => JSON.stringify(d.path) === JSON.stringify(["operations", 0, "geometry", "width"]))).toBe(true);
    }

    // Ensure fail-fast invariant: rejecting scalar/type mismatch on object prevents reading tail array elements.
    const poisonArray = [{ op: "replaceText", nodeId: "n1", from: 0, to: 0, expectedText: "", text: "x" }];
    Object.defineProperty(poisonArray, 1, {
      enumerable: true,
      get() {
        throw new Error("Array tail should not be read before preceding rejection");
      },
    });
    expect(() =>
      parseContract("document-transaction", {
        protocolVersion: 999,
        documentId: "doc-1",
        baseRevision: 0,
        operations: poisonArray,
      }),
    ).toThrow(DocumentError);
  });

  test("setInlineStyles batches property writes identically to chained setInlineStyle", () => {
    const entries: readonly (readonly [string, string])[] = [
      ["color", "#112233!important"],
      ["font-size", "14pt!important"],
      ["margin", "0!important"],
      ["padding", "0!important"],
    ];
    let sequential = "font-family:serif;color:red";
    for (const [prop, value] of entries) {
      sequential = setInlineStyle(sequential, prop, value, DEFAULT_DOCUMENT_READ_LIMITS);
    }
    const batched = setInlineStyles("font-family:serif;color:red", entries, DEFAULT_DOCUMENT_READ_LIMITS);
    expect(batched).toBe(sequential);
  });

  test("PPTX slide impact cache tracks per-slide, layout, and undo/redo changes accurately", () => {
    const pkg = createPresentation({ documentId: "ppt-impact" });
    const s = createDocumentSession(openDocument(pkg, { kind: "presentation" }));
    const meta0 = s.snapshot().metadata.presentation!;
    const slide1 = meta0.slides[0]!;
    s.commit(
      s.prepare({
        protocolVersion: 1,
        documentId: "ppt-impact",
        baseRevision: 0,
        operations: [
          {
            op: "insertPresentationObject",
            parentNodeId: slide1.rootNodeId,
            geometry: { x: 20, y: 20, width: 120, height: 60, rotation: 0, flipH: false, flipV: false },
            object: { kind: "geometry", preset: "rect", text: "Slide 1 Shape" },
          },
        ],
      }),
    );
    const obj1 = s.snapshot().metadata.presentation!.objects.find((o) => {
      let cur = s.getNode(o.nodeId);
      while (cur) {
        if (cur.nodeId === slide1.rootNodeId) return true;
        cur = cur.parentNodeId ? s.getNode(cur.parentNodeId) : undefined;
      }
      return false;
    })!;
    const slide2 = s.prepare({
      protocolVersion: 1,
      documentId: "ppt-impact",
      baseRevision: s.snapshot().manifest.revision,
      operations: [{ op: "duplicateSlide", slideId: slide1.slideId }],
    });
    s.commit(slide2);
    const meta2 = s.snapshot().metadata.presentation!;
    expect(meta2.slides).toHaveLength(2);

    // Editing slide 1 affects only slide-1, leaving duplicated slide untouched.
    const editSlide1 = s.prepare({
      protocolVersion: 1,
      documentId: "ppt-impact",
      baseRevision: s.snapshot().manifest.revision,
      operations: [{ op: "setStyle", nodeId: obj1.nodeId, property: "background-color", value: "#abcdef" }],
    });
    expect(editSlide1.affectedSlideIds).toEqual([slide1.slideId]);
    const commit1 = s.commit(editSlide1);
    expect(commit1.affectedSlideIds).toEqual([slide1.slideId]);

    // Undo and redo report exact same impacted slide IDs.
    expect(s.undo().affectedSlideIds).toEqual([slide1.slideId]);
    expect(s.redo().affectedSlideIds).toEqual([slide1.slideId]);

    // Editing a shared master object impacts both slides inheriting that master.
    const masterId = meta2.masters[0]!.rootNodeId;
    const masterEdit = s.prepare({
      protocolVersion: 1,
      documentId: "ppt-impact",
      baseRevision: s.snapshot().manifest.revision,
      operations: [
        {
          op: "insertPresentationObject",
          parentNodeId: masterId,
          geometry: { x: 10, y: 10, width: 40, height: 20, rotation: 0, flipH: false, flipV: false },
          object: {
            kind: "geometry",
            preset: "rect",
            text: "Master Header",
          },
        },
      ],
    });
    expect(new Set(masterEdit.affectedSlideIds)).toEqual(new Set(meta2.slides.map((sl) => sl.slideId)));
    s.dispose();
  });

  test("workbook rebase(), plain-cell patching, and AST-reused formula calculation preserve exact source and results", () => {
    const wb = createWorkbook({ documentId: "wb-opt" });
    const session = createDocumentSession(openDocument(wb, { kind: "workbook" }));
    const calculator = createWorkbookCalculator(session);

    const commit = (operations: DocumentOperation[]) =>
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: "wb-opt",
          baseRevision: session.snapshot().manifest.revision,
          operations,
        }),
      );

    commit([
      {
        op: "setWorkbookNumberFormat",
        format: { formatId: "nf-opt", code: "0.00" },
      },
      {
        op: "addWorkbookComment",
        anchor: { kind: "cells", sheetId: "sheet-1", ranges: [{ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }] },
        html: "<p>Note</p>",
      },
      {
        op: "setWorkbookCells",
        sheetId: "sheet-1",
        cells: [
          { row: 0, column: 0, source: { kind: "value", value: { type: "number", value: 12 } } },
          { row: 0, column: 1, source: { kind: "formula", expression: "=A1*3" } },
          { row: 0, column: 2, source: { kind: "formula", expression: "=SUM(A1:B1)" } },
        ],
      },
    ]);

    expect(session.snapshot().manifest.revision).toBe(1);
    expect(session.snapshot().annotations[0]!.baseRevision).toBe(1);

    const calc1 = calculator.calculateSync();
    expect(calc1.cells.find((c) => c.row === 0 && c.column === 2)).toMatchObject({
      state: "valid",
      value: { type: "number", value: 48 },
    });

    // Format-only edit uses parseWorkbookCellAttrs fast path cleanly and preserves cached/stale state & formula.
    commit([
      {
        op: "setWorkbookCellFormats",
        sheetId: "sheet-1",
        cells: [{ row: 0, column: 1, formatId: "nf-opt" }],
      },
    ]);
    const b1 = session.getCell("sheet-1", 0, 1)!;
    expect(b1.formula?.expression).toBe("=A1*3");
    expect(b1.formatId).toBe("nf-opt");
    expect(parseWorkbookCellAttrs(b1.html).attrs["data-format-id"]).toBe("nf-opt");

    const capturedRev2 = captureWorkbookModel(session);
    expect(capturedRev2.snapshot().manifest.revision).toBe(2);
    expect(openDocument(session.serialize(), { kind: "workbook" }).snapshot()).toEqual(session.snapshot());

    session.undo();
    expect(session.snapshot().annotations[0]!.baseRevision).toBe(3);
    expect(capturedRev2.getCell("sheet-1", 0, 1)?.formatId).toBe("nf-opt");

    session.redo();
    expect(session.snapshot().annotations[0]!.baseRevision).toBe(4);
    expect(calculator.calculateSync().cells.find((c) => c.row === 0 && c.column === 2)).toMatchObject({
      state: "valid",
      value: { type: "number", value: 48 },
    });

    calculator.dispose();
    session.dispose();
  });

  test("freeze() deeply freezes shallow-frozen objects and sets deep-freeze tracking", () => {
    const nested = { a: 1 };
    const list = [2];
    const shallow = Object.freeze({ nested, list });
    expect(isDeeplyFrozen(shallow)).toBe(false);

    expect(freeze(shallow)).toBe(shallow);
    expect(isDeeplyFrozen(shallow)).toBe(true);
    expect(Object.isFrozen(nested)).toBe(true);
    expect(Object.isFrozen(list)).toBe(true);
    expect(() => {
      nested.a = 9;
    }).toThrow(TypeError);
    expect(() => {
      list.push(3);
    }).toThrow(TypeError);
  });

  test("reconcileFragment preserves data-node-id on <br> and <img> void nodes", () => {
    const png = new Uint8Array(
      readFileSync(new URL("../../../examples/fidelity/assets/sample.png", import.meta.url)),
    );
    const pkg = new Map(createWordDocument({ documentId: "reconcile-void" }));
    const manifest = JSON.parse(new TextDecoder().decode(pkg.get("manifest.json")));
    manifest.assets = [createAssetDescriptor("assets/sample.png", "image/png", png)];
    pkg.set("manifest.json", encode(JSON.stringify(manifest)));
    pkg.set("assets/sample.png", png);

    const session = createDocumentSession(openDocument(pkg, { kind: "document" }));
    const commit = (operations: DocumentOperation[]) =>
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: "reconcile-void",
          baseRevision: session.snapshot().manifest.revision,
          operations,
        }),
      );

    // 1) <br data-node-id="...">
    commit([
      { op: "replaceText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "A\nB" },
    ]);
    const brId = session.snapshot().html.match(/<br[^>]*data-node-id="(edit-[^"]+)"/)?.[1];
    expect(brId).toBeDefined();
    commit([
      {
        op: "reconcileFragment",
        nodeId: "paragraph-1",
        html: `A2<br data-node-id="${brId}">B2`,
        textEdits: [{ nodeId: "paragraph-1", from: 0, to: 3, expectedText: "A\nB", text: "A2\nB2" }],
      },
    ]);
    expect(session.getNode("paragraph-1")!.text).toBe("A2\nB2");
    expect(session.getNode(brId!)?.tagName).toBe("br");

    // 2) <img data-node-id="...">
    commit([
      { op: "insertFragment", nodeId: "paragraph-1", position: "end", html: '<img src="assets/sample.png" alt="pic">' },
    ]);
    const imgId = session.snapshot().html.match(/<img[^>]*data-node-id="(edit-[^"]+)"/)?.[1];
    expect(imgId).toBeDefined();
    commit([
      {
        op: "reconcileFragment",
        nodeId: "paragraph-1",
        html: `A2<br data-node-id="${brId}">B2<img data-node-id="${imgId}" src="assets/sample.png" alt="after">`,
        textEdits: [],
      },
    ]);
    expect(session.getNode(imgId!)?.tagName).toBe("img");
    expect(session.getNode(imgId!)?.attributes.alt).toBe("after");
    session.dispose();
  });

  test("DocumentEdit.apply preserves per-op budget and asset checks before subsequent removeNode", () => {
    const png = new Uint8Array(
      readFileSync(new URL("../../../examples/fidelity/assets/sample.png", import.meta.url)),
    );
    const jsonBytes = encode('{"ok":true}');
    const pkg = new Map(createWordDocument({ documentId: "multi-op-check" }));
    const manifest = JSON.parse(new TextDecoder().decode(pkg.get("manifest.json")));
    manifest.assets = [
      createAssetDescriptor("assets/sample.png", "image/png", png),
      createAssetDescriptor("assets/data.json", "application/json", jsonBytes),
    ];
    pkg.set("manifest.json", encode(JSON.stringify(manifest)));
    pkg.set("assets/sample.png", png);
    pkg.set("assets/data.json", jsonBytes);

    // Non-image replaceAsset followed by removeNode still fails UnsupportedFeature on op 1.
    const imgSession = createDocumentSession(openDocument(pkg, { kind: "document" }));
    imgSession.commit(
      imgSession.prepare({
        protocolVersion: 1,
        documentId: "multi-op-check",
        baseRevision: 0,
        operations: [
          { op: "insertFragment", nodeId: "paragraph-1", position: "end", html: '<img src="assets/sample.png" alt="pic">' },
        ],
      }),
    );
    const imgId = imgSession.snapshot().html.match(/<img[^>]*data-node-id="(edit-[^"]+)"/)?.[1]!;
    expect(() =>
      imgSession.prepare({
        protocolVersion: 1,
        documentId: "multi-op-check",
        baseRevision: 1,
        operations: [
          { op: "replaceAsset", nodeId: imgId, assetPath: "assets/data.json" },
          { op: "removeNode", nodeId: imgId },
        ],
      }),
    ).toThrowError(expect.objectContaining({ code: "UnsupportedFeature" }));
    imgSession.dispose();

    // Oversized setStyle followed by removeNode still fails ResourceLimitExceeded against maxFileBytes on op 1.
    const tightSession = createDocumentSession(
      openDocument(pkg, { kind: "document" }),
      { limits: { maxFileBytes: 2500 } },
    );
    tightSession.commit(
      tightSession.prepare({
        protocolVersion: 1,
        documentId: "multi-op-check",
        baseRevision: 0,
        operations: [
          { op: "insertFragment", nodeId: "paragraph-1", position: "after", html: "<p>temp</p>" },
        ],
      }),
    );
    const tempId = tightSession.snapshot().html.match(/data-node-id="(edit-[^"]+)"[^>]*>temp/)?.[1]!;
    expect(() =>
      tightSession.prepare({
        protocolVersion: 1,
        documentId: "multi-op-check",
        baseRevision: 1,
        operations: [
          { op: "setStyle", nodeId: tempId, property: "font-family", value: "a".repeat(2200) },
          { op: "removeNode", nodeId: tempId },
        ],
      }),
    ).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    tightSession.dispose();
  });

  test("parseContract matches Zod error semantics across unions, discriminatedUnions, __proto__, and optional undefined", () => {
    // 3a: union failing before entering nested array yields invalid_union at [] (not Option 0 unrecognized_keys).
    const badMetaInput = { workbook: { activeSheetId: "s1", sheets: [{ sheetId: "s1", name: 123 }] } };
    const zodMeta = contractSchemas["document-metadata"].safeParse(badMetaInput);
    expect(zodMeta.success).toBe(false);
    try {
      parseContract("document-metadata", badMetaInput);
      throw new Error("Expected failure");
    } catch (error) {
      const err = error as DocumentError;
      expect(err.code).toBe("InvalidDocument");
      expect(err.details[0]?.code).toBe(zodMeta.error!.issues[0]!.code);
      expect(err.details[0]?.path).toEqual(zodMeta.error!.issues[0]!.path);
    }

    // 3a: union inside outer array prefers later matching option's nested array error over earlier scalar mismatch.
    const badTextSetAnnotation = {
      annotationId: "a1",
      documentId: "d1",
      baseRevision: 0,
      status: "open",
      bodyNodeId: "comment-body",
      anchor: { kind: "text-set", ranges: [{ nodeId: "", from: 0, to: 1, quote: "x" }] },
    };
    try {
      parseContract("annotations", [badTextSetAnnotation]);
      throw new Error("Expected failure");
    } catch (error) {
      const err = error as DocumentError;
      expect(err.details[0]?.code).toBe("too_small");
      expect(err.details[0]?.path).toEqual([0, "anchor", "ranges", 0, "nodeId"]);
    }

    // 3a: union inside outer array where all options fail on scalars yields invalid_union at [0].
    const zodAnnEmpty = contractSchemas.annotations.safeParse([{}]);
    expect(zodAnnEmpty.success).toBe(false);
    try {
      parseContract("annotations", [{}]);
      throw new Error("Expected failure");
    } catch (error) {
      const err = error as DocumentError;
      expect(err.details[0]?.code).toBe(zodAnnEmpty.error!.issues[0]!.code);
      expect(err.details[0]?.path).toEqual(zodAnnEmpty.error!.issues[0]!.path);
    }

    // 3b: discriminatedUnion unknown discriminator preserves discriminator field in issue path.
    const badOp = { op: "nonexistentOp" };
    const zodOp = contractSchemas["document-operation"].safeParse(badOp);
    expect(zodOp.success).toBe(false);
    try {
      parseContract("document-operation", badOp);
      throw new Error("Expected failure");
    } catch (error) {
      const err = error as DocumentError;
      expect(err.details[0]?.code).toBe("invalid_union");
      expect(err.details[0]?.path).toEqual(zodOp.error!.issues[0]!.path);
    }
    const badTx = { protocolVersion: 1, documentId: "d", baseRevision: 0, operations: [badOp] };
    const zodTx = contractSchemas["document-transaction"].safeParse(badTx);
    expect(zodTx.success).toBe(false);
    try {
      parseContract("document-transaction", badTx);
      throw new Error("Expected failure");
    } catch (error) {
      const err = error as DocumentError;
      expect(err.details[0]?.path).toEqual(zodTx.error!.issues[0]!.path);
    }

    // 3c: ZodRecord and clonePlain are safe against __proto__ prototype mutation.
    const opWithProto = {
      op: "setWorkbookStyleClass",
      cssClass: "c1",
      properties: JSON.parse('{"__proto__":{"polluted":true},"color":"red"}'),
    };
    const zodProtoOp = contractSchemas["document-operation"].safeParse(opWithProto);
    expect(zodProtoOp.success).toBe(true);
    const parsedProtoOp = parseContract("document-operation", opWithProto) as {
      properties: Record<string, unknown>;
    };
    expect(Object.getPrototypeOf(parsedProtoOp.properties)).toBe(Object.prototype);
    expect(parsedProtoOp.properties).toEqual((zodProtoOp.data as { properties: Record<string, unknown> }).properties);

    const clonedProto = clonePlain(JSON.parse('{"__proto__":{"polluted":true},"ok":1}') as Record<string, unknown>);
    expect(Object.getPrototypeOf(clonedProto)).toBe(Object.prototype);
    expect(Object.hasOwn(clonedProto, "__proto__")).toBe(true);
    expect(clonedProto.ok).toBe(1);

    // 3d: ZodObject preserves explicit own undefined optional fields and omits absent ones.
    const docMetaBase = JSON.parse(
      new TextDecoder().decode(createWordDocument({ documentId: "meta-undef" }).get("metadata.json")!),
    ) as Record<string, unknown>;
    const withOwnUndefined = { ...docMetaBase, title: undefined };
    const zodUndef = contractSchemas["document-metadata"].safeParse(withOwnUndefined);
    expect(zodUndef.success).toBe(true);
    const parsedUndef = parseContract("document-metadata", withOwnUndefined);
    expect(Object.hasOwn(parsedUndef, "title")).toBe(Object.hasOwn(zodUndef.data as object, "title"));
    const { title: _omitted, ...docMetaWithoutTitle } = docMetaBase;
    const parsedAbsent = parseContract("document-metadata", docMetaWithoutTitle);
    expect(Object.hasOwn(parsedAbsent, "title")).toBe(false);
  });

  test("SourceStyleEdit.snapshot is deeply frozen and caches reject shallow-frozen inputs", () => {
    const files = new Map<string, Uint8Array>([["styles.css", encode(".a{color:red}")]]);
    const stylesEdit = new SourceStyleEdit(files, ["styles.css"], DEFAULT_DOCUMENT_READ_LIMITS);
    const snap = stylesEdit.snapshot();
    expect(Object.isFrozen(snap)).toBe(true);
    expect(Object.isFrozen(snap[0])).toBe(true);
    expect(isDeeplyFrozen(snap)).toBe(true);
    expect(() => {
      (snap[0] as { css: string }).css = "mutated";
    }).toThrow(TypeError);

    // Shallow-frozen styles array with mutable ContextStyle entry must not stay cached across mutations.
    const mutableEntry = { path: "styles.css", css: ".a{color:red}" };
    const shallowStyles = Object.freeze([mutableEntry]);
    const fn1 = presentationStyleImpact(shallowStyles);
    expect(fn1(new Set(["a"]), new Set())).toContain("red");
    mutableEntry.css = ".a{color:blue}";
    const fn2 = presentationStyleImpact(shallowStyles);
    expect(fn2(new Set(["a"]), new Set())).toContain("blue");

    // Shallow-frozen snapshot.styles passed to presentationSlideFingerprints must not serve stale fingerprints.
    const pkg = createPresentation({ documentId: "ppt-shallow-cache" });
    const model = openDocument(pkg, { kind: "presentation" });
    const html = parseHtml(
      model.snapshot().html,
      model.snapshot().manifest,
      new Map(model.serialize()),
      DEFAULT_DOCUMENT_READ_LIMITS,
      { nodes: 0 },
    );
    const slideId = model.snapshot().metadata.presentation!.slides[0]!.slideId;
    const themeClass = model.snapshot().metadata.presentation!.themes[0]!.cssClass;
    const styleEntry = { path: "styles.css", css: `.${themeClass}{color:#111111}` };
    const shallowState = {
      snapshot: {
        ...model.snapshot(),
        styles: Object.freeze([styleEntry]),
      },
      html,
    };
    const fp1 = presentationSlideFingerprints(shallowState).get(slideId);
    styleEntry.css = `.${themeClass}{color:#222222}`;
    const fp2 = presentationSlideFingerprints(shallowState).get(slideId);
    expect(fp2).not.toBe(fp1);
  });
});
