import { describe, expect, test } from "vitest";
import {
  captureContentModel,
  captureWorkbookModel,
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
import { freeze } from "../src/document/validation.js";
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
    const doc = createWordDocument({ documentId: "lazy-history" });
    const session = createDocumentSession(openDocument(doc, { kind: "document" }), {
      sessionLimits: { maxHistoryBytes: 256 * 1024 },
    });

    const p0 = captureContentModel(session);
    const rev0Html = p0.getNode("paragraph-1")!.html;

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
    apply([{ op: "replaceText", nodeId: secondId!, from: 0, to: 3, expectedText: "第二段", text: "第三段" }]);
    const p2 = captureContentModel(session);

    // Earlier captured models remain readable after active tree transitions released prior trees.
    expect(p0.getNode("paragraph-1")!.html).toBe(rev0Html);
    expect(p1.getNode(secondId!)!.text).toBe("第二段😀");
    expect(p2.getNode(secondId!)!.text).toBe("第三段😀");

    session.undo();
    expect(session.getNode(secondId!)!.text).toBe("第二段😀");
    session.undo();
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
});
