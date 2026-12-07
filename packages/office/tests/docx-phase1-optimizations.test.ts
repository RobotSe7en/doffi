import { describe, expect, test } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import {
  DEFAULT_DOCUMENT_READ_LIMITS,
  SourceStyleResolver,
  captureContentModel,
  createDocumentSession,
  openDocument,
} from "@doffi/core";
import type { SourceStyleNode } from "@doffi/core";
import { exportDocx, importDocx } from "@doffi/office";
import { body, mutateDocx } from "./regression-fixtures.js";
import { tableStylesFixture } from "./table-style-fixture.js";

function resolvedCss(session: ReturnType<typeof createDocumentSession>, nodeId: string) {
  const resolver = new SourceStyleResolver(
    session.snapshot().styles.map((sheet) => sheet.css),
    DEFAULT_DOCUMENT_READ_LIMITS,
  );
  const project = (id: string): SourceStyleNode => {
    const node = session.getNode(id)!;
    return {
      tag: node.tagName,
      attrs: node.attributes,
      parent: node.parentNodeId ? project(node.parentNodeId) : undefined,
    };
  };
  return resolver.get(project(nodeId));
}

describe("DOCX Phase 1 HTML/CSS bloat & export model reuse regressions", () => {
  test.each([
    { value: "中文𠀀\u{e0100}", script: "eastAsia" },
    { value: "é\u0301à", script: "hAnsi" },
    { value: "مرحبا", script: "cs" },
    { value: "Plain", script: undefined },
  ])("hoists a single $script script onto its run", ({ value, script }) => {
    const bytes = mutateDocx("01-text-numbering.docx", {
      "word/document.xml": (source) => body(source, `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`),
    });
    const model = openDocument(importDocx(bytes, { documentId: "hoisted-run" }), { kind: "document" });
    const runId = [...model.snapshot().html.matchAll(/data-node-id="([^"]+)"/g)]
      .map((match) => match[1]!)
      .find((id) => model.getNode(id)!.attributes["data-word-run"] === "true")!;
    const run = model.getNode(runId)!;
    expect(run.attributes["data-word-script"]).toBe(script);
    expect(run.attributes.class).toContain("word-default-run");
    expect(run.childNodeIds).toEqual([]);
    expect(run.text).toBe(value);
    const reopened = openDocument(importDocx(exportDocx(model).bytes, { documentId: "hoisted-reopened" }), { kind: "document" });
    expect(reopened.snapshot().html).toContain(value);
  });

  test.each([
    { chunks: ["中文", "汉字"], script: "eastAsia", segments: [] },
    { chunks: ["中文", "ASCII"], script: undefined, segments: [["eastAsia", "中文"]] },
    { chunks: ["中文", "é"], script: undefined, segments: [["eastAsia", "中文"], ["hAnsi", "é"]] },
    { chunks: ["é", "مرحبا"], script: undefined, segments: [["hAnsi", "é"], ["cs", "مرحبا"]] },
    { chunks: ["中文", "汉字A中é"], script: undefined, segments: [["eastAsia", "中文"], ["eastAsia", "汉字"], ["eastAsia", "中"], ["hAnsi", "é"]] },
    { chunks: ["A", "中文"], script: undefined, segments: [["eastAsia", "中文"]] },
  ])("preserves script roles across text chunks (case %#)", ({ chunks, script, segments }) => {
    const bytes = mutateDocx("01-text-numbering.docx", {
      "word/document.xml": (source) => body(source, "<w:p><w:r>" + chunks.map((value) => `<w:t>${value}</w:t>`).join("") + "</w:r></w:p>"),
    });
    const model = openDocument(importDocx(bytes, { documentId: "chunked-run" }), { kind: "document" });
    const runId = [...model.snapshot().html.matchAll(/data-node-id="([^"]+)"/g)]
      .map((match) => match[1]!)
      .find((id) => model.getNode(id)!.attributes["data-word-run"] === "true")!;
    const run = model.getNode(runId)!;
    expect(run.text).toBe(chunks.join(""));
    expect(run.attributes["data-word-script"]).toBe(script);
    expect(run.attributes.class).toContain("word-default-run");
    expect(run.childNodeIds.map((id) => {
      const child = model.getNode(id)!;
      return [child.attributes["data-word-script"], child.text];
    })).toEqual(segments);
    const reopened = openDocument(importDocx(exportDocx(model).bytes, { documentId: "chunked-reopened" }), { kind: "document" });
    const root = reopened.snapshot().metadata.word!.stories.find((story) => story.kind === "main")!.rootNodeId;
    expect(reopened.getNode(root)!.text).toBe(chunks.join(""));
  });

  test("default read limits admit more than 100k generated nodes while explicit budgets remain enforced", () => {
    expect(DEFAULT_DOCUMENT_READ_LIMITS).toEqual({
      maxFiles: 1024, maxPackageBytes: 32 * 1024 * 1024, maxFileBytes: 16 * 1024 * 1024,
      maxNodes: 300_000, maxDepth: 128, maxCssNodes: 100_000,
    });
    const count = 20_001;
    const bytes = mutateDocx("01-text-numbering.docx", {
      "word/document.xml": (source) => body(source, "<w:p><w:r><w:t>A中</w:t></w:r></w:p>".repeat(count)),
    });
    const pkg = importDocx(bytes, { documentId: "default-large" });
    const model = openDocument(pkg, { kind: "document" });
    const root = model.snapshot().metadata.word!.stories.find((story) => story.kind === "main")!.rootNodeId;
    expect(model.getNode(root)!.text).toBe("A中".repeat(count));
    // Each paragraph owns a run, two text leaves and an East Asian script span.
    expect(count * 5).toBeGreaterThan(100_000);
    expect(() => importDocx(bytes, { documentId: "limited-large", limits: { maxNodes: 100_000 } }))
      .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    expect(() => openDocument(pkg, { kind: "document", limits: { maxNodes: 100_000 } }))
      .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    expect(() => openDocument(pkg, { kind: "document", limits: { maxFileBytes: 1024 } }))
      .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  });

  test("extracts [data-word-script] font rules to styles.css and omits empty style attributes", () => {
    const bytes = mutateDocx("01-text-numbering.docx", {
      "word/styles.xml": () =>
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">' +
          '<w:name w:val="Normal"/>' +
          "<w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:eastAsia=\"SimSun\" w:hAnsi=\"Georgia\" w:cs=\"Amiri\"/></w:rPr>" +
          "</w:style>" +
          "</w:styles>",
      "word/document.xml": () =>
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          "<w:body>" +
          "<w:p><w:r><w:t>Hello 中文 مرحبا —</w:t></w:r></w:p>" +
          "<w:p><w:r><w:t>Plain</w:t></w:r></w:p>" +
          "</w:body></w:document>",
    });

    const pkg = importDocx(bytes, { documentId: "script-css", unsupportedContent: "reject" });
    const session = createDocumentSession(openDocument(pkg, { kind: "document" }));
    const snapshot = session.snapshot();

    expect(snapshot.html).not.toContain('style=""');
    expect(snapshot.styles[0]!.css).toContain('[data-word-script="eastAsia"]');
    expect(snapshot.styles[0]!.css).toContain('[data-word-script="hAnsi"]');
    expect(snapshot.styles[0]!.css).toContain('[data-word-script="cs"]');
    expect(snapshot.styles[0]!.css).toContain('[data-word-script="ascii"]');

    const collectScriptSpans = (id: string, out: string[] = []): string[] => {
      const node = session.getNode(id)!;
      if (node.attributes["data-word-script"]) out.push(id);
      for (const childId of node.childNodeIds) collectScriptSpans(childId, out);
      return out;
    };

    const mainRootId = snapshot.metadata.word!.stories.find((s) => s.kind === "main")!.rootNodeId;
    const scriptSpans = collectScriptSpans(mainRootId);
    expect(scriptSpans.length).toBeGreaterThanOrEqual(2);
    for (const spanId of scriptSpans) {
      expect(session.getNode(spanId)!.attributes.style).toBeUndefined();
    }

    const eastAsiaSpanId = scriptSpans.find(
      (id) => session.getNode(id)!.attributes["data-word-script"] === "eastAsia",
    )!;
    expect(resolvedCss(session, eastAsiaSpanId)["font-family"]).toContain("SimSun");

    const exported = exportDocx(session);
    const reopened = openDocument(
      importDocx(exported.bytes, { documentId: "script-css-reopened", unsupportedContent: "reject" }),
      { kind: "document" },
    );
    expect(reopened.snapshot().html).toContain("中文");
    session.dispose();
  });

  test("deduplicates identical table context classes as wt-c* while isolating edits", () => {
    const archive = unzipSync(tableStylesFixture());
    archive["word/document.xml"] = strToU8(
      strFromU8(archive["word/document.xml"]!).replace(/<w:tbl>[\s\S]*?<\/w:tbl>/, (t) => t + t),
    );
    const pkg = importDocx(zipSync(archive), {
      documentId: "dedup-wt",
      unsupportedContent: "reject",
    });
    const session = createDocumentSession(openDocument(pkg, { kind: "document" }));
    const tables = session.snapshot().metadata.word!.tables;
    expect(tables).toHaveLength(2);
    expect(tables[0]!.styleContexts!.length).toBeGreaterThan(0);
    expect(tables[0]!.styleContexts!.every((ctx) => /^wt-c\d+$/.test(ctx.cssClass))).toBe(true);
    expect(tables[0]!.styleContexts!.map((c) => c.cssClass)).toEqual(
      tables[1]!.styleContexts!.map((c) => c.cssClass),
    );

    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "dedup-wt",
        baseRevision: session.snapshot().manifest.revision,
        operations: [{ op: "formatWordTable", nodeId: tables[0]!.nodeId, styleId: "Blue" }],
      }),
    );
    const cellColor = (tableId: string) => {
      const findTd = (id: string): string | undefined => {
        const node = session.getNode(id)!;
        if (node.tagName === "td") return id;
        for (const childId of node.childNodeIds) {
          const hit = findTd(childId);
          if (hit) return hit;
        }
        return undefined;
      };
      return resolvedCss(session, findTd(tableId)!)["background-color"];
    };
    expect(cellColor(tables[0]!.nodeId)).toBe("#1111aa");
    expect(cellColor(tables[1]!.nodeId)).toBe("#aa1111");
    session.dispose();
  });

  test("captureContentModel and exportDocx reuse raised-limit validated sessions without re-parsing", () => {
    const paragraphs = Array.from(
      { length: 250 },
      (_, i) => `<w:p><w:r><w:t>Row ${i} 检查数据</w:t></w:r></w:p>`,
    ).join("");
    const bytes = mutateDocx("01-text-numbering.docx", {
      "word/document.xml": () =>
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        `<w:body>${paragraphs}</w:body></w:document>`,
    });
    const narrowLimits = { ...DEFAULT_DOCUMENT_READ_LIMITS, maxNodes: 200 };
    const raisedLimits = { ...DEFAULT_DOCUMENT_READ_LIMITS, maxNodes: 50_000 };
    const model = openDocument(
      importDocx(bytes, { documentId: "limits-reuse", limits: raisedLimits }),
      { kind: "document", limits: raisedLimits },
    );
    const session = createDocumentSession(model, { limits: raisedLimits });

    // Even when node count is above narrowLimits, matching raisedLimits reuses validated state.
    const captured = captureContentModel(session, "document", raisedLimits);
    expect(captured.snapshot().manifest.documentId).toBe("limits-reuse");

    const exported = exportDocx(session, { limits: raisedLimits });
    expect(exported.bytes.byteLength).toBeGreaterThan(0);

    // Narrower caller limits still force re-validation and fail against the node budget.
    expect(() => captureContentModel(session, "document", narrowLimits)).toThrow(
      /node budget|ResourceLimitExceeded|maxNodes/i,
    );
    session.dispose();
  });
});
