import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { describe, expect, test } from "vitest";
import { createDocumentSession, createWordDocument, openDocument } from "@doffi/core";
import { buildWordOutlineLevelOperations } from "../src/word-dialog-kit.js";
import { createWordCommandRouter } from "../src/rich-text/word-command-router.js";
import type { WordCommandRouterHost } from "../src/rich-text/word-command-router.js";

describe("Editor Phase 1 regressions", () => {
  test("setOutlineLevel auto-creates missing Heading2..6 styles without throwing", () => {
    const model = openDocument(createWordDocument({ documentId: "outline-missing-style" }), {
      kind: "document",
    });
    const session = createDocumentSession(model);
    const snapshot = session.snapshot();
    const paragraph = session
      .getNode(snapshot.metadata.word!.stories.find((s) => s.kind === "main")!.rootNodeId)!
      .childNodeIds
      .flatMap((sec) => session.getNode(sec)!.childNodeIds)[0]!;

    // createWordDocument starts with Normal, Heading1, Heading2 — Heading3 is missing.
    expect(snapshot.metadata.word!.styles.some((s) => s.styleId === "Heading3")).toBe(false);

    let errorThrown: unknown;
    const fakeParagraph = { dataset: { nodeId: paragraph } } as unknown as HTMLElement;
    const router = createWordCommandRouter({
      document: {} as Document,
      shadow: {} as ShadowRoot,
      stage: {} as HTMLElement,
      session,
      multiSelection: {
        paragraphs: () => [fakeParagraph],
        clear: () => {},
        cells: () => [],
      } as unknown as WordCommandRouterHost["multiSelection"],
      typingStyles: new Map(),
      parityControls: {} as WordCommandRouterHost["parityControls"],
      academicControls: {} as WordCommandRouterHost["academicControls"],
      templateControls: {} as WordCommandRouterHost["templateControls"],
      drawTable: {} as WordCommandRouterHost["drawTable"],
      drawingControls: {} as WordCommandRouterHost["drawingControls"],
      referenceControls: {} as WordCommandRouterHost["referenceControls"],
      linkControls: {} as WordCommandRouterHost["linkControls"],
      chartControls: {} as WordCommandRouterHost["chartControls"],
      controlControls: {} as WordCommandRouterHost["controlControls"],
      mathControls: {} as WordCommandRouterHost["mathControls"],
      toolsControls: {} as WordCommandRouterHost["toolsControls"],
      reviewControls: {} as WordCommandRouterHost["reviewControls"],
      listControls: {} as WordCommandRouterHost["listControls"],
      fontControls: {} as WordCommandRouterHost["fontControls"],
      styleControls: {} as WordCommandRouterHost["styleControls"],
      pageControls: {} as WordCommandRouterHost["pageControls"],
      watermarkControls: {} as WordCommandRouterHost["watermarkControls"],
      tableControls: {} as WordCommandRouterHost["tableControls"],
      getRoot: () => ({}) as HTMLElement,
      getFrame: () => ({}) as Document,
      isDisposed: () => false,
      isComposing: () => false,
      getProjection: () => ({}) as ReturnType<WordCommandRouterHost["getProjection"]>,
      getActiveStoryId: () => undefined,
      getSavedSelection: () => undefined,
      setSavedSelection: () => {},
      setTypingAnchor: () => {},
      setPendingPasteMode: () => {},
      setRevisionDisplay: () => {},
      setShowMarks: () => {},
      ensureBodyEditable: () => {},
      currentSection: () => snapshot.metadata.sections![0]!.sectionId,
      currentSource: () => ({}) as ReturnType<WordCommandRouterHost["currentSource"]>,
      selectedRange: () => undefined,
      selectedParagraphs: () => [fakeParagraph],
      editStory: () => {},
      openWordPanel: () => {},
      applyLivePreview: () => {},
      clearLivePreviewIfActive: () => {},
      formatAppearance: () => {},
      mutate: () => {},
      insert: () => {},
      refresh: () => {},
      notifyFormat: () => {},
      onError: (reason) => {
        errorThrown = reason;
      },
    });

    router.executeWordCommand({ type: "word", action: "setOutlineLevel", level: 2 });

    expect(errorThrown).toBeUndefined();
    const next = session.snapshot();
    expect(next.manifest.revision).toBe(1);
    expect(next.metadata.word!.styles.some((s) => s.styleId === "Heading3")).toBe(true);
    expect(session.getNode(paragraph)!.attributes["data-word-style"]).toBe("Heading3");
    expect(session.getNode(paragraph)!.attributes["data-word-outline-level"]).toBe("2");
    router.dispose();
    session.dispose();
  });

  test("buildWordOutlineLevelOperations creates missing Heading styles and omits missing Normal", () => {
    const model = openDocument(createWordDocument({ documentId: "outline-helper" }), {
      kind: "document",
    });
    const session = createDocumentSession(model);
    const snapshot = session.snapshot();
    const paragraph = session
      .getNode(snapshot.metadata.word!.stories.find((s) => s.kind === "main")!.rootNodeId)!
      .childNodeIds.flatMap((sec) => session.getNode(sec)!.childNodeIds)[0]!;

    const demoteOps = buildWordOutlineLevelOperations(session, [paragraph], 3);
    expect(demoteOps.map((op) => op.op)).toEqual(["setWordStyle", "setWordParagraph"]);
    expect(demoteOps[1]).toMatchObject({
      op: "setWordParagraph",
      nodeId: paragraph,
      outlineLevel: 3,
      styleId: "Heading4",
    });

    // Simulate a document missing the Normal style when demoting to body text (level === null).
    const bodyOnlyOps = buildWordOutlineLevelOperations(
      {
        ...session,
        snapshot: () =>
          ({
            ...snapshot,
            metadata: {
              ...snapshot.metadata,
              word: {
                ...snapshot.metadata.word!,
                styles: snapshot.metadata.word!.styles.filter((s) => s.styleId !== "Normal"),
              },
            },
          }) as typeof snapshot,
      },
      [paragraph],
      null,
    );
    expect(bodyOnlyOps).toEqual([
      {
        op: "setWordParagraph",
        nodeId: paragraph,
        outlineLevel: null,
      },
    ]);
    session.dispose();
  });

  test("interaction.ts preserves --doffi-interaction-columns in @media(max-width:1350px)", () => {
    const source = readFileSync(resolve(__dirname, "../src/interaction.ts"), "utf8");
    expect(source).toMatch(
      /@media\(max-width:1350px\)\{\.workspace-body\{grid-template-columns:var\(--doffi-interaction-columns,/,
    );
  });
});
