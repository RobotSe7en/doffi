import { expect, test } from "vitest";
import { createDocumentSession, createWordDocument, openDocument } from "@doffi/core";
import { mountDocumentInteraction } from "../src/interaction.js";
import { mountDocumentTextEditor } from "../src/rich-text.js";
import type { SharedPreviewHost } from "../src/shared-preview.js";

test("a canvas cannot cross editing sessions even when their document IDs and revisions agree", () => {
  const files = createWordDocument({ documentId: "same-document" });
  const owner = createDocumentSession(openDocument(files, { kind: "document" }));
  const other = createDocumentSession(openDocument(files, { kind: "document" }));
  const sharedPreview = { owner } as unknown as SharedPreviewHost;
  try {
    for (const mount of [mountDocumentInteraction, mountDocumentTextEditor])
      expect(() => mount({} as HTMLElement, other, { sharedPreview }))
        .toThrowError(expect.objectContaining({ code: "InvalidOperation" }));
    expect(owner.snapshot().manifest.revision).toBe(0);
    expect(other.snapshot().manifest.revision).toBe(0);
  } finally {
    owner.dispose();
    other.dispose();
  }
});
