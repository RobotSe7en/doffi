import { ensureWordMainStoryContainer, relocateWordSectionRoot } from "./word-story-container.js";
import { copyWordStorySemantics } from "./word-story-copy.js";
import type { DocumentNode } from "../runtime.js";
import { DocumentError } from "../errors.js";
import type { WordOperation } from "../contracts/word-operations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DocumentEdit } from "../document/edit.js";
import type { ParsedHtml } from "../document/html.js";
import type { SourceStyleEdit } from "./source-styles.js";
import { clonePlain, samePlainValue } from "../internal/plain.js";

function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}

type WordNode = Omit<DocumentNode, "text" | "html">;

export function setWordOptions(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  styles: SourceStyleEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "setWordOptions" }>,
): void {
  const word = metadata.word!;
  if (node.parentNodeId !== null) fail("Shared Word settings require the document root.");
  if (operation.mirrorMargins !== undefined) {
    word.mirrorMargins = operation.mirrorMargins;
    if (word.nativeContent)
      word.nativeContent.fragments = word.nativeContent.fragments.filter(
        (fragment) =>
          !(
            fragment.ownerName === "settings" &&
            fragment.propertyName ===
              "http://schemas.openxmlformats.org/wordprocessingml/2006/main mirrorMargins"
          ),
      );
  }
  if (operation.evenAndOddHeaders !== undefined)
    word.evenAndOddHeaders = operation.evenAndOddHeaders;
  if (operation.typography !== undefined) word.typography = operation.typography;
  for (const key of [
    "noColumnBalance",
    "adjustLineHeightInTable",
    "doNotWrapTextWithPunct",
  ] as const)
    if (operation[key] !== undefined) word[key] = operation[key];
  if (operation.automaticHyphenation !== undefined)
    word.automaticHyphenation = operation.automaticHyphenation;
  for (const key of ["bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter"] as const)
    if (operation[key] !== undefined) word[key] = operation[key];
  if (operation.pageBackground !== undefined) {
    if (operation.pageBackground === null) delete word.pageBackground;
    else word.pageBackground = operation.pageBackground;
  }
  if (operation.protection !== undefined) {
    if (operation.protection === null) delete word.protection;
    else word.protection = operation.protection;
  }
  if (operation.properties !== undefined) word.properties = operation.properties;
  if (operation.bibliography !== undefined) word.bibliography = operation.bibliography;
  if (operation.buildingBlocks !== undefined) word.buildingBlocks = operation.buildingBlocks;
  if (operation.template !== undefined) {
    if (operation.template === null) delete word.template;
    else word.template = operation.template;
    if (word.nativeContent)
      word.nativeContent.fragments = word.nativeContent.fragments.filter(
        (fragment) =>
          !(
            fragment.ownerName === "settings" &&
            (fragment.propertyName ===
              "http://schemas.openxmlformats.org/wordprocessingml/2006/main attachedTemplate" ||
              fragment.propertyName ===
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main linkStyles")
          ),
      );
  }
  if (operation.title !== undefined) metadata.title = operation.title;
  if (operation.theme !== undefined) {
    word.theme = { ...word.theme, ...operation.theme };
    if (word.nativeContent?.relationships) {
      word.nativeContent.relationships = word.nativeContent.relationships.filter(
        (rel) => !(rel.root && rel.type.endsWith("/theme")),
      );
    }
    if (operation.theme.colors) {
      const aliases: Record<string, string> = {
        dk1: "tx1",
        lt1: "bg1",
        dk2: "tx2",
        lt2: "bg2",
      };
      for (const [role, hex] of Object.entries(operation.theme.colors)) {
        if (!hex) continue;
        const colorValue = "#" + hex.toLowerCase();
        edit.sourceStyle(operation.nodeId, "--office-theme-" + role, colorValue);
        if (aliases[role])
          edit.sourceStyle(operation.nodeId, "--office-theme-" + aliases[role], colorValue);
      }
    }
    if (operation.theme.minorLatin || operation.theme.minorEastAsia) {
      const normal = word.styles.find(
        (style) => style.kind === "paragraph" && (style.default || style.styleId === "Normal"),
      );
      const fontProps: Record<string, string> = {};
      if (operation.theme.minorLatin) {
        const quoted = JSON.stringify(operation.theme.minorLatin);
        fontProps["font-family"] = quoted;
        fontProps["--word-font-ascii"] = quoted;
        fontProps["--word-font-hAnsi"] = quoted;
      }
      if (operation.theme.minorEastAsia)
        fontProps["--word-font-eastAsia"] = JSON.stringify(operation.theme.minorEastAsia);
      if (normal) styles.setClass(normal.runCssClass ?? normal.cssClass, fontProps);
    }
    if (operation.theme.majorLatin || operation.theme.majorEastAsia) {
      const headingProps: Record<string, string> = {};
      if (operation.theme.majorLatin) {
        const quoted = JSON.stringify(operation.theme.majorLatin);
        headingProps["font-family"] = quoted;
        headingProps["--word-font-ascii"] = quoted;
        headingProps["--word-font-hAnsi"] = quoted;
      }
      if (operation.theme.majorEastAsia)
        headingProps["--word-font-eastAsia"] = JSON.stringify(operation.theme.majorEastAsia);
      for (const style of word.styles)
        if (style.kind === "paragraph" && /^Heading[1-9]$|^Title$|^Subtitle$/.test(style.styleId))
          styles.setClass(style.runCssClass ?? style.cssClass, headingProps);
    }
  }
}

export function setWordSection(
  metadata: WordDocumentMetadata,
  operation: Extract<WordOperation, { op: "setWordSection" }>,
): void {
  const word = metadata.word!;
  const section = metadata.sections.find((section) => section.rootNodeId === operation.nodeId);
  if (!section) fail("Page changes require a section root.");
  if (word.trackChanges) {
    const previous = word.revisions.find(
      (item) =>
        item.nodeId === operation.nodeId && item.kind === "format" && item.property === "section",
    );
    if (previous) {
      previous.author = word.trackingAuthor ?? "";
      previous.date = new Date().toISOString();
    } else {
      const before = clonePlain(section) as Partial<typeof section>;
      delete before.sectionId;
      delete before.rootNodeId;
      const id = operation.nodeId + "-format-section";
      word.revisions.push({
        nodeId: operation.nodeId,
        sourceId: id,
        revisionId: id,
        kind: "format",
        property: "section",
        before: { section: before, inheritNativeProperties: true },
        author: word.trackingAuthor ?? "",
        date: new Date().toISOString(),
      });
    }
  }
  if (operation.changes.pageBorders && word.nativeContent) {
    const revision = word.revisions.find(
      (item) =>
        item.nodeId === operation.nodeId && item.property === "section" && item.kind === "format",
    );
    word.nativeContent.fragments = word.nativeContent.fragments.flatMap((fragment) => {
      if (
        fragment.nodeId !== section.rootNodeId ||
        fragment.revisionPrevious ||
        !(
          fragment.propertyName?.endsWith(" pgBorders") ||
          fragment.propertyPath.some((name) => name.endsWith(" pgBorders"))
        )
      )
        return [fragment];
      if (!word.trackChanges || !revision) return [];
      return [
        {
          ...fragment,
          propertyPath: [
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main sectPrChange",
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main sectPr",
            ...fragment.propertyPath,
          ],
          ...(fragment.propertyIndices
            ? { propertyIndices: [0, 0, ...fragment.propertyIndices] }
            : {}),
          revisionPrevious: true,
          revisionSourceId: revision.sourceId,
        },
      ];
    });
  }
  Object.assign(section, operation.changes);
  if (operation.changes.lineNumbers === null) delete section.lineNumbers;
}

export function syncWordSectionNoteOptions(
  metadata: WordDocumentMetadata,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "setWordNoteOptions" }>,
): void {
  if (node.parentNodeId !== null || !Object.keys(operation.options).length) return;
  const key = operation.kind === "footnote" ? "footnoteOptions" : "endnoteOptions";
  for (const section of metadata.sections) {
    const options = { ...section[key], ...operation.options };
    if (!samePlainValue(options, section[key] ?? {})) {
      if (!parse().peekNode(section.rootNodeId)) fail("The Word source target is missing.");
      setWordSection(metadata, {
        op: "setWordSection",
        nodeId: section.rootNodeId,
        changes: { [key]: options },
      });
    }
  }
}

export function splitWordSection(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "splitWordSection" }>,
): void {
  const word = metadata.word!;
  if (!/^p$|^h[1-6]$/.test(node.tagName)) fail("A section break requires a paragraph.");
  const index = metadata.sections.findIndex(
      (section) => section.rootNodeId === node.parentNodeId,
    ),
    section = metadata.sections[index];
  if (!section) fail("A section break requires a paragraph directly in its section.");
  ensureWordMainStoryContainer(metadata, edit, parse);
  const main = word.stories.find((story) => story.kind === "main")!;
  if (section.rootNodeId === main.rootNodeId) {
    const children = [...parse().peekNode(main.rootNodeId)!.childNodeIds],
      wrapper = edit.insertSource(main.rootNodeId, "<section></section>").rootNodeIds[0]!;
    edit.moveSource(children, wrapper);
    relocateWordSectionRoot(metadata, section.rootNodeId, wrapper);
  }
  const html = parse(),
    siblings = html.peekNode(main.rootNodeId)!.childNodeIds,
    ordinal = siblings.indexOf(section.rootNodeId);
  const rootId = edit.insertSource(main.rootNodeId, "<section></section>", siblings[ordinal + 1])
    .rootNodeIds[0]!;
  const children = html.peekNode(section.rootNodeId)!.childNodeIds,
    tail = children.slice(children.indexOf(operation.nodeId) + 1);
  if (tail.length) edit.moveSource(tail, rootId);
  else edit.insertSource(rootId, "<p></p>");
  const next = {
    ...section,
    sectionId: rootId,
    rootNodeId: rootId,
    breakType: operation.breakType,
  };
  delete next.pageNumberStart;
  metadata.sections.splice(index + 1, 0, next);
}

export function insertWordStory(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  operation: Extract<WordOperation, { op: "insertWordStory" }>,
): void {
  const word = metadata.word!;
  const section = metadata.sections.find((section) => section.rootNodeId === operation.nodeId);
  if (!section) fail("Header/footer creation requires a section.");
  const rootId = ensureWordMainStoryContainer(metadata, edit, parse);
  const storyRoot = edit.insertSource(
    rootId,
    '<div data-office-story="' + operation.kind + '">' + operation.html + "</div>",
  ).rootNodeIds[0]!;
  word.stories.push({ storyId: storyRoot, kind: operation.kind, rootNodeId: storyRoot });
  const normal = word.styles.find(
    (style) => style.kind === "paragraph" && style.styleId === "Normal",
  );
  if (normal) {
    const tree = parse(),
      visit = (id: string): void => {
        const paragraph = tree.peekNode(id)!;
        if (paragraph.tagName === "p" && !paragraph.attributes["data-word-style"])
          edit.attributes(id, {
            "data-word-style": normal.styleId,
            class: [paragraph.attributes.class, normal.cssClass].filter(Boolean).join(" "),
          });
        for (const child of paragraph.childNodeIds) visit(child);
      };
    visit(storyRoot);
  }
  const key = operation.kind === "header" ? "headers" : "footers";
  section[key] = { ...section[key], [operation.variant]: storyRoot };
  if (operation.variant === "first") section.differentFirstPage = true;
  if (operation.variant === "even") word.evenAndOddHeaders = true;
}

export function cloneWordStory(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  operation: Extract<WordOperation, { op: "cloneWordStory" }>,
): void {
  const word = metadata.word!;
  const section = metadata.sections.find((section) => section.rootNodeId === operation.nodeId),
    story = word.stories.find((story) => story.storyId === operation.storyId);
  if (!section || !story || !["header", "footer"].includes(story.kind))
    fail("Copying a header/footer requires its source story and target section.");
  const source = parse(),
    article = source.nodeIds().find((id) => source.peekNode(id)!.parentNodeId === null)!,
    clone = edit.cloneSource(story.rootNodeId, article),
    rootId = clone.rootNodeIds[0]!;
  copyWordStorySemantics(word, clone.identities, edit, source, rootId);
  word.stories.push({ ...story, storyId: rootId, rootNodeId: rootId });
  const key = story.kind === "header" ? "headers" : "footers";
  section[key] = { ...section[key], [operation.variant]: rootId };
  if (operation.variant === "first") section.differentFirstPage = true;
  if (operation.variant === "even") word.evenAndOddHeaders = true;
}

export function setWordStoryContent(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  operation: Extract<WordOperation, { op: "setWordStoryContent" }>,
): void {
  if (!word.stories.some((story) => story.rootNodeId === operation.nodeId && story.kind !== "main"))
    fail("Auxiliary story editing requires an existing header, footer or comment story.");
  edit.replaceSourceContent(operation.nodeId, operation.html);
}
