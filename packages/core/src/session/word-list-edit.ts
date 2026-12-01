import { recordWordFormat } from "./word-format-revisions.js";
import type { DocumentNode } from "../runtime.js";
import { DocumentError } from "../errors.js";
import type { WordOperation } from "../contracts/word-operations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DocumentEdit } from "../document/edit.js";
import type { ParsedHtml } from "../document/html.js";
import type { SourceStyleEdit } from "./source-styles.js";

function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}

type WordNode = Omit<DocumentNode, "text" | "html">;

export function setWordNumbering(
  word: NonNullable<WordDocumentMetadata["word"]>,
  styles: SourceStyleEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "setWordNumbering" }>,
): void {
  if (node.tagName !== "article" || node.parentNodeId !== null)
    fail("Shared Word definitions require the complete document root.");
  if (operation.copyFromNumberingId) {
    const previous = word.numbering.find(
      (item) => item.numberingId === operation.copyFromNumberingId,
    );
    if (!previous) fail("The numbering appearance source is missing.");
    for (const level of operation.levels) {
      const source =
        previous.levels.find((item) => item.level === level.level) ?? previous.levels.at(-1)!;
      if (source.cssClass !== level.cssClass) styles.cloneClass(source.cssClass, level.cssClass);
    }
  }
  for (const item of operation.levelProperties ?? []) {
    const level = operation.levels.find((level) => level.level === item.level);
    if (!level) fail("Numbering appearance requires an existing level.");
    styles.setClass(level.cssClass, item.properties);
  }
  const index = word.numbering.findIndex((n) => n.numberingId === operation.numberingId),
    definition = {
      numberingId: operation.numberingId,
      ...(operation.name !== undefined ? { name: operation.name } : {}),
      ...(operation.multiLevelType !== undefined
        ? { multiLevelType: operation.multiLevelType }
        : {}),
      ...(operation.styleLink !== undefined ? { styleLink: operation.styleLink } : {}),
      ...(operation.numStyleLink !== undefined ? { numStyleLink: operation.numStyleLink } : {}),
      levels: operation.levels,
    };
  if (index < 0) word.numbering.push(definition);
  else word.numbering[index] = definition;
}

export function reorderWordNodes(
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "reorderWordNodes" }>,
): void {
  const siblings = node.childNodeIds;
  if (new Set(operation.childNodeIds).size !== operation.childNodeIds.length)
    fail("Reordering requires unique child identities.");
  const positions = operation.childNodeIds.map((id) => siblings.indexOf(id));
  if (positions.some((index) => index < 0))
    fail("All reordered nodes must be direct children of the target container.");
  const min = Math.min(...positions),
    max = Math.max(...positions);
  if (max - min + 1 !== operation.childNodeIds.length)
    fail("Reordered nodes must form a contiguous sibling range.");
  const tags = operation.childNodeIds.map((id) => parse().peekNode(id)!.tagName);
  const allRows = tags.every((tag) => tag === "tr");
  const allParagraphs = tags.every((tag) => /^p$|^h[1-6]$/.test(tag));
  if (!allRows && !allParagraphs)
    fail("Only contiguous paragraphs or table rows can be reordered.");
  if (allRows) {
    for (const rowId of operation.childNodeIds) {
      for (const cellId of parse().peekNode(rowId)!.childNodeIds) {
        const cell = parse().peekNode(cellId);
        if (cell && Number(cell.attributes.rowspan ?? 1) > 1)
          fail("Rows containing vertically merged cells cannot be sorted.");
      }
    }
  }
  const beforeId = siblings[max + 1];
  edit.moveSource(operation.childNodeIds, operation.nodeId, beforeId);
}

export function setWordList(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "setWordList" }>,
): void {
  if (!/^p$|^h[1-6]$|^li$/.test(node.tagName))
    fail("Paragraph commands require a paragraph or list item.");
  recordWordFormat(word, parse(), operation.nodeId, "paragraph");
  const definition = word.numbering.find((n) => n.numberingId === operation.numberingId);
  if (
    operation.numberingId !== null &&
    !definition?.levels.some((l) => l.level === (operation.level ?? 0))
  )
    fail("A list requires an existing numbering level.");
  edit.attributes(operation.nodeId, {
    "data-word-numbering": operation.numberingId ?? undefined,
    "data-word-numbering-off": operation.numberingId === null ? "true" : undefined,
    "data-word-level": operation.numberingId === null ? undefined : String(operation.level ?? 0),
  });
  edit.sourceStyle(
    operation.nodeId,
    "margin-left",
    operation.numberingId === null ? "0pt" : ((operation.level ?? 0) + 1) * 24 + "pt",
  );
  edit.sourceStyle(
    operation.nodeId,
    "text-indent",
    operation.numberingId === null ? "0pt" : "-18pt",
  );
}

export function setWordParagraph(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "setWordParagraph" }>,
): void {
  if (!/^p$|^h[1-6]$|^li$/.test(node.tagName))
    fail("Paragraph commands require a paragraph or list item.");
  recordWordFormat(word, parse(), operation.nodeId, "paragraph");
  if (operation.clearDirectFormatting)
    edit.attributes(operation.nodeId, { style: undefined, "data-word-outline-level": undefined });
  if (operation.styleId !== undefined) {
    const definition =
      operation.styleId === null
        ? undefined
        : word.styles.find((s) => s.styleId === operation.styleId && s.kind === "paragraph");
    if (operation.styleId !== null && !definition)
      fail("A paragraph style is missing or has the wrong kind.");
    const previous = word.styles.find((s) => s.styleId === node.attributes["data-word-style"]);
    const ancestry = (style: typeof definition): typeof word.styles => {
      const result: typeof word.styles = [],
        seen = new Set<string>();
      for (
        let current = style;
        current && !seen.has(current.styleId);
        current = current.basedOn
          ? word.styles.find((s) => s.styleId === current!.basedOn)
          : undefined
      ) {
        result.unshift(current);
        seen.add(current.styleId);
      }
      return result;
    };
    const oldClasses = new Set(ancestry(previous).map((style) => style.cssClass));
    const classes = (node.attributes.class ?? "")
      .split(/\s+/)
      .filter((c) => c && !oldClasses.has(c));
    if (definition) classes.push(definition.cssClass);
    edit.attributes(operation.nodeId, {
      "data-word-style": operation.styleId ?? undefined,
      class: classes.join(" "),
    });
    const previousRun = previous?.runCssClass,
      nextRun = definition?.runCssClass;
    const tree = parse(),
      visit = (id: string): void => {
        const child = tree.peekNode(id)!;
        if (child.attributes["data-word-run"]) {
          const runClasses = (child.attributes.class ?? "")
            .split(/\s+/)
            .filter((c) => c && c !== previousRun);
          if (nextRun) runClasses.push(nextRun);
          edit.attributes(id, { class: [...new Set(runClasses)].join(" ") });
        }
        for (const next of child.childNodeIds) visit(next);
      };
    visit(operation.nodeId);
    let outline = operation.clearDirectFormatting
      ? definition?.outlineLevel
      : node.attributes["data-word-outline-level"] !== undefined
        ? Number(node.attributes["data-word-outline-level"])
        : definition?.outlineLevel;
    for (let current = definition; outline === undefined && current?.basedOn; ) {
      current = word.styles.find((style) => style.styleId === current!.basedOn);
      outline = current?.outlineLevel;
    }
    outline ??= definition?.styleId.match(/^Heading([1-9])$/)
      ? Number(definition.styleId.at(-1)) - 1
      : undefined;
    edit.renameSource(
      operation.nodeId,
      outline !== undefined && outline < 6 ? "h" + (outline + 1) : "p",
    );
  }
  if (operation.outlineLevel !== undefined) {
    edit.attributes(operation.nodeId, {
      "data-word-outline-level":
        operation.outlineLevel === null ? undefined : String(operation.outlineLevel),
    });
    if (operation.outlineLevel !== null)
      edit.renameSource(
        operation.nodeId,
        operation.outlineLevel < 6 ? "h" + (operation.outlineLevel + 1) : "p",
      );
  }
  for (const [property, value] of Object.entries(operation.properties ?? {})) {
    if (
      !/^(?:margin-(?:top|right|bottom|left)|text-(?:align|indent)|line-height|break-(?:before|after|inside)|widows|orphans|background-color|border(?:-(?:top|right|bottom|left)(?:-(?:style|color|width))?)?|--word-[a-z-]+)$/.test(
        property,
      )
    )
      fail("A paragraph property is outside the Word format contract.");
    edit.sourceStyle(operation.nodeId, property, value);
  }
}
