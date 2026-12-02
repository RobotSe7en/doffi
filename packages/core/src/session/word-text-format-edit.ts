import {
  wordResetTextProperties,
  wordRunCharacterStyle,
  wordRunCharacterStyleAt,
} from "./word-reset-text.js";
import { recordWordFormat, prepareWordRunFormat } from "./word-format-revisions.js";
import { wordTextDefaults, clearCoveredWordRuns } from "../document/word-format.js";
import { setWordParagraph } from "./word-list-edit.js";
import type { DocumentNode, DocumentReadLimits } from "../runtime.js";
import { DocumentError } from "../errors.js";
import type { WordOperation } from "../contracts/word-operations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DocumentEdit } from "../document/edit.js";
import type { ParsedHtml } from "../document/html.js";
import type { SourceStyleEdit } from "./source-styles.js";
import { escapeHtml } from "../internal/html-utils.js";

function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}

type WordNode = Omit<DocumentNode, "text" | "html">;

export function resetWordText(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  styles: SourceStyleEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "resetWordText" }>,
  limits: DocumentReadLimits,
): void {
  if (!/^p$|^h[1-6]$/.test(node.tagName))
    fail("Resetting text formatting requires a paragraph range.");
  if (operation.resetParagraph) {
    if (operation.from !== 0 || operation.to !== parse().getNode(operation.nodeId)!.text.length)
      fail("Paragraph formatting can only be reset for a complete paragraph.");
    const normal = word.styles.find(
      (style) => style.kind === "paragraph" && style.styleId === "Normal",
    );
    setWordParagraph(word, edit, parse, node, {
      op: "setWordParagraph",
      nodeId: operation.nodeId,
      clearDirectFormatting: true,
      ...(normal ? { styleId: normal.styleId } : {}),
    });
  }
  const range = word.trackChanges
      ? prepareWordRunFormat(word, edit, parse, styles, operation)
      : { ...operation, preferred: new Set<string>() },
    source = parse(),
    defaults = wordTextDefaults(
      word,
      source,
      operation.nodeId,
      styles.resolver(),
      limits.maxNodes * 8,
    ),
    changed: string[] = [];
  let groupId: string | undefined;
  edit.formatSourceText(
    range.nodeId,
    range,
    wordResetTextProperties(defaults),
    (change) => {
      changed.push(change.nodeId);
      if (!word.trackChanges) return;
      const previous = word.revisions.find(
          (item) =>
            item.nodeId === change.nodeId && item.kind === "format" && item.property === "run",
        ),
        id = previous?.revisionId ?? change.nodeId + "-format";
      groupId ??= id;
      if (previous) {
        previous.author = word.trackingAuthor ?? "";
        previous.date = new Date().toISOString();
        previous.groupId = groupId;
        const before = previous.before!,
          attributes = (before.attributes ??= {});
        if (attributes["data-word-current-format"] === undefined)
          attributes["data-word-current-format"] = null;
        if (attributes["data-word-reset-text"] === undefined)
          attributes["data-word-reset-text"] =
            source.peekNode(change.nodeId)?.attributes["data-word-reset-text"] ?? null;
        if (before.characterStyleId === undefined)
          before.characterStyleId =
            wordRunCharacterStyle(word, source, change.nodeId, attributes) ?? null;
      } else {
        const current = source.peekNode(change.nodeId),
          character = current
            ? wordRunCharacterStyle(word, source, change.nodeId)
            : wordRunCharacterStyleAt(word, source, range.nodeId, change.from);
        word.revisions.push({
          nodeId: change.nodeId,
          sourceId: id,
          revisionId: id,
          groupId,
          kind: "format",
          property: "run",
          author: word.trackingAuthor ?? "",
          date: new Date().toISOString(),
          before: {
            inheritNativeProperties: true,
            characterStyleId: character ?? null,
            attributes: {
              style: change.previousStyle ?? null,
              "data-word-reset-text": current?.attributes["data-word-reset-text"] ?? null,
              "data-word-current-format": current?.attributes["data-word-current-format"] ?? null,
            },
          },
        });
      }
    },
    range.preferred,
    true,
    true,
  );
  for (const id of changed) {
    const current = parse().peekNode(id)!,
      character = word.styles.find(
        (style) =>
          style.styleId === current.attributes["data-word-style"] && style.kind === "character",
      );
    if (character) {
      const revision = word.revisions.find(
        (item) => item.nodeId === id && item.property === "run" && item.kind === "format",
      );
      if (word.trackChanges && revision) {
        const attributes = (revision.before!.attributes ??= {});
        for (const key of ["data-word-style", "class"] as const)
          if (attributes[key] === undefined)
            attributes[key] = source.peekNode(id)?.attributes[key] ?? null;
      }
      edit.attributes(id, {
        "data-word-style": undefined,
        class: (current.attributes.class ?? "")
          .split(/\s+/)
          .filter((name) => name && name !== character.cssClass && name !== character.runCssClass)
          .join(" "),
      });
    }
    edit.attributes(id, { "data-word-reset-text": "true", "data-word-current-format": "true" });
  }
  if (!word.trackChanges)
    clearCoveredWordRuns(word, parse(), edit, operation.nodeId, operation.from, operation.to);
}

export function insertWordRuby(
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "insertWordRuby" }>,
): void {
  if (!/^p$|^h[1-6]$/.test(node.tagName))
    fail("Phonetic guide (ruby) requires a paragraph target.");
  const source = parse(),
    target = source.getNode(operation.nodeId)!;
  if (target.text.slice(operation.from, operation.to) !== operation.expectedText)
    fail("The ruby text range is stale.");
  const wrapped = edit.wrapSourceText(operation.nodeId, operation.from, operation.to, "span");
  if (!wrapped.length) fail("Ruby requires a nonempty text selection.");
  const attrs: Record<string, string> = {
    "data-word-ruby": "true",
    "data-word-ruby-text": operation.rubyText,
    "data-word-ruby-align": operation.align ?? "distributeSpace",
    ...(operation.fontSize !== undefined ? { "data-word-ruby-size": String(operation.fontSize) } : {}),
    ...(operation.raise !== undefined ? { "data-word-ruby-raise": String(operation.raise) } : {}),
    ...(operation.baseSize !== undefined ? { "data-word-ruby-base-size": String(operation.baseSize) } : {}),
    ...(operation.languageId ? { "data-word-ruby-lang": operation.languageId } : {}),
  };
  for (const id of wrapped) edit.attributes(id, attrs);
}

export function removeWordRuby(
  edit: DocumentEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "removeWordRuby" }>,
): void {
  if (!node.attributes["data-word-ruby"]) fail("The target node is not a ruby annotation.");
  edit.attributes(operation.nodeId, {
    "data-word-ruby": undefined,
    "data-word-ruby-text": undefined,
    "data-word-ruby-align": undefined,
    "data-word-ruby-size": undefined,
    "data-word-ruby-raise": undefined,
    "data-word-ruby-base-size": undefined,
    "data-word-ruby-lang": undefined,
  });
}

export function setWordTabs(
  word: NonNullable<WordDocumentMetadata["word"]>,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "setWordTabs" }>,
): void {
  recordWordFormat(word, parse(), operation.nodeId, "paragraph");
  if (!/^p$|^h[1-6]$/.test(node.tagName)) fail("Tab stops require a paragraph.");
  const definition = {
      paragraphNodeId: operation.nodeId,
      defaultInterval: operation.defaultInterval,
      stops: operation.stops,
    },
    index = word.tabs.findIndex((item) => item.paragraphNodeId === operation.nodeId);
  if (index < 0) word.tabs.push(definition);
  else word.tabs[index] = definition;
}

export function insertWordField(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "insertWordField" }>,
): void {
  if (!/^p$|^h[1-6]$/.test(node.tagName)) fail("A field insertion requires a paragraph.");
  const cached = operation.cachedText ?? "1";
  const source = '<span data-word-field="simple">' + escapeHtml(cached) + "</span>",
    id = (
      operation.offset === undefined
        ? edit.insertSource(operation.nodeId, source)
        : edit.insertSourceAt(operation.nodeId, operation.offset, source)
    ).rootNodeIds[0]!;
  word.fields.push({
    nodeId: id,
    instruction: operation.instruction,
    resultState: "cached",
    resultNodeIds: [id],
  });
}

export function applyWordCharacterStyle(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  styles: SourceStyleEdit,
  operation: Extract<WordOperation, { op: "applyWordCharacterStyle" }>,
): void {
  const source = parse(),
    target = source.getNode(operation.nodeId)!,
    style = word.styles.find(
      (style) => style.styleId === operation.styleId && style.kind === "character",
    );
  if (!style) fail("The character style is missing.");
  if (target.text.slice(operation.from, operation.to) !== operation.expectedText)
    fail("The character-style range is stale.");
  const range = word.trackChanges
      ? prepareWordRunFormat(word, edit, parse, styles, operation)
      : { ...operation, preferred: new Set<string>() },
    tree = parse(),
    base = tree.textOffset(range.nodeId)!,
    covered = [...range.preferred]
      .map((id) => ({
        id,
        from: tree.textOffset(id)! - base,
        to: tree.textOffset(id)! - base + tree.getNode(id)!.text.length,
      }))
      .sort((a, b) => a.from - b.from),
    gaps: { from: number; to: number }[] = [];
  let at = range.from;
  for (const area of covered) {
    if (area.from > at) gaps.push({ from: at, to: area.from });
    at = Math.max(at, area.to);
  }
  if (at < range.to) gaps.push({ from: at, to: range.to });
  let groupId: string | undefined;
  for (const area of covered) {
    const revision = word.revisions.find(
        (item) => item.nodeId === area.id && item.kind === "format" && item.property === "run",
      )!,
      attributes = (revision.before!.attributes ??= {});
    for (const key of ["class", "data-word-style", "lang", "data-word-current-format"] as const)
      if (attributes[key] === undefined)
        attributes[key] = tree.peekNode(area.id)!.attributes[key] ?? null;
    groupId ??= revision.revisionId ?? revision.nodeId;
    revision.groupId = groupId;
    revision.author = word.trackingAuthor ?? "";
    revision.date = new Date().toISOString();
    const css = styles.resolver().specifiedClass(style.cssClass);
    if (Object.keys(css).length)
      edit.formatSourceText(
        area.id,
        { from: 0, to: area.to - area.from, expectedText: tree.getNode(area.id)!.text },
        css,
        undefined,
        range.preferred,
        false,
        true,
      );
    edit.attributes(area.id, {
      "data-word-style": style.styleId,
      class: style.cssClass,
      "data-word-run-overlay": "true",
      "data-word-current-format": "true",
    });
  }
  for (const gap of gaps)
    for (const id of edit.wrapSourceText(range.nodeId, gap.from, gap.to, "span")) {
      if (word.trackChanges) {
        const current = parse();
        let parent = current.peekNode(id)!.parentNodeId,
          previous: string | undefined;
        while (parent) {
          const owner = current.peekNode(parent)!;
          if (/^p$|^h[1-6]$/.test(owner.tagName)) break;
          if (owner.attributes["data-word-style"]) {
            previous = owner.attributes["data-word-style"];
            break;
          }
          parent = owner.parentNodeId;
        }
        const identity = id + "-format";
        groupId ??= identity;
        word.revisions.push({
          nodeId: id,
          sourceId: identity,
          revisionId: identity,
          groupId,
          kind: "format",
          property: "run",
          author: word.trackingAuthor ?? "",
          date: new Date().toISOString(),
          before: {
            inheritNativeProperties: true,
            attributes: {
              "data-word-style": previous ?? null,
              class: previous
                ? word.styles.find((style) => style.styleId === previous)!.cssClass
                : null,
              style: null,
              "data-word-current-format": null,
            },
          },
        });
      }
      edit.attributes(id, {
        "data-word-style": style.styleId,
        class: style.cssClass,
        "data-word-run-overlay": "true",
        "data-word-current-format": "true",
      });
    }
}

export function formatWordText(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  styles: SourceStyleEdit,
  operation: Extract<WordOperation, { op: "formatWordText" }>,
): void {
  const properties = { ...operation.properties };
  if (properties["font-weight"] !== undefined && properties["--word-bold-cs"] === undefined)
    properties["--word-bold-cs"] =
      properties["font-weight"] === "bold" || Number(properties["font-weight"]) >= 600
        ? "1"
        : "0";
  if (properties["font-style"] !== undefined && properties["--word-italic-cs"] === undefined)
    properties["--word-italic-cs"] = properties["font-style"] === "italic" ? "1" : "0";
  const changed: string[] = [],
    force =
      word.nativeContent?.fragments.some(
        (fragment) =>
          fragment.kind === "property" &&
          fragment.propertyName ===
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main rPr",
      ) ?? false;
  if (!word.trackChanges) {
    edit.formatSourceText(
      operation.nodeId,
      operation,
      properties,
      (change) => changed.push(change.nodeId),
      undefined,
      force,
      true,
    );
    for (const id of changed) edit.attributes(id, { "data-word-current-format": "true" });
    return;
  }
  const range = prepareWordRunFormat(word, edit, parse, styles, operation),
    source = parse();
  let groupId: string | undefined;
  edit.formatSourceText(
    range.nodeId,
    range,
    properties,
    (change) => {
      changed.push(change.nodeId);
      const character = source.hasNode(change.nodeId)
          ? wordRunCharacterStyle(word, source, change.nodeId)
          : wordRunCharacterStyleAt(word, source, range.nodeId, change.from),
        previous = word.revisions.find(
          (item) =>
            item.nodeId === change.nodeId && item.kind === "format" && item.property === "run",
        ),
        id = previous?.revisionId ?? change.nodeId + "-format";
      groupId ??= id;
      if (previous) {
        previous.author = word.trackingAuthor ?? "";
        previous.date = new Date().toISOString();
        previous.groupId = groupId;
      } else
        word.revisions.push({
          nodeId: change.nodeId,
          sourceId: id,
          revisionId: id,
          groupId,
          kind: "format",
          property: "run",
          author: word.trackingAuthor ?? "",
          date: new Date().toISOString(),
          before: {
            inheritNativeProperties: true,
            ...(character ? { characterStyleId: character } : {}),
            attributes: {
              style: change.previousStyle ?? null,
              "data-word-current-format":
                source.peekNode(change.nodeId)?.attributes["data-word-current-format"] ?? null,
            },
          },
        });
    },
    range.preferred,
    force,
    true,
  );
  for (const id of changed) edit.attributes(id, { "data-word-current-format": "true" });
}
