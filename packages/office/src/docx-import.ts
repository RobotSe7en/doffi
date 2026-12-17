import { createWordChunkStream, DEFAULT_WORD_BLOCKS_PER_CHUNK, type WordChunkModelOptions, type WordDocumentMetadata } from "@doffi/core";
import { documentPass, scanDocument, sectionProperties, WordImportScratch } from "./docx-stream.js";
import type { DeferredZipPart } from "./document-zip.js";
import type { ImportControl } from "./import-control.js";
import { readEditableWordGrid, wordSectionTableWidth } from "./docx-table-grid.js";
import { wordRowExceptionProperties, wordRowExceptionCellProperties } from "@doffi/core";
import { commentControl, wordScope } from "./docx-native-comments.js";
import { readWordEmptyContinuation } from "./docx-table-continuation.js";
import { bindWordGridInsertion } from "./docx-grid-revision.js";
import { readWordRowGapCount, readWordRowGapWidths } from "./docx-row-gaps.js";
import { measurePoints } from "./ooxml/measure.js";
import { wordCompatibilityKey, wordCompatibilityNames } from "./ooxml/word-compatibility.js";
import { readWordTypography } from "./ooxml/word-typography.js";
import { bindWordConditionalFormat, readWordConditionalFormat } from "./docx-conditional-format.js";
import {
  resolveWordTableStyle,
  wordTableRegions,
  wordTableRowRegions,
  wordTableRowCellProperties,
} from "@doffi/core";
import { WordMoveReader } from "./docx-moves.js";
import { readWordPageBorders } from "./docx-page-borders.js";
import { readWordBibliography } from "./docx-bibliography.js";
import { readWordFormatRevision } from "./docx-revisions-import.js";
import { readWordCommentExtensions, wordCommentAnnotations } from "./docx-comments.js";
import type { WordCommentState as CommentState } from "./docx-comments.js";
import { readWordControl } from "./docx-control.js";
import { readNoteOptions } from "./docx-note-options.js";
import { M, readWordMath } from "./docx-math.js";
import { importWordDrawing, WPS, WPG } from "./docx-drawing-import.js";
import { createTreeAssetDescriptor, wordScriptRole, DocumentError, openDocument, openContentModelFromTree } from "@doffi/core";
import type {
  ContentDocumentManifest,
  ContentDocumentMetadata,
  ContentDocumentModel,
  DocumentPackage,
  DocumentSection,
  PageSetup,
  WordMetadata,
  WordTableEmptyParagraph,
} from "@doffi/core";
import type { DocumentZipOptions } from "./document-zip.js";
import { encodeUtf8 } from "./ooxml/codecs.js";
import { openOpc, openOpcFiles } from "./ooxml/package.js";
import type { OpcPackage } from "./ooxml/package.js";
import {
  DocxStyles,
  declarations,
  escapeHtml,
  inheritedRun,
  mergeTabs,
  tableLookMask,
} from "./ooxml/styles.js";
import type { Css } from "./ooxml/styles.js";
import {
  A,
  MC,
  PIC,
  R,
  W,
  WP,
  attr,
  check,
  child,
  elements,
  fail,
  number,
  on,
  text,
  unsupported,
  unsupportedSource,
  unsupportedType,
} from "./ooxml/xml.js";
import type { XmlNode } from "./ooxml/xml.js";

import { DocxNativeImport, RestartWordImport } from "./docx-native-import.js";

export interface DocxImportOptions extends DocumentZipOptions {
  readonly unsupportedContent?: "preserve" | "reject";
  readonly documentId: string;
}
interface Html {
  tag: string;
  attrs: Record<string, string>;
  children: (Html | string)[];
}
interface FieldState {
  definition: WordMetadata["fields"][number];
  result: boolean;
}

/** Serialized HTML size without allocating an escaped string or UTF-8 buffer. */
function htmlBytes(value: string): number {
  let bytes = 0;
  for (const character of value) {
    const code = character.codePointAt(0)!;
    bytes +=
      character === "&"
        ? 5
        : character === '"'
          ? 6
          : character === "<" || character === ">"
            ? 4
            : code <= 0x7f
              ? 1
              : code <= 0x7ff
                ? 2
                : code <= 0xffff
                  ? 3
                  : 4;
  }
  return bytes;
}
function serializeInto(node: Html, out: string[]): void {
  out.push("<", node.tag);
  for (const name in node.attrs)
    if (Object.prototype.hasOwnProperty.call(node.attrs, name))
      out.push(" ", name, '="', escapeHtml(node.attrs[name]!), '"');
  out.push(">");
  if (node.tag === "img" || node.tag === "br") return;
  for (const item of node.children) {
    if (typeof item === "string") out.push(escapeHtml(item));
    else serializeInto(item, out);
  }
  out.push("</", node.tag, ">");
}
function serialize(node: Html): string {
  const out: string[] = [];
  serializeInto(node, out);
  return out.join("");
}
function styleAttr(css: Css): Record<string, string> {
  const value = declarations(css);
  return value ? { style: value } : {};
}
const emptyWord = (): WordMetadata => ({
  stories: [],
  styles: [],
  numbering: [],
  hyperlinks: [],
  bookmarks: [],
  fields: [],
  tabs: [],
  revisions: [],
  tables: [],
});

const blockArrays = ["stories", "hyperlinks", "bookmarks", "fields", "tabs", "revisions", "tables",
  "controls", "equations", "notes", "noteReferences", "drawings", "conditionalFormats", "moves"] as const;

class Importer {
  private serial = 0;
  private streamRules?: string[];
  private streamTargets: Set<string> | undefined;
  private streamComments: Set<string> | undefined;
  private generatedNodes = 0;
  private generatedBytes = 0;
  private readonly textLengths = new WeakMap<Html, number>();
  private currentRun: Html | undefined;
  private paragraphRunClasses: string[] = ["word-default-run"];
  private readonly files = new Map<string, Uint8Array>();
  private readonly word: WordMetadata = emptyWord();
  private readonly sections: DocumentSection[] = [];
  private readonly assetSources = new Map<string, string>();
  private readonly assets: ContentDocumentManifest["assets"] = [];
  private readonly styles: DocxStyles;
  private readonly root: Html;
  private readonly auxiliary: Html[] = [];
  private readonly comments = new Map<string, CommentState>();
  private activeComments = new Set<string>();
  private moves = new WordMoveReader(this.word);
  private commentRangeCount = 0;
  private commentRangeBytes = 0;
  private fieldResultCount = 0;
  private fieldResultBytes = 0;
  private fieldStack: FieldState[] = [];
  private bookmarkStarts = new Map<string, { name: string; nodeId: string }>();
  private readonly loadedStories = new Map<string, string>();
  private readonly settings: XmlNode | undefined;
  private readonly defaultTab: number;
  private currentPart: string;
  private currentStory = "";
  private pendingNoteCustomMark: string | undefined;
  private readonly nativeNotes = new Map<string, string>();
  constructor(
    private readonly opc: OpcPackage,
    private readonly main: string,
    private readonly documentId: string,
    private readonly native?: DocxNativeImport,
  ) {
    this.currentPart = main;
    this.styles = new DocxStyles(opc, main, !!native, (part, source) =>
      this.registerImage(part, source),
    );
    this.word.evenAndOddHeaders = on(
      child(
        opc.related(main, "settings") ? opc.read(opc.related(main, "settings")!) : undefined,
        "evenAndOddHeaders",
      ),
    );
    this.word.defaultRunCssClass = "word-default-run";
    this.word.styles = this.styles.styles;
    this.word.numbering = this.styles.numbering;
    const importedTheme = this.styles.themeMetadata();
    if (importedTheme) this.word.theme = importedTheme;
    this.root = this.make("article", {
      "data-office-kind": "document",
      ...styleAttr(this.styles.drawingThemeProperties()),
    });
    const settingsPath = opc.related(main, "settings");
    this.settings = settingsPath ? opc.read(settingsPath) : undefined;
    if (this.settings && (this.settings.uri !== W || this.settings.name !== "settings"))
      fail(this.settings, "The settings part has an invalid root.");
    const footnoteOptions = readNoteOptions(child(this.settings, "footnotePr")),
      endnoteOptions = readNoteOptions(child(this.settings, "endnotePr"));
    if (footnoteOptions) this.word.footnoteOptions = footnoteOptions;
    if (endnoteOptions) this.word.endnoteOptions = endnoteOptions;
    this.defaultTab =
      number(
        attr(child(this.settings, "defaultTabStop"), "val"),
        this.settings ?? { part: main, name: "document" },
        720,
      ) / 20;
    this.word.trackChanges = on(child(this.settings, "trackRevisions"));
    this.word.mirrorMargins = on(child(this.settings, "mirrorMargins"));
    this.word.bordersDoNotSurroundHeader = on(child(this.settings, "bordersDoNotSurroundHeader"));
    this.word.bordersDoNotSurroundFooter = on(child(this.settings, "bordersDoNotSurroundFooter"));
    const compat = child(this.settings, "compat");
    const mode = elements(compat).find((option) => wordCompatibilityKey(option) === "compatibilityMode");
    const modeValue = attr(mode, "val")?.trim();
    if (modeValue && /^\d+$/.test(modeValue)) {
      const parsed = Number(modeValue);
      if (parsed >= 1 && parsed <= 2147483647) this.word.compatibilityMode = parsed;
    }
    for (const name of wordCompatibilityNames) {
      const flag = child(compat, name);
      if (flag) this.word[name] = on(flag);
    }
    this.word.automaticHyphenation = on(child(this.settings, "autoHyphenation"));
    const typography = readWordTypography(this.settings);
    if (typography) this.word.typography = typography;
    const docProtect = child(this.settings, "documentProtection");
    if (docProtect) {
      const hasCrypto =
        attr(docProtect, "hash") !== undefined || attr(docProtect, "cryptProviderType") !== undefined;
      const editMode = attr(docProtect, "edit") ?? "none";
      const enforcementRaw = attr(docProtect, "enforcement");
      if (
        !hasCrypto &&
        ["none", "readOnly", "comments", "trackedChanges", "forms"].includes(editMode)
      ) {
        this.word.protection = {
          edit: editMode as "none" | "readOnly" | "comments" | "trackedChanges" | "forms",
          enforcement:
            enforcementRaw === undefined ||
            enforcementRaw === "1" ||
            enforcementRaw === "true" ||
            enforcementRaw === "on",
        };
      } else {
        unsupported(
          docProtect,
          "Password-protected document protection settings are not supported.",
        );
      }
    }
    const attachedTemplate = child(this.settings, "attachedTemplate");
    const linkStyles = on(child(this.settings, "linkStyles"));
    let templateTarget: string | undefined;
    if (attachedTemplate && settingsPath) {
      const relId = attr(attachedTemplate, "id", R);
      if (relId) {
        const rel = opc.relationships(settingsPath).get(relId);
        if (rel?.target) {
          if (
            /^\s*(?:javascript|vbscript|data):/i.test(rel.target) ||
            /[\u0000-\u001f\u007f]/.test(rel.target)
          )
            unsupported(attachedTemplate, "Unsafe attached template target.");
          templateTarget = rel.target;
        }
      }
    }
    if (templateTarget || linkStyles) {
      this.word.template = {
        ...(templateTarget ? { target: templateTarget } : {}),
        ...(linkStyles ? { linkStyles: true } : {}),
      };
    }
    const bibliography = readWordBibliography(opc, main);
    if (bibliography) this.word.bibliography = bibliography;
    for (const name of ["writeProtection", "mailMerge"]) {
      if (child(this.settings, name))
        unsupported(
          child(this.settings, name)!,
          "Protected or externally dependent document settings are not supported.",
        );
    }
  }
  private tableAvailable = 468;
  private activeTable: WordMetadata["tables"][number] | undefined;
  private readonly tableContextClasses = new Map<string, string>();
  private tableContextSerial = 0;
  private context(
    node: Html,
    kind: "table" | "row" | "cell" | "paragraph" | "run",
    css: Css,
    info = this.activeTable,
  ): void {
    if (!info) return;
    const block = declarations(css);
    let cssClass = this.tableContextClasses.get(block);
    if (!cssClass) {
      cssClass = "wt-c" + ++this.tableContextSerial;
      this.write(this.tableContextClasses, block, cssClass);
      this.styles.addIndependentRule(("." + cssClass).repeat(5), css);
      this.streamRules?.push(("." + cssClass).repeat(5) + "{" + block + "}");
    }
    info.styleContexts ??= [];
    info.styleContexts.push({ nodeId: this.id(node), kind, cssClass });
    node.attrs.class = [node.attrs.class, cssClass].filter(Boolean).join(" ");
  }
  private make(tag: string, attrs: Record<string, string> = {}): Html {
    const id = "n" + (this.serial + 1);
    let bytes =
      (["img", "br"].includes(tag) ? tag.length + 2 : tag.length * 2 + 5) +
      ' data-node-id=""'.length +
      id.length;
    for (const [name, value] of Object.entries(attrs)) bytes += name.length + 4 + htmlBytes(value);
    this.reserveHtml(1, bytes);
    this.serial++;
    return {
      tag,
      attrs: { "data-node-id": id, ...attrs },
      children: [],
    };
  }
  private reserveHtml(nodes: number, bytes: number): void {
    if (
      this.generatedNodes + nodes > this.opc.limits.maxNodes ||
      this.generatedBytes + bytes >
        Math.min(this.opc.limits.maxFileBytes, this.opc.limits.maxPackageBytes)
    )
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Generated HTML exceeds the configured node or byte budget.",
      );
    this.generatedNodes += nodes;
    this.generatedBytes += bytes;
  }
  private id(node: Html): string {
    return node.attrs["data-node-id"]!;
  }
  private offset(node: Html, value: string): number {
    const from = this.textLengths.get(node) ?? 0;
    this.textLengths.set(node, from + value.length);
    if (this.currentRun && this.currentRun !== node)
      this.textLengths.set(
        this.currentRun,
        (this.textLengths.get(this.currentRun) ?? 0) + value.length,
      );
    return from;
  }
  private addText(node: Html, value: string): void {
    if (!value) return;
    const from = this.offset(node, value);
    const hoistedScript = node.attrs["data-word-script"];
    if (hoistedScript) {
      let script: "ascii" | "hAnsi" | "eastAsia" | "cs" | undefined;
      for (const character of value) {
        script = wordScriptRole(character, script);
        if (script !== hoistedScript) {
          const previous = this.make("span", { "data-word-script": hoistedScript });
          previous.children = node.children;
          node.children = [previous];
          delete node.attrs["data-word-script"];
          break;
        }
      }
    }
    let content = node;
    const field = this.fieldStack.filter((item) => item.result).pop();
    if (field) {
      content = this.make("span", {
        "data-word-field-result": field.definition.nodeId,
      });
      node.children.push(content);
      this.fieldResult(content);
    }
    if (node.tag === "span" && !node.attrs["data-word-tab"]) {
      // Flush one script part at a time; reserve text and wrapper budgets before
      // creating substrings or HTML nodes. Never build an unbounded parts array.
      let script: "ascii" | "hAnsi" | "eastAsia" | "cs" | undefined;
      let start = 0,
        end = 0,
        bytes = 0;
      const append = (): void => {
        if (!script) return;
        this.reserveHtml(1, bytes);
        let target = content;
        if (script !== "ascii") {
          if (
            content === node &&
            !node.children.length &&
            !node.attrs["data-word-script"] &&
            // A run can set the Latin family inline. Keep the script selector
            // on a child in that case so it wins in preview and on export.
            !node.attrs.style?.includes("font-family:") &&
            start === 0 &&
            end === value.length
          ) {
            this.reserveHtml(0, ' data-word-script=""'.length + script.length);
            node.attrs["data-word-script"] = script;
          } else if (content !== node || node.attrs["data-word-script"] !== script) {
            target = this.make("span", {
              "data-word-script": script,
            });
            content.children.push(target);
          }
        }
        target.children.push(start === 0 && end === value.length ? value : value.slice(start, end));
      };
      for (const character of value) {
        const nextScript = wordScriptRole(character, script);
        if (script !== nextScript) {
          append();
          start = end;
          bytes = 0;
          script = nextScript;
        }
        end += character.length;
        bytes += htmlBytes(character);
      }
      append();
    } else {
      this.reserveHtml(1, htmlBytes(value));
      content.children.push(value);
    }
    this.record(node, from, value);
  }
  private fieldResult(node: Html): void {
    // Ancestor results also own nested fields' cached content.
    for (const field of this.fieldStack)
      if (field.result) {
        const bytes = 16 + this.id(node).length * 6;
        if (
          this.fieldResultCount + 1 > this.opc.limits.maxNodes ||
          this.fieldResultBytes + bytes >
            Math.min(this.opc.limits.maxFileBytes, this.opc.limits.maxPackageBytes)
        )
          throw new DocumentError(
            "ResourceLimitExceeded",
            "Generated field result references exceed the configured node or byte budget.",
          );
        this.fieldResultCount++;
        this.fieldResultBytes += bytes;
        (field.definition.resultNodeIds ??= []).push(this.id(node));
      }
  }
  private record(node: Html, from: number, value: string): void {
    for (const id of this.activeComments) {
      const comment = this.comments.get(id);
      if (!comment)
        throw new DocumentError("InvalidDocument", "A comment range refers to a missing comment.");
      this.trackComment(comment);
      if (!comment.parentId) {
        this.streamTargets?.add(this.id(node));
        this.streamComments?.add("comment-" + id);
      }
      const previous = comment.ranges[comment.ranges.length - 1];
      const extend = previous?.nodeId === this.id(node) && previous.to === from;
      // Six bytes per UTF-16 unit bounds JSON escaping and UTF-8. The fixed
      // allowance covers keys, offsets and pretty-printing before allocation.
      const bytes = value.length * 6 + (extend ? 0 : 256 + this.id(node).length * 6);
      if (
        this.commentRangeCount + (extend ? 0 : 1) > this.opc.limits.maxNodes ||
        this.commentRangeBytes + bytes >
          Math.min(this.opc.limits.maxFileBytes, this.opc.limits.maxPackageBytes)
      )
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Generated comment ranges exceed the configured node or byte budget.",
        );
      this.commentRangeBytes += bytes;
      if (extend) {
        previous.to += value.length;
        previous.quote += value;
      } else {
        this.commentRangeCount++;
        comment.ranges.push({
          nodeId: this.id(node),
          from,
          to: from + value.length,
          quote: value,
        });
      }
    }
  }
  private story(
    kind: "main" | "header" | "footer" | "comment" | "textBox" | "footnote" | "endnote",
    storyId: string,
  ): Html {
    const root = this.make("div", { "data-office-story": kind });
    this.word.stories.push({ storyId, kind, rootNodeId: this.id(root) });
    return root;
  }
  private undo: (() => void)[] | undefined;
  private changedComments: Set<CommentState> | undefined;

  private write<T>(map: Map<string, T>, key: string, value: T): void {
    if (this.undo) {
      const previous = map.get(key);
      this.undo.push(() => previous === undefined ? map.delete(key) : map.set(key, previous));
    }
    map.set(key, value);
  }

  private trackComment(comment: CommentState): void {
    if (!this.undo || this.changedComments?.has(comment)) return;
    (this.changedComments ??= new Set()).add(comment);
    const { point, ranges } = comment, length = ranges.length;
    const last = ranges.at(-1), tail = last && { to: last.to, quote: last.quote };
    this.undo.push(() => {
      ranges.length = length;
      if (last && tail) Object.assign(last, tail);
      if (point === undefined) delete comment.point;
      else comment.point = point;
    });
  }

  /** Save lengths and open ranges only. Maps journal writes, so a long document
   * never copies its accumulated assets, styles or closed definitions per block. */
  private checkpoint(): () => void {
    const { serial, generatedNodes, generatedBytes, commentRangeCount, commentRangeBytes,
      fieldResultCount, fieldResultBytes, tableContextSerial, pendingNoteCustomMark,
      activeTable, currentRun, paragraphRunClasses, tableAvailable } = this;
    const lengths = blockArrays.map(key => this.word[key]?.length);
    const auxiliary = this.auxiliary.length, assets = this.assets.length,
      sections = this.sections.length, connections = this.drawingConnections.length;
    const reference = this.word.noteReferences?.at(-1), mark = reference?.customMark;
    const fields = this.fieldStack.map(({ definition, result }) => ({
      definition, result, instruction: definition.instruction, end: definition.endNodeId,
      results: definition.resultNodeIds?.length, nested: definition.instructionFields?.length,
    }));
    const comments = new Set(this.activeComments), starts = new Map(this.bookmarkStarts);
    const moves = this.moves.snapshot(), styles = this.styles.checkpoint(), native = this.native!.checkpoint();
    const undo: (() => void)[] = this.undo = [];
    this.changedComments = undefined;
    return () => {
      Object.assign(this, { serial, generatedNodes, generatedBytes, commentRangeCount, commentRangeBytes,
        fieldResultCount, fieldResultBytes, tableContextSerial, pendingNoteCustomMark,
        activeTable, currentRun, paragraphRunClasses, tableAvailable });
      blockArrays.forEach((key, i) => {
        const length = lengths[i];
        if (length === undefined) delete this.word[key];
        else this.word[key]!.length = length;
      });
      this.auxiliary.length = auxiliary;
      this.assets.length = assets;
      this.sections.length = sections;
      this.drawingConnections.length = connections;
      if (reference) {
        if (mark === undefined) delete reference.customMark;
        else reference.customMark = mark;
      }
      this.fieldStack = fields.map(({ definition, result, instruction, end, results, nested }) => {
        definition.instruction = instruction;
        if (end === undefined) delete definition.endNodeId;
        else definition.endNodeId = end;
        if (results === undefined) delete definition.resultNodeIds;
        else definition.resultNodeIds!.length = results;
        if (nested === undefined) delete definition.instructionFields;
        else definition.instructionFields!.length = nested;
        return { definition, result };
      });
      this.activeComments = comments;
      this.bookmarkStarts = starts;
      this.moves.restore(moves);
      for (let i = undo.length - 1; i >= 0; --i) undo[i]!();
      this.undo = undefined;
      styles();
      native();
    };
  }

  private compat(node: XmlNode, items = node.content, inspectSections = false): XmlNode[] {
    const result: XmlNode[] = [];
    for (const item of items) {
      if (typeof item === "string") {
        if (item.trim()) fail(node, "Unexpected OOXML text.");
        continue;
      }
      if (item.uri === MC && item.name === "AlternateContent") {
        const supported = new Set([W, R, A, WP, PIC, WPS, WPG]);
        const choices = elements(item, "Choice", MC);
        if (
          this.native &&
          choices.some((choice) =>
            (attr(choice, "Requires", "") ?? "")
              .split(/\s+/)
              .filter(Boolean)
              .some((prefix) => !supported.has(choice.namespaces[prefix] ?? "")),
          )
        ) {
          if (inspectSections) continue;
          unsupported(
            item,
            "The native compatibility choices are preserved together with their cached fallback.",
          );
        }
        const branch =
          elements(item, "Choice", MC).find((choice) =>
            (attr(choice, "Requires", "") ?? "")
              .split(/\s+/)
              .filter(Boolean)
              .every((prefix) => supported.has(choice.namespaces[prefix] ?? "")),
          ) ?? child(item, "Fallback", MC);
        if (!branch && inspectSections) continue;
        if (!branch) unsupported(item, "No supported compatibility alternative is available.");
        result.push(...this.compat(branch, branch.content, inspectSections));
      } else result.push(item);
    }
    return result;
  }
  private prepareSource(source: XmlNode) {
    this.native?.bind(source, this.root.attrs);
    if (source.uri !== W || source.name !== "document")
      fail(source, "The main part is not a Word document.");
    check(source, ["background", "body"]);
    const background = child(source, "background");
    if (background) {
      if (elements(background).length) {
        unsupported(background, "Drawing document backgrounds are not supported.");
      } else {
        const bgColor = this.styles.color(background, "color");
        if (bgColor && /^#[0-9a-f]{6}$/i.test(bgColor)) {
          this.word.pageBackground = { color: bgColor.slice(1).toUpperCase() };
        }
      }
    }
  }

  private prepareParts() {
    const fontTable = this.opc.related(this.main, "fontTable");
    if (fontTable) {
      const table = this.opc.read(fontTable);
      for (const font of elements(table, "font"))
        for (const item of elements(font))
          if (item.name.startsWith("embed"))
            unsupported(
              item,
              "Embedded fonts require an authorized font adapter and are not supported by this reader.",
            );
    }
    const mainStory = this.story("main", "main");
    this.currentStory = "main";
    this.readComments();
    this.readNotes();
    return mainStory;
  }

  private closeRanges(source: XmlNode, local?: boolean) {
    if (
      this.fieldStack.length ||
      this.activeComments.size ||
      this.bookmarkStarts.size ||
      this.moves.pending
    )
      fail(source, "A field, comment range or bookmark is not closed.");
    try {
      this.resolveDrawingConnections();
    } catch (error) {
      if (local && unsupportedSource(error)) throw new RestartWordImport("connector");
      throw error;
    }
  }

  private metadata() {
    const metadata: WordDocumentMetadata & { word: WordMetadata } = {
      ...(this.styles.language ? { locale: this.styles.language } : {}),
      pageSetup: this.sections[0]?.pageSetup ?? { unit: "pt", width: 612, height: 792, margins: { top: 72, bottom: 72, left: 72, right: 72 } },
      sections: this.sections,
      word: this.word,
    };
    const core = this.opc.related("", "metadata/core-properties");
    if (core) {
      const properties = this.opc.read(core);
      const DC = "http://purl.org/dc/elements/1.1/";
      const CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
      const title = elements(properties, "title", DC)[0];
      if (title) metadata.title = text(title);
      const language = elements(properties, "language", DC)[0];
      if (language && text(language)) metadata.locale = text(language);
      const docProps: NonNullable<WordMetadata["properties"]> = {};
      const creator = elements(properties, "creator", DC)[0];
      if (creator && text(creator)) docProps.creator = text(creator);
      const subject = elements(properties, "subject", DC)[0];
      if (subject && text(subject)) docProps.subject = text(subject);
      const keywords = elements(properties, "keywords", CP)[0];
      if (keywords && text(keywords)) docProps.keywords = text(keywords);
      const description = elements(properties, "description", DC)[0];
      if (description && text(description)) docProps.description = text(description);
      const category = elements(properties, "category", CP)[0];
      if (category && text(category)) docProps.category = text(category);
      if (Object.keys(docProps).length) this.word.properties = docProps;
    }
    const appProps = this.opc.related("", "extended-properties");
    if (appProps) {
      try {
        const properties = this.opc.read(appProps);
        const EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        const templateNode = elements(properties, "Template", EP)[0];
        const templateName = templateNode ? text(templateNode).trim() : "";
        if (templateName && templateName.length <= 256) {
          this.word.template = { ...this.word.template, name: templateName };
        }
      } catch {
        // Ignore non-standard extended properties cleanly.
      }
    }
    return metadata;
  }

  private manifest() {
    const manifest: ContentDocumentManifest = {
      format: "doffi",
      formatVersion: 1,
      documentId: this.documentId,
      kind: "document",
      revision: 0,
      entrypoint: "content.html",
      styles: ["styles.css"],
      metadata: "metadata.json",
      annotations: "annotations.json",
      assets: this.assets,
    };
    return manifest;
  }

  private stylesheet() {
    return (
      '.word-main{white-space:normal}.word-main p,.word-main h1,.word-main h2,.word-main h3,.word-main h4,.word-main h5,.word-main h6{white-space:pre-wrap}.word-main table{border-collapse:collapse}.word-main td{vertical-align:top}.word-main ins{text-decoration:underline;color:#006400}.word-main del{text-decoration:line-through;color:#a00000}[data-word-script="eastAsia"]{font-family:var(--word-font-eastAsia,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="hAnsi"]{font-family:var(--word-font-hAnsi,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="cs"]{font-family:var(--word-font-cs,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="ascii"]{font-family:var(--word-font-ascii,var(--word-font-hAnsi,inherit))}\n' +
      this.styles.stylesheet());
  }

  private scan(part: DeferredZipPart, options: WordChunkModelOptions, control: ImportControl) {
    return scanDocument(this.opc, part, control, this.styles,
      options.tableRowsPerChunk ?? options.blocksPerChunk ?? DEFAULT_WORD_BLOCKS_PER_CHUNK);
  }

  async stream(part: DeferredZipPart, options: WordChunkModelOptions, control: ImportControl,
    state: { scan?: Awaited<ReturnType<typeof scanDocument>> }) {
    const { native, opc, word } = this, scratch = new WordImportScratch();
    const capacity = options.blocksPerChunk ?? DEFAULT_WORD_BLOCKS_PER_CHUNK;
    const metadata = this.metadata(), manifest = this.manifest();
    const mainStory = this.prepareParts();
    // Metadata recovery can retry before any body block is mapped. Preserve
    // the first scan and its recovered document-level properties across retries.
    const scan = state.scan ??= await this.scan(part, options, control);
    const { source } = scan;
    native?.registerMain(source);
    this.prepareSource(source);
    const body = child(source, "body")!;
    mainStory.attrs.class = "word-main";
    this.root.children.push(mainStory);
    if (native && scan.sections.length) {
      const rollback = this.checkpoint();
      for (const { properties } of scan.sections) {
        this.storyReferences(properties);
        this.storyReferences(child(child(properties, "sectPrChange"), "sectPr"));
      }
      rollback();
    }
    const fragments = native?.fragmentWriter(this.files, manifest, word, scratch.shard);
    const output = createWordChunkStream({ manifest, metadata, root: this.root, files: this.files,
      limits: opc.limits, stylesheet: this.stylesheet(), options: { ...options, assets: scratch.assets }, stage: scratch.stage });
    // A later reference can change the associated record even after a range
    // has closed. Threaded comments and auxiliary stories close at EOF.
    const closing = new Map<number, { id: string; position: number }[]>();
    let position = 0;
    const threaded = new Set([...this.comments.values()].map(c => c.parentId));
    for (const [id, comment] of this.comments) {
      if (comment.parentId) continue;
      const last = scan.lastSeen.get(id);
      if (last !== undefined && !threaded.has(id)) {
        const entries = closing.get(last) ?? [];
        entries.push({ id, position });
        closing.set(last, entries);
      }
      position++;
    }
    let registered = 0, index = 0, section = this.make("section"), final = false, sinceFlush = 0;
    const register = () => {
      while (registered < this.assets.length) {
        const asset = this.assets[registered++]!;
        scratch.register(asset, this.files.get(asset.path));
      }
    };
    output.section(section);
    const available = () => wordSectionTableWidth(scan.sections[this.sections.length]?.properties,
      this.sections.at(-1)?.pageSetup);
    const targets = this.streamTargets = new Set<string>();
    const commentIds = this.streamComments = new Set<string>();
    const rules: string[] = this.streamRules = [];
    let cssStart = this.styles.css.length, connectionStart = 0;
    const commit = () => {
      this.undo = undefined;
      this.changedComments = undefined;
      this.styles.commit();
      register();
      output.commit([...this.styles.css.slice(cssStart), ...rules].join("\n"),
        this.drawingConnections.slice(connectionStart).map(item => item.nodeId));
      connectionStart = this.drawingConnections.length;
      cssStart = this.styles.css.length;
      rules.length = 0;
    };
    const release = (boundary: boolean) => {
      targets.clear();
      commentIds.clear();
      for (const { id, position } of closing.get(index) ?? []) {
        const state = this.comments.get(id)!;
        if (!state.ranges.length && !state.point) continue;
        const item = { ...word };
        const [annotation] = wordCommentAnnotations(new Map([[id, state]]), item, this.documentId);
        output.comment(annotation!, position, item.comments![0]!);
      }
      if ((++sinceFlush < capacity && !boundary) || this.fieldStack.length || this.bookmarkStarts.size ||
          this.moves.pending || this.pendingNoteCustomMark) return;
      fragments?.flush();
      register();
      output.drain();
      sinceFlush = 0;
    };
    const map = (item: XmlNode) => {
      // Recovery replaces a child in its parent. A one-item window gives the
      // mapper the same parent and sibling ordinal without retaining the body.
      body.content.push(item);
      native?.startBlock(body, item);
      let blocks: Html[], next: Html | undefined;
      const previousFinal = final;
      for (;;) {
        const rollback = native && this.checkpoint();
        const current = body.content[0] as XmlNode;
        try {
          this.tableAvailable = available();
          blocks = [];
          for (const part of this.compat(body, [current])) {
            const properties = sectionProperties(part);
            if (part.name !== "sectPr" || part.uri !== W) blocks.push(...this.blocks([part]));
            if (properties) {
              this.sections.push(this.section(properties, section));
              if (part === properties) final = true;
              else next = this.make("section");
            }
          }
          break;
        } catch (error) {
          if (!rollback || !unsupportedSource(error)) throw error;
          rollback();
          next = undefined;
          final = previousFinal;
          rules.length = 0;
          targets.clear();
          commentIds.clear();
          if (!native!.recoverBlock(current, error)) throw error;
        }
      }
      native?.endBlock();
      fragments?.capture(body.content[0] as XmlNode);
      body.content.length = 0;
      commit();
      for (const block of blocks) output.append(block, targets, commentIds);
      if (next) {
        section = next;
        output.section(section);
      }
      release(!!next);
    };
    let active: XmlNode | undefined, parentBody: XmlNode | undefined, document: XmlNode | undefined;
    let reader: ReturnType<Importer["tableReader"]> | undefined;
    let table: ReturnType<typeof output.table> | undefined;
    const row = (node: XmlNode) => {
      if (!reader) {
        const summary = scan.tables.get(index)!;
        this.tableAvailable = available();
        native?.startBlock(body, active!);
        reader = this.tableReader(active!, summary.rows, summary.grid.finish(this.tableAvailable));
        this.native?.bind(active!, reader.table.attrs);
        native?.endBlock();
        fragments?.capture(active!);
        commit();
        table = output.table(reader.table, summary.rows);
      }
      native?.startBlock(active!, node);
      const html = reader.append(node, table!.rowspan);
      native?.endBlock();
      fragments?.capture(node);
      commit();
      table!.append(html, targets, commentIds);
      targets.clear();
      commentIds.clear();
    };
    await documentPass(opc, part, control, "content", {
      open(node, parent) {
        if (!parent) document = node;
        else if (parent === document && node.uri === W && node.name === "body") parentBody = node;
        else if (parent === parentBody) {
          if (final) fail(node, "Body content follows final section properties.");
          if (scan.tables.has(index)) active = node;
        }
      },
      complete: (node, parent) => {
        if (active && parent === active && node.uri === W && node.name === "tr") {
          try { row(node); }
          catch (error) {
            if (native && unsupportedSource(error)) throw new RestartWordImport("table row");
            throw error;
          }
          return false;
        }
        if (!parentBody || parent !== parentBody) return true;
        if (node === active) {
          try {
            check(node, ["tblPr", "tblGrid", "tr"]);
            reader!.finish();
            table!.done();
            commit();
            release(true);
          } catch (error) {
            if (native && unsupportedSource(error)) throw new RestartWordImport("table");
            throw error;
          }
          active = reader = table = undefined;
        } else map(node);
        index++;
        return false;
      },
      drain: scratch.drain,
    });
    if (!final) this.sections.push(this.section(undefined, section));
    this.closeRanges(source, !!native);
    metadata.pageSetup = this.sections[0]!.pageSetup!;
    const annotations = wordCommentAnnotations(this.comments, word, this.documentId);
    fragments?.flush();
    fragments?.finish();
    register();
    const result = output.finish(this.auxiliary, annotations, this.stylesheet(), scratch.lengths);
    await scratch.drain();
    const preserved = (word.nativeContent?.fragments ?? []).map(({ nativeId, nodeId, kind, label }) =>
      Object.freeze({ nativeId, ...(nodeId ? { nodeId } : {}), kind, label }));
    const report = Object.freeze({ documentId: this.documentId, preserved: Object.freeze(preserved) });
    return { ...result, report, files: this.files, scratch };
  }

  import(directTree: boolean): { model: ContentDocumentModel; report: DocxImportReport } {
    const source = this.opc.read(this.main);
    this.prepareSource(source);
    const mainStory = this.prepareParts();
    const body = child(source, "body");
    if (!body) fail(source, "A Word body is missing.");
    let section = this.make("section");
    mainStory.children.push(section);
    let settings: XmlNode | undefined;
    const addSection = (properties: XmlNode | undefined): void => {
      const item = this.section(properties, section);
      this.sections.push(item);
    };
    const local = this.native?.local;
    const items = local ? body.content : this.compat(body);
    const propertiesOf = (item: XmlNode) => item.uri !== W ? undefined :
      item.name === "sectPr" ? item : item.name === "p" ? child(child(item, "pPr"), "sectPr") : undefined;
    // Look ahead only for section widths and referenced stories. A top-level
    // alternate that requires preservation belongs to its own block retry.
    const sectionSources: XmlNode[] = [];
    const nextSection = new Map<XmlNode, XmlNode>();
    const alternatives = new Map<XmlNode, XmlNode[]>();
    let upcoming: XmlNode | undefined;
    const inspect = (item: XmlNode) => {
      const properties = propertiesOf(item);
      if (properties) {
        upcoming = properties;
        sectionSources.push(properties);
      }
      if (upcoming) nextSection.set(item, upcoming);
    };
    for (let i = items.length - 1; i >= 0; --i) {
      const item = items[i]!;
      if (typeof item === "string") continue;
      if (local && item.uri === MC && item.name === "AlternateContent") {
        const parts = this.compat(body, [item], true);
        if (upcoming) nextSection.set(item, upcoming);
        for (let j = parts.length - 1; j >= 0; --j) inspect(parts[j]!);
        if (parts.length) alternatives.set(item, parts);
      } else inspect(item);
    }
    if (local && sectionSources.length) {
      // Recover the small stories before starting the body. Discard provisional
      // IDs so the real section still allocates them at the original source offset.
      const rollback = this.checkpoint();
      for (const properties of sectionSources.reverse()) {
        this.storyReferences(properties);
        this.storyReferences(child(child(properties, "sectPrChange"), "sectPr"));
      }
      rollback();
    }
    const map = (item: XmlNode, properties: XmlNode | undefined) => {
      this.tableAvailable = wordSectionTableWidth(properties, this.sections.at(-1)?.pageSetup);
      if (item.uri === W && item.name === "sectPr") {
        if (settings) fail(item, "A body has repeated section properties.");
        settings = item;
        addSection(settings);
        return;
      }
      if (settings) fail(item, "Body content follows final section properties.");
      section.children.push(...this.blocks([item]));
      const own = propertiesOf(item);
      if (own) {
        addSection(own);
        section = this.make("section");
        mainStory.children.push(section);
      }
    };
    for (let index = 0; index < items.length; index++) {
      const item = items[index]!;
      if (typeof item === "string") {
        if (item.trim()) fail(body, "Unexpected OOXML text.");
        continue;
      }
      if (!local) { map(item, nextSection.get(item)); continue; }
      this.native!.startBlock(body, item);
      const before = section, length = before.children.length, stories = mainStory.children.length;
      const previousSettings: XmlNode | undefined = settings;
      for (;;) {
        const current = items[index] as XmlNode, rollback = this.checkpoint();
        try {
          const parts = alternatives.get(current) ?? this.compat(body, [current]);
          for (const part of parts) map(part, nextSection.get(part) ?? nextSection.get(item));
          break;
        } catch (error) {
          if (!unsupportedSource(error)) throw error;
          rollback();
          section = before;
          section.children.length = length;
          mainStory.children.length = stories;
          settings = previousSettings;
          alternatives.delete(item);
          if (!this.native!.recoverBlock(current, error)) throw error;
        }
      }
      this.undo = undefined;
      this.changedComments = undefined;
      this.styles.commit();
      this.native!.endBlock();
    }
    if (!settings) addSection(undefined);
    this.closeRanges(source, local);
    this.root.children.push(mainStory, ...this.auxiliary);
    const annotations = wordCommentAnnotations(this.comments, this.word, this.documentId);
    const metadata = this.metadata(), manifest = this.manifest();
    this.native?.finish(this.files, manifest, this.word);
    const css = this.stylesheet();
    mainStory.attrs.class = "word-main";

    const model = directTree
      ? openContentModelFromTree({ manifest, root: this.root, metadata, annotations, styles: [css], assets: this.files },
          { kind: "document", limits: this.opc.limits })
      : this.packageModel(manifest, metadata, annotations, css);
    this.files.clear();
    const preserved = (model.snapshot().metadata.word?.nativeContent?.fragments ?? []).map(
      ({ nativeId, nodeId, kind, label }) =>
        Object.freeze({ nativeId, ...(nodeId ? { nodeId } : {}), kind, label }),
    );
    return { model, report: Object.freeze({ documentId: manifest.documentId, preserved: Object.freeze(preserved) }) };
  }
  private packageModel(manifest: ContentDocumentManifest, metadata: ContentDocumentMetadata, annotations: unknown, css: string): ContentDocumentModel {
    this.put("manifest.json", JSON.stringify(manifest));
    this.put("metadata.json", JSON.stringify(metadata));
    this.put("annotations.json", JSON.stringify(annotations));
    this.put("styles.css", css);
    this.put(
      "content.html",
      "<!doctype html><html" +
        (metadata.locale ? ' lang="' + escapeHtml(metadata.locale) + '"' : "") +
        '><head><meta charset="utf-8"><link rel="stylesheet" href="styles.css"></head><body>' +
        serialize(this.root) +
        "</body></html>",
    );
    return openDocument(this.files, { kind: "document", limits: this.opc.limits });
  }
  private put(path: string, value: string): void {
    this.write(this.files, path, encodeUtf8(value));
  }
  private registerImage(part: string, source: XmlNode): string {
    let path = this.assetSources.get(part);
    if (path) return path;
    const mime = this.opc.contentType(part),
      extensions: Record<string, string> = {
        "image/png": "png",
        "image/jpeg": "jpg",
        "image/webp": "webp",
      };
    if (!mime || !extensions[mime])
      unsupported(source, "This image encoding is preserved as native content.");
    path = "assets/image-" + (this.assets.length + 1) + "." + extensions[mime];
    const bytes = this.opc.files.get(part);
    if (!bytes) fail(source, "An embedded image resource is missing.");
    this.write(this.files, path, bytes);
    this.assets.push(createTreeAssetDescriptor(path, mime, bytes));
    this.write(this.assetSources, part, path);
    return path;
  }
  private blocks(
    items: readonly XmlNode[],
    inherited: { p: Css; r: Css; runClasses?: readonly string[] } = {
      p: {},
      r: {},
    },
  ): Html[] {
    const result: Html[] = [];
    for (const item of items) {
      if (item.uri === M && (item.name === "oMath" || item.name === "oMathPara")) {
        const paragraph = this.make("p", { "data-word-math-paragraph": "true" });
        if (item.name === "oMathPara") {
          this.mathParagraph(item, paragraph);
        } else this.math(item, paragraph, "block");
        result.push(paragraph);
        continue;
      }
      if (item.uri !== W) unsupportedType(item);
      if (this.native?.isPlaceholder(item)) result.push(this.nativeObject(item, "p"));
      else if (item.name === "p") result.push(this.paragraph(item, inherited));
      else if (item.name === "tbl") result.push(this.table(item));
      else if (item.name === "sdt") {
        const properties = child(item, "sdtPr"),
          object = child(properties, "docPartObj");
        if (attr(child(object, "docPartGallery"), "val") === "Table of Contents") {
          check(properties, ["docPartObj", "id", "alias", "tag"]);
          check(object, ["docPartGallery", "docPartUnique"]);
          const wrapper = this.make("div", { "data-word-content-control": "toc" });
          this.native?.bind(item, wrapper.attrs);
          for (const name of ["id", "alias", "tag"]) {
            const value = attr(child(properties, name), "val");
            if (value !== undefined) wrapper.attrs["data-word-control-" + name] = value;
          }
          const content = child(item, "sdtContent");
          if (!content) fail(item, "A content control has no content.");
          wrapper.children.push(...this.blocks(this.compat(content), inherited));
          result.push(wrapper);
        } else result.push(this.control(item, "block", inherited));
      } else if (
        item.name === "bookmarkStart" ||
        item.name === "bookmarkEnd" ||
        item.name === "commentRangeStart" ||
        item.name === "commentRangeEnd" ||
        /^move(?:From|To)Range(?:Start|End)$/.test(item.name)
      ) {
        const marker = this.make("div");
        this.inline(item, marker);
        if (marker.children.length) result.push(marker);
      } else unsupportedType(item);
    }
    return result;
  }
  private paragraph(
    source: XmlNode,
    inherited: { p: Css; r: Css; runClasses?: readonly string[] } = {
      p: {},
      r: {},
    },
  ): Html {
    const properties = child(source, "pPr");
    const styleId = attr(child(properties, "pStyle"), "val") ?? this.styles.defaultParagraph;
    const style = this.styles.get(styleId);
    const paragraphRun = this.styles.runStyle(styleId, {
      ...this.styles.defaults.r,
      ...inherited.r,
    });
    const contextualParagraph = Object.fromEntries(
      Object.entries(inherited.p).filter(([name]) => style.p[name] === undefined),
    );
    const css: Css = {
      ...(this.activeTable ? {} : contextualParagraph),
      ...this.styles.paragraph(properties),
    };
    const effectiveParagraph = {
      ...this.styles.defaults.p,
      ...inherited.p,
      ...style.p,
      ...css,
    };
    const outline = child(properties, "outlineLvl");
    const level = outline ? number(attr(outline, "val"), outline) : style.outline;
    const tag = level !== undefined && level < 6 ? "h" + (level + 1) : "p";
    const paragraph = this.make(tag, {
      ...(outline ? { "data-word-outline-level": String(level) } : {}),
      ...styleAttr(css),
      ...(styleId ? { "data-word-style": styleId, class: this.styles.styleClass(styleId) } : {}),
    });
    bindWordConditionalFormat(this.word, properties, this.id(paragraph));
    if (this.activeTable)
      this.context(paragraph, "paragraph", {
        ...contextualParagraph,
        ...style.p,
        ...inheritedRun(paragraphRun),
      });
    if (
      effectiveParagraph["line-height"] &&
      /^\d+(?:\.\d+)?$/.test(effectiveParagraph["line-height"])
    )
      paragraph.attrs["data-word-line-rule"] = "auto";
    const numbering = this.styles.paragraphNumbering(source, properties, styleId),
      numbered = numbering !== undefined && numbering.id !== "0",
      tabs = child(properties, "tabs"),
      baseTabs = style.tabs ?? this.styles.defaults.tabs ?? [],
      stops =
        numbering?.tabs || tabs
          ? mergeTabs(numbering?.tabs ? mergeTabs(baseTabs, numbering.tabs) : baseTabs, tabs)
          : baseTabs;
    if (numbered || stops.length || tabs || this.hasTab(source))
      this.word.tabs.push({
        paragraphNodeId: this.id(paragraph),
        defaultInterval: this.defaultTab,
        stops,
      });
    if (numbering?.id === "0") paragraph.attrs["data-word-numbering-off"] = "true";
    if (numbered) {
      paragraph.attrs["data-word-numbering"] = numbering.id;
      paragraph.attrs["data-word-level"] = String(numbering.level);
      const mergedStyle = declarations({
        ...numbering.paragraph,
        ...css,
      });
      if (mergedStyle) paragraph.attrs.style = mergedStyle;
      else delete paragraph.attrs.style;
    }
    for (const change of elements(child(properties, "rPr")).filter(
      (item) => ["ins", "del", "moveFrom", "moveTo"].includes(item.name) && item.uri === W,
    ))
      this.moves.mark(change, paragraph);
    const oldRunClasses = this.paragraphRunClasses;
    this.paragraphRunClasses = [
      "word-default-run",
      ...(inherited.runClasses ?? []),
      ...this.styles.runClass(styleId),
    ];
    for (const item of this.compat(source)) {
      if (item.uri === W && item.name === "pPr") continue;
      this.inline(item, paragraph, paragraphRun);
    }
    const mark = child(properties, "rPr");
    if (mark) {
      const character = attr(child(mark, "rStyle"), "val"),
        known = character && this.styles.hasStyle(character, "character") ? character : undefined;
      const inheritedMark = this.styles.runStyle(
          known ?? this.styles.defaultCharacter,
          paragraphRun,
        ),
        markCss = this.styles.run(mark, inheritedMark, false, true, true);
      if (known) {
        const standalone = this.styles.get(known).r;
        for (const name of ["font-weight", "font-style", "font-variant", "text-transform"])
          if (
            standalone[name] !== undefined &&
            inheritedMark[name] !== standalone[name] &&
            markCss[name] === undefined
          )
            markCss[name] = inheritedMark[name]!;
      }
      const marker = this.make("span", {
        "data-word-paragraph-mark": "true",
        ...(known ? { "data-word-style": known, class: this.styles.styleClass(known) } : {}),
        ...styleAttr(markCss),
      });
      paragraph.children.push(marker);
      readWordFormatRevision(this.word, mark, marker, "run", this.styles, {
        inheritedRun: paragraphRun,
      });
      this.native?.bind(mark, marker.attrs);
    }
    readWordFormatRevision(this.word, properties, paragraph, "paragraph", this.styles, {
      defaultTab: this.defaultTab,
    });
    this.paragraphRunClasses = oldRunClasses;
    this.native?.bind(source, paragraph.attrs);
    return paragraph;
  }
  private hasTab(source: XmlNode): boolean {
    const content = source.content;
    for (let i = 0, len = content.length; i < len; i++) {
      const item = content[i]!;
      if (typeof item !== "string" && ((item.uri === W && item.name === "tab") || this.hasTab(item))) {
        return true;
      }
    }
    return false;
  }
  private fieldFlags(source: XmlNode): Pick<WordMetadata["fields"][number], "locked" | "dirty"> {
    const result: Pick<WordMetadata["fields"][number], "locked" | "dirty"> = {};
    for (const [name, key] of [
      ["fldLock", "locked"],
      ["dirty", "dirty"],
    ] as const) {
      const value = attr(source, name);
      if (value !== undefined) {
        if (!["0", "1", "true", "false", "on", "off"].includes(value))
          fail(source, "A field flag is invalid.");
        result[key] = ["1", "true", "on"].includes(value);
      }
    }
    return result;
  }
  private nativeObject(source: XmlNode, tag: "p" | "span"): Html {
    const object = this.make(tag, {});
    this.native!.bind(source, object.attrs);
    object.children.push("\ufffc");
    const active = new Set(this.activeComments),
      covered = new Set(active),
      original = this.native!.originalPlaceholder(source)!;
    const visit = (node: XmlNode, parent = true): void => {
      const scope = wordScope(node, parent),
        kind = scope ? commentControl(node) : undefined;
      if (kind) {
        const id = attr(node, "id"),
          comment = id === undefined ? undefined : this.comments.get(id);
        if (!comment) fail(node, "A native comment control targets a missing comment.");
        if (kind === "commentRangeStart") {
          if (active.has(id!)) fail(node, "A native comment range start is repeated.");
          active.add(id!);
          covered.add(id!);
        } else if (kind === "commentRangeEnd") {
          if (!active.delete(id!)) fail(node, "A native comment range end has no start.");
        } else {
          this.trackComment(comment);
          comment.point = this.id(object);
          if (!comment.parentId) {
            this.streamTargets?.add(comment.point);
            this.streamComments?.add("comment-" + id);
          }
        }
      }
      const children =
        node.uri === MC && node.name === "AlternateContent"
          ? [elements(node, "Choice", MC)[0] ?? child(node, "Fallback", MC)].filter(
              (item): item is XmlNode => !!item,
            )
          : node.content.filter((item): item is XmlNode => typeof item !== "string");
      for (const item of children) visit(item, scope);
    };
    visit(original);
    this.activeComments = covered;
    this.record(object, 0, "\ufffc");
    this.activeComments = active;
    return object;
  }
  private inline(source: XmlNode, parent: Html, paragraphStyle: Css = {}): void {
    if (this.native?.isPlaceholder(source)) {
      this.offset(parent, "\ufffc");
      const object = this.nativeObject(source, "span");
      parent.children.push(object);
      this.fieldResult(object);
      return;
    }
    if (this.native?.preservedMove(source))
      unsupported(
        source,
        "A move crossing a native object boundary remains preserved as native content.",
      );
    if (
      this.native &&
      source.uri === W &&
      /^(?:bookmark|perm|(?:moveFrom|moveTo|customXmlIns|customXmlDel|customXmlMoveFrom|customXmlMoveTo)Range)(?:Start|End)$/.test(
        source.name,
      )
    ) {
      const marker = this.make("span");
      if (this.native.rangeMarker(source, marker.attrs)) {
        parent.children.push(marker);
        return;
      }
    }
    if (source.uri === M && source.name === "oMath") {
      this.math(source, parent, "inline");
      return;
    }
    if (source.uri === M && source.name === "oMathPara") {
      this.mathParagraph(source, parent);
      return;
    }
    if (source.uri !== W) unsupportedType(source);
    switch (source.name) {
      case "sdt":
        parent.children.push(this.control(source, "inline", { p: {}, r: paragraphStyle }));
        return;
      case "r": {
        const properties = child(source, "rPr");
        const requestedStyleId = attr(child(properties, "rStyle"), "val");
        const styleId =
          requestedStyleId && this.styles.hasStyle(requestedStyleId, "character")
            ? requestedStyleId
            : undefined;
        const inherited = this.styles.runStyle(styleId ?? this.styles.defaultCharacter, {
          ...this.styles.defaults.r,
          ...paragraphStyle,
        });
        const css = this.styles.run(properties, inherited, false, false, true);
        // Character-style toggles are relative to paragraph formatting; other
        // inherited font/color values remain inherited CSS rather than copies.
        if (styleId && !this.activeTable) {
          const standalone = this.styles.get(styleId).r;
          for (const name of ["font-weight", "font-style", "font-variant", "text-transform"]) {
            if (
              standalone[name] !== undefined &&
              inherited[name] !== standalone[name] &&
              css[name] === undefined
            )
              css[name] = inherited[name]!;
          }
        }
        const classes = [
          ...this.paragraphRunClasses,
          ...(styleId ? [this.styles.styleClass(styleId)] : []),
        ];
        const run = this.make("span", {
          ...styleAttr(css),
          class: classes.join(" "),
          "data-word-run": "true",
          ...(styleId
            ? {
                "data-word-style": styleId,
              }
            : {}),
        });
        if (this.activeTable)
          this.context(run, "run", {
            ...Object.fromEntries(
              Object.entries(inherited).filter(
                ([key, value]) =>
                  value !== paragraphStyle[key] ||
                  key === "background-color" ||
                  key.startsWith("text-decoration"),
              ),
            ),
          });
        if (requestedStyleId && !styleId)
          run.attrs["data-word-ignored-character-style"] = requestedStyleId;
        readWordFormatRevision(this.word, properties, run, "run", this.styles, {
          inheritedRun: { ...this.styles.defaults.r, ...paragraphStyle },
          runClasses: this.paragraphRunClasses,
        });
        this.native?.bind(source, run.attrs);
        parent.children.push(run);
        const language = attr(child(properties, "lang"), "val");
        if (language) run.attrs.lang = language;
        const previousRun = this.currentRun;
        this.currentRun = run;
        const contentNames = [
          "t",
          "delText",
          "br",
          "cr",
          "tab",
          "noBreakHyphen",
          "softHyphen",
          "drawing",
          "fldChar",
          "instrText",
          "ruby",
          "commentReference",
          "lastRenderedPageBreak",
          "annotationRef",
          "footnoteReference",
          "endnoteReference",
          "footnoteRef",
          "endnoteRef",
          "separator",
          "continuationSeparator",
        ];
        for (const item of this.compat(source)) {
          if (item.uri === W && item.name === "rPr") continue;
          if (
            !this.native?.isPlaceholder(item) &&
            (item.uri !== W || !contentNames.includes(item.name))
          )
            unsupportedType(item, "The run contains unsupported or invalid inline content.");
          this.inline(item, run, paragraphStyle);
        }
        this.currentRun = previousRun;
        break;
      }
      case "t":
      case "delText": {
        if (this.pendingNoteCustomMark) {
          const reference = this.word.noteReferences!.find(
            (item) => item.nodeId === this.pendingNoteCustomMark,
          )!;
          reference.customMark = text(source);
          this.pendingNoteCustomMark = undefined;
          break;
        }
        if (source.content.some((item) => typeof item !== "string"))
          fail(source, "A text node contains XML elements.");
        const active = this.fieldStack[this.fieldStack.length - 1];
        if (active && !active.result)
          fail(source, "A complex field contains result text before its separator.");
        this.addText(parent, text(source));
        break;
      }
      case "br":
      case "cr": {
        const type = attr(source, "type") ?? "textWrapping";
        if (!["textWrapping", "page", "column"].includes(type))
          unsupported(source, "The break type is not supported.");
        const mark = this.make(
          "br",
          type === "page" || type === "column" ? { "data-word-break": type } : {},
        );
        const offset = this.offset(parent, "\n");
        parent.children.push(mark);
        this.fieldResult(mark);
        this.record(parent, offset, "\n");
        break;
      }
      case "tab": {
        const tab = this.make("span", { "data-word-tab": "true" });
        parent.children.push(tab);
        this.fieldResult(tab);
        this.addText(tab, "\t");
        break;
      }
      case "noBreakHyphen":
        this.addText(parent, "\u2011");
        break;
      case "softHyphen":
        this.addText(parent, "\u00ad");
        break;
      case "drawing": {
        const image = this.image(source);
        const value = (node: Html): string =>
          node.tag === "img"
            ? "\ufffc"
            : node.children
                .map((child) => (typeof child === "string" ? child : value(child)))
                .join("");
        const content = value(image),
          offset = this.offset(parent, content);
        parent.children.push(image);
        this.fieldResult(image);
        this.record(parent, offset, content);
        break;
      }
      case "ruby": {
        const rubyPr = child(source, "rubyPr");
        const rt = child(source, "rt");
        const rubyBase = child(source, "rubyBase");
        if (!rt || !rubyBase) fail(source, "A ruby annotation requires rt and rubyBase.");
        const rubyText = text(rt);
        const alignVal = attr(child(rubyPr, "rubyAlign"), "val") ?? "distributeSpace";
        const hps = attr(child(rubyPr, "hps"), "val");
        const hpsRaise = attr(child(rubyPr, "hpsRaise"), "val");
        const hpsBase = attr(child(rubyPr, "hpsBaseText"), "val");
        const lid = attr(child(rubyPr, "lid"), "val");
        const span = this.make("span", {
          "data-word-ruby": "true",
          "data-word-ruby-text": rubyText,
          "data-word-ruby-align": alignVal,
          ...(hps && /^\d+$/.test(hps) ? { "data-word-ruby-size": String(Number(hps) / 2) } : {}),
          ...(hpsRaise && /^\d+$/.test(hpsRaise)
            ? { "data-word-ruby-raise": String(Number(hpsRaise) / 2) }
            : {}),
          ...(hpsBase && /^\d+$/.test(hpsBase)
            ? { "data-word-ruby-base-size": String(Number(hpsBase) / 2) }
            : {}),
          ...(lid ? { "data-word-ruby-lang": lid } : {}),
        });
        parent.children.push(span);
        for (const item of this.compat(rubyBase)) this.inline(item, span, paragraphStyle);
        break;
      }
      case "hyperlink": {
        const link = this.make("span", { "data-word-link": "true" });
        parent.children.push(link);
        const id = attr(source, "id", R);
        const bookmark = attr(source, "anchor");
        let target: string | undefined;
        if (id) {
          const relation = this.opc.relationships(this.currentPart).get(id);
          if (!relation || !relation.type.endsWith("/hyperlink") || !relation.external)
            fail(source, "A hyperlink relationship is invalid.");
          target = relation.target;
        }
        this.word.hyperlinks.push({
          nodeId: this.id(link),
          ...(target ? { target } : {}),
          ...(bookmark ? { bookmark } : {}),
        });
        for (const item of this.compat(source)) this.inline(item, link, paragraphStyle);
        break;
      }
      case "footnoteReference":
      case "endnoteReference": {
        const kind = source.name === "footnoteReference" ? "footnote" : "endnote",
          nativeId = attr(source, "id"),
          noteId = this.nativeNotes.get(kind + "\n" + nativeId);
        if (!noteId) fail(source, "A note reference targets a missing native note.");
        const offset = this.offset(parent, "\ufffc"),
          marker = this.make("span", { "data-word-note-reference": kind });
        marker.children.push("\ufffc");
        parent.children.push(marker);
        (this.word.noteReferences ??= []).push({ nodeId: this.id(marker), noteId });
        this.native?.bind(source, marker.attrs);
        this.fieldResult(marker);
        this.record(parent, offset, "\ufffc");
        if (["1", "true", "on"].includes(attr(source, "customMarkFollows") ?? "0"))
          this.pendingNoteCustomMark = this.id(marker);
        break;
      }
      case "footnoteRef":
      case "endnoteRef": {
        const offset = this.offset(parent, "\ufffc"),
          marker = this.make("span", { "data-word-note-number": "true" });
        marker.children.push("\ufffc");
        parent.children.push(marker);
        this.fieldResult(marker);
        this.record(parent, offset, "\ufffc");
        break;
      }
      case "separator":
      case "continuationSeparator": {
        parent.children.push(this.make("span", { "data-word-note-separator": source.name }));
        break;
      }
      case "bookmarkStart": {
        const id = attr(source, "id");
        const name = attr(source, "name");
        if (id === undefined || !name || this.bookmarkStarts.has(id))
          fail(source, "A bookmark start is invalid.");
        const marker = this.make("span", { "data-word-bookmark": "start" });
        parent.children.push(marker);
        this.bookmarkStarts.set(id, { name, nodeId: this.id(marker) });
        break;
      }
      case "bookmarkEnd": {
        const id = attr(source, "id");
        const start = id !== undefined ? this.bookmarkStarts.get(id) : undefined;
        if (!start) fail(source, "A bookmark end has no start.");
        const marker = this.make("span", { "data-word-bookmark": "end" });
        parent.children.push(marker);
        this.bookmarkStarts.delete(id!);
        this.word.bookmarks.push({
          bookmarkId: this.currentStory + "-" + id,
          name: start.name,
          startNodeId: start.nodeId,
          endNodeId: this.id(marker),
        });
        break;
      }
      case "fldSimple": {
        if (this.fieldStack.length >= this.opc.limits.maxDepth)
          throw new DocumentError(
            "ResourceLimitExceeded",
            "Field nesting exceeds the configured depth.",
          );
        const field = this.make("span", { "data-word-field": "simple" });
        parent.children.push(field);
        this.fieldResult(field);
        const definition: WordMetadata["fields"][number] = {
          nodeId: this.id(field),
          instruction: attr(source, "instr") ?? "",
          resultState: "cached",
          ...this.fieldFlags(source),
          resultNodeIds: [],
        };
        const active = this.fieldStack[this.fieldStack.length - 1];
        if (active && !active.result)
          (active.definition.instructionFields ??= []).push({
            offset: active.definition.instruction.length,
            fieldNodeId: definition.nodeId,
          });
        this.word.fields.push(definition);
        const state = { definition, result: true };
        this.fieldStack.push(state);
        for (const item of this.compat(source)) this.inline(item, field, paragraphStyle);
        if (this.fieldStack.pop() !== state)
          fail(source, "A simple field has unbalanced nested controls.");
        break;
      }
      case "fldChar": {
        check(source, []);
        const type = attr(source, "fldCharType");
        if (type === "begin") {
          if (this.fieldStack.length >= this.opc.limits.maxDepth)
            throw new DocumentError(
              "ResourceLimitExceeded",
              "Field nesting exceeds the configured depth.",
            );
          const marker = this.make("span", { "data-word-field": "begin" });
          parent.children.push(marker);
          const definition: WordMetadata["fields"][number] = {
            nodeId: this.id(marker),
            instruction: "",
            resultState: "cached",
            ...this.fieldFlags(source),
            resultNodeIds: [],
          };
          const active = this.fieldStack[this.fieldStack.length - 1];
          if (active && !active.result)
            (active.definition.instructionFields ??= []).push({
              offset: active.definition.instruction.length,
              fieldNodeId: definition.nodeId,
            });
          this.word.fields.push(definition);
          this.fieldStack.push({ definition, result: false });
        } else {
          const active = this.fieldStack[this.fieldStack.length - 1];
          if (!active) fail(source, "A field control has no matching begin.");
          if (type === "separate") {
            if (active.result) fail(source, "A field has repeated separators.");
            active.result = true;
          } else if (type === "end") {
            const marker = this.make("span", {
              "data-word-field-end": active.definition.nodeId,
            });
            parent.children.push(marker);
            active.definition.endNodeId = this.id(marker);
            this.fieldStack.pop();
          } else fail(source, "A field control type is invalid.");
        }
        break;
      }
      case "instrText": {
        const active = this.fieldStack[this.fieldStack.length - 1];
        if (!active || active.result)
          fail(source, "Field instructions occur outside a field instruction range.");
        active.definition.instruction += text(source);
        break;
      }
      case "commentRangeStart": {
        const id = attr(source, "id");
        if (id === undefined || !this.comments.has(id) || this.activeComments.has(id))
          fail(source, "A comment range start is invalid.");
        this.activeComments.add(id);
        break;
      }
      case "commentRangeEnd": {
        const id = attr(source, "id");
        if (id === undefined || !this.activeComments.delete(id))
          fail(source, "A comment range end is invalid.");
        break;
      }
      case "commentReference": {
        const id = attr(source, "id");
        const state = id !== undefined ? this.comments.get(id) : undefined;
        if (!state) fail(source, "A comment reference is invalid.");
        const marker = this.make("span");
        parent.children.push(marker);
        this.trackComment(state);
        state.point = this.id(marker);
        if (!state.parentId) {
          this.streamTargets?.add(state.point);
          this.streamComments?.add("comment-" + id);
        }
        break;
      }
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd": {
        const marker = this.moves.marker(source, (tag, attrs) => this.make(tag, attrs));
        if (marker) parent.children.push(marker);
        break;
      }
      case "ins":
      case "del":
      case "moveFrom":
      case "moveTo": {
        const sourceId = attr(source, "id");
        if (sourceId === undefined) fail(source, "A revision has no identity.");
        const revision = this.make(["ins", "moveTo"].includes(source.name) ? "ins" : "del", {
          "data-word-run-overlay": "true",
        });
        parent.children.push(revision);
        const author = attr(source, "author");
        const date = attr(source, "date");
        this.word.revisions.push({
          nodeId: this.id(revision),
          sourceId,
          ...(source.name.startsWith("move")
            ? this.moves.revision(source)
            : { kind: source.name === "ins" ? ("insert" as const) : ("delete" as const) }),
          ...(author !== undefined ? { author } : {}),
          ...(date !== undefined ? { date } : {}),
        });
        for (const item of this.compat(source)) this.inline(item, revision, paragraphStyle);
        break;
      }
      case "annotationRef":
        parent.children.push(this.make("span", { "data-word-comment-mark": "true" }));
        break;
      case "proofErr":
      case "lastRenderedPageBreak":
        break; // Proofing and stale renderer positions carry no source content.
      default:
        unsupportedType(source);
    }
  }
  private section(
    source: XmlNode | undefined,
    root: Html,
    previousProperties = false,
  ): DocumentSection {
    check(source, [
      "headerReference",
      "footerReference",
      "footnotePr",
      "endnotePr",
      "type",
      "pgSz",
      "pgMar",
      "pgBorders",
      "paperSrc",
      "lnNumType",
      "pgNumType",
      "cols",
      "formProt",
      "vAlign",
      "noEndnote",
      "titlePg",
      "textDirection",
      "bidi",
      "rtlGutter",
      "docGrid",
      "printerSettings",
      "sectPrChange",
    ]);
    const lnNum = child(source, "lnNumType");
    let lineNumbers: DocumentSection["lineNumbers"];
    if (lnNum) {
      const countBy = attr(lnNum, "countBy");
      const start = attr(lnNum, "start");
      const distance = attr(lnNum, "distance");
      const restart = attr(lnNum, "restart");
      if (restart && !["newPage", "newSection", "continuous"].includes(restart))
        fail(lnNum, "Invalid line number restart rule.");
      lineNumbers = {
        ...(countBy !== undefined ? { countBy: number(countBy, lnNum) } : {}),
        ...(start !== undefined ? { start: number(start, lnNum) } : {}),
        ...(distance !== undefined ? { distance: number(distance, lnNum) / 20 } : {}),
        ...(restart ? { restart: restart as "newPage" | "newSection" | "continuous" } : {}),
      };
    }
    const vAlignNode = child(source, "vAlign");
    const vAlignVal = attr(vAlignNode, "val");
    if (vAlignVal && !["top", "center", "both", "bottom"].includes(vAlignVal))
      fail(vAlignNode!, "Invalid section vertical alignment.");
    if (
      (child(source, "textDirection") && attr(child(source, "textDirection"), "val") !== "lrTb") ||
      on(child(source, "bidi")) ||
      on(child(source, "formProt"))
    )
      unsupported(source!, "The section writing direction or protection is not supported.");
    const grid = child(source, "docGrid");
    const gridType = attr(grid, "type") ?? "default";
    if (!["default", "lines", "linesAndChars", "snapToChars"].includes(gridType))
      unsupported(grid!, "The document grid type is not supported.");
    const columns = child(source, "cols");
    const unequal = columns && ["0", "false", "off"].includes(attr(columns, "equalWidth") ?? ""),
      columnDefinitions = unequal ? elements(columns, "col") : [];
    if (columns) check(columns, ["col"]);
    if (unequal && !columnDefinitions.length)
      fail(columns!, "Unequal columns require explicit column widths.");
    const size = child(source, "pgSz");
    const margins = child(source, "pgMar");
    if (source && !previousProperties) this.native?.bind(source, root.attrs);
    const previous = this.sections[this.sections.length - 1];
    const fallback = previous?.pageSetup ?? {
      unit: "pt" as const,
      width: 612,
      height: 792,
      margins: { top: 72, right: 72, bottom: 72, left: 72 },
    };
    const setup: PageSetup = {
      unit: "pt",
      width: size ? number(attr(size, "w"), size) / 20 : fallback.width,
      height: size ? number(attr(size, "h"), size) / 20 : fallback.height,
      margins: { ...fallback.margins },
    };
    if (margins) {
      for (const side of ["top", "right", "bottom", "left"] as const) {
        const value = attr(margins, side);
        if (value !== undefined) setup.margins[side] = number(value, margins) / 20;
      }
    }
    const { headers, footers } = this.storyReferences(source, previous);
    const breakType = attr(child(source, "type"), "val") ?? "nextPage";
    if (!["continuous", "nextPage", "nextColumn", "evenPage", "oddPage"].includes(breakType))
      unsupported(source!, "A section break type is not supported.");
    const pageNumber = child(source, "pgNumType");
    const pageNumberStart = attr(pageNumber, "start");
    const pageNumberFormat = attr(pageNumber, "fmt");
    if (
      pageNumberFormat &&
      !["decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"].includes(
        pageNumberFormat,
      )
    )
      unsupported(pageNumber!, "The page numbering format is not supported.");
    const definition: DocumentSection = {
      ...(pageNumberStart !== undefined
        ? { pageNumberStart: number(pageNumberStart, pageNumber!) }
        : {}),
      ...(pageNumberFormat
        ? {
            pageNumberFormat: pageNumberFormat as
              | "decimal"
              | "upperRoman"
              | "lowerRoman"
              | "upperLetter"
              | "lowerLetter",
          }
        : {}),
      sectionId: "section-" + (this.sections.length + 1),
      rootNodeId: this.id(root),
      ...(child(source, "pgBorders")
        ? { pageBorders: readWordPageBorders(child(source, "pgBorders"))! }
        : {}),
      ...(vAlignVal && vAlignVal !== "top"
        ? { verticalAlign: vAlignVal as "top" | "center" | "both" | "bottom" }
        : {}),
      ...(lineNumbers ? { lineNumbers } : {}),
      ...(columns
        ? {
            columns: {
              count: unequal ? columnDefinitions.length : number(attr(columns, "num"), columns, 1),
              gap: number(attr(columns, "space"), columns, 720) / 20,
              separator: ["1", "true", "on"].includes(attr(columns, "sep") ?? ""),
              ...(unequal
                ? {
                    widths: columnDefinitions.map(
                      (column) => number(attr(column, "w"), column) / 20,
                    ),
                    spaces: columnDefinitions.map(
                      (column) => number(attr(column, "space"), column, 0) / 20,
                    ),
                  }
                : {}),
            },
          }
        : {}),
      ...(grid
        ? {
            grid: {
              type: gridType as "default" | "lines" | "linesAndChars" | "snapToChars",
              ...(attr(grid, "linePitch") !== undefined
                ? { linePitch: number(attr(grid, "linePitch"), grid) / 20 }
                : {}),
              ...(attr(grid, "charSpace") !== undefined
                ? { characterSpacing: number(attr(grid, "charSpace"), grid) }
                : {}),
            },
          }
        : {}),
      ...(margins && attr(margins, "gutter") !== undefined
        ? { gutter: number(attr(margins, "gutter"), margins) / 20 }
        : {}),
      gutterPosition: on(child(this.settings, "gutterAtTop"))
        ? "top"
        : on(child(source, "rtlGutter"))
          ? "right"
          : "left",
      pageSetup: setup,
      breakType: breakType as DocumentSection["breakType"] & string,
      differentFirstPage: on(child(source, "titlePg")),
      ...(child(source, "footnotePr")
        ? {
            footnoteOptions: readNoteOptions(
              child(source, "footnotePr"),
            ) as DocumentSection["footnoteOptions"],
          }
        : {}),
      ...(child(source, "endnotePr")
        ? {
            endnoteOptions: readNoteOptions(
              child(source, "endnotePr"),
            ) as DocumentSection["endnoteOptions"],
          }
        : {}),
      ...(child(source, "noEndnote") ? { noEndnote: on(child(source, "noEndnote")) } : {}),
      headerDistance: margins ? number(attr(margins, "header"), margins, 720) / 20 : 36,
      footerDistance: margins ? number(attr(margins, "footer"), margins, 720) / 20 : 36,
      headers,
      footers,
    };
    if (definition.columns?.widths) {
      const columns = definition.columns,
        available =
          setup.width -
          setup.margins.left -
          setup.margins.right -
          (definition.gutterPosition === "top" ? 0 : (definition.gutter ?? 0));
      if (
        columns.widths!.reduce(
          (sum, width, index) =>
            sum +
            width +
            (index < columns.count - 1 ? (columns.spaces?.[index] ?? columns.gap) : 0),
          0,
        ) >
        available + 0.1
      )
        unsupported(
          child(source, "cols")!,
          "Overflowing native columns retain their original layout.",
        );
    }
    const change = child(source, "sectPrChange");
    if (change) {
      if (previousProperties) fail(change, "Section property histories cannot be nested.");
      check(change, ["sectPr"]);
      const original = child(change, "sectPr"),
        id = attr(change, "id");
      if (!original || id === undefined)
        fail(change, "A section revision requires its previous properties and identity.");
      const before = this.section(original, root, true),
        { sectionId: _sectionId, rootNodeId: _rootNodeId, ...properties } = before;
      this.word.revisions.push({
        nodeId: this.id(root),
        revisionId: this.id(root) + "-format-section",
        sourceId: id,
        kind: "format",
        property: "section",
        before: { section: properties },
        ...(attr(change, "author") !== undefined ? { author: attr(change, "author")! } : {}),
        ...(attr(change, "date") !== undefined ? { date: attr(change, "date")! } : {}),
      });
    }
    return definition;
  }
  private storyReferences(source: XmlNode | undefined, previous?: DocumentSection) {
    const headers = { ...previous?.headers };
    const footers = { ...previous?.footers };
    for (const [name, kind, refs] of [
      ["headerReference", "header", headers],
      ["footerReference", "footer", footers],
    ] as const) {
      for (const ref of elements(source, name)) {
        const type = attr(ref, "type") ?? "default";
        if (!["default", "first", "even"].includes(type))
          fail(ref, "A header or footer reference has an invalid type.");
        const relation = this.opc.relationships(this.main).get(attr(ref, "id", R) ?? "");
        if (!relation || relation.external || !relation.type.endsWith("/" + kind))
          fail(ref, "A header or footer relationship is invalid.");
        refs[type as "default" | "first" | "even"] = this.readStory(relation.target, kind);
      }
    }
    return { headers, footers };
  }

  private readStory(part: string, kind: "header" | "footer"): string {
    const cached = this.loadedStories.get(part);
    if (cached) return cached;
    const source = this.opc.read(part);
    if (source.uri !== W || source.name !== (kind === "header" ? "hdr" : "ftr"))
      fail(source, "An auxiliary story has the wrong root.");
    const storyId = kind + "-" + this.loadedStories.size;
    this.write(this.loadedStories, part, storyId);
    const root = this.story(kind, storyId);
    root.attrs.class = "word-main";
    this.native?.bind(source, root.attrs);
    root.children.push(...this.readStoryContent(part, storyId, source));
    this.auxiliary.push(root);
    return storyId;
  }
  private readStoryContent(part: string, storyId: string, source: XmlNode, width?: number): Html[] {
    const {
      currentPart,
      currentStory,
      fieldStack,
      activeComments,
      streamTargets,
      streamComments,
      bookmarkStarts,
      currentRun,
      paragraphRunClasses,
      moves,
      activeTable,
      tableAvailable,
    } = this;
    this.currentPart = part;
    this.currentStory = storyId;
    this.moves = new WordMoveReader(this.word);
    this.fieldStack = [];
    this.activeComments = new Set();
    this.streamTargets = undefined;
    this.streamComments = undefined;
    this.bookmarkStarts = new Map();
    this.currentRun = undefined;
    this.paragraphRunClasses = ["word-default-run"];
    this.activeTable = undefined;
    if (width !== undefined) this.tableAvailable = width;
    try {
      const content = this.blocks(this.compat(source));
      if (
        this.fieldStack.length ||
        this.activeComments.size ||
        this.bookmarkStarts.size ||
        this.moves.pending
      )
        fail(source, "An auxiliary story has an unclosed content range.");
      return content;
    } finally {
      this.currentPart = currentPart;
      this.currentStory = currentStory;
      this.fieldStack = fieldStack;
      this.activeComments = activeComments;
      this.streamTargets = streamTargets;
      this.streamComments = streamComments;
      this.bookmarkStarts = bookmarkStarts;
      this.currentRun = currentRun;
      this.paragraphRunClasses = paragraphRunClasses;
      this.moves = moves;
      this.activeTable = activeTable;
      this.tableAvailable = tableAvailable;
    }
  }
  private control(
    source: XmlNode,
    level: "inline" | "block",
    inherited: { p: Css; r: Css; runClasses?: readonly string[] },
  ): Html {
    const definition = readWordControl(source, level),
      properties = child(source, "sdtPr"),
      content = child(source, "sdtContent");
    check(source, ["sdtPr", "sdtEndPr", "sdtContent"]);
    if (!content) fail(source, "A content control has no content.");
    const css = this.styles.run(child(properties, "rPr"), inherited.r),
      wrapper = this.make(level === "inline" ? "span" : "div", {
        "data-word-content-control": definition.kind,
        ...styleAttr(css),
      });
    this.native?.bind(source, wrapper.attrs);
    (this.word.controls ??= []).push({ ...definition, nodeId: this.id(wrapper) });
    if (level === "block")
      wrapper.children.push(
        ...this.blocks(this.compat(content), { ...inherited, r: { ...inherited.r, ...css } }),
      );
    else
      for (const item of this.compat(content))
        this.inline(item, wrapper, { ...inherited.r, ...css });
    return wrapper;
  }
  private mathParagraph(source: XmlNode, parent: Html): void {
    try {
      check(source, ["oMathParaPr", "oMath"], M);
      const properties = child(source, "oMathParaPr", M);
      check(properties, ["jc"], M);
      const align =
          attr(child(properties, "jc", M), "val", M) ??
          attr(child(child(this.settings, "mathPr", M), "defJc", M), "val", M) ??
          "centerGroup",
        maths = elements(source, "oMath", M);
      if (!maths.length || !["left", "right", "center", "centerGroup"].includes(align))
        unsupported(source, "This math paragraph is preserved natively.");
      this.math(source, parent, "block", align as "left" | "right" | "center" | "centerGroup");
    } catch (error) {
      if (error instanceof DocumentError && error.code === "UnsupportedFeature")
        unsupported(source, "This math paragraph is preserved natively.");
      throw error;
    }
  }
  private math(
    source: XmlNode,
    parent: Html,
    display: "inline" | "block",
    alignment?: "left" | "right" | "center" | "centerGroup",
  ): void {
    const defaults = child(this.settings, "mathPr", M),
      math = readWordMath(source, {
        display,
        ...(attr(child(defaults, "intLim", M), "val", M)
          ? { integralLimits: attr(child(defaults, "intLim", M), "val", M)! }
          : {}),
        ...(attr(child(defaults, "naryLim", M), "val", M)
          ? { naryLimits: attr(child(defaults, "naryLim", M), "val", M)! }
          : {}),
      }),
      marker = this.make("span", { "data-word-equation": "true" }),
      offset = this.offset(parent, "\ufffc");
    marker.children.push("\ufffc");
    parent.children.push(marker);
    (this.word.equations ??= []).push({
      nodeId: this.id(marker),
      display,
      ...math,
      ...(alignment ? { alignment } : {}),
      ...(attr(child(defaults, "mathFont", M), "val", M)
        ? { fontFamily: attr(child(defaults, "mathFont", M), "val", M)! }
        : {}),
    });
    this.native?.bind(source, marker.attrs);
    this.fieldResult(marker);
    this.record(parent, offset, "\ufffc");
  }
  private readNotes(): void {
    for (const kind of ["footnote", "endnote"] as const) {
      const part = this.opc.related(this.main, kind + "s");
      if (!part) continue;
      const root = this.opc.read(part);
      if (root.uri !== W || root.name !== kind + "s")
        fail(root, "A note part has an invalid root.");
      check(root, [kind]);
      for (const source of elements(root, kind)) {
        const id = attr(source, "id");
        if (
          id === undefined ||
          !Number.isSafeInteger(Number(id)) ||
          this.nativeNotes.has(kind + "\n" + id)
        )
          fail(source, "A native note identity is invalid or repeated.");
        const type = attr(source, "type") ?? "normal";
        if (!["normal", "separator", "continuationSeparator", "continuationNotice"].includes(type))
          fail(source, "A native note type is invalid.");
        const storyId = kind + "-" + id,
          story = this.story(kind, storyId);
        story.attrs.class = "word-main";
        this.nativeNotes.set(kind + "\n" + id, storyId);
        (this.word.notes ??= []).push({
          noteId: storyId,
          storyId,
          kind,
          type: type as "normal" | "separator" | "continuationSeparator" | "continuationNotice",
        });
        this.native?.bind(source, story.attrs);
        story.children.push(...this.readStoryContent(part, storyId, source));
        this.auxiliary.push(story);
      }
    }
  }
  private readComments(): void {
    const part = this.opc.related(this.main, "comments");
    if (!part) {
      if (this.opc.related(this.main, "commentsExtended"))
        fail({ part: this.main, name: "document" }, "Comment status requires a classic comments part.");
      readWordCommentExtensions(
        this.opc,
        this.main,
        this.comments,
        this.word,
        this.id(this.root),
        this.native,
      );
      return;
    }
    const root = this.opc.read(part);
    if (root.uri !== W || root.name !== "comments")
      fail(root, "The comments part has an invalid root.");
    check(root, ["comment"]);
    for (const source of elements(root, "comment")) {
      const id = attr(source, "id");
      if (id === undefined || this.comments.has(id)) fail(source, "A comment identity is invalid.");
      const story = this.story("comment", "comment-" + id);
      story.attrs.class = "word-main";
      story.children.push(...this.readStoryContent(part, "comment-" + id, source));
      this.auxiliary.push(story);
      this.comments.set(id, { source, bodyNodeId: this.id(story), ranges: [] });
      this.native?.bind(source, story.attrs);
    }
    readWordCommentExtensions(
      this.opc,
      this.main,
      this.comments,
      this.word,
      this.id(this.root),
      this.native,
    );
  }

  private readonly drawingNativeIds = new Map<string, string>();
  private readonly drawingAliases = new Map<string, string | null>();
  private readonly drawingConnections: {
    source: XmlNode;
    nodeId: string;
    part: string;
    start?: string;
    end?: string;
    local: ReadonlyMap<string, string>;
  }[] = [];
  private resolveDrawingConnections(): void {
    for (const connection of this.drawingConnections) {
      const definition = this.word.drawings!.find((item) => item.nodeId === connection.nodeId)!;
      if (definition.kind !== "connector") continue;
      for (const side of ["start", "end"] as const) {
        const nativeId = connection[side];
        if (nativeId === undefined) continue;
        const key = connection.part + "\n" + nativeId,
          candidates = [
            connection.local.get(nativeId),
            this.drawingNativeIds.get(key),
            this.drawingAliases.get(key),
          ];
        const target = candidates.find((id) => id && id !== definition.nodeId);
        if (!target)
          unsupported(
            connection.source,
            "The connector endpoint is preserved with its native drawing.",
          );
        definition.connector[side === "start" ? "startNodeId" : "endNodeId"] = target;
      }
    }
  }
  private image(source: XmlNode): Html {
    return importWordDrawing(source, {
      word: this.word,
      opc: this.opc,
      part: this.currentPart,
      main: this.main,
      make: (tag, attrs) => this.make(tag, attrs),
      asset: (part, mime) => {
        let path = this.assetSources.get(part);
        if (path) return path;
        const ext = /\.([a-zA-Z0-9]{1,8})$/.exec(part)?.[1] ?? "bin";
        path = "assets/chart-" + (this.assets.length + 1) + "." + ext;
        const bytes = this.opc.files.get(part);
        if (!bytes) fail(source, "A chart resource is missing.");
        this.write(this.files, path, bytes);
        this.assets.push(createTreeAssetDescriptor(path, mime, bytes));
        this.write(this.assetSources, part, path);
        return path;
      },
      image: (part, source) => this.registerImage(part, source),
      story: (source, width) => {
        const id = "text-box-" + this.word.stories.length,
          root = this.story("textBox", id);
        root.attrs.class = "word-main";
        root.children.push(...this.readStoryContent(this.currentPart, id, source, width));
        this.auxiliary.push(root);
        return id;
      },
      native: (source, node) => this.native?.bind(source, node.attrs),
      identity: (source, id, nativeId) => {
        if (nativeId === undefined) return;
        number(nativeId, source);
        this.native?.identity(source, id, nativeId);
        const key = this.currentPart + "\n" + nativeId;
        if (source.uri === WP) {
          const previous = this.drawingNativeIds.get(key);
          if (previous && previous !== id) fail(source, "A drawing frame identity is repeated.");
          this.write(this.drawingNativeIds, key, id);
        } else if (nativeId !== "0") {
          const previous = this.drawingAliases.get(key);
          this.write(this.drawingAliases, key, previous === undefined || previous === id ? id : null);
        }
      },
      connector: (source, nodeId, start, end, local) =>
        this.drawingConnections.push({
          source,
          nodeId,
          part: this.currentPart,
          ...(start !== undefined ? { start } : {}),
          ...(end !== undefined ? { end } : {}),
          local,
        }),
    });
  }
  private validateMergeContinuation(cell: XmlNode): WordTableEmptyParagraph[] {
    if (cell.attrs.size || child(child(cell, "tcPr"), "tcFitText"))
      unsupported(cell, "A vertical merge continuation retains independent native properties.");
    const cellChange = child(child(cell, "tcPr"), "tcPrChange");
    if (cellChange)
      unsupported(cellChange, "A vertical merge continuation has independent formatting history.");

    return readWordEmptyContinuation(
      cell,
      this.styles,
      (node) => this.compat(node),
      (css) => {
        if (!Object.keys(css).length) return undefined;
        const name = "word-empty-continuation-" + this.styles.css.length;
        this.styles.css.push("." + name + "{" + declarations(css) + "}");
        return name;
      },
      this.defaultTab,
    );
  }

  private table(source: XmlNode): Html {
    const rows = elements(source, "tr");
    const reader = this.tableReader(source, rows.length);
    for (const row of rows) reader.append(row);
    return reader.finish();
  }

  private tableReader(source: XmlNode, total: number, streamedGrid?: number[]) {
    check(source, ["tblPr", "tblGrid", "tr"]);
    const properties = child(source, "tblPr");
    const styleId = attr(child(properties, "tblStyle"), "val") ?? this.styles.defaultTable;
    const style = this.styles.get(styleId);
    const resolvedTableStyle = resolveWordTableStyle(
      this.word,
      this.styles.readComponent,
      styleId,
      [],
    ).table;
    const directTableCss = this.styles.table(properties);
    const tableCss: Css = {
      "margin-left": "0pt",
      ...style.table,
      ...resolvedTableStyle,
      ...directTableCss,
    };
    const table = this.make("table", {
      ...styleAttr(directTableCss),
      ...(styleId ? { "data-word-style": styleId, class: this.styles.styleClass(styleId) } : {}),
    });
    const gridSource = child(source, "tblGrid");
    const grid = streamedGrid ?? readEditableWordGrid(
      source,
      this.styles,
      this.tableAvailable,
      this.opc.limits.maxNodes,
    );
    this.word.tables.push({ nodeId: this.id(table), grid });
    type MergeHead = { nodeId: string; span: number; css: Css; textDirection: string | undefined; rowspan: number; cell?: Html };
    let previous = new Map<number, MergeHead>();
    let rowIndex = 0;
    const look = child(properties, "tblLook");
    const rawLook = attr(look, "val");
    if (rawLook && !/^[0-9a-f]{1,4}$/i.test(rawLook)) fail(look!, "A table look mask is invalid.");
    const ownMask = tableLookMask(look);
    const mask = ownMask ?? this.styles.tableSetting(styleId, "tableLookMask") ?? 0;
    const tableInfo = this.word.tables[this.word.tables.length - 1]!;
    this.context(
      table,
      "table",
      {
        "margin-left": "0pt",
        ...style.table,
        ...resolvedTableStyle,
      },
      tableInfo,
    );
    if (ownMask !== undefined) tableInfo.lookMask = ownMask;
    const tableCellMargins = this.styles.margins(child(properties, "tblCellMar"));
    for (const [name, key] of [
      ["tblStyleRowBandSize", "rowBandSize"],
      ["tblStyleColBandSize", "columnBandSize"],
    ] as const) {
      const item = child(properties, name);
      if (item) tableInfo[key] = number(attr(item, "val"), item);
    }
    const rowBand = tableInfo.rowBandSize ?? this.styles.tableSetting(styleId, "rowBandSize") ?? 0;
    const columnBand =
      tableInfo.columnBandSize ?? this.styles.tableSetting(styleId, "columnBandSize") ?? 0;
    const append = (row: XmlNode, rowspan?: (id: string, count: number) => void) => {
      check(row, ["tblPrEx", "trPr", "tc"]);
      const exceptions = child(row, "tblPrEx");
      const exceptionCss = this.styles.rowException(exceptions);
      const rowProperties = child(row, "trPr");
      const rowCss = this.styles.row(rowProperties);
      const tblHeader = child(rowProperties, "tblHeader");
      const isHeaderRow = on(tblHeader);
      const htmlRow = this.make("tr", {
        ...readWordRowGapWidths(rowProperties),
        ...styleAttr(rowCss),
        ...(tblHeader ? { "data-word-repeat-header": isHeaderRow ? "true" : "false" } : {}),
      });
      if (Object.keys(exceptionCss).length) {
        const name = "word-row-exception-" + this.styles.css.length;
        this.styles.css.push("." + name + "{" + declarations(exceptionCss) + "}");
        htmlRow.attrs.class = name;
      }
      const rowExceptionProps = wordRowExceptionProperties(exceptionCss);
      const rowMask =
        rowExceptionProps["look-mask"] === undefined
          ? mask
          : Number(rowExceptionProps["look-mask"]);
      const rowRegions = wordTableRowRegions(
        rowIndex,
        total,
        grid.length,
        rowMask,
        rowBand,
        columnBand,
      );
      const rowStyle = resolveWordTableStyle(
          this.word,
          this.styles.readComponent,
          styleId,
          rowRegions,
        ),
        rowCell = wordTableRowCellProperties(rowStyle.cell);
      bindWordConditionalFormat(this.word, rowProperties, this.id(htmlRow));
      this.context(htmlRow, "row", rowStyle.row, tableInfo);
      for (const [kind, name] of [
        ["rowInsert", "ins"],
        ["rowDelete", "del"],
      ] as const) {
        const marker = child(rowProperties, name);
        if (marker) {
          check(marker, []);
          const id = attr(marker, "id");
          if (id === undefined) fail(marker, "A row revision requires an identity.");
          this.word.revisions.push({
            nodeId: this.id(htmlRow),
            sourceId: id,
            revisionId: this.id(htmlRow) + "-" + kind,
            kind,
            ...(this.moves.current(kind === "rowDelete" ? "from" : "to")
              ? { moveId: this.moves.current(kind === "rowDelete" ? "from" : "to")! }
              : {}),
            ...(attr(marker, "author") !== undefined ? { author: attr(marker, "author")! } : {}),
            ...(attr(marker, "date") !== undefined ? { date: attr(marker, "date")! } : {}),
          });
        }
      }
      readWordFormatRevision(this.word, rowProperties, htmlRow, "row", this.styles);
      readWordFormatRevision(this.word, exceptions, htmlRow, "tableException", this.styles);
      this.native?.bind(row, htmlRow.attrs);
      if (!streamedGrid) table.children.push(htmlRow);
      const before = readWordRowGapCount(rowProperties, "before");
      readWordRowGapCount(rowProperties, "after");
      const gap = (side: "before" | "after", start: number, count: number): Html =>
        this.make("td", {
          "data-word-grid-gap": side,
          ...(count > 1 ? { colspan: String(count) } : {}),
          style: "width:" + grid.slice(start, start + count).reduce((a, b) => a + b, 0) + "pt",
        });
      if (before) htmlRow.children.push(gap("before", 0, before));
      let column = before;
      const next = new Map<number, MergeHead>();
      for (const cell of elements(row, "tc")) {
        const props = child(cell, "tcPr");
        if (child(props, "cellIns") && child(props, "cellDel"))
          fail(props!, "A native cell can carry only one insertion, deletion or merge mark.");
        const span = number(attr(child(props, "gridSpan"), "val"), cell, 1);
        if (span < 1) fail(cell, "A table cell exceeds its grid.");
        const merge = child(props, "vMerge");
        if (merge && (child(props, "cellIns") || child(props, "cellDel")))
          unsupported(
            source,
            "A cell revision in a vertical merge is preserved with its physical native cells.",
          );
        const value = attr(merge, "val") ?? "continue";
        const continuation = merge && value === "continue";
        if (merge && !["continue", "restart"].includes(value))
          fail(merge, "A vertical merge type is invalid.");
        let cellCss: Css;
        try {
          cellCss = this.styles.cell(props);
        } catch (error) {
          if (continuation && error instanceof DocumentError && error.code === "UnsupportedFeature")
            unsupported(cell, "A vertical merge continuation has independent native properties.");
          throw error;
        }
        const textDirection = attr(child(props, "textDirection"), "val");
        if (textDirection) delete cellCss["--word-cell-text-direction"];
        if (continuation) {
          const above = previous.get(column);
          if (!above || above.span !== span)
            fail(cell, "A vertical merge has no matching cell above.");
          try {
            const emptyParagraphs = this.validateMergeContinuation(cell),
              canonical = (css: Readonly<Css>) =>
                JSON.stringify(Object.entries(css).sort(([a], [b]) => a.localeCompare(b))),
              independent =
                canonical(above.css) !== canonical(cellCss) ||
                textDirection !== above.textDirection;
            let cellCssClass: string | undefined;
            if (independent) {
              cellCssClass = "word-continuation-cell-" + this.styles.css.length;
              this.styles.css.push("." + cellCssClass + "{" + declarations(cellCss) + "}");
            }
            const format = readWordConditionalFormat(props),
              paragraphs = elements(cell, "p").map(
                (paragraph) => readWordConditionalFormat(child(paragraph, "pPr")) ?? null,
              ),
              keepParagraphs = paragraphs.length > 1 || paragraphs.some(Boolean);
            if (independent || format || keepParagraphs || emptyParagraphs.length) {
              tableInfo.continuationFormats ??= [];
              tableInfo.continuationFormats.push({
                row: rowIndex,
                column,
                ...(cellCssClass ? { cellCssClass } : {}),
                ...(textDirection
                  ? { textDirection: textDirection as "lrTb" | "tbRl" | "btLr" }
                  : {}),
                ...(format ? { format } : {}),
                ...(keepParagraphs ? { paragraphs } : {}),
                ...(emptyParagraphs.length ? { emptyParagraphs } : {}),
              });
            }
          } catch (error) {
            if (error instanceof DocumentError && error.code === "UnsupportedFeature")
              unsupported(cell, "A vertical merge continuation has independent native properties.");
            throw error;
          }
          above.rowspan++;
          if (above.cell) above.cell.attrs.rowspan = String(above.rowspan);
          else rowspan!(above.nodeId, above.rowspan);
          next.set(column, above);
        } else {
          const regions = wordTableRegions(
            rowIndex,
            column,
            total,
            grid.length,
            span,
            rowMask,
            rowBand,
            columnBand,
          );
          const conditional = resolveWordTableStyle(
            this.word,
            this.styles.readComponent,
            styleId,
            regions,
          );
          const inner: Css = {};
          if (tableCss["--word-border-inside-h"] && rowIndex > 0)
            inner["border-top"] = "var(--word-border-inside-h)";
          if (tableCss["--word-border-inside-v"] && column > 0)
            inner["border-left"] = "var(--word-border-inside-v)";
          const htmlCell = this.make(isHeaderRow ? "th" : "td", {
            ...styleAttr(cellCss),
            ...(span > 1 ? { colspan: String(span) } : {}),
          });
          bindWordConditionalFormat(this.word, props, this.id(htmlCell));
          const exceptionCellCss = wordRowExceptionCellProperties(
            rowExceptionProps,
            column,
            span,
            grid.length,
          );
          const exceptionCellPadding: Css = {};
          for (const key in exceptionCellCss) {
            if (key.startsWith("padding-")) exceptionCellPadding[key] = exceptionCellCss[key]!;
          }
          this.context(
            htmlCell,
            "cell",
            {
              "padding-left": "0pt",
              "padding-right": "0pt",
              ...inner,
              ...exceptionCellCss,
              ...style.cell,
              ...conditional.cell,
              ...rowCell,
              ...tableCellMargins,
              ...exceptionCellPadding,
            },
            tableInfo,
          );
          const previousTable = this.activeTable,
            previousAvailable = this.tableAvailable;
          this.tableAvailable = grid.slice(column, column + span).reduce((a, b) => a + b, 0);
          this.activeTable = tableInfo;
          htmlCell.children.push(
            ...this.blocks(
              this.compat(cell).filter((item) => !(item.uri === W && item.name === "tcPr")),
              {
                p: { ...style.p, ...conditional.p },
                r: { ...style.r, ...conditional.r },
                runClasses: this.styles.runClass(styleId),
              },
            ),
          );
          this.activeTable = previousTable;
          this.tableAvailable = previousAvailable;
          if (textDirection) htmlCell.attrs["data-word-text-direction"] = textDirection;
          readWordFormatRevision(this.word, props, htmlCell, "cell", this.styles);
          for (const [kind, name] of [
            ["cellInsert", "cellIns"],
            ["cellDelete", "cellDel"],
          ] as const) {
            const marker = child(props, name);
            if (marker) {
              check(marker, []);
              const id = attr(marker, "id");
              if (id === undefined) fail(marker, "A cell revision requires an identity.");
              this.word.revisions.push({
                nodeId: this.id(htmlCell),
                sourceId: id,
                revisionId: this.id(htmlCell) + "-" + kind,
                kind,
                ...(attr(marker, "author") !== undefined
                  ? { author: attr(marker, "author")! }
                  : {}),
                ...(attr(marker, "date") !== undefined ? { date: attr(marker, "date")! } : {}),
              });
            }
          }
          this.native?.bind(cell, htmlCell.attrs);
          htmlRow.children.push(htmlCell);
          if (merge) next.set(column, { nodeId: this.id(htmlCell), span, css: cellCss,
            textDirection, rowspan: 1, ...(!streamedGrid ? { cell: htmlCell } : {}) });
        }
        column += span;
      }
      if (column < grid.length) htmlRow.children.push(gap("after", column, grid.length - column));
      previous = next;
      rowIndex++;
      return htmlRow;
    };
    const finish = () => {
      if (!streamedGrid) {
        const rows = elements(source, "tr");
        const gridChange = child(gridSource, "tblGridChange");
        if (gridChange) {
          check(gridChange, ["tblGrid"]);
          const before = child(gridChange, "tblGrid"),
            id = attr(gridChange, "id");
          if (!before || id === undefined)
            fail(gridChange, "A table grid revision requires its original grid and identity.");
          check(before, ["gridCol"]);
          const previous = elements(before, "gridCol").map((column) =>
            measurePoints(attr(column, "w"), column, 20, 0),
          );
          if (!previous.length || previous.some((width) => width <= 0))
            unsupported(gridChange, "An inferred original grid remains native.");
          const revision: WordMetadata["revisions"][number] = {
            nodeId: this.id(table),
            revisionId: this.id(table) + "-format-grid",
            sourceId: id,
            kind: "format",
            property: "tableGrid",
            before: { grid: previous },
            ...(attr(gridChange, "author") !== undefined
              ? { author: attr(gridChange, "author")! }
              : {}),
            ...(attr(gridChange, "date") !== undefined ? { date: attr(gridChange, "date")! } : {}),
          };
          this.word.revisions.push(revision);
          if (previous.length !== grid.length)
            bindWordGridInsertion(this.word, table, revision, gridChange, this.opc.limits.maxNodes);
        }
        const currentSpans = new Map(
          table.children.flatMap((row) =>
            typeof row === "string"
              ? []
              : row.children.flatMap((cell) =>
                  typeof cell === "string"
                    ? []
                    : [[cell.attrs["data-node-id"]!, Number(cell.attrs.colspan ?? 1)] as const],
                ),
          ),
        );
        for (const revision of this.word.revisions)
          if (
            currentSpans.has(revision.nodeId) &&
            revision.property === "cell" &&
            revision.before?.attributes &&
            "colspan" in revision.before.attributes &&
            !revision.groupId &&
            currentSpans.get(revision.nodeId) !== Number(revision.before.attributes.colspan ?? 1)
          )
            unsupported(
              source,
              "A horizontal merge history without a complete native grid inverse remains native.",
            );
        const currentRows = new Map(
          table.children.flatMap((row, index) =>
            typeof row === "string"
              ? []
              : [[row.attrs["data-node-id"]!, child(rows[index], "trPr")] as const],
          ),
        );
        for (const revision of this.word.revisions)
          if (
            currentRows.has(revision.nodeId) &&
            revision.property === "row" &&
            revision.before?.rowOmissions &&
            !revision.groupId
          ) {
            const properties = currentRows.get(revision.nodeId);
            if (
              (["before", "after"] as const).some(
                (side) =>
                  revision.before!.rowOmissions![side] !== readWordRowGapCount(properties, side),
              )
            )
              unsupported(
                source,
                "A row omission history without a complete native grid inverse remains native.",
              );
          }
      }
      readWordFormatRevision(this.word, properties, table, "table", this.styles);
      this.native?.bind(source, table.attrs);
      return table;
    };
    return { table, append, finish };
  }
}

export function documentMain(opc: OpcPackage, options: DocxImportOptions, directTree: boolean): string {
  if (!options || typeof options.documentId !== "string" || !options.documentId)
    throw new DocumentError("InvalidDocument", "DOCX import requires a document identity supplied by its host.");
  const main = opc.related("", "officeDocument");
  if (
    !main ||
    opc.contentType(main) !==
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
  )
    throw new DocumentError("UnsupportedFormat", "The input is not a supported DOCX document.");
  if (
    options.unsupportedContent !== undefined &&
    !["preserve", "reject"].includes(options.unsupportedContent)
  )
    throw new DocumentError("InvalidDocument", "Unknown DOCX unsupported-content policy.");
  if (directTree && options.kind !== undefined && options.kind !== "document")
      throw new DocumentError("UnsupportedFormat", "Document kind does not match the expected format.");
  return main;
}

export async function importDocxStream(opc: OpcPackage, main: string, part: DeferredZipPart,
  options: DocxImportOptions & WordChunkModelOptions, control: ImportControl): Promise<{
    manifest: import("@doffi/core").ChunkManifest;
    styles: import("@doffi/core").WordStyles;
    report: DocxImportReport;
    files: DocumentPackage;
    scratch: WordImportScratch;
  }> {
  const native = options.unsupportedContent === "reject" ? undefined : new DocxNativeImport(opc, main);
  const view = native?.initialize() ?? opc;
  const state: { scan?: Awaited<ReturnType<typeof scanDocument>> } = {};
  for (;;) {
    native?.beginAttempt();
    try {
      const importer = new Importer(view, main, options.documentId, native);
      return await importer.stream(part, options, control, state);
    } catch (error) {
      if (!native?.recover(error)) throw error;
    }
  }
}

/** Internal native boundary. Chunk consumers can use this validated model directly. */
export function importDocxModel(
  bytes: Uint8Array,
  options: DocxImportOptions,
  directTree = false,
  opened?: OpcPackage,
): { model: ContentDocumentModel; report: DocxImportReport } {
  if (!options || typeof options.documentId !== "string" || !options.documentId)
    throw new DocumentError(
      "InvalidDocument",
      "DOCX import requires a document identity supplied by its host.",
    );
  const opc = opened ?? openOpc(bytes, options);
  const main = documentMain(opc, options, directTree);
  try {
    if (options.unsupportedContent === "reject")
      return new Importer(opc, main, options.documentId).import(directTree);
    const attempt = (source: OpcPackage, local: boolean) => {
      const native = new DocxNativeImport(source, main, local), view = native.initialize();
      for (;;) {
        native.beginAttempt();
        try {
          return new Importer(view, main, options.documentId, native).import(directTree);
        } catch (error) {
          if (!native.recover(error)) throw error;
        }
      }
    };
    try {
      return attempt(opc, true);
    } catch (error) {
      if (!(error instanceof RestartWordImport)) throw error;
      // Fresh XML cache, same bounded ZIP bytes. Only cross-block dependencies
      // can enter the original whole-document recovery loop.
      return attempt(openOpcFiles(opc.files, options), false);
    }
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    throw new DocumentError(
      "InvalidDocument",
      "The DOCX document could not be mapped to the supported document model.",
    );
  }
}

/** Import authorized DOCX bytes to the one persistent HTML document source. */
export function importDocx(bytes: Uint8Array, options: DocxImportOptions): DocumentPackage {
  return importDocxModel(bytes, options).model.serialize();
}

export interface DocxImportReport {
  readonly documentId: string;
  readonly preserved: readonly {
    readonly nativeId: string;
    readonly nodeId?: string;
    readonly kind: "inline" | "block" | "property";
    readonly label: string;
  }[];
}
export interface DocxImportResult {
  readonly files: DocumentPackage;
  readonly report: DocxImportReport;
}
/** Same importer, with a bounded capability report derived from the saved source. */
export function importDocxWithReport(
  bytes: Uint8Array,
  options: DocxImportOptions,
): DocxImportResult {
  const { model, report } = importDocxModel(bytes, options);
  return Object.freeze({ files: model.serialize(), report });
}
