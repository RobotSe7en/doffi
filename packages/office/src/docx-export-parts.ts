import type { DeepReadonly } from "@doffi/core";
import type { ContentDocumentSnapshot } from "@doffi/core/internal";
import { wordCompatibilityNames, wordCompatibilityUri } from "./ooxml/word-compatibility.js";
import { writeWordTypography } from "./ooxml/word-typography.js";
import { contentType } from "./export/opc.js";
import type { OutputOpc } from "./export/opc.js";
import { unsupported } from "./export/properties.js";
import { nativeInteger } from "./export/values.js";
import { declaration, empty, escapeXml, namespaces, orderedProperties, value } from "./export/xml.js";

const DEFAULT_THEME_COLORS: Readonly<Record<string, string>> = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "44546A",
  lt2: "E7E6E6",
  accent1: "4472C4",
  accent2: "ED7D31",
  accent3: "A5A5A5",
  accent4: "FFC000",
  accent5: "5B9BD5",
  accent6: "70AD47",
  hlink: "0563C1",
  folHlink: "954F72",
};

const THEME_COLOR_ORDER = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

export function writeDocxTheme(opc: OutputOpc, snapshot: DeepReadonly<ContentDocumentSnapshot>): void {
  const word = snapshot.metadata.word;
  const theme = word?.theme;
  if (!theme) return;
  if (word?.nativeContent?.relationships.some((rel) => rel.root && rel.type.endsWith("/theme"))) {
    return;
  }
  const colors = { ...DEFAULT_THEME_COLORS, ...(theme.colors ?? {}) };
  const clrXml = THEME_COLOR_ORDER.map(
    (role) => `<a:${role}><a:srgbClr val="${(colors[role] ?? DEFAULT_THEME_COLORS[role]!).toUpperCase()}"/></a:${role}>`,
  ).join("");
  const majorLatin = escapeXml(theme.majorLatin ?? "Calibri Light");
  const minorLatin = escapeXml(theme.minorLatin ?? "Calibri");
  const majorEa = escapeXml(theme.majorEastAsia ?? "等线 Light");
  const minorEa = escapeXml(theme.minorEastAsia ?? "等线");
  const out = opc.part(
    "word/theme/theme1.xml",
    "application/vnd.openxmlformats-officedocument.theme+xml",
  );
  out.add(
    declaration +
      `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXml(theme.name ?? "Office 主题")}">` +
      `<a:themeElements>` +
      `<a:clrScheme name="${escapeXml(theme.colorSchemeName ?? "Office")}">${clrXml}</a:clrScheme>` +
      `<a:fontScheme name="${escapeXml(theme.fontSchemeName ?? "Office")}">` +
      `<a:majorFont><a:latin typeface="${majorLatin}"/><a:ea typeface="${majorEa}"/><a:cs typeface=""/>` +
      `<a:font script="Hans" typeface="${majorEa}"/></a:majorFont>` +
      `<a:minorFont><a:latin typeface="${minorLatin}"/><a:ea typeface="${minorEa}"/><a:cs typeface=""/>` +
      `<a:font script="Hans" typeface="${minorEa}"/></a:minorFont>` +
      `</a:fontScheme>` +
      `<a:fmtScheme name="Office">` +
      `<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
      `<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
      `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
      `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>` +
      `</a:fmtScheme>` +
      `</a:themeElements></a:theme>`,
  );
  out.finish();
  opc.relate("word/document.xml", "theme", "theme/theme1.xml");
}

export function writeDocxSettings(
  opc: OutputOpc,
  snapshot: DeepReadonly<ContentDocumentSnapshot>,
  noteSettings: (kind: "footnote" | "endnote") => string,
  chunkIntervals?: ReadonlySet<number>,
): void {
  const out = opc.part("word/settings.xml", contentType("settings"));
  const tabs = snapshot.metadata.word?.tabs ?? [];
  const intervals = new Set(tabs.map((tab) => tab.defaultInterval));
  if (chunkIntervals) for (const interval of chunkIntervals) intervals.add(interval);
  const word = snapshot.metadata.word;
  const compatibility =
    wordCompatibilityNames
      .filter((name) => word?.[name] !== undefined)
      .map((name) => value(name, word![name] ? 1 : 0))
      .join("") +
    (word?.compatibilityMode === undefined
      ? ""
      : `<w:compatSetting w:name="compatibilityMode" w:uri="${wordCompatibilityUri}" w:val="${word.compatibilityMode}"/>`);
  if (intervals.size > 1) unsupported("DOCX has one document-wide default tab interval.");
  const sections = snapshot.metadata.sections ?? [];
  const hasTopGutter = sections.some((section) => section.gutterPosition === "top" && section.gutter);
  const hasSideGutter = sections.some((section) => section.gutterPosition !== "top" && section.gutter);
  if (hasTopGutter && hasSideGutter) {
    unsupported(
      "DOCX gutterAtTop is document-wide; nonzero top and side gutters cannot be mixed.",
    );
  }
  const attachedTemplateXml = word?.template?.target
    ? empty("w:attachedTemplate", {
        "r:id": opc.relate("word/settings.xml", "attachedTemplate", word.template.target, true),
      })
    : "";
  out.add(
    declaration +
      "<w:settings" +
      namespaces +
      ">" +
      orderedProperties(
        "settings",
        (word?.pageBackground?.color ? value("displayBackgroundShape", 1) : "") +
          (word?.protection && word.protection.edit !== "none"
            ? empty("w:documentProtection", {
                "w:edit": word.protection.edit,
                "w:enforcement": word.protection.enforcement ? 1 : 0,
              })
            : "") +
          attachedTemplateXml +
          (word?.template?.linkStyles ? value("linkStyles", 1) : "") +
          value("bordersDoNotSurroundHeader", word?.bordersDoNotSurroundHeader ? 1 : 0) +
          value("bordersDoNotSurroundFooter", word?.bordersDoNotSurroundFooter ? 1 : 0) +
          value("mirrorMargins", word?.mirrorMargins ? 1 : 0) +
          value("evenAndOddHeaders", word?.evenAndOddHeaders ? 1 : 0) +
          value("defaultTabStop", nativeInteger(intervals.values().next().value ?? 36, 20, 1)) +
          value("autoHyphenation", word?.automaticHyphenation ? 1 : 0) +
          value("trackRevisions", word?.trackChanges ? 1 : 0) +
          value("gutterAtTop", hasTopGutter ? 1 : 0) +
          value("updateFields", 0) +
          writeWordTypography(word?.typography) +
          noteSettings("footnote") +
          noteSettings("endnote") +
          (compatibility ? "<w:compat>" + compatibility + "</w:compat>" : ""),
      ) +
      "</w:settings>",
  );
  out.finish();
  opc.relate("word/document.xml", "settings", "settings.xml");
}

export function writeDocxPackageProperties(
  opc: OutputOpc,
  snapshot: DeepReadonly<ContentDocumentSnapshot>,
): void {
  const core = opc.part(
    "docProps/core.xml",
    "application/vnd.openxmlformats-package.core-properties+xml",
  );
  const props = snapshot.metadata.word?.properties;
  core.add(
    declaration +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>' +
      escapeXml(snapshot.metadata.title ?? "") +
      "</dc:title>" +
      (props?.subject ? "<dc:subject>" + escapeXml(props.subject) + "</dc:subject>" : "") +
      (props?.creator ? "<dc:creator>" + escapeXml(props.creator) + "</dc:creator>" : "") +
      (props?.keywords ? "<cp:keywords>" + escapeXml(props.keywords) + "</cp:keywords>" : "") +
      (props?.description
        ? "<dc:description>" + escapeXml(props.description) + "</dc:description>"
        : "") +
      (props?.category ? "<cp:category>" + escapeXml(props.category) + "</cp:category>" : "") +
      "</cp:coreProperties>",
  );
  core.finish();
  const templateName = snapshot.metadata.word?.template?.name;
  if (templateName) {
    const app = opc.part(
      "docProps/app.xml",
      "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    );
    app.add(
      declaration +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Template>' +
        escapeXml(templateName) +
        "</Template><Application>doffi</Application></Properties>",
    );
    app.finish();
    opc.relate("", "extended-properties", "docProps/app.xml");
  }
  opc.relate("", "officeDocument", "word/document.xml");
  opc.relate(
    "",
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
    "docProps/core.xml",
  );
}
