import type { FontResolution } from "./contracts.js";

export function createPreviewIframe(hostDocument: Document, title: string): HTMLIFrameElement {
  const iframe = hostDocument.createElement("iframe");
  iframe.title = title;
  iframe.setAttribute("sandbox", "allow-same-origin allow-scripts");
  iframe.style.cssText = "width:100%;height:480px;border:0;display:block";
  return iframe;
}

/** Decode any incomplete images in a preview document. Returns true if any
 * image actually decoded asynchronously (meaning geometry may have changed). */
export async function waitForPreviewImages(document: Document): Promise<boolean> {
  const pending = [...document.images].filter((image) => !image.complete || !image.naturalWidth);
  if (!pending.length) return false;
  await Promise.all(pending.map((image) => image.decode()));
  return true;
}

export function formatFontDiagnosticsNote(
  fonts: readonly FontResolution[],
  includeGlyphPreview: boolean,
): string | undefined {
  const substitutions = fonts.filter((item) => item.substituted);
  const missing = [...new Set(fonts.flatMap((item) => [...item.missingCharacters]))];
  const incomplete = fonts.some((item) => !item.glyphAuditComplete);
  if (!substitutions.length && !missing.length && !incomplete) return undefined;
  return (
    (substitutions.length
      ? "字体替代：" +
        substitutions.map((item) => item.requestedFamily + " → " + item.selectedFamily).join("；") +
        "。"
      : "") +
    (missing.length
      ? "缺少字形：" +
        missing
          .map((character) =>
            includeGlyphPreview
              ? "U+" + character.codePointAt(0)!.toString(16).toUpperCase() + "（" + character + "）"
              : "U+" + character.codePointAt(0)!.toString(16).toUpperCase(),
          )
          .join("、") +
        "。"
      : "") +
    (incomplete ? "部分字形未核验。" : "") +
    (includeGlyphPreview && substitutions.length ? "断行和版式可能与原字体不同。" : "")
  );
}
