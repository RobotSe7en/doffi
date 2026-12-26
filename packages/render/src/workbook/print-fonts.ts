import type { FontResolution } from "../contracts.js";

/** Merge repeated page and measurement diagnostics without serializing the
 * missing-glyph arrays. Preserve first-seen report order. */
export class WorkbookPrintFonts {
  private readonly families = new Map<string, FontResolution[]>();
  private readonly entries = new Set<FontResolution>();
  get size(): number { return this.entries.size; }
  values(): IterableIterator<FontResolution> { return this.entries.values(); }
  find(font: FontResolution): FontResolution | undefined {
    return this.families.get(font.requestedFamily)?.find(item => item === font ||
      item.selectedFamily === font.selectedFamily && item.substituted === font.substituted &&
      item.glyphAuditComplete === font.glyphAuditComplete && item.missingCharacters.length === font.missingCharacters.length &&
      item.missingCharacters.every((character, index) => character === font.missingCharacters[index]));
  }
  add(font: FontResolution): void {
    if (this.find(font)) return;
    const family = this.families.get(font.requestedFamily);
    if (family) family.push(font);
    else this.families.set(font.requestedFamily, [font]);
    this.entries.add(font);
  }
}
