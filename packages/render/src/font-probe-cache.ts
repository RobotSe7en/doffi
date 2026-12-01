import { DocumentError } from "@doffi/core";

const FIELDS_PER_FACE = 12;

/** One renderer owner retains bounded local-font measurements. Font-set
 * identity/descriptors invalidate them; no document text or DOM is shared. */
export class FontProbeCache {
  private readonly entries = new Map<string, number | boolean>();
  private fonts: FontFaceSet | undefined;
  private context: CanvasRenderingContext2D | undefined;
  private snapshotFaces: FontFace[] = [];
  private snapshotFields: (string | undefined)[] = [];
  private hasSnapshot = false;
  private epoch = 0;
  private units = 0;
  constructor(
    private readonly maxEntries: number = 4096,
    private readonly maxUnits: number = 4 * 1024 * 1024,
  ) {
    if (![maxEntries, maxUnits].every((value) => Number.isSafeInteger(value) && value > 0))
      throw new DocumentError("InvalidOperation", "Font probes require positive finite cache budgets.");
  }
  watch(fonts: FontFaceSet): { readonly ready: boolean; readonly epoch: number } {
    const ready = fonts.status !== "loading";
    // fonts.ready can force source-table layout; this descriptor check does not.
    if (fonts !== this.fonts) this.context = undefined;
    let unchanged =
      this.hasSnapshot &&
      fonts === this.fonts &&
      ready &&
      fonts.size === this.snapshotFaces.length;
    if (unchanged) {
      let index = 0;
      for (const face of fonts) {
        if (face !== this.snapshotFaces[index]) {
          unchanged = false;
          break;
        }
        const base = index * FIELDS_PER_FACE;
        const f = this.snapshotFields;
        if (
          face.family !== f[base] ||
          face.style !== f[base + 1] ||
          face.weight !== f[base + 2] ||
          face.stretch !== f[base + 3] ||
          face.unicodeRange !== f[base + 4] ||
          face.featureSettings !== f[base + 5] ||
          face.variationSettings !== f[base + 6] ||
          face.ascentOverride !== f[base + 7] ||
          face.descentOverride !== f[base + 8] ||
          face.lineGapOverride !== f[base + 9] ||
          face.display !== f[base + 10] ||
          face.status !== f[base + 11]
        ) {
          unchanged = false;
          break;
        }
        index++;
      }
      if (index !== this.snapshotFaces.length) unchanged = false;
    }
    if (!unchanged) {
      const nextFaces: FontFace[] = [];
      const nextFields: (string | undefined)[] = [];
      for (const face of fonts) {
        nextFaces.push(face);
        nextFields.push(
          face.family,
          face.style,
          face.weight,
          face.stretch,
          face.unicodeRange,
          face.featureSettings,
          face.variationSettings,
          face.ascentOverride,
          face.descentOverride,
          face.lineGapOverride,
          face.display,
          face.status,
        );
      }
      this.snapshotFaces = nextFaces;
      this.snapshotFields = nextFields;
      this.hasSnapshot = true;
      this.entries.clear();
      this.units = 0;
      this.epoch++;
    }
    this.fonts = fonts;
    return { ready, epoch: this.epoch };
  }
  private read<Value extends number | boolean>(key: string, create: () => Value): Value {
    const known = this.entries.get(key);
    if (known !== undefined) {
      this.entries.delete(key);
      this.entries.set(key, known);
      return known as Value;
    }
    const value = create();
    if (key.length <= 4096 && key.length <= this.maxUnits) {
      while (
        this.entries.size &&
        (this.entries.size >= this.maxEntries || this.units + key.length > this.maxUnits)
      ) {
        const first = this.entries.keys().next().value!;
        this.entries.delete(first);
        this.units -= first.length;
      }
      this.entries.set(key, value);
      this.units += key.length;
    }
    return value;
  }
  available(family: string, create: () => boolean): boolean {
    return this.read("a:" + family, create);
  }
  glyph(key: string, create: () => number): number {
    return this.read("g:" + key, create);
  }
  missing(key: string, create: () => boolean): boolean {
    return this.read("m:" + key, create);
  }
  canvas(create: () => CanvasRenderingContext2D): CanvasRenderingContext2D {
    return (this.context ??= create());
  }
  clear(): void {
    this.entries.clear();
    this.units = 0;
    this.context = undefined;
    this.fonts = undefined;
    this.snapshotFaces = [];
    this.snapshotFields = [];
    this.hasSnapshot = false;
    this.epoch++;
  }
}
