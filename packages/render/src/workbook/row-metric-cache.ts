import type { WorkbookDisplayFormat, WorkbookNumberFormatter } from "@doffi/core";
import type { WorkbookCellTextInput } from "./cell-text-layout.js";
import { workbookTextAlignment } from "./text-alignment.js";
export interface WorkbookRowTypography {
  readonly eligible: boolean;
  readonly measurements: Map<number, Map<string, object>>;
}

/** Identities belong to one pass and its settled fonts. General selectors
 * get independent measurements, even when two TDs share a class name. */
export class WorkbookRowMetrics {
  private readonly styles = new Map<string, Map<string, WorkbookRowTypography>>();
  private stylesCount = 0;
  private entries = 0;
  private units = 0;
  constructor(private readonly simpleClasses: boolean) {}

  font(input: WorkbookCellTextInput): WorkbookRowTypography {
    const element = input.source.element, { cssClass } = input.source.format, inline = element.style.cssText;
    let group = this.styles.get(cssClass);
    const known = group?.get(inline);
    if (known) return known;
    const style = element.ownerDocument.defaultView!.getComputedStyle(element);
    const alignment = workbookTextAlignment(style, input.value?.type ?? "blank", "ltr");
    const result = { eligible: !alignment.wrap && !alignment.rotationDegrees && !alignment.stacked && !alignment.shrink,
      measurements: new Map<number, Map<string, object>>() };
    if (this.simpleClasses && this.stylesCount < 1024 && cssClass.length + inline.length <= 4096) {
      if (!group) this.styles.set(cssClass, group = new Map());
      group.set(inline, result);
      this.stylesCount++;
    }
    return result;
  }

  key(input: WorkbookCellTextInput, formatter: WorkbookNumberFormatter, formats: ReadonlyMap<string, WorkbookDisplayFormat>): object | undefined {
    if (!this.simpleClasses || !input.value || input.value.type === "blank" || input.source.element.children.length) return;
    const font = this.font(input);
    if (!font.eligible) return;
    const text = displayText(input.value, input.source.format.numberFormatId, formatter, formats);
    if (/[\u0000-\u001f]/.test(text)) return;
    const width = input.value.type === "number" ? input.widthPt : 0;
    let texts = font.measurements.get(width);
    const previous = texts?.get(text);
    if (previous) return previous;
    if (this.entries >= 4096 || this.units + text.length > 4 * 1024 * 1024) return;
    if (!texts) font.measurements.set(width, texts = new Map());
    const key = {};
    texts.set(text, key);
    this.entries++;
    this.units += text.length;
    return key;
  }
}

function displayText(value: Exclude<NonNullable<WorkbookCellTextInput["value"]>, { type: "blank" }>, formatId: string | undefined,
  formatter: WorkbookNumberFormatter, formats: ReadonlyMap<string, WorkbookDisplayFormat>): string {
  let text: string;
  if (value.type === "number" || value.type === "text") {
    const display = formatter.format(value.value, formatId ? formats.get(formatId) : undefined);
    text = display.kind === "parts" ? display.parts.map(part => part.kind === "text" ? part.text : part.character).join("") : "#";
  } else text = value.type === "boolean" ? value.value ? "TRUE" : "FALSE" : value.value;
  return text;
}
