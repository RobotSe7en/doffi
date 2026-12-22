import { describe, expect, it } from "vitest";
import { describeWorkbookNativeIcon, selectWorkbookNativeIcon, workbookNativeBarGeometry, workbookNativeIconCount } from "../../../packages/render/src/workbook/canvas/native-visual-rules.js";
import type { WorkbookCanvasNativeIconSet, WorkbookCanvasNativeVisualRule } from "../../../packages/render/src/workbook/canvas/native-visual-rules.js";
import { WorkbookCanvasCellPainter } from "../../../packages/render/src/workbook/canvas/cell-painter.js";

const base = { ruleId: "native", sheetId: "s1", ranges: [], origin: { row: 0, column: 0 }, priority: 1, showValue: true, stopIfTrue: false, dialect: "legacy" as const };
const bar: Extract<WorkbookCanvasNativeVisualRule, { kind: "dataBar" }> = { ...base, kind: "dataBar", minimum: 0, maximum: 100, minLength: 10, maxLength: 90, fillClass: "positive", gradient: true, border: false, direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true };
const icons: Extract<WorkbookCanvasNativeVisualRule, { kind: "iconSet" }> = { ...base, kind: "iconSet", iconSet: "3Arrows", cuts: [{ value: 30, gte: true }, { value: 60, gte: false }], icons: [{ set: "3Arrows", index: 0 }, { set: "3Arrows", index: 1 }, { set: "3Arrows", index: 2 }] };
const allSets: readonly WorkbookCanvasNativeIconSet[] = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes", "NoIcons"];

describe("Workbook v3 native visual projections", () => {
  it("represents all 17 standard and four extension icon families with their distinct native identities", () => {
    expect(allSets).toHaveLength(21);
    for (const set of allSets) {
      const count = workbookNativeIconCount(set); expect(count).toBe(set === "NoIcons" ? 0 : Number(set[0]));
      for (let index = 0; index < Math.max(1, count); index++) expect(describeWorkbookNativeIcon({ set, index }).kind).not.toBe(set === "NoIcons" ? "arrow" : "none");
      expect(() => describeWorkbookNativeIcon({ set, index: Math.max(1, count) })).toThrow();
    }
    expect(() => workbookNativeIconCount("unknown")).toThrow();
    expect([0, 1, 2].map(index => describeWorkbookNativeIcon({ set: "3Arrows", index }).angle)).toEqual([180, 90, 0]);
    expect([0, 1, 2, 3].map(index => describeWorkbookNativeIcon({ set: "4Arrows", index }).angle)).toEqual([180, 135, 45, 0]);
    expect(describeWorkbookNativeIcon({ set: "3TrafficLights2", index: 1 })).toMatchObject({ kind: "circle", housed: true });
    expect([0, 1, 2].map(index => describeWorkbookNativeIcon({ set: "3Signs", index }).kind)).toEqual(["diamond", "triangle", "circle"]);
    expect([0, 1, 2].map(index => describeWorkbookNativeIcon({ set: "3Symbols2", index }).kind)).toEqual(["cross", "exclamation", "check"]);
    expect([0, 1, 2, 3].map(index => describeWorkbookNativeIcon({ set: "4Rating", index }).filled)).toEqual([1, 2, 3, 4]);
    expect([0, 1, 2, 3, 4].map(index => describeWorkbookNativeIcon({ set: "5Rating", index }).filled)).toEqual([0, 1, 2, 3, 4]);
    expect(describeWorkbookNativeIcon({ set: "3Stars", index: 1 })).toMatchObject({ kind: "star", filled: .5 });
    expect(describeWorkbookNativeIcon({ set: "3Triangles", index: 1 }).kind).toBe("dash");
    expect(describeWorkbookNativeIcon({ set: "5Boxes", index: 4 })).toMatchObject({ kind: "boxes", filled: 4 });
    expect(describeWorkbookNativeIcon({ set: "NoIcons", index: 0 }).kind).toBe("none");
  });
  it("uses N−1 resolved cuts, exact gte equality and already-resolved reverse/custom icon assignments", () => {
    expect([29, 30, 60, 61].map(value => selectWorkbookNativeIcon(icons, value).index)).toEqual([0, 1, 1, 2]);
    const reverse = { ...icons, icons: [...icons.icons].reverse() };
    expect([29, 30, 61].map(value => selectWorkbookNativeIcon(reverse, value).index)).toEqual([2, 1, 0]);
    const custom = { ...icons, icons: [{ set: "3Flags", index: 2 }, { set: "NoIcons", index: 0 }, { set: "5Boxes", index: 4 }] as const };
    expect(selectWorkbookNativeIcon(custom, 30)).toEqual({ set: "NoIcons", index: 0 });
    expect(selectWorkbookNativeIcon(custom, 61)).toEqual({ set: "5Boxes", index: 4 });
    expect(() => selectWorkbookNativeIcon({ ...icons, cuts: [] }, 0)).toThrow();
  });
  it("keeps legacy 10/90 lengths, clipping and RTL independent of signed x14 axes", () => {
    expect([-10, 0, 50, 100, 200].map(value => workbookNativeBarGeometry(value, bar).end)).toEqual([.1, .1, .5, .9, .9]);
    expect(workbookNativeBarGeometry(50, bar, true)).toEqual({ start: 1, end: .5, negative: false });
    const signed = { ...bar, dialect: "x14" as const, minimum: -100, maximum: 300, minLength: 0, maxLength: 100, axisPosition: "automatic" as const };
    expect(workbookNativeBarGeometry(-100, signed)).toEqual({ start: .25, end: 0, axis: .25, negative: true });
    expect(workbookNativeBarGeometry(300, signed)).toEqual({ start: .25, end: 1, axis: .25, negative: false });
    expect(workbookNativeBarGeometry(0, signed)).toEqual({ start: .25, end: .25, axis: .25, negative: false });
    expect(workbookNativeBarGeometry(-100, { ...signed, direction: "rightToLeft" })).toEqual({ start: .75, end: 1, axis: .75, negative: true });
    expect(workbookNativeBarGeometry(300, { ...signed, axisPosition: "middle", maxLength: 90 }).end).toBe(.95);
    expect(workbookNativeBarGeometry(-100, { ...signed, axisPosition: "none" })).toEqual({ start: 0, end: 0, negative: true });
    expect(workbookNativeBarGeometry(-100, { ...signed, maximum: -10 }).axis).toBeUndefined();
    expect(() => workbookNativeBarGeometry(0, { ...bar, maximum: 0 })).toThrow();
    expect(() => workbookNativeBarGeometry(Infinity, bar)).toThrow();
  });
  it("inherits native theme color variables through xlsx-theme for both cells and rule classes", () => {
    const painter = new WorkbookCanvasCellPainter({} as Document, { dateSystem: "1900", sheets: [], strings: [], styles: [{ cssClass: "cell" }], numberFormats: [] } as any, ".xlsx-theme{--office-theme-accent1:#123456}.cell{color:var(--office-theme-accent1)}.rule{--office-scale-color:var(--office-theme-accent1);--office-scale-tint:.5}");
    expect(painter.style(0).color).toBe("#123456"); expect(painter.classStyle("rule")).toMatchObject({ "--office-scale-color": "#123456", "--office-scale-tint": ".5" }); painter.dispose();
  });
});
