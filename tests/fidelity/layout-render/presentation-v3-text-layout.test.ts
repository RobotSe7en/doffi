import { presentationSystemOutline } from "../../../packages/render/src/presentation/typography.js";
import { describe, expect, it } from "vitest";
import { nextPresentationV3FontScale, growPresentationV3TextBox, songAdvanceAdjustment } from "../../../packages/render/src/presentation/stage/text-layout.js";
describe("presentation v3 bounded native text fitting", () => {
  it("reserves synthetic outlines for single-weight Mac CJK faces without a registered replacement", () => {
    for (const face of ["仿宋", "simhei", "kaiti", "新宋体"]) {
      expect(presentationSystemOutline(face, false, true)).toBe(true);
      expect(presentationSystemOutline(face, true, true)).toBe(false);
      expect(presentationSystemOutline(face, false, false)).toBe(false);
    }
    for (const face of ["microsoft yahei", "dengxian", "等线", "arial"])
      expect(presentationSystemOutline(face, false, true)).toBe(false);
  });
  it("shrinks overflowing text by both width and height and retains native fontScale as the ceiling", () => {
    expect(nextPresentationV3FontScale(.8, { contentWidth: 200, availableWidth: 100, contentHeight: 400, availableHeight: 100 })).toBe(.4);
    expect(nextPresentationV3FontScale(.01, { contentWidth: 10000, availableWidth: 1, contentHeight: 1, availableHeight: 1 })).toBe(.01);
  });
  it("uses eighth-point Song advances for wrapping at the right edge of a text box", () => {
    const advance = (pt: number) => pt + songAdvanceAdjustment(pt * 4 / 3) * .75;
    expect(advance(7.2)).toBeCloseTo(7.25);
    expect(advance(7.4)).toBeCloseTo(7.375);
    expect(advance(10)).toBe(10);
    expect(Math.floor(136.8 / advance(7.2))).toBe(18);
  });
  it("grows only overflowing shape dimensions in point geometry", () => {
    expect(growPresentationV3TextBox(100, 50, { contentWidth: 150, availableWidth: 100, contentHeight: 120, availableHeight: 80 })).toEqual({ width: 137.5, height: 80 });
    expect(growPresentationV3TextBox(100, 50, { contentWidth: 90, availableWidth: 100, contentHeight: 70, availableHeight: 80 })).toEqual({ width: 100, height: 50 });
  });
});
