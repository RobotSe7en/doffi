import { describe, expect, it } from "vitest";
import { nextPresentationV3FontScale, growPresentationV3TextBox } from "../src/presentation-v3/text-layout.js";
describe("presentation v3 bounded native text fitting", () => {
  it("shrinks overflowing text by both width and height and retains native fontScale as the ceiling", () => {
    expect(nextPresentationV3FontScale(.8, { contentWidth: 200, availableWidth: 100, contentHeight: 400, availableHeight: 100 })).toBe(.4);
    expect(nextPresentationV3FontScale(.01, { contentWidth: 10000, availableWidth: 1, contentHeight: 1, availableHeight: 1 })).toBe(.01);
  });
  it("grows only overflowing shape dimensions in point geometry", () => {
    expect(growPresentationV3TextBox(100, 50, { contentWidth: 150, availableWidth: 100, contentHeight: 120, availableHeight: 80 })).toEqual({ width: 137.5, height: 80 });
    expect(growPresentationV3TextBox(100, 50, { contentWidth: 90, availableWidth: 100, contentHeight: 70, availableHeight: 80 })).toEqual({ width: 100, height: 50 });
  });
});
