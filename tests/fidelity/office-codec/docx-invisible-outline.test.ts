import { expect, it } from "vitest";
import { lineXml } from "../../../packages/office/src/export/drawing-paint.js";

it("does not introduce a pen inset for a transparent outline with no width", () => {
  const invisible = { "--office-line-kind": "none" };
  expect(lineXml(invisible)).not.toMatch(/<a:ln [^>]*\bw=/);
  expect(lineXml({ ...invisible, "--office-line-width": "0.75pt" })).toContain('w="9525"');
  expect(lineXml({ "--office-line-kind": "solid" })).toContain('w="9525"');
});
