import { expect, it } from "vitest";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { textBodyProperties } from "../../../packages/office/src/drawingml/text.js";
import { xml, A } from "../../../packages/office/src/ooxml/xml.js";
function body(attributes: string) {
  return xml(new TextEncoder().encode('<a:bodyPr xmlns:a="' + A + '" ' + attributes + '/>'), "body.xml", DEFAULT_DOCUMENT_READ_LIMITS, {nodes:0});
}
it("preserves DrawingML column measures and native writing modes only for presentation text", () => {
  const columns = body('numCol="3" spcCol="19050" vert="vert270"');
  expect(() => textBodyProperties(columns, true)).toThrow();
  expect(textBodyProperties(columns,false,true)).toMatchObject({
    text:{columns:3,columnSpacing:1.5,direction:"vertical270"},
    css:{"--office-text-direction":"vert270"}
  });
  expect(textBodyProperties(body(""),false,true).text).toEqual({});
  for (const attributes of ['rot="1"', 'numCol="0"', 'numCol="17"', 'spcCol="-1"', 'rtlCol="1"', 'vert="unknown"'])
    expect(() => textBodyProperties(body(attributes),false,true)).toThrow();
});
