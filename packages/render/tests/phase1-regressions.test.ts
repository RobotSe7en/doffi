import { describe, expect, test } from "vitest";
import { collectDocumentFontNames } from "../src/fonts.js";
import { SourceProjection } from "../src/projection.js";

describe("Render Phase 1 regressions", () => {
  test("collectDocumentFontNames unwraps nested var(..., inherit) without emitting inherit)) or inherit)))", () => {
    const names = collectDocumentFontNames({
      styles: [
        {
          css:
            '.p{--word-font-eastAsia:"Noto Sans CJK SC";--word-font-ascii:inherit;--word-font-hAnsi:inherit}' +
            '[data-word-script="eastAsia"]{font-family:var(--word-font-eastAsia,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}' +
            '.fb{font-family:var(--missing, var(--also-missing, "Times New Roman", serif))}' +
            '.only-var{font-family:var(--unbound)}',
        },
      ],
      html: '<p data-node-id="n1" style="margin-top:6pt;line-height:1.5"><span style="font-family:&quot;SimSun&quot;,sans-serif">字</span></p>',
    });

    expect(names.has("inherit")).toBe(false);
    expect(names.has("inherit)")).toBe(false);
    expect(names.has("inherit))")).toBe(false);
    expect(names.has("inherit)))")).toBe(false);
    expect(names.has("noto sans cjk sc")).toBe(true);
    expect(names.has("times new roman")).toBe(true);
    expect(names.has("simsun")).toBe(true);
    expect(names.has("serif")).toBe(false);
    expect(names.has("sans-serif")).toBe(false);
  });

  test("SourceProjection creates cloned output elements in an inert staging document", () => {
    const importedByLive: string[] = [];
    const importedByInert: string[] = [];

    const makeFakeImg = (doc: { kind: string }, src: string) => {
      const attrs = new Map<string, string>([
        ["data-node-id", "img-1"],
        ["src", src],
      ]);
      const attrArray = () =>
        [...attrs.entries()].map(([name, value]) => ({ name, value }));
      const styleMap = new Map<string, string>();
      const el = {
        nodeType: 1,
        tagName: "IMG",
        localName: "img",
        ownerDocument: doc,
        dataset: { nodeId: "img-1" },
        children: [] as unknown[],
        childNodes: [] as unknown[],
        get attributes() {
          return attrArray();
        },
        style: {
          length: 0,
          getPropertyValue: (k: string) => styleMap.get(k) ?? "",
          getPropertyPriority: () => "",
          setProperty: (k: string, v: string) => {
            styleMap.set(k, v);
          },
          removeProperty: (k: string) => {
            styleMap.delete(k);
          },
          [Symbol.iterator]: function* () {
            yield* styleMap.keys();
          },
        },
        classList: { contains: () => false },
        hasAttribute: (name: string) => attrs.has(name),
        getAttribute: (name: string) => attrs.get(name) ?? null,
        setAttribute: (name: string, value: string) => {
          attrs.set(name, value);
        },
        removeAttribute: (name: string) => {
          attrs.delete(name);
        },
        querySelectorAll: () => [],
        append: () => {},
        cloneNode(deep?: boolean) {
          return makeFakeImg(doc, attrs.get("src") ?? (deep ? "" : ""));
        },
      };
      return el;
    };

    const inertDoc = {
      kind: "inert",
      createDocumentFragment: () => ({ nodeType: 11, childNodes: [], append: () => {} }),
      createTextNode: (text: string) => ({ nodeType: 3, textContent: text }),
      importNode(node: { getAttribute(n: string): string | null }, _deep?: boolean) {
        importedByInert.push(node.getAttribute("src") ?? "");
        return makeFakeImg(inertDoc, node.getAttribute("src") ?? "");
      },
    };
    const liveDoc = {
      kind: "live",
      implementation: {
        createHTMLDocument: () => inertDoc,
      },
      createDocumentFragment: () => ({ nodeType: 11, childNodes: [], append: () => {} }),
      createTextNode: (text: string) => ({ nodeType: 3, textContent: text }),
      importNode(node: { getAttribute(n: string): string | null }) {
        importedByLive.push(node.getAttribute("src") ?? "");
        return makeFakeImg(liveDoc, node.getAttribute("src") ?? "");
      },
    };

    const sourceImg = makeFakeImg(inertDoc, "assets/image-1.png") as unknown as HTMLElement;
    const liveImg = makeFakeImg(liveDoc, "blob:http://localhost/123") as unknown as HTMLElement;

    const projection = new SourceProjection();
    projection.capture(liveImg, sourceImg);
    const serialized = projection.serialize(liveImg) as unknown as {
      ownerDocument: { kind: string };
      getAttribute(n: string): string | null;
    };

    expect(serialized.ownerDocument.kind).toBe("inert");
    expect(serialized.getAttribute("src")).toBe("assets/image-1.png");
    expect(importedByLive).toEqual([]);
    expect(importedByInert.length).toBeGreaterThanOrEqual(2);
  });
});
