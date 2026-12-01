import { expect, test } from "vitest";
import { strToU8 } from "fflate";
import { SaxesParser } from "saxes";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { EMPTY_XML_ATTRS, mergeXmlNamespaces, setXmlAttr, deleteXmlAttr, xml } from "../src/ooxml/xml.js";
import { serializeXml } from "../src/ooxml/serialize.js";
test("native namespace reuse remains bounded and preserves shadowed and default QName bindings", () => {
  let source =
      '<r:root xmlns:r="urn:root" xmlns:p="urn:first" xmlns:x="urn:types" xmlns="urn:default" x:type="Thing"><p:outer x:type="p:Type"/><p:inner xmlns:p="urn:second" x:type="p:Other"><p:leaf/></p:inner></r:root>',
    namespaceCount: number | undefined;
  for (let pass = 0; pass < 8; pass++) {
    source = serializeXml(
      xml(strToU8(source), "native.xml", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 }),
    );
    const count = source.match(/xmlns(?::[\w.-]+)?=/g)?.length ?? 0;
    if (namespaceCount !== undefined) expect(count).toBe(namespaceCount);
    namespaceCount = count;
    const parser = new SaxesParser({ xmlns: true }),
      values: string[] = [],
      scopes: Record<string, string>[] = [];
    parser.on("opentag", (tag) => {
      const scope = { ...scopes.at(-1), ...tag.ns };
      scopes.push(scope);
      const value = Object.values(tag.attributes).find(
        (attribute) => attribute.uri === "urn:types" && attribute.local === "type",
      )?.value;
      if (!value) return;
      const [prefix, name] = value.includes(":") ? value.split(":") : ["", value];
      values.push(scope[prefix!] + " " + name);
    });
    parser.on("closetag", () => {
      scopes.pop();
    });
    parser.write(source).close();
    expect(values).toEqual(["urn:default Thing", "urn:first Type", "urn:second Other"]);
  }
});

test("zero-copy XmlNode attributes and namespaces enforce copy-on-write safety", () => {
  const root = xml(
    strToU8('<root xmlns="urn:root"><a/><b/></root>'),
    "cow.xml",
    DEFAULT_DOCUMENT_READ_LIMITS,
    { nodes: 0 },
  );
  const a = root.content[0]!;
  const b = root.content[1]!;
  expect(typeof a !== "string" && typeof b !== "string").toBe(true);
  if (typeof a === "string" || typeof b === "string") return;

  expect(a.attrs).toBe(EMPTY_XML_ATTRS);
  expect(b.attrs).toBe(EMPTY_XML_ATTRS);
  expect(a.namespaces).toBe(root.namespaces);
  expect(b.namespaces).toBe(root.namespaces);

  setXmlAttr(a, " id", "42");
  expect(a.attrs).not.toBe(EMPTY_XML_ATTRS);
  expect(a.attrs.get(" id")).toBe("42");
  expect(b.attrs).toBe(EMPTY_XML_ATTRS);
  expect(b.attrs.size).toBe(0);
  expect(deleteXmlAttr(b, " id")).toBe(false);
  expect(deleteXmlAttr(a, " id")).toBe(true);

  mergeXmlNamespaces(a, { x: "urn:ext" });
  expect(a.namespaces).not.toBe(root.namespaces);
  expect(a.namespaces.x).toBe("urn:ext");
  expect(root.namespaces.x).toBeUndefined();
  expect(b.namespaces).toBe(root.namespaces);
});

test("pruneUnusedNamespaces strips unused inherited bindings while keeping QName and mc:Ignorable aliases", () => {
  const root = xml(
    strToU8(
      '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
        'xmlns:wp="urn:unused-wp" xmlns:pic="urn:unused-pic" ' +
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
        'xmlns:ext="urn:ext" xmlns:q="urn:qname" mc:Ignorable="ext" w:rsidR="00AA1122">' +
        '<w:r ext:flag="1" q:type="q:Item"/>' +
        "</w:p>",
    ),
    "prune.xml",
    DEFAULT_DOCUMENT_READ_LIMITS,
    { nodes: 0 },
  );
  const serialized = serializeXml(root, undefined, undefined, { pruneUnusedNamespaces: true });
  expect(serialized).not.toContain("urn:unused-wp");
  expect(serialized).not.toContain("urn:unused-pic");
  expect(serialized).toContain('mc:Ignorable="ext"');
  expect(serialized).toContain('w:rsidR="00AA1122"');
  expect(serialized).toContain('xmlns:ext="urn:ext"');
  expect(serialized).toContain('xmlns:q="urn:qname"');
  const reparsed = xml(strToU8(serialized), "reparsed.xml", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
  expect(reparsed.namespaces.ext).toBe("urn:ext");
  expect(reparsed.namespaces.q).toBe("urn:qname");
});
