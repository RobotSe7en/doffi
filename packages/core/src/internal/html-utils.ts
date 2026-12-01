import type { DefaultTreeAdapterTypes as Tree } from "parse5";

const HAS_HTML_SPECIAL = /[&<>"]/;
const HTML_ESCAPE_RE = /[&<>"]/g;
const HAS_HTML_SPECIAL_CR = /[&<>"]|\r/;
const HTML_ESCAPE_CR_RE = /[&<>"]|\r/g;
const HTML_ENTITIES: Readonly<Record<string, string>> = {
  "&": "&amp;",
  "<": "&lt;",
  ">": "&gt;",
  '"': "&quot;",
  "\r": "&#13;",
};

export function escapeHtml(value: string): string {
  return HAS_HTML_SPECIAL.test(value)
    ? value.replace(HTML_ESCAPE_RE, (ch) => HTML_ENTITIES[ch]!)
    : value;
}

export function escapeHtmlWithCr(value: string): string {
  return HAS_HTML_SPECIAL_CR.test(value)
    ? value.replace(HTML_ESCAPE_CR_RE, (ch) => HTML_ENTITIES[ch]!)
    : value;
}

export function escapeHtmlLines(value: string): string {
  return escapeHtml(value).replace(/\r\n?/g, "\n").replaceAll("\n", "<br>");
}

export function isHtmlElement(node: Tree.Node): node is Tree.Element {
  return "tagName" in node;
}

export function htmlAttr(node: Tree.Element, name: string): string | undefined {
  for (let i = 0; i < node.attrs.length; i++) {
    const item = node.attrs[i]!;
    if (item.name === name) return item.value;
  }
  return undefined;
}

export function setHtmlAttr(node: Tree.Element, name: string, value: string): void {
  for (let i = 0; i < node.attrs.length; i++) {
    const item = node.attrs[i]!;
    if (item.name === name) {
      item.value = value;
      return;
    }
  }
  node.attrs.push({ name, value });
}

export function visitHtmlTree(root: Tree.Node, callback: (node: Tree.Node) => void): void {
  const stack: Tree.Node[] = [root];
  while (stack.length) {
    const node = stack.pop()!;
    callback(node);
    if ("childNodes" in node) {
      for (let index = node.childNodes.length - 1; index >= 0; index--)
        stack.push(node.childNodes[index]!);
    }
  }
}

export function htmlTextContent(root: Tree.Node): string {
  const parts: string[] = [];
  const stack: Tree.Node[] = [root];
  while (stack.length) {
    const current = stack.pop()!;
    if (current.nodeName === "#text" && "value" in current) parts.push(current.value);
    else if (isHtmlElement(current) && current.tagName === "br") parts.push("\n");
    else if (isHtmlElement(current) && current.tagName === "img") parts.push("\ufffc");
    else if ("childNodes" in current) {
      for (let index = current.childNodes.length - 1; index >= 0; index--)
        stack.push(current.childNodes[index]!);
    }
  }
  return parts.join("");
}
