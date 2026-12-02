export type Css = Record<string, string>;

export interface Html {
  tag: string;
  attrs: Record<string, string>;
  children: (Html | string)[];
}

export function escapeHtml(value: string): string {
  let out = "";
  let last = 0;
  for (let i = 0, len = value.length; i < len; i++) {
    const code = value.charCodeAt(i);
    let replacement: string;
    if (code === 38) replacement = "&amp;";
    else if (code === 60) replacement = "&lt;";
    else if (code === 62) replacement = "&gt;";
    else if (code === 34) replacement = "&quot;";
    else if (code === 13) replacement = "&#13;";
    else continue;
    out += value.slice(last, i) + replacement;
    last = i + 1;
  }
  return last === 0 ? value : out + value.slice(last);
}

export function declarations(css: Css): string {
  let result = "";
  let first = true;
  for (const key in css) {
    if (!Object.prototype.hasOwnProperty.call(css, key)) continue;
    if (first) {
      result = key + ":" + css[key];
      first = false;
    } else {
      result += ";" + key + ":" + css[key];
    }
  }
  return result;
}

export function pt(value: number): string {
  return String(Math.round(value * 10000) / 10000) + "pt";
}

function appendHtml(node: Html, out: string[]): void {
  out.push("<", node.tag);
  for (const name in node.attrs) {
    if (Object.prototype.hasOwnProperty.call(node.attrs, name)) {
      out.push(" ", name, '="', escapeHtml(node.attrs[name]!), '"');
    }
  }
  out.push(">");
  if (node.tag === "br" || node.tag === "img") return;
  for (const item of node.children) {
    if (typeof item === "string") out.push(escapeHtml(item));
    else appendHtml(item, out);
  }
  out.push("</", node.tag, ">");
}

export function serializeHtml(node: Html): string {
  const out: string[] = [];
  appendHtml(node, out);
  return out.join("");
}
