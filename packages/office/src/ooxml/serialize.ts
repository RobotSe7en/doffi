import type { XmlNode } from "./xml.js";
import { MC } from "./xml.js";
import { escapeXml, escapeXmlAttr } from "./xml-escape.js";

const XML = "http://www.w3.org/XML/1998/namespace";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const TRANSIENT_URI = "urn:doffi:transient:native";
const qnamePrefixPattern = /[A-Za-z_][\w.-]*(?=:)/g;

export interface SerializeXmlOptions {
  /** Prefix bindings already in scope on the enclosing streamed element. */
  readonly inheritedNamespaces?: ReadonlyMap<string, string>;
  /** Omit inherited xmlns:* aliases not referenced by any element, attribute, or QName/MC value in the subtree. */
  readonly pruneUnusedNamespaces?: boolean;
}

function collectAttributePrefixRefs(
  uri: string,
  local: string,
  value: string,
  refs: Set<string>,
): void {
  if (
    (uri === MC && (local === "Ignorable" || local === "MustUnderstand")) ||
    (uri === "" && local === "Requires")
  ) {
    for (const token of value.split(/\s+/)) {
      if (token) refs.add(token);
    }
    return;
  }
  if (value.includes(":")) {
    qnamePrefixPattern.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = qnamePrefixPattern.exec(value)) !== null) {
      refs.add(match[0]);
    }
  }
}

/** Serialize expanded names with explicit bindings, including detached native fragments. */
export function serializeXml(
  root: XmlNode,
  mapAttribute: (uri: string, name: string, value: string) => string = (_u, _n, v) => v,
  defaultElementNamespace?: string,
  options?: SerializeXmlOptions,
): string {
  const pruneUnused = options?.pruneUnusedNamespaces === true;
  const prefixes = new Map<string, string>([[XML, "xml"]]);
  const usedPrefixNames = new Set<string>(["xml"]);
  const reserved = new Set<string>(["xml"]);
  const bindings = new Map<string, Set<string>>();
  const aliases = new Map<string, string[]>();
  const seenNamespaces = new Set<Readonly<Record<string, string>>>();
  const referencedPrefixes = pruneUnused ? new Set<string>() : undefined;

  const reserve = (node: XmlNode): void => {
    const ns = node.namespaces;
    if (!seenNamespaces.has(ns)) {
      seenNamespaces.add(ns);
      for (const name in ns) {
        if (!Object.prototype.hasOwnProperty.call(ns, name)) continue;
        const uri = ns[name]!;
        reserved.add(name);
        let values = bindings.get(name);
        if (!values) {
          values = new Set<string>();
          bindings.set(name, values);
        }
        values.add(uri);
        if (name) {
          let names = aliases.get(uri);
          if (!names) {
            names = [name];
            aliases.set(uri, names);
          } else if (!names.includes(name)) {
            names.push(name);
          }
        }
      }
    }
    const content = node.content;
    for (let i = 0, len = content.length; i < len; i++) {
      const child = content[i]!;
      if (typeof child !== "string") reserve(child);
    }
  };
  reserve(root);
  const rootScope = new Map(options?.inheritedNamespaces);
  for (const [p, uri] of rootScope) {
    reserved.add(p);
    if (p && !prefixes.has(uri) && (!bindings.has(p) || (bindings.get(p)!.size === 1 && bindings.get(p)!.has(uri)))) {
      prefixes.set(uri, p);
      usedPrefixNames.add(p);
    }
  }

  let serial = 0;
  const prefix = (uri: string): string => {
    if (!uri) return "";
    let value = prefixes.get(uri);
    if (!value) {
      // A globally unambiguous existing alias is safe for expanded names and
      // QName-valued attributes. Reusing it also keeps repeated native round
      // trips from accumulating a fresh namespace declaration on every pass.
      const candidates = aliases.get(uri);
      if (candidates) {
        for (let i = 0; i < candidates.length; i++) {
          const candidate = candidates[i]!;
          if (candidate !== "xml" && !rootScope.has(candidate) && bindings.get(candidate)?.size === 1) {
            value = candidate;
            break;
          }
        }
      }
      if (!value) {
        do {
          value = "doffiXml" + ++serial;
        } while (reserved.has(value));
        reserved.add(value);
      }
      prefixes.set(uri, value);
      usedPrefixNames.add(value);
    }
    return value + ":";
  };

  const collect = (node: XmlNode): void => {
    if (node.uri !== defaultElementNamespace) prefix(node.uri);
    if (node.attrs.size > 0) {
      for (const [key, value] of node.attrs) {
        const split = key.lastIndexOf(" ");
        const uri = key.slice(0, split);
        if (uri !== XMLNS) {
          prefix(uri);
          if (referencedPrefixes) {
            collectAttributePrefixRefs(uri, key.slice(split + 1), value, referencedPrefixes);
          }
        }
      }
    }
    const content = node.content;
    for (let i = 0, len = content.length; i < len; i++) {
      const item = content[i]!;
      if (typeof item !== "string") collect(item);
    }
  };
  collect(root);

  const out: string[] = [];
  const write = (
    node: XmlNode,
    top: boolean,
    inherited: ReadonlyMap<string, string>,
    parentNs: Readonly<Record<string, string>> | undefined,
  ): void => {
    let scope: ReadonlyMap<string, string> = inherited;
    let writableScope: Map<string, string> | undefined;
    const ensureScope = (): Map<string, string> => {
      if (!writableScope) {
        writableScope = new Map(inherited);
        scope = writableScope;
      }
      return writableScope;
    };

    const name = (node.uri === defaultElementNamespace ? "" : prefix(node.uri)) + node.name;
    out.push("<", name);
    if (top) {
      const s = ensureScope();
      for (const [uri, p] of prefixes) {
        if (uri !== XML && scope.get(p) !== uri) {
          out.push(" xmlns:", p, '="', escapeXml(uri), '"');
          s.set(p, uri);
        }
      }
    }
    const defaultUri =
      node.uri === defaultElementNamespace
        ? defaultElementNamespace
        : defaultElementNamespace && !node.uri
          ? ""
          : node.namespaces[""];
    if (defaultUri !== undefined && scope.get("") !== defaultUri) {
      out.push(' xmlns="', escapeXml(defaultUri), '"');
      ensureScope().set("", defaultUri);
    }
    // Preserve aliases used in mc:Ignorable and other QName-valued attributes.
    if (top || node.namespaces !== parentNs) {
      const ns = node.namespaces;
      for (const p in ns) {
        if (!Object.prototype.hasOwnProperty.call(ns, p)) continue;
        const uri = ns[p]!;
        if (
          p &&
          p !== "xml" &&
          uri !== TRANSIENT_URI &&
          !usedPrefixNames.has(p) &&
          (!referencedPrefixes || referencedPrefixes.has(p)) &&
          scope.get(p) !== uri
        ) {
          out.push(" xmlns:", p, '="', escapeXml(uri), '"');
          ensureScope().set(p, uri);
        }
      }
    }
    if (node.attrs.size > 0) {
      for (const [key, value] of node.attrs) {
        const split = key.lastIndexOf(" ");
        const uri = key.slice(0, split);
        if (uri === XMLNS) continue;
        const local = key.slice(split + 1);
        out.push(" ", prefix(uri), local, '="', escapeXmlAttr(mapAttribute(uri, local, value)), '"');
      }
    }
    out.push(">");
    const content = node.content;
    for (let i = 0, len = content.length; i < len; i++) {
      const item = content[i]!;
      if (typeof item === "string") out.push(escapeXml(item));
      else write(item, false, scope, node.namespaces);
    }
    out.push("</", name, ">");
  };

  write(root, true, rootScope, undefined);
  return out.join("");
}
