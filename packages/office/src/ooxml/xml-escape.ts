import { DocumentError } from "@doffi/core";

export const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

function invalidXmlChar(): never {
  throw new DocumentError(
    "UnsupportedFeature",
    "The document contains a character that XML 1.0 cannot encode.",
  );
}

/** XML text and attributes are always data. Reject characters XML 1.0 cannot
 * encode rather than changing the user's UTF-16 source. */
export function escapeXml(value: string): string {
  let out = "";
  let last = 0;
  for (let i = 0, len = value.length; i < len; i++) {
    const code = value.charCodeAt(i);
    if (code >= 0x20 && code < 0xd800) {
      if (code === 38) {
        out += value.slice(last, i) + "&amp;";
        last = i + 1;
      } else if (code === 60) {
        out += value.slice(last, i) + "&lt;";
        last = i + 1;
      } else if (code === 62) {
        out += value.slice(last, i) + "&gt;";
        last = i + 1;
      } else if (code === 34) {
        out += value.slice(last, i) + "&quot;";
        last = i + 1;
      }
      continue;
    }
    if (code < 0x20) {
      if (code === 13) {
        out += value.slice(last, i) + "&#13;";
        last = i + 1;
      } else if (code !== 9 && code !== 10) {
        invalidXmlChar();
      }
      continue;
    }
    if (code <= 0xdbff) {
      if (i + 1 >= len) invalidXmlChar();
      const next = value.charCodeAt(i + 1);
      if (next < 0xdc00 || next > 0xdfff) invalidXmlChar();
      i++;
      continue;
    }
    if (code <= 0xdfff || code === 0xfffe || code === 0xffff) invalidXmlChar();
  }
  return last === 0 ? value : out + value.slice(last);
}

export function escapeXmlAttr(value: string): string {
  let out = "";
  let last = 0;
  for (let i = 0, len = value.length; i < len; i++) {
    const code = value.charCodeAt(i);
    if (code >= 0x20 && code < 0xd800) {
      if (code === 38) {
        out += value.slice(last, i) + "&amp;";
        last = i + 1;
      } else if (code === 60) {
        out += value.slice(last, i) + "&lt;";
        last = i + 1;
      } else if (code === 62) {
        out += value.slice(last, i) + "&gt;";
        last = i + 1;
      } else if (code === 34) {
        out += value.slice(last, i) + "&quot;";
        last = i + 1;
      }
      continue;
    }
    if (code < 0x20) {
      if (code === 9) {
        out += value.slice(last, i) + "&#9;";
        last = i + 1;
      } else if (code === 10) {
        out += value.slice(last, i) + "&#10;";
        last = i + 1;
      } else if (code === 13) {
        out += value.slice(last, i) + "&#13;";
        last = i + 1;
      } else {
        invalidXmlChar();
      }
      continue;
    }
    if (code <= 0xdbff) {
      if (i + 1 >= len) invalidXmlChar();
      const next = value.charCodeAt(i + 1);
      if (next < 0xdc00 || next > 0xdfff) invalidXmlChar();
      i++;
      continue;
    }
    if (code <= 0xdfff || code === 0xfffe || code === 0xffff) invalidXmlChar();
  }
  return last === 0 ? value : out + value.slice(last);
}

export function attributes(values: Readonly<Record<string, string | number | undefined>>): string {
  let result = "";
  for (const name in values) {
    if (!Object.prototype.hasOwnProperty.call(values, name)) continue;
    const val = values[name];
    if (val === undefined) continue;
    result += " " + name + '="' + escapeXmlAttr(typeof val === "string" ? val : String(val)) + '"';
  }
  return result;
}

export const empty = (
  name: string,
  values?: Readonly<Record<string, string | number | undefined>>,
): string => (values ? "<" + name + attributes(values) + "/>" : "<" + name + "/>");

export const value = (name: string, val: string | number | undefined): string =>
  val === undefined ? "" : "<w:" + name + ' w:val="' + escapeXmlAttr(typeof val === "string" ? val : String(val)) + '"/>';

/** Compute UTF-8 byte length and opening-element count matching /<(?![!?/])/g in one allocation-free pass. */
export function measureXmlChunk(source: string): { bytes: number; nodes: number } {
  let bytes = 0;
  let nodes = 0;
  for (let i = 0, len = source.length; i < len; i++) {
    const code = source.charCodeAt(i);
    if (code < 0x80) {
      bytes += 1;
      if (code === 60) {
        const next = i + 1 < len ? source.charCodeAt(i + 1) : -1;
        if (next !== 33 && next !== 63 && next !== 47) nodes++;
      }
    } else if (code < 0x800) {
      bytes += 2;
    } else if (code >= 0xd800 && code <= 0xdbff && i + 1 < len) {
      const next = source.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        bytes += 4;
        i++;
      } else {
        bytes += 3;
      }
    } else {
      bytes += 3;
    }
  }
  return { bytes, nodes };
}

export function countXmlElements(source: string): number {
  let nodes = 0;
  for (let i = 0, len = source.length; i < len; i++) {
    if (source.charCodeAt(i) === 60) {
      const next = i + 1 < len ? source.charCodeAt(i + 1) : -1;
      if (next !== 33 && next !== 63 && next !== 47) nodes++;
    }
  }
  return nodes;
}
