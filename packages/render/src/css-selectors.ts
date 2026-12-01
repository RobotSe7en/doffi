/** Replace CSS comments and optionally quoted string contents with placeholders. */
export function stripCssCommentsAndStrings(css: string, keepStrings = false): string {
  let out = "";
  for (let i = 0; i < css.length; i++) {
    const ch = css[i]!;
    if (ch === "/" && css[i + 1] === "*") {
      const end = css.indexOf("*/", i + 2);
      i = end === -1 ? css.length : end + 1;
      out += " ";
      continue;
    }
    if (ch === '"' || ch === "'") {
      const quote = ch;
      let j = i + 1;
      while (j < css.length) {
        const cur = css[j]!;
        if (cur === "\\") {
          j += 2;
          continue;
        }
        if (cur === quote) break;
        j++;
      }
      out += keepStrings ? css.slice(i, Math.min(css.length, j + 1)) : quote + quote;
      i = j;
      continue;
    }
    out += ch;
  }
  return out;
}

/** Extract rule selectors and selector-bearing @supports preludes, discarding declaration blocks. */
export function extractCssSelectors(css: string, keepStrings = false): string {
  const cleaned = stripCssCommentsAndStrings(css, keepStrings);
  const selectors: string[] = [];
  let buf = "";
  for (let i = 0; i < cleaned.length; i++) {
    const ch = cleaned[i]!;
    if (ch === '"' || ch === "'") {
      const quote = ch;
      let j = i + 1;
      while (j < cleaned.length) {
        const cur = cleaned[j]!;
        if (cur === "\\") {
          j += 2;
          continue;
        }
        if (cur === quote) break;
        j++;
      }
      buf += cleaned.slice(i, Math.min(cleaned.length, j + 1));
      i = j;
      continue;
    }
    if (ch === "{") {
      const trimmed = buf.trim();
      if (trimmed && (!trimmed.startsWith("@") || /selector\(/i.test(trimmed))) {
        selectors.push(trimmed);
      }
      buf = "";
    } else if (ch === ";" || ch === "}") {
      buf = "";
    } else {
      buf += ch;
    }
  }
  return selectors.join("\n");
}
