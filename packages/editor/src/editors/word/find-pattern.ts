import { DocumentError } from "@doffi/core";

interface Match { readonly from: number; readonly to: number }
type Token = { readonly kind: "star" | "start" | "end" } | { readonly kind: "character"; readonly test: (character: string) => boolean };
export interface WordV3FindPattern { matches(text: string, signal?: AbortSignal): AsyncGenerator<Match, void, unknown> }
const cancel = (signal?: AbortSignal): void => { if (signal?.aborted) throw new DocumentError("OperationCancelled", "Word find was cancelled."); };
const escape = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
const word = (character: string): boolean => /[\p{L}\p{N}_]/u.test(character);
const before = (text: string, at: number): string => at ? text.slice(at - (/[\udc00-\udfff]/.test(text[at - 1]!) ? 2 : 1), at) : "";
const after = (text: string, at: number): string => at < text.length ? String.fromCodePoint(text.codePointAt(at)!) : "";
const any = (character: string): boolean => !/[\n\r\u2028\u2029\ufffc]/u.test(character);
/** Word's source escapes are expanded before matching, never through HTML. */
export function expandWordV3FindSpecials(text: string): string {
  return text.replace(/\^([tls^])/g, (_match: string, code: string) => code === "t" ? "\t" : code === "l" ? "\n" : code === "s" ? "\u00a0" : "^");
}
function tokens(query: string, sensitive: boolean): readonly Token[] {
  if (query.length > 4096) throw new DocumentError("ResourceLimitExceeded", "Word wildcard query exceeds its token budget.");
  const result: Token[] = [], flags = sensitive ? "u" : "iu";
  const literals = new Map<string, Token>();
  const literal = (value: string): void => {
    let token = literals.get(value);
    if (!token) {
      const pattern = sensitive ? undefined : new RegExp("^" + escape(value) + "$", flags);
      token = { kind: "character", test: pattern ? char => pattern.test(char) : char => char === value };
      literals.set(value, token);
    }
    result.push(token);
  };
  for (let at = 0; at < query.length;) {
    const character = after(query, at); at += character.length;
    if (character === "\\" && at < query.length) { const next = after(query, at); at += next.length; if (next === "<" || next === ">") result.push({ kind: next === "<" ? "start" : "end" }); else literal(next); }
    else if (character === "*") { if (result.at(-1)?.kind !== "star") result.push({ kind: "star" }); }
    else if (character === "?") result.push({ kind: "character", test: any });
    else if (character === "<" || character === ">") result.push({ kind: character === "<" ? "start" : "end" });
    else if (character === "[") {
      let end = at;
      while (end < query.length && query[end] !== "]") { if (query[end] === "\\" && end + 1 < query.length) end++; end++; }
      if (end === at || end === query.length) { literal(character); continue; }
      // A character class can inspect only one Unicode scalar. The caller's
      // expression never becomes a quantified or nested regular expression.
      let pattern: RegExp;
      try { pattern = new RegExp("^[" + query.slice(at, end).replace(/^!/, "^") + "]$", flags); }
      catch { throw new DocumentError("InvalidOperation", "Invalid Word wildcard character class."); }
      result.push({ kind: "character", test: value => pattern.test(value) }); at = end + 1;
    } else literal(character);
  }
  return result;
}
/** Ordered finite states retain the earliest source start for each token.
 * Stars revisit a state rather than recursively trying alternative substrings.
 * Work is bounded and yields inside a paragraph so cancellation stays useful. */
export function compileWordV3FindPattern(query: string, options: { readonly wildcards?: boolean; readonly specialChars?: boolean; readonly caseSensitive?: boolean }): WordV3FindPattern {
  const expanded = options.specialChars ? expandWordV3FindSpecials(query) : query;
  if (!options.wildcards) {
    const pattern = new RegExp(escape(expanded), options.caseSensitive ? "gu" : "giu");
    return { async *matches(text: string, signal?: AbortSignal): AsyncGenerator<Match, void, unknown> { pattern.lastIndex = 0; for (let match = pattern.exec(text); match; match = pattern.exec(text)) { cancel(signal); if (match[0].length) yield { from: match.index, to: match.index + match[0].length }; else pattern.lastIndex++; } } };
  }
  const program = tokens(expanded, options.caseSensitive ?? false);
  let work = 0;
  return { async *matches(text: string, signal?: AbortSignal): AsyncGenerator<Match, void, unknown> {
    let active = new Int32Array(program.length + 1).fill(-1), next = new Int32Array(active.length), at = 0, best: Match | undefined;
    const checkpoint = async (): Promise<void> => {
      cancel(signal);
      await new Promise<void>(resolve => setTimeout(resolve, 0));
      cancel(signal);
    };
    const put = (states: Int32Array, index: number, start: number): void => { if (states[index] === -1 || states[index]! > start) states[index] = start; };
    while (at <= text.length) {
      cancel(signal); put(active, 0, at);
      for (let index = 0; index < program.length; index++) {
        if (++work > 8_000_000) throw new DocumentError("ResourceLimitExceeded", "Word wildcard search exceeds its bounded work budget.");
        if (work % 8192 === 0) await checkpoint();
        const start = active[index]!, token = program[index]!; if (start < 0) continue;
        if (token.kind === "star" || token.kind === "start" && !word(before(text, at)) && word(after(text, at)) || token.kind === "end" && word(before(text, at)) && !word(after(text, at))) put(active, index + 1, start);
      }
      const accepted = active[program.length]!;
      if (accepted >= 0 && accepted < at && (!best || accepted < best.from)) best = { from: accepted, to: at };
      if (best && (at === text.length || !active.some(start => start >= 0 && start < best!.from))) {
        yield best; at = best.to; best = undefined; active.fill(-1); continue;
      }
      if (at === text.length) return;
      const character = after(text, at); next.fill(-1);
      for (let index = 0; index < program.length; index++) {
        if (++work > 8_000_000) throw new DocumentError("ResourceLimitExceeded", "Word wildcard search exceeds its bounded work budget.");
        if (work % 8192 === 0) await checkpoint();
        const start = active[index]!, token = program[index]!; if (start < 0) continue;
        if (token.kind === "star" ? any(character) : token.kind === "character" && token.test(character)) put(next, token.kind === "star" ? index : index + 1, start);
      }
      const previous = active; active = next; next = previous; at += character.length;
    }
  } };
}
