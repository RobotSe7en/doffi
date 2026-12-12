import type { WordChunkView, WordNodeView } from "./types.js";

type Boundary = "space" | "word" | "connector";
const empty = () => ({ words: 0, characters: 0, charactersWithoutSpaces: 0, paragraphs: 0 });
type Counts = ReturnType<typeof empty>;

// A continuation can split a word immediately before or after a connector.
// Count Unicode code points, but leave all Kernel offsets in UTF-16.
function scan(text: string, counts: Counts, boundary: Boundary): Boundary {
  for (const char of text) {
    const code = char.charCodeAt(0);
    if (code === 0xfffc) continue;
    if (code !== 10) counts.characters++;
    if (code < 128 ? code === 32 || code >= 9 && code <= 13 : /\s/u.test(char)) {
      boundary = "space";
      continue;
    }
    counts.charactersWithoutSpaces++;
    if (code >= 0x2e80 && /\p{Script=Han}/u.test(char)) {
      counts.words++;
      boundary = "space";
    } else if (code < 128 ? code >= 48 && code <= 57 || (code | 32) >= 97 && (code | 32) <= 122 : /[\p{L}\p{N}]/u.test(char)) {
      if (boundary === "space") counts.words++;
      boundary = "word";
    } else boundary = boundary === "word" && (char === "'" || char === "’" || char === "-") ? "connector" : "space";
  }
  return boundary;
}

export function countWordText(text: string): Counts {
  const counts = empty();
  scan(text, counts, "space");
  return counts;
}

const cached = new WeakMap<WordChunkView, { start: Boundary; end: Boundary; counts: Counts }>();
function chunkCounts(view: WordChunkView, start: Boundary) {
  const prior = cached.get(view);
  if (prior?.start === start) return prior;
  const counts = empty();
  let end = start;
  const visit = (node: WordNodeView): void => {
    if (node.text === undefined) { node.children.forEach(visit); return; }
    if ("data-word-native-object" in node.attributes) return;
    if (!node.properties.continuationOf) { counts.paragraphs++; end = "space"; }
    end = scan(node.text, counts, end);
  };
  view.blocks.forEach(visit);
  const result = { start, end, counts };
  cached.set(view, result);
  return result;
}

export function countWordBody(views: Iterable<WordChunkView>): Counts {
  const total = empty();
  let boundary: Boundary = "space";
  for (const view of views) {
    const { counts, end } = chunkCounts(view, boundary);
    boundary = end;
    total.words += counts.words;
    total.characters += counts.characters;
    total.charactersWithoutSpaces += counts.charactersWithoutSpaces;
    total.paragraphs += counts.paragraphs;
  }
  return total;
}
