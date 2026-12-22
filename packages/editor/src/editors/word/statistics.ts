import { countWordBody, wordNativeText } from "@doffi/core";
import type { WordChunkView, WordChunkDescriptor, WordKernelSession, WordNodeView, WordStyles } from "@doffi/core";
import { wordNumberingLabels } from "@doffi/render";

export interface WordStatistics {
  words: number;
  characters: number;
  charactersWithoutSpaces: number;
  paragraphs: number;
}

type ReadSession = Pick<WordKernelSession, "getStyles" | "getChunk">;
type Numbering = NonNullable<WordStyles["word"]["metadata"]["word"]>["numbering"];
const empty = (): WordStatistics => ({ words: 0, characters: 0, charactersWithoutSpaces: 0, paragraphs: 0 });

/** Chinese desktop Word counts full-width punctuation and ideographs
 * individually. Western punctuation is part of the adjacent token. Preserve
 * the SDK's pictograph exclusion and the original UTF-16 source offsets. */
function scan(text: string, counts: WordStatistics, inToken: boolean): boolean {
  for (const char of text) {
    if (char === "\ufffc") continue;
    if (char !== "\n") counts.characters++;
    if (/\s/u.test(char)) {
      inToken = false;
      continue;
    }
    counts.charactersWithoutSpaces++;
    if (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3001-\u303f\uff01-\uff60\uffe0-\uffe6]/u.test(char)) {
      counts.words++;
      inToken = false;
    } else if (/[–—\p{Extended_Pictographic}]/u.test(char)) {
      inToken = false;
    } else {
      if (!inToken) counts.words++;
      inToken = true;
    }
  }
  return inToken;
}

interface ChunkCounts {
  descriptor: WordChunkDescriptor;
  numbering: Numbering | undefined;
  start: boolean;
  inToken: boolean;
  emptyLast: boolean;
  counts: WordStatistics;
}
const cached = new WeakMap<WordChunkView, ChunkCounts>();

function desktopChunk(view: WordChunkView, descriptor: WordChunkDescriptor, numbering: Numbering | undefined, start: boolean): ChunkCounts {
  const previous = cached.get(view);
  if (previous?.descriptor === descriptor && previous.numbering === numbering && previous.start === start) return previous;
  const counts = empty();
  const label = numbering?.length ? wordNumberingLabels(numbering, descriptor.numberingStart) : undefined;
  let inToken = start, emptyLast = false;
  function visit(node: WordNodeView): void {
    if (node.text === undefined) { node.children.forEach(visit); return; }
    const attrs = node.attributes;
    if ("data-word-native-object" in attrs) return;
    if (!node.properties.continuationOf) {
      counts.paragraphs++;
      inToken = false;
      const marker = attrs["data-word-numbering-off"] !== "true" && label?.(
        attrs["data-word-numbering"], Number(attrs["data-word-level"] ?? 0), attrs["data-word-style"],
      );
      if (marker && marker.text && !marker.rule.pictureBulletAssetPath) {
        inToken = scan(marker.text, counts, false);
        if (marker.rule.suffix !== "nothing") {
          counts.characters++;
          inToken = false;
        }
      }
    }
    emptyLast = !node.text && !node.properties.continuationOf;
    inToken = scan(node.text.includes("\ufffc") ? wordNativeText(node) : node.text, counts, inToken);
  }
  view.blocks.forEach(visit);
  const result = { descriptor, numbering, start, inToken, emptyLast, counts };
  cached.set(view, result);
  return result;
}

/** No loading or DOM measurement on the status path. An absent body
 * chunk means the current total is not known yet. */
export function desktopWordStatistics(session: ReadSession): WordStatistics | undefined {
  const { chunks, metadata } = session.getStyles().word;
  const total = empty();
  let previous: ChunkCounts | undefined;
  for (const descriptor of chunks) {
    if (descriptor.sectionIndex === undefined) continue;
    const view = session.getChunk(descriptor.chunkId);
    if (!view) return;
    // A paragraph consisting solely of a section break contributes −1
    // to Word's with-spaces count, unlike a normal empty paragraph.
    if (previous?.emptyLast && previous.descriptor.sectionIndex !== descriptor.sectionIndex)
      total.characters--;
    previous = desktopChunk(view, descriptor, metadata.word?.numbering, previous?.inToken ?? false);
    const { counts } = previous;
    total.words += counts.words;
    total.characters += counts.characters;
    total.charactersWithoutSpaces += counts.charactersWithoutSpaces;
    total.paragraphs += counts.paragraphs;
  }
  total.characters = Math.max(total.characters, total.charactersWithoutSpaces);
  return total;
}

/** Count logical body paragraphs, including unmounted content. Keep word
 * boundaries across chunks without joining the whole document. */
export async function wordStatistics(
  session: ReadSession & Pick<WordKernelSession, "ensureChunksLoaded">,
  signal: AbortSignal,
  profile: "body" | "desktop" = "body",
): Promise<WordStatistics | undefined> {
  const body = session.getStyles().word.chunks.filter(chunk => chunk.sectionIndex !== undefined);
  for (let i = 0; i < body.length; i += 8) {
    if (signal.aborted) return;
    const cold = body.slice(i, i + 8).filter(chunk => !session.getChunk(chunk.chunkId));
    if (cold.length) await Promise.all(cold.map(chunk => session.ensureChunksLoaded([chunk.chunkId])));
  }
  if (signal.aborted) return;
  if (profile === "desktop") return desktopWordStatistics(session);
  return countWordBody(body.map(chunk => session.getChunk(chunk.chunkId)!));
}
