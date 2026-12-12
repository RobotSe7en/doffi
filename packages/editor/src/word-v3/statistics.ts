import type { WordKernelSession } from "@doffi/core";

import { wordV3Paragraphs } from "./selection.js";

export interface WordStatistics {
  words: number;
  characters: number;
  charactersWithoutSpaces: number;
  paragraphs: number;
}

/** Count logical body paragraphs, including unmounted content. Keep word
 * boundaries across chunks without joining the whole document. */
export async function wordStatistics(session: WordKernelSession, signal: AbortSignal): Promise<WordStatistics | undefined> {
  const stats = { words: 0, characters: 0, charactersWithoutSpaces: 0, paragraphs: 0 };
  let inWord = false, connector = false;
  for (const { chunkId, sectionIndex } of session.getStyles().word.chunks) {
    if (signal.aborted) return;
    if (sectionIndex === undefined) continue;
    const view = session.getChunk(chunkId) ?? (await session.ensureChunksLoaded([chunkId]))[0]!;
    if (signal.aborted) return;
    for (const node of wordV3Paragraphs(view)) {
      if (node.text === undefined || Object.prototype.hasOwnProperty.call(node.attributes, "data-word-native-object")) continue;
      if (!node.properties.continuationOf) {
        stats.paragraphs++;
        inWord = connector = false;
      }
      for (const char of node.text) {
        if (char === "\ufffc") continue;
        if (char !== "\n") stats.characters++;
        if (!/\s/u.test(char)) stats.charactersWithoutSpaces++;
        if (/\p{Script=Han}/u.test(char)) {
          stats.words++;
          inWord = connector = false;
        } else if (/[\p{L}\p{N}]/u.test(char)) {
          if (!inWord) stats.words++;
          inWord = true;
          connector = false;
        } else if (inWord && !connector && /['’-]/.test(char)) connector = true;
        else inWord = connector = false;
      }
    }
  }
  return stats;
}
