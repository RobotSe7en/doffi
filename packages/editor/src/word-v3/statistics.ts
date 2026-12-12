import { countWordBody, type WordKernelSession } from "@doffi/core";

export interface WordStatistics {
  words: number;
  characters: number;
  charactersWithoutSpaces: number;
  paragraphs: number;
}

/** Count logical body paragraphs, including unmounted content. Keep word
 * boundaries across chunks without joining the whole document. */
export async function wordStatistics(session: Pick<WordKernelSession, "getStyles" | "getChunk" | "ensureChunksLoaded">, signal: AbortSignal): Promise<WordStatistics | undefined> {
  const body = session.getStyles().word.chunks.filter(chunk => chunk.sectionIndex !== undefined);
  for (let i = 0; i < body.length; i += 8) {
    if (signal.aborted) return;
    const cold = body.slice(i, i + 8).filter(chunk => !session.getChunk(chunk.chunkId));
    if (cold.length) await Promise.all(cold.map(chunk => session.ensureChunksLoaded([chunk.chunkId])));
  }
  if (signal.aborted) return;
  return countWordBody(body.map(chunk => session.getChunk(chunk.chunkId)!));
}
