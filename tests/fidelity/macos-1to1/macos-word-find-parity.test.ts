import { expect, it, vi } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { desktopWordStatistics, wordStatistics } from "../../../packages/editor/src/editors/word/statistics.js";
import { WordV3Find } from "../../../packages/editor/src/editors/word/find.js";

it("MAC-WORD-FIND retains the original wildcard and special-character matches, exact replacement and one-step Undo through the current Kernel", async () => {
  const text = "Order #102\tStatus: OK  Order #205\tStatus: DONE", { session } = await dailyWord('<p data-node-id="p0">' + text + '</p>');
  try {
    const finder = new WordV3Find(session), tabs = await finder.find("^tStatus:", { specialChars: true }), wildcard = await finder.find("Order #[0-9][0-9][0-9]", { wildcards: true });
    expect(tabs.matches).toHaveLength(2);
    expect(tabs.matches.map(match => match.text)).toEqual(["\tStatus:", "\tStatus:"]);
    expect(wildcard.matches.map(match => match.text)).toEqual(["Order #102", "Order #205"]);
    await session.replaceTextRanges(tabs.matches.map(match => ({ target: { chunkId: match.chunkId, nodeId: match.nodeId }, from: match.from, to: match.to, text: " -> " })));
    expect((await session.readParagraph("p0")).text).toBe("Order #102 ->  OK  Order #205 ->  DONE");
    await session.undo(); expect((await session.readParagraph("p0")).text).toBe(text); expect(session.canUndo).toBe(false);
    await session.redo(); expect((await session.readParagraph("p0")).text).toBe("Order #102 ->  OK  Order #205 ->  DONE");
  } finally { await session.dispose(); }
});

it("MAC-WORD-FIND keeps literal defaults and Unicode source offsets while supporting bounded stars, classes, escapes and Word specials", async () => {
  const { session } = await dailyWord('<p data-node-id="p0">aaab axxb a😀b [] ABC abc_ abc A\tB\nC\u00a0D^E</p>');
  try {
    const finder = new WordV3Find(session);
    expect((await finder.find("a*b")).matches).toEqual([]);
    expect((await finder.find("^tB")).matches).toEqual([]);
    expect((await finder.find("a*b", { wildcards: true, caseSensitive: true })).matches.map(match => match.text)).toEqual(["aaab", "axxb", "a😀b", "ab", "ab"]);
    const astral = (await finder.find("a?b", { wildcards: true, caseSensitive: true })).matches;
    expect(astral.map(match => match.text)).toEqual(["aab", "a😀b"]); expect(astral[1]!.to - astral[1]!.from).toBe(4);
    expect((await finder.find("\\[\\]", { wildcards: true })).matches.map(match => match.text)).toEqual(["[]"]);
    expect((await finder.find("<abc>", { wildcards: true, caseSensitive: true })).matches.map(match => match.text)).toEqual(["abc"]);
    expect((await finder.find("A^tB^lC^sD^^E", { specialChars: true, caseSensitive: true })).matches.map(match => match.text)).toEqual(["A\tB\nC\u00a0D^E"]);
    await expect(finder.find("[z-a]", { wildcards: true })).rejects.toMatchObject({ code: "InvalidOperation" });
  } finally { await session.dispose(); }
});

it("MAC-WORD-FIND keeps match caps, cancellation and cold-chunk boundaries for wildcard search", async () => {
  const { session, store } = await dailyWord('<p data-node-id="p0">Order #102</p><p data-node-id="p1">Order #205</p>'), read = vi.spyOn(store, "readChunk");
  try {
    const finder = new WordV3Find(session), query = "Order #[0-9][0-9][0-9]";
    expect((await finder.find(query, { wildcards: true })).matches.map(match => match.text)).toEqual(["Order #102"]); expect(read).not.toHaveBeenCalled();
    const all = await finder.find(query, { wildcards: true, loadColdChunks: true }); expect(all.matches.map(match => match.text)).toEqual(["Order #102", "Order #205"]);
    expect((await finder.find(query, { wildcards: true, maxMatches: 1 }))).toMatchObject({ matches: [{ text: "Order #102" }], truncated: true });
    const abort = new AbortController(); abort.abort(); await expect(finder.find(query, { wildcards: true, signal: abort.signal })).rejects.toMatchObject({ code: "OperationCancelled" });
    await expect(finder.find(query, { wildcards: true, maxMatches: 0 })).rejects.toMatchObject({ code: "InvalidOperation" });
  } finally { await session.dispose(); }
});

it("MAC-WORD-FIND scans repeated wildcard alternatives without backtracking and cancels within one loaded paragraph", async () => {
  const { session } = await dailyWord('<p data-node-id="p0">' + "a".repeat(12000) + '</p>');
  try {
    const finder = new WordV3Find(session);
    expect((await finder.find("*a".repeat(20) + "z", { wildcards: true })).matches).toEqual([]);
    const abort = new AbortController(), task = finder.find("*a".repeat(30) + "z", { wildcards: true, signal: abort.signal }); setTimeout(() => abort.abort(), 0);
    await expect(task).rejects.toMatchObject({ code: "OperationCancelled" }); expect(session.canUndo).toBe(false);
  } finally { await session.dispose(); }
});

it("counts Unicode body text consistently across loaded and cold chunks, without standalone punctuation", async () => {
  const { session } = await dailyWord('<p data-node-id="p0">a-b - -</p><p data-node-id="p1">𠮷𠮷 A好 don’t</p>');
  try {
    const signal = new AbortController();
    const counts = await wordStatistics(session, signal.signal);
    expect(counts).toEqual({ words: 6, characters: 18, charactersWithoutSpaces: 14, paragraphs: 2 });
    await session.insertText("p1", 0, "test ");
    expect((await wordStatistics(session, signal.signal))?.words).toBe(7);
    signal.abort();
    expect(await wordStatistics(session, signal.signal)).toBeUndefined();
  } finally { await session.dispose(); }
});

it("MAC-DESKTOP counts full-width punctuation, Western tokens and numbered labels across chunks without warming the status path", async () => {
  const { session, store } = await dailyWord('<p data-node-id="p0">甲、乙，丙。</p><p data-node-id="p1">甲\t3.5TB/4T</p>');
  const read = vi.spyOn(store, "readChunk");
  try {
    expect(desktopWordStatistics(session)).toBeUndefined();
    expect(read).not.toHaveBeenCalled();
    const signal = new AbortController().signal;
    const stats = { words: 8, characters: 16, charactersWithoutSpaces: 15, paragraphs: 2 };
    expect(await wordStatistics(session, signal, "desktop")).toEqual(stats);
    expect(read).toHaveBeenCalled();
    expect(desktopWordStatistics(session)).toEqual(stats);
    await session.setListNumbering(["p0", "p1"], "doffi-decimal");
    expect(desktopWordStatistics(session)).toEqual({ words: 10, characters: 22, charactersWithoutSpaces: 19, paragraphs: 2 });
    await session.undo();
    expect(desktopWordStatistics(session)).toEqual(stats);
  } finally { await session.dispose(); }
});
