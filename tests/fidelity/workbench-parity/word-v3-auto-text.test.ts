import { expect, it } from "vitest";
import { WordBuildingBlockSchema } from "@doffi/core";
import { loadWordV3AutoText, resetWordV3AutoText, saveWordV3AutoText, wordV3AutoTextBuildingBlock, WORD_V3_AUTOTEXT_KEY } from "../../../packages/editor/src/editors/word/auto-text.js";
import type { WordV3AutoTextEntry } from "../../../packages/editor/src/editors/word/auto-text.js";

it("macOS AutoText preferences preserve plain Unicode text and escape it into current pre-wrap building blocks", () => {
  const records = new Map<string, string>([["other-preference", "keep"]]);
  const storage = { getItem: (key: string) => records.get(key) ?? null, setItem: (key: string, value: string) => { records.set(key, value); }, removeItem: (key: string) => { records.delete(key); } };
  const entry = { id: "at-cjk", name: "签名😀", text: "甲<&>\"'😀𠀀\n第二段" };
  expect(loadWordV3AutoText(storage)).toEqual([]);
  const block = wordV3AutoTextBuildingBlock(entry);
  expect(WordBuildingBlockSchema.parse(block)).toEqual(block);
  expect(block).toMatchObject({ id: entry.id, name: entry.name, gallery: "autoText", description: entry.text, html: '<p style="white-space:pre-wrap">甲&lt;&amp;&gt;&quot;&#39;😀𠀀\n第二段</p>' });
  expect(block.html).not.toMatch(/data-|class=|id=/);
  saveWordV3AutoText(storage, [entry]);
  expect(loadWordV3AutoText(storage)).toEqual([entry]);
  expect(Object.keys(JSON.parse(records.get(WORD_V3_AUTOTEXT_KEY)!)[0]).sort()).toEqual(["id", "name", "text"]);
  entry.text = "changed after save";
  expect(loadWordV3AutoText(storage)[0]?.text).toBe("甲<&>\"'😀𠀀\n第二段");
  const emoji = wordV3AutoTextBuildingBlock({ id: "at-emoji", name: "emoji", text: "😀".repeat(41) });
  expect(emoji.description).toBe("😀".repeat(40));
  resetWordV3AutoText(storage); expect(loadWordV3AutoText(storage)).toEqual([]); expect(records.get("other-preference")).toBe("keep");
});

it("macOS AutoText rejects invalid libraries atomically and reports every storage failure", () => {
  const records = new Map<string, string>();
  const storage = { getItem: (key: string) => records.get(key) ?? null, setItem: (key: string, value: string) => { records.set(key, value); } };
  const valid = { id: "at-valid", name: "有效条目", text: "valid 中文" };
  saveWordV3AutoText(storage, [valid]); const before = records.get(WORD_V3_AUTOTEXT_KEY);
  const invalid: unknown[] = [null, {}, [valid, valid], [...Array.from({ length: 65 }, (_, index) => ({ ...valid, id: "at-" + index }))], [{ ...valid, html: "<script>bad()</script>" }], [{ ...valid, text: "   " }], [{ ...valid, name: " " }], [{ ...valid, text: "bad\u0000text" }], [{ ...valid, text: "bad\ud800text" }], [{ ...valid, name: "bad\udfff" }], [{ ...valid, id: undefined }]];
  for (const entries of invalid) {
    expect(() => saveWordV3AutoText(storage, entries as readonly WordV3AutoTextEntry[])).toThrow(/自动图文集/);
    expect(records.get(WORD_V3_AUTOTEXT_KEY)).toBe(before);
    records.set(WORD_V3_AUTOTEXT_KEY, JSON.stringify(entries));
    expect(() => loadWordV3AutoText(storage)).toThrow(/自动图文集/);
    records.set(WORD_V3_AUTOTEXT_KEY, before!);
  }
  records.set(WORD_V3_AUTOTEXT_KEY, "{"); expect(() => loadWordV3AutoText(storage)).toThrow(/无效/);
  records.set(WORD_V3_AUTOTEXT_KEY, " ".repeat(9 * 1024 * 1024 + 1)); expect(() => loadWordV3AutoText(storage)).toThrow(/无效/);
  expect(() => loadWordV3AutoText({ getItem: () => { throw new Error("denied"); } })).toThrow(/无法读取/);
  expect(() => saveWordV3AutoText({ setItem: () => { throw new Error("full"); } }, [valid])).toThrow(/无法保存/);
  expect(() => resetWordV3AutoText({ removeItem: () => { throw new Error("denied"); } })).toThrow(/无法清除/);
});
