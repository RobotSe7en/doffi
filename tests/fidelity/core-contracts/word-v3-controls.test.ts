import { expect, it, vi } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { wordNodeHtml } from "../../../packages/core/src/index.js";

it("keeps native content control properties and atomic source in one undoable transaction", async () => {
  const { session, store } = await dailyWord();
  try {
    const read = vi.spyOn(store, "readChunk");
    const rich = await session.insertControl("p0", 0, { kind: "richText", alias: "图注" }, "初始");
    const plain = await session.insertControl("p0", 1, { kind: "text" }, "内容");
    const check = await session.insertControl("p0", 2, { kind: "checkBox" });
    const date = await session.insertControl("p0", 3, { kind: "date", dateFormat: "yyyy年M月d日" });
    const drop = await session.insertControl("p0", 4, {
      kind: "dropDown",
      items: [{ value: "cn", displayText: "中文" }],
    });
    expect((await session.readParagraph("p0")).text).toBe("\ufffc".repeat(5) + "ab𠀀 CD. next word");
    await session.setControlValue(rich, "正文", { bold: true });
    await session.setControlValue(check, true);
    await session.setControlValue(date, "2024-02-29");
    await session.setControlValue(drop, "cn");
    const html = () => wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!);
    for (const needle of ["font-weight:bold", "正文", "☒", "2024年2月29日", "中文"]) expect(html()).toContain(needle);
    await session.setControlProperties(plain, { lock: "sdtContentLocked", tag: "locked" });
    const before = session.getVersionVector();
    await expect(session.setControlValue(plain, "改写")).rejects.toThrow();
    await expect(session.removeControl(plain)).rejects.toThrow();
    await expect(session.deleteText("p0", 0, 6)).rejects.toThrow();
    await expect(session.removeNode("p0")).rejects.toThrow();
    await expect(session.setControlValue(date, "2023-02-29")).rejects.toThrow();
    await expect(session.setControlValue(drop, "other")).rejects.toThrow();
    await expect(session.setControlValue(check, "true")).rejects.toThrow();
    expect(session.getVersionVector()).toEqual(before);
    expect(await session.undo()).toBe(true);
    await session.removeControl(plain);
    expect((await session.readParagraph("p0")).text).toContain("内容");
    expect(session.getControls()).toHaveLength(4);
    expect(await session.undo()).toBe(true);
    expect(session.getControls()).toHaveLength(5);
    expect(await session.redo()).toBe(true);
    expect(session.getControls()).toHaveLength(4);
    expect(read).not.toHaveBeenCalled();
  } finally {
    await session.dispose();
  }
});

it("permits form fills only, and keeps forced change tracking enabled until protection is removed", async () => {
  const { session } = await dailyWord();
  try {
    const id = await session.insertControl("p0", 0, { kind: "checkBox" });
    await session.setWordOptions({ protection: { edit: "forms", enforcement: true } });
    await session.setControlValue(id, true);
    expect(session.getControls()[0]?.checked).toBe(true);
    await expect(session.insertText("p0", 1, "x")).rejects.toThrow();
    await expect(session.insertSectionBreak("p0", 1, "nextPage")).rejects.toThrow();
    await expect(session.setControlProperties(id, { alias: "拒绝" })).rejects.toThrow();
    await expect(session.insertControl("p0", 1, { kind: "text" })).rejects.toThrow();
    await expect(session.setWordOptions({ title: "越界" })).rejects.toThrow();
    expect(await session.undo()).toBe(true);
    expect(session.getControls()[0]?.checked).toBe(false);
    expect(await session.undo()).toBe(false);
    expect(await session.redo()).toBe(true);
    await session.setWordOptions({ protection: { edit: "trackedChanges", enforcement: true } });
    expect(session.getStyles().word.metadata.word?.trackChanges).toBe(true);
    expect(await session.undo()).toBe(false);
    await session.setWordOptions({ title: "待审文档" });
    expect(await session.undo()).toBe(true);
    expect(session.getStyles().word.metadata.word?.trackChanges).toBe(true);
    await expect(session.setWordOptions({ trackChanges: false })).rejects.toThrow();
    await session.insertText("p0", 1, "审");
    expect(session.getChunk("s0.c0")!.records.some((r) => r.field === "revisions")).toBe(true);
    await session.setWordOptions({ protection: { edit: "none", enforcement: false } });
    await session.setWordOptions({ trackChanges: false });
    expect(session.getStyles().word.metadata.word?.trackChanges).toBe(false);
  } finally {
    await session.dispose();
  }
});
