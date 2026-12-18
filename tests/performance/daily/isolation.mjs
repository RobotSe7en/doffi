import assert from "node:assert/strict";

// Only drive chrome outside the measurement interval. A failed command can
// leave a dialog open, so every case takes the same path out and back in.
export async function resetSurface(a, format) {
  const { page: p, button, label, key, click, idle, cmd } = a;
  if (await p.getByRole("dialog").first().isVisible()) await key("Escape");
  await p.evaluate(async () => {
    if (document.querySelector(".doffi-wb-root").dataset.mode !== "edit") await daily.wb.setMode("edit");
    if (daily.format === "ppt") await daily.editor.finishTextEdit();
    await daily.idle();
  });
  const close = async (name) => {
    if (await button(name).isVisible()) await click(button(name));
  };
  if (format === "word") {
    for (const name of ["关闭查找", "关闭样式", "收起大纲", "关闭批注"]) await close(name);
    if (await p.evaluate(() => !!daily.session.getStyles().word.metadata.word?.trackChanges)) {
      await p.evaluate(() => daily.wb.executeCommand("track-changes"));
    }
  } else if (format === "excel") {
    await close("关闭查找");
    await close("关闭批注窗格");
  } else {
    if (await p.getByRole("toolbar", { name: "幻灯片放映" }).isVisible()) await key("Escape");
    if (await label("批注抽屉").isVisible()) await click(button("批注"));
    if (await label("演讲者备注").isVisible()) await click(cmd("notes"));
  }
  await p.evaluate(() => daily.wb.setTab("home"));
  await idle();
  const state = await p.evaluate(() => ({
    edit: document.querySelector(".doffi-wb-root").dataset.mode === "edit",
    tracked: daily.format === "word" && !!daily.session.getStyles().word.metadata.word?.trackChanges,
    panels: [
      ...document.querySelectorAll(
        '.wb-word-comments-pane, .wb-comments, .wb-ppt-comments, [aria-label="演讲者备注"], [aria-label="页面缩略图"], [aria-label="Word 查找替换"], [aria-label="文档样式列表"], [role="dialog"]',
      ),
    ]
      .filter((el) => el.getClientRects().length)
      .map((el) => el.ariaLabel || el.className),
  }));
  assert.deepEqual(state, { edit: true, tracked: false, panels: [] });
  return state;
}

export async function position(a, format, id) {
  const state = await resetSurface(a, format);
  await a.page.evaluate(async (id) => {
    const { editor: e, format } = daily;
    if (format === "word") {
      const target = {
        "W-08": 3,
        "W-09": 4,
        "W-10": 5,
        "W-11": 6,
        "W-12": 7,
        "W-13": 8,
        "W-15": 10,
        "W-16": 11,
        "W-17": 11,
        "W-18": 3,
        "W-21": 2,
        "W-22": 2,
        "W-24": 4,
        "W-25": 8,
      }[id];
      e.selection.clear();
      if (target) await e.canvas.jumpToOutlineEntry(daily.manifest.outline[target - 1]);
      else await e.canvas.jumpToPage(0);
      await e.canvas.syncViewport();
    } else if (format === "excel") {
      e.select({ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } });
      await e.surface.scrollToCell(1, id === "X-14" ? 16 : 1, "start");
    } else {
      await e.showSlide(0);
      e.select([]);
      daily.initialSlide = e.stage.slide;
    }
    if (["W-25", "X-21", "P-20"].includes(id)) await daily.prepareRemote();
    await daily.idle();
  }, id);
  await a.frames();
  return state;
}

// Roll back local commands outside the probe to keep one real long-lived
// editor and worker per round while isolating subsequent document edits.
export async function restore(a, format) {
  await resetSurface(a, format);
  const undone = await a.page.evaluate(async () => {
    const { session } = daily;
    let count = 0;
    while (session.canUndo) {
      if (++count > 512 || (await session.undo()) === false) throw Error("Cannot restore editing history");
    }
    await daily.idle();
    return count;
  });
  return { undone, state: await resetSurface(a, format) };
}
