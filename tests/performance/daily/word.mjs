import assert from "node:assert/strict";

export function word(a) {
  const {
    page: p,
    key,
    idle,
    button,
    label,
    cmd,
    tab,
    click,
    input,
    type,
    repeat,
    wheel,
    drag,
    ime,
    history,
    mode,
    zoom,
    remote,
  } = a;
  const canvas = p.locator("[data-doffi-word-canvas]");
  // A wrapped inline span has a union box that can include empty space
  // across lines. Aim the physical pointer at a visible text fragment.
  const point = (text = "quarterly") =>
    p.evaluate((text) => {
      const stage = daily.editor.canvas.stage,
        root = stage.getRootNode(),
        box = daily.editor.canvas.element.getBoundingClientRect();
      for (const el of stage.querySelectorAll(".doffi-word-page [data-word-source-node]")) {
        if (!el.textContent.includes(text)) continue;
        const range = document.createRange();
        range.selectNodeContents(el);
        for (const rect of range.getClientRects()) {
          const x = rect.left + Math.min(rect.width / 2, 18),
            y = rect.top + rect.height / 2;
          if (y > box.top && y < box.bottom && el.contains(root.elementFromPoint(x, y))) return { x, y };
        }
      }
      throw Error("No visible Word text: " + text + " near " + stage.textContent.slice(0, 100));
    }, text);
  const focus = async () => {
    const { x, y } = await point();
    await p.mouse.click(x, y);
    await key("Home");
  };
  const select = async () => {
    await focus();
    await repeat(4, () => key("Shift+ArrowRight"));
  };
  const goto = async (n) => {
    // The layout estimate can advance ahead of the React number input's
    // max. Native constraint validation otherwise silently cancels submit.
    await p.waitForFunction((n) => {
      const field = document.querySelector('[aria-label="目标页码"]');
      return !field.disabled && Number(field.max) >= n;
    }, n);
    const field = label("目标页码");
    await input(field, n, false);
    const entry = await field.evaluate((el) => ({
      value: el.valueAsNumber,
      max: el.max,
      valid: el.validity.valid,
    }));
    assert(entry.valid && entry.value === n, JSON.stringify({ n, entry }));
    await click(button("跳转至输入页码"));
    const landed = await p.evaluate(() => {
      const c = daily.editor.canvas;
      const at = daily.alignedPage;
      daily.alignedPage = undefined;
      const index = daily.editor.getState().pageIndex;
      const visible = c.layout.page(index).chunkSlices.map((s) => s.chunkId);
      return { at, settled: index + 1, version: c.layout.version, visible };
    });
    // The viewport tracks the same content as previously estimated chunks
    // above it are measured. Check the page at alignment and the content
    // after settling instead of polling a page number that can be renumbered.
    assert.equal(landed.at?.page, n, JSON.stringify(landed));
    if (landed.settled !== n) {
      assert(
        landed.version > landed.at.version && landed.at.chunks.some((id) => landed.visible.includes(id)),
        JSON.stringify(landed),
      );
    }
    return landed;
  };
  const scroll = (n, step, cycle) => wheel(canvas, n, step, 0, cycle);
  return {
    "W-02": () => scroll(120, 60),
    "W-03": async () => {
      // Cold pagination continuously revises the extent. Re-check every
      // burst instead of spending most of the scroll against the bottom.
      const positions = [];
      const extent = () =>
        p.evaluate(() => {
          const el = daily.editor.canvas.element;
          return { offset: el.scrollTop, limit: el.scrollHeight - el.clientHeight };
        });
      await canvas.hover();
      for (let remaining = 48; remaining > 0; remaining -= 8) {
        const pos = await extent();
        positions.push(pos);
        const step = Math.max(1, Math.ceil((pos.limit - pos.offset) / Math.max(1, remaining - 1)));
        await repeat(8, () => p.mouse.wheel(0, step));
      }
      await a.frames();
      await idle();
      const end = await extent();
      positions.push(end);
      assert(end.offset > 0 && end.offset >= end.limit * 0.8, "Fast wheel did not reach the final region");
      return { positions };
    },
    "W-04": async () => {
      const count = Number(await label("目标页码").getAttribute("max"));
      assert(count > 1, "No estimated Word pages");
      const targets = [],
        landings = [];
      // This scenario has its own session, disposed before the next case.
      await p.evaluate(() => {
        const c = daily.editor.canvas,
          align = c.alignPage;
        daily.alignedPage = undefined;
        c.alignPage = function (page) {
          align.call(this, page);
          const index = daily.editor.getState().pageIndex;
          daily.alignedPage = {
            page: index + 1,
            version: this.layout.version,
            chunks: this.layout.page(index).chunkSlices.map((s) => s.chunkId),
          };
        };
      });
      // Background pagination can change the estimate between the two jumps.
      for (const end of [false, true]) {
        const n = await p.evaluate((end) => {
          const layout = daily.editor.canvas.layout,
            ids = layout.chunkIds;
          return layout.firstPageForChunk(end ? ids.at(-1) : ids[Math.floor(ids.length / 2)]) + 1;
        }, end);
        targets.push(n);
        landings.push(await goto(n));
      }
      landings.push(await goto(1));
      return { estimatedPages: count, targets, landings };
    },
    "W-05": () => zoom("Word 缩放", [75, 100, 125, 150, 100]),
    "W-06": async () => {
      for (const name of ["连续视图", "草稿视图", "页面视图"]) await click(button(name));
      await repeat(2, () => click(cmd("format-marks")));
    },
    "W-07": mode,
    "W-08": async () => {
      await focus();
      await type(60);
      await idle();
      assert(await p.evaluate(() => daily.editor.canvas.stage.textContent.includes("daily1234")));
    },
    "W-09": async () => {
      await focus();
      await ime(20);
    },
    "W-10": async () => {
      await focus();
      await key("End");
      await p.keyboard.insertText("跨页换行 Mixed text ".repeat(80));
      await idle();
      await a.frames();
      await canvas.hover();
      await ime(5, (i) => p.mouse.wheel(0, i % 2 ? -20 : 20));
    },
    "W-11": async () => {
      await focus();
      await key("ArrowRight");
      await repeat(15, async () => {
        await key("Enter");
        await key("Backspace");
      });
    },
    "W-12": async () => {
      await focus();
      await key("End");
      await repeat(50, () => key("Backspace"));
    },
    "W-13": async () => {
      const box = await canvas.boundingBox();
      await drag(null, 30, box.height, 60, await point());
    },
    "W-14": async () => {
      await focus();
      await key("ControlOrMeta+a");
      await idle();
      await p.evaluate(() => daily.probe.endSelectAll());
      await focus();
      await key("Shift+ArrowDown");
      await key("Shift+ArrowDown");
      await key("ControlOrMeta+c");
      await key("ArrowRight");
      await key("ControlOrMeta+v");
      await idle();
    },
    "W-15": async () => {
      await focus();
      await repeat(20, async () => {
        await key("Enter");
        await idle();
      });
      await history(20);
    },
    "W-16": async () => {
      await select();
      for (const id of ["bold", "italic"]) await click(cmd(id));
      await input(label("字号"), 16);
      for (const id of ["text-color", "align-center"]) await click(cmd(id));
      await click(button("标题 1"));
    },
    "W-17": async () => {
      await click(button("打开页面导航"));
      await label("页面缩略图").waitFor();
      await focus();
      await type(30);
      await scroll(60, 60, 30);
      await click(button("收起大纲"));
    },
    "W-18": async () => {
      if (!(await button("关闭批注").isVisible())) await click(button("批注"));
      await select();
      await tab("审阅");
      await click(cmd("comment"));
      await input(label("批注内容或回复"), "讨论范围", false);
      await click(button("发送"));
      await input(label("回复批注"), "已核对", false);
      await click(button("发送回复"));
      await focus();
      await type(12);
      await scroll(20, 60, 10);
    },
    "W-19": async () => {
      await click(button("替换"));
      await input(label("Word 查找内容"), "Project");
      await input(label("Word 替换内容"), "Review", false);
      await repeat(20, () => click(button("下一个匹配")));
      await click(button("替换当前"));
      await click(button("关闭查找"));
    },
    "W-20": async () => {
      await click(button("样式窗格"));
      const choices = label("文档样式列表").getByRole("option");
      await repeat(10, async (i) => {
        await p.evaluate(async (i) => {
          const h = daily.manifest.outline[i];
          await daily.editor.canvas.jumpToOutlineEntry(h);
        }, i);
        const { x, y } = await point("Daily report");
        await p.mouse.click(x, y);
        await choices.nth(i % 2).click();
        await click(button("应用"));
      });
      await click(button("关闭样式"));
    },
    "W-21": async () => {
      const { x, y } = await point("表格行");
      await p.mouse.click(x, y);
      await type(20);
      await tab("表格布局");
      await click(button("在下方插入行"));
      await click(button("删除行"));
    },
    "W-22": async () => {
      const handle = (axis) =>
        p.evaluate((axis) => {
          const c = daily.editor.canvas,
            box = c.element.getBoundingClientRect();
          for (const el of c.stage.querySelectorAll("[data-doffi-word-resize-" + axis + "]")) {
            const b = el.getBoundingClientRect(),
              x = b.x + b.width / 2,
              y = b.y + b.height / 2;
            if (
              y > box.top + 10 &&
              y < box.bottom - 40 &&
              el.contains(el.getRootNode().elementFromPoint(x, y))
            )
              return { x, y };
          }
          throw Error("No visible " + axis + " handle");
        }, axis);
      await drag(null, 25, 0, 30, await handle("column"));
      await a.frames();
      await drag(null, 0, 15, 20, await handle("row"));
    },
    "W-23": async () => {
      const picture = p.locator("[data-sdk-word-object]").first();
      await drag(picture, 40, 35, 30);
      await drag(label("缩放对象 se"), 22, 16, 30);
    },
    "W-24": async () => {
      await tab("审阅");
      await click(cmd("track-changes"));
      await focus();
      await repeat(15, async () => {
        await key("a");
        await key("Backspace");
      });
      await idle();
      await a.frames();
      for (const action of ["接受", "拒绝"]) {
        await click(cmd("next-revision"));
        await a.frames();
        await click(button(action));
        await click(cmd(action === "接受" ? "review-accept-current" : "review-reject-current"));
      }
    },
    "W-25": () =>
      remote(async () => {
        await focus();
        await type(40);
        await scroll(60, 60, 30);
      }),
    "W-26": async () => {
      await focus();
      await type(10);
      await scroll(20, 60, 10);
    },
  };
}
