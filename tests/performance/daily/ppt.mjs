import assert from "node:assert/strict";

export function ppt(a) {
  const {
    page: p,
    size,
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
  const slide = p.locator(".doffi-presentation-slide").first();
  const shape = p.locator('[data-presentation-object="geometry"]').first();
  const thumb = (n) => p.locator('[data-slide-chunk-id="slide.' + (n - 1) + '"]');
  const text = p.locator('[data-presentation-object="text"]').first();
  const edit = async () => {
    await text.dblclick({ position: { x: 42, y: 15 } });
    await p.locator('.doffi-presentation-slide [contenteditable="true"]').first().waitFor();
  };
  const shapes = () => click(thumb(2));
  const next = async (k) => {
    await key(k);
    await idle();
  };
  const index = () => p.evaluate(() => daily.editor.getState().activeSlideIndex);
  const background = () => slide.click({ position: { x: 8, y: 8 } });
  const move = async () => drag(shape, 45, 28, 40);
  const notes = label("演讲者备注");
  return {
    "P-02": async () => {
      await background();
      await repeat(20, () => next("PageDown"));
      assert.equal(await index(), 20);
    },
    "P-03": async () => {
      await repeat(4, async () => {
        await background();
        await next("End");
        assert.equal(await index(), size - 1);
        const strip = p.locator(".doffi-presentation-thumbnails");
        await strip.hover();
        const distance = await strip.evaluate((el) => (el.scrollHeight - el.clientHeight) / 2);
        await p.mouse.wheel(0, -distance);
        await click(thumb(Math.ceil(size / 2)));
        await background();
        await next("Home");
        assert.equal(await index(), 0);
      });
    },
    "P-04": () => wheel(p.locator(".doffi-presentation-thumbnails"), 120, 50, 0, 60),
    "P-05": async () => {
      await zoom("幻灯片缩放", [50, 75, 100, 150]);
      await click(button("幻灯片适应窗口"));
    },
    "P-06": mode,
    "P-07": async () => {
      await edit();
      await type(50);
      await idle();
      assert(await text.evaluate((el) => el.textContent.includes("daily1234")));
    },
    "P-08": async () => {
      await edit();
      await ime(15);
      await key("Escape");
    },
    "P-09": async () => {
      await edit();
      await key("ControlOrMeta+a");
      await input(label("字号"), 22);
      for (const id of ["bold", "font-color", "text-align-center", "text-bullet"]) await click(cmd(id));
    },
    "P-10": async () => {
      if (!(await notes.isVisible())) await click(cmd("notes"));
      await click(button("批注"));
      await notes.click();
      await type(30);
      await input(label("新批注"), "页面批注", false);
      await click(button("添加批注"));
      await shapes();
    },
    "P-11": async () => {
      await shapes();
      const target = p.locator('[data-presentation-object="geometry"]').nth(4);
      const box = await target.boundingBox();
      await drag(target, 25, 15, 40);
      assert.notEqual((await target.boundingBox()).x, box.x);
    },
    "P-12": async () => {
      await shapes();
      await p.locator('[data-presentation-object="geometry"]').nth(5).click();
      for (const handle of ["se", "rotate"])
        await drag(p.locator('[data-presentation-handle="' + handle + '"]').first(), 30, 26, 30);
    },
    "P-13": async () => {
      await shapes();
      const b = await slide.boundingBox();
      await drag(null, b.width - 18, b.height * 0.25, 45, { x: b.x + 9, y: b.y + 8 });
      assert.equal(await p.evaluate(() => daily.editor.getState().selectedObjects.length), 4);
      await drag(shape, 16, 30, 30);
    },
    "P-14": async () => {
      await shapes();
      await p.locator('[data-presentation-object="geometry"]').nth(6).click();
      await next("ControlOrMeta+d");
      await tab("对象格式");
      for (const id of ["front", "back", "align-center", "align-middle"]) await click(cmd(id));
    },
    "P-15": async () => {
      await edit();
      await repeat(5, async () => {
        await next("a");
        await next("Shift+ArrowLeft");
        await click(cmd("bold"));
        await next("ArrowRight");
      });
      await next("Escape");
      await shapes();
      const target = p.locator('[data-presentation-object="geometry"]').nth(2);
      await target.click();
      await repeat(5, async () => {
        await drag(p.locator('[data-presentation-handle="se"]').first(), 3, 4, 4);
        await drag(target, 4, 2, 4);
      });
      await history(20);
    },
    "P-16": async () => {
      await click(thumb(3));
      await p.locator("[data-presentation-table-cell]").first().dblclick();
      await type(6);
      await click(cmd("bold"));
      await key("Escape");
      await click(thumb(4));
      await p.locator('[data-presentation-object="chart"]').first().click();
      await tab("图表设计");
      await click(cmd("chart-data"));
      await label("图表系列 1 数值 1").press("ArrowUp");
      await click(button("确定"));
    },
    "P-17": async () => {
      await tab("设计");
      await p.evaluate(async () => {
        const strip = daily.strip;
        await strip.refresh();
        daily.themeBefore = new Set(daily.session.loadedChunkIds);
        daily.themeFrames = Array.from(
          strip.element.querySelectorAll("button[data-slide-chunk-id]"),
          (node) => [node.dataset.slideChunkId, strip.cache.get(node.dataset.slideChunkId)],
        );
        // A mounted thumbnail may retain its bitmap after the source slide
        // has been evicted. Its redraw needs that source, never other pages.
        for (const [id] of daily.themeFrames) daily.themeBefore.add(id);
      });
      await click(button("Helena"));
      await a.frames();
      const result = await p.evaluate(async () => {
        const strip = daily.strip;
        await strip.refresh();
        const delta = {
          updated: daily.themeFrames.filter(
            ([id, frame]) => strip.cache.get(id) && strip.cache.get(id) !== frame,
          ).length,
          warmed: daily.session.loadedChunkIds.filter((id) => !daily.themeBefore.has(id)),
        };
        delete daily.themeFrames;
        delete daily.themeBefore;
        return delta;
      });
      assert.deepEqual(result.warmed, [], "Theme change preloaded cold slides");
      assert(result.updated > 0, "No visible thumbnail redrawn");
    },
    "P-18": async () => {
      await click(cmd("add-slide"));
      await cmd("duplicate-slide").press("Enter");
      await idle();
      const order = () => p.evaluate(() => daily.session.getSlides().map((s) => s.chunkId));
      const before = await order();
      assert.equal(before.length, size + 2);
      await a.frames();
      const items = p.locator(".wb-ppt-thumbnails button[data-slide-chunk-id]");
      const [source, target] = await items.evaluateAll((nodes) => {
        const clip = nodes[0].closest(".doffi-presentation-thumbnails").getBoundingClientRect();
        const visible = nodes.filter((node) => {
          const box = node.getBoundingClientRect();
          return box.top >= clip.top && box.bottom <= clip.bottom;
        });
        return [visible[0].dataset.slideChunkId, visible[2].dataset.slideChunkId];
      });
      const item = (id) => p.locator('.wb-ppt-thumbnails button[data-slide-chunk-id="' + id + '"]');
      const bounds = await item(target).boundingBox();
      await item(source).dragTo(item(target), { targetPosition: { x: 10, y: bounds.height * 0.8 } });
      await idle();
      const expected = before.filter((id) => id !== source);
      expected.splice(expected.indexOf(target) + 1, 0, source);
      assert.deepEqual(await order(), expected, "Thumbnail drop did not reorder slides");
      await cmd("delete-slide").press("Enter");
      await idle();
      assert.equal(await p.evaluate(() => daily.editor.getState().slideCount), size + 1);
    },
    "P-19": async () => {
      await click(button("从当前幻灯片放映"));
      await p.getByRole("toolbar", { name: "幻灯片放映" }).waitFor();
      let animated = 0;
      await repeat(10, async (i) => {
        await next("ArrowRight");
        await p.waitForFunction((n) => daily.editor.getState().activeSlideIndex === n, i + 1);
        if (
          await p.evaluate(async () => {
            const done = daily.editor.stage.transitionFinished;
            if (!done) return false;
            await done;
            return true;
          })
        )
          animated++;
      });
      assert(animated > 0, "No transition played");
      await next("Escape");
    },
    "P-20": () =>
      remote(async () => {
        await shapes();
        await move();
        await click(thumb(1));
        await edit();
        await type(24);
        await key("Escape");
      }),
  };
}
