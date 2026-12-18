import assert from "node:assert/strict";

export function actions(page, cdp, format, size) {
  const key = (value) => page.keyboard.press(value);
  const idle = () => page.evaluate(() => daily.idle());
  const frames = () =>
    page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  const label = (name) => page.getByLabel(name, { exact: true }).first();
  const button = (name) => page.getByRole("button", { name, exact: true }).first();
  const cmd = (id) => page.locator('[data-command-id="' + id + '"]:visible').first();
  const tab = (name) => page.getByRole("tab", { name, exact: true }).first().click();
  const click = async (item) => {
    await item.click();
    await idle();
  };
  const input = async (field, text, submit = true) => {
    await field.click();
    await key("ControlOrMeta+a");
    await page.keyboard.insertText(String(text));
    if (submit) await key("Enter");
    await idle();
  };
  const type = (n, delay = 35) =>
    page.keyboard.type("daily1234".repeat(Math.ceil(n / 9)).slice(0, n), { delay });
  async function repeat(n, fn) {
    for (let i = 0; i < n; i++) await fn(i);
  }
  const wheel = async (locator, n, y = 60, x = 0, cycle = 0) => {
    const box = await locator.boundingBox();
    await page.mouse.move(box.x + box.width * 0.56, box.y + box.height * 0.6);
    await repeat(n, async (i) => {
      const direction = cycle && Math.floor(i / cycle) % 2 ? -1 : 1;
      await page.mouse.wheel(x * direction, y * direction);
    });
    await idle();
  };
  async function drag(locator, dx, dy, steps, position) {
    if (locator) {
      await locator.scrollIntoViewIfNeeded();
      const box = await locator.boundingBox();
      assert(box, "Invisible drag target");
      position = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
    }
    const { x, y } = position;
    await page.mouse.move(x, y);
    await page.mouse.down();
    try {
      await page.mouse.move(x + dx, y + dy, { steps });
    } finally {
      await page.mouse.up();
    }
    await idle();
  }
  async function ime(count, during) {
    const before = await page.evaluate(() => (window.imeCounts ??= { start: 0, end: 0, input: 0 }));
    await page.evaluate(() => {
      if (window.imeInstalled) return;
      window.imeInstalled = true;
      window.addEventListener("compositionstart", () => imeCounts.start++, true);
      window.addEventListener("compositionend", () => imeCounts.end++, true);
      window.addEventListener(
        "beforeinput",
        (e) => {
          if (e.inputType === "insertCompositionText") imeCounts.input++;
        },
        true,
      );
    });
    await repeat(count, async (i) => {
      for (const text of ["z", "zhong", "中文"]) {
        await cdp.send("Input.imeSetComposition", {
          text,
          selectionStart: text.length,
          selectionEnd: text.length,
        });
        await page.evaluate(() => new Promise(requestAnimationFrame));
      }
      await during?.(i);
      await cdp.send("Input.insertText", { text: "中文" });
      await idle();
    });
    const after = await page.evaluate(() => imeCounts);
    assert.equal(after.start - before.start, count, "Missing compositionstart");
    assert.equal(after.end - before.end, count, "Missing compositionend");
    assert(after.input - before.input >= count * 3, "Missing IME candidates");
  }
  async function mode() {
    await repeat(10, async (i) => {
      if (format !== "word") await button("文件菜单").click();
      await page
        .getByRole(format === "word" ? "button" : "menuitem", {
          name: i % 2 ? "切换编辑" : "切换查看",
          exact: true,
        })
        .click();
      await page.waitForFunction(
        (m) => document.querySelector(".doffi-wb-root").dataset.mode === m,
        i % 2 ? "edit" : "readonly",
      );
    });
    if (format === "ppt") assert(await page.evaluate(() => daily.editor.stage.slide === daily.initialSlide));
  }
  async function zoom(name, values) {
    const range = label(name);
    if (format === "word") {
      for (const value of values) {
        const diff = value - Number(await range.inputValue());
        await repeat(Math.abs(diff) / 25, () => click(button(diff > 0 ? "放大" : "缩小")));
        await page.waitForFunction(
          (v) => Number(document.querySelector('[aria-label="Word 缩放"]').value) === v,
          value,
        );
      }
      return;
    }
    for (const value of values) {
      const target = await range.evaluate((el, v) => {
        const b = el.getBoundingClientRect();
        return { x: b.x + 8 + ((b.width - 16) * (v - el.min)) / (el.max - el.min), y: b.y + b.height / 2 };
      }, value);
      await page.mouse.click(target.x, target.y);
      await idle();
      await frames();
      const diff = value - Number(await range.inputValue());
      assert(Math.abs(diff) < 10, "Zoom control delta " + diff);
      await repeat(Math.abs(diff), () => range.press(diff > 0 ? "ArrowRight" : "ArrowLeft"));
      await idle();
    }
  }
  async function history(n) {
    for (const action of ["z", "y"])
      await repeat(n, async () => {
        await key("ControlOrMeta+" + action);
        await idle();
      });
  }
  async function remote(run) {
    await page.evaluate(() => daily.startRemote());
    try {
      await run();
    } finally {
      assert((await page.evaluate(() => daily.stopRemote())) > 0, "No concurrent writes");
    }
  }
  return {
    page,
    size,
    key,
    idle,
    frames,
    label,
    button,
    cmd,
    tab,
    click,
    input,
    type,
    repeat,
    wheel,
    drag,
    ime,
    mode,
    zoom,
    history,
    remote,
  };
}
