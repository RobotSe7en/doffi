import assert from "node:assert/strict";

export function excel(a) {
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
    remote,
  } = a;
  const grid = p.locator('[data-workbook-layer="interaction"]');
  const goto = (address) => input(label("名称框"), address);
  const point = (row, column, where = "center") =>
    p.evaluate(
      ({ row, column, where }) => {
        const surface = daily.editor.surface,
          rect = surface.element.getBoundingClientRect(),
          cell = surface.cellRect(row, column),
          scale = surface.screenScale;
        const x =
          where === "row"
            ? 14
            : cell.x +
              cell.width * (where === "column" || where === "fill" ? 1 : 0.5) -
              (where === "column" || where === "fill" ? 2 : 0);
        const y =
          where === "column"
            ? 10
            : cell.y +
              cell.height * (where === "row" || where === "fill" ? 1 : 0.5) -
              (where === "row" || where === "fill" ? 2 : 0);
        return { x: rect.left + scale * x, y: rect.top + scale * y };
      },
      { row, column, where },
    );
  const cell = async (row, column, double = false) => {
    const { x, y } = await point(row, column);
    if (double) await p.mouse.dblclick(x, y);
    else await p.mouse.click(x, y);
  };
  const series = async (count) => {
    await cell(2, 0);
    await repeat(count, async (i) => {
      await p.keyboard.type(String(310 + i));
      await key(i % 2 ? "Tab" : "Enter");
      await idle();
    });
  };
  const menu = async (trigger, id) => {
    await button(trigger).click();
    await click(p.locator('[role="menuitem"][data-command-id="' + id + '"]'));
  };
  return {
    "X-02": () => wheel(grid, 120, 60),
    "X-03": () => wheel(grid, 90, 36, 48),
    "X-04": () => wheel(grid, 90, 40, 0, 15),
    "X-05": () => {
      const names = size === 5000 ? ["Sheet2", "Sheet3", "Data"] : ["Sheet2", "Sheet3", "Sheet4", "Data"];
      return repeat(12, (i) => tab(names[i % names.length]));
    },
    "X-06": async () => {
      await goto("T" + (size - 1));
      await goto("A1");
    },
    "X-07": mode,
    "X-08": async () => {
      await cell(0, 0);
      await repeat(40, (i) => (i % 2 ? cell(i % 5, i % 4) : key("ArrowDown")));
    },
    "X-09": () => series(25),
    "X-10": async () => {
      await cell(1, 1, true);
      await label("编辑单元格").waitFor();
      await ime(10, (i) => p.mouse.wheel(0, i % 2 ? -10 : 10));
      await key("Enter");
      await idle();
      await label("公式栏").click();
      await ime(10, (i) => p.mouse.wheel(0, i % 2 ? -10 : 10));
      await key("Enter");
    },
    "X-11": () =>
      repeat(15, async (i) => {
        await goto("A1");
        await input(label("公式栏"), 100 + i);
      }),
    "X-12": async () => {
      await goto("A1:E20");
      await key("ControlOrMeta+c");
      await goto("I60");
      await key("ControlOrMeta+v");
      await idle();
      await goto("B3");
      await repeat(9, async (i) => {
        await p.keyboard.type(String(i));
        await key("Enter");
        await idle();
      });
      await history(10);
    },
    "X-13": async () => {
      const box = await grid.boundingBox(),
        start = await point(1, 1);
      await drag(null, box.x + box.width - 6 - start.x, box.y + box.height - 4 - start.y, 45, start);
    },
    "X-14": async () => {
      await goto("T2");
      await a.frames();
      const from = await point(1, 19, "fill"),
        to = await point(31, 19, "fill");
      await drag(null, 0, to.y - from.y, 30, from);
      assert.equal(await p.evaluate(() => daily.editor.getState().selection.to.row), 31);
    },
    "X-15": async () => {
      await drag(null, 40, 0, 30, await point(1, 2, "column"));
      await drag(null, 0, 20, 20, await point(2, 1, "row"));
    },
    "X-16": async () => {
      await goto("A60:J109");
      await click(cmd("bold"));
      await click(cmd("fill-color"));
      await button("边框").click();
      await click(cmd("border-all"));
      await click(cmd("numberPercent"));
      await click(cmd("wrap-text"));
      await menu("展开合并后居中", "merge-clear");
      await menu("展开合并后居中", "unmerge");
    },
    "X-17": async () => {
      await cell(2, 1);
      await repeat(5, async () => {
        for (const axis of ["row", "column"]) {
          await menu("插入", "insert-" + axis + "-before");
          await menu("删除", "delete-" + axis);
        }
      });
    },
    "X-18": async () => {
      await goto("Q4:R4");
      await menu("展开合并后居中", "unmerge");
      await goto("A1:T" + size);
      await tab("数据");
      await button("筛选").click();
      await button("条件筛选…").click();
      await input(label("显示值"), "1", false);
      await click(button("确定"));
      await click(cmd("clear-filter"));
      await button("排序").click();
      await button("添加条件").click();
      await label("顺序 2").selectOption("desc");
      await click(button("确定"));
      await key("ControlOrMeta+z");
    },
    "X-19": async () => {
      await click(button("查找"));
      await input(label("工作表查找"), "项目");
      await repeat(15, () => click(button("下一个匹配")));
      await input(label("替换为"), "计划", false);
      await click(button("替换"));
      await click(button("关闭查找"));
    },
    "X-20": async () => {
      await click(button("批注"));
      await click(button("下一条"));
      await goto("F2");
      await click(button("新建线程"));
      await input(label("批注正文"), "进度", false);
      await click(button("保存批注"));
      await click(button("回复"));
      await input(label("批注正文"), "收到", false);
      await click(button("保存批注"));
      await wheel(grid, 30, 40);
    },
    "X-21": () =>
      remote(async () => {
        await cell(1, 2);
        await type(12);
        await key("Enter");
        await wheel(grid, 60, 60);
      }),
    "X-22": async () => {
      await series(2);
      await wheel(grid, 35, 70);
      await a.frames();
      assert((await p.locator("[data-doffi-workbook-editor] *").count()) < 100, "Grid DOM grew past 99 nodes");
    },
  };
}
