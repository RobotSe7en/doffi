import {
  createDocumentSession,
  createWordDocument,
  openDocument as openWordDocument,
} from "@doffi/core";
import { openSdkHost } from "./sdk-host.js";
import { importDocx } from "@doffi/office";
import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { expect, test } from "@playwright/test";
import type { Page } from "@playwright/test";
import { build } from "vite";
import type { DocumentInteractionRequest, EditProposal } from "@doffi/core";
import type { WorkbenchHost } from "./fixtures/workbench-host.js";

declare global {
  interface Window {
    workbenchHost: WorkbenchHost;
  }
}
let hostCode: string;
const report = [
  "manifest.json",
  "content.html",
  "styles.css",
  "metadata.json",
  "annotations.json",
].map(
  (path) =>
    [path, [...readFileSync(new URL("../../examples/report/" + path, import.meta.url))]] as [
      string,
      number[],
    ],
);
const exampleProposal = JSON.parse(
  readFileSync(new URL("../../examples/report.proposal.json", import.meta.url), "utf8"),
) as EditProposal;
async function mount(page: Page): Promise<void> {
  await openSdkHost(page);
  await page.addScriptTag({ type: "module", content: hostCode });
  await page.waitForFunction(() => !!window.workbenchHost);
  await page.evaluate((files) => window.workbenchHost.mount(files), report);
}
async function generated(page: Page): Promise<DocumentInteractionRequest> {
  await page.getByRole("button", { name: "生成请求", exact: true }).click();
  return page.evaluate(() => window.workbenchHost.view!.request()!);
}
function proposal(
  request: DocumentInteractionRequest,
  changes: Partial<EditProposal> = {},
): EditProposal {
  return {
    ...exampleProposal,
    requestId: request.requestId,
    documentId: request.documentId,
    baseRevision: request.baseRevision,
    ...changes,
  };
}
async function importProposal(page: Page, value: EditProposal): Promise<void> {
  await page.getByLabel("导入提案 JSON", { exact: true }).setInputFiles({
    name: "proposal.json",
    mimeType: "application/json",
    buffer: Buffer.from(JSON.stringify(value)),
  });
}
test.beforeAll(async () => {
  const result = await build({
    configFile: false,
    logLevel: "silent",
    build: {
      write: false,
      target: "es2022",
      lib: {
        entry: fileURLToPath(new URL("./fixtures/workbench-host.ts", import.meta.url)),
        formats: ["es"],
        fileName: "workbench-host",
      },
    },
  });
  if (!("output" in result) && !Array.isArray(result))
    throw new Error("Expected browser fixture build output");
  const output = Array.isArray(result) ? result.flatMap((entry) => entry.output) : result.output;
  hostCode = output.flatMap((item) => (item.type === "chunk" ? [item.code] : [])).join("\n");
});

test("public Word reading commands follow the active preview or editor without changing source or history", async ({ page }) => {
  await mount(page);
  const before = await page.evaluate(() => window.workbenchHost.session!.snapshot().html);
  for (const editing of [false, true, false]) {
    await page.evaluate(async editing => {
      await window.workbenchHost.view!.setEditing(editing);
      window.workbenchHost.view!.openWordNavigation("find");
    }, editing);
    const pane = page.getByRole("region", { name: editing ? "查找和替换" : "全文查找", exact: true });
    await pane.getByLabel("查找内容", { exact: true }).fill("第三季度");
    await pane.getByRole("button", { name: "1 · 第三季度", exact: true }).click();
    await page.evaluate(() => window.workbenchHost.view!.openWordNavigation("wordCount"));
    await expect(page.getByRole("region", { name: "字数统计", exact: true }).filter({ visible: true })).toContainText("字符数");
    expect(await page.evaluate(() => ({ html: window.workbenchHost.session!.snapshot().html,
      revision: window.workbenchHost.session!.snapshot().manifest.revision, steps: window.workbenchHost.session!.history().undoSteps })))
      .toEqual({ html: before, revision: 0, steps: 0 });
  }
  expect(await page.evaluate(() => window.workbenchHost.errors)).toEqual([]);
});

test("plain JS host exports a frozen two-annotation request, reviews a proposal, applies and undoes atomically", async ({
  page,
}, info) => {
  await mount(page);
  const request = await generated(page);
  expect(request.annotations).toHaveLength(2);
  expect(request.context.blocks.map((block) => block.nodeId)).toEqual(["n-title", "n-summary"]);
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "下载请求 JSON" }).click();
  const path = info.outputPath("request.json");
  await (await download).saveAs(path);
  expect(JSON.parse(readFileSync(path, "utf8"))).toEqual(request);
  await importProposal(page, proposal(request));
  await expect(page.getByLabel("提案差异", { exact: true })).toBeVisible();
  await expect(page.getByLabel("修改后").filter({ hasText: "第四季度" })).toHaveCount(1);
  expect(
    await page.evaluate(() => window.workbenchHost.session!.snapshot().manifest.revision),
  ).toBe(0);
  await page.getByRole("button", { name: "整批应用提案", exact: true }).click();
  await expect(page.getByLabel("会话状态")).toContainText("修订 1");
  expect(
    await page.evaluate(() => ({
      text: window.workbenchHost.session!.getNode("n-summary")!.text,
      statuses: window.workbenchHost.session!.getAnnotations().map((a) => a.status),
      history: window.workbenchHost.session!.history().undoSteps,
    })),
  ).toEqual({
    text:
      exampleProposal.operations[0]!.op === "replaceText"
        ? exampleProposal.operations[0]!.text
        : "",
    statuses: ["needs_reanchor", "resolved"],
    history: 1,
  });
  await page.getByRole("button", { name: "撤销", exact: true }).click();
  expect(
    await page.evaluate(() => window.workbenchHost.session!.getAnnotations().map((a) => a.status)),
  ).toEqual(["open", "open"]);
  await page.getByRole("button", { name: "重做", exact: true }).click();
  expect(
    await page.evaluate(() => window.workbenchHost.session!.snapshot().manifest.revision),
  ).toBe(3);
  expect(await page.evaluate(() => window.workbenchHost.errors)).toEqual([]);
});

test("choosing an annotation subset bounds the request, and rejecting a candidate changes nothing", async ({
  page,
}) => {
  await mount(page);
  await page
    .getByLabel("提交批注：改为第四季度完成，交付内容说明包含系统上线和用户培训。", { exact: true })
    .uncheck();
  const request = await generated(page);
  expect(request.annotations.map((a) => a.annotationId)).toEqual(["a-heading"]);
  await importProposal(
    page,
    proposal(request, {
      annotationIds: ["a-heading"],
      operations: [exampleProposal.operations[1]!],
    }),
  );
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
  await page.getByRole("button", { name: "拒绝提案", exact: true }).click();
  await expect(page.getByLabel("提案差异", { exact: true })).toBeHidden();
  expect(
    await page.evaluate(() => ({
      revision: window.workbenchHost.session!.snapshot().manifest.revision,
      history: window.workbenchHost.session!.history().undoSteps,
    })),
  ).toEqual({ revision: 0, history: 0 });
});

test("submission hands data to the host and host failure preserves document and annotations", async ({
  page,
}) => {
  await mount(page);
  await page.evaluate(() => {
    window.workbenchHost.failSubmission = true;
  });
  await page.getByRole("button", { name: "统一提交批注" }).click();
  await expect(page.getByRole("alert")).toContainText("host could not accept");
  expect(
    await page.evaluate(() => window.workbenchHost.session!.snapshot().manifest.revision),
  ).toBe(0);
  await page.evaluate(() => {
    window.workbenchHost.failSubmission = false;
  });
  await page.getByRole("button", { name: "统一提交批注" }).click();
  await expect(page.getByLabel("协作状态")).toContainText("请求已交给宿主");
  expect(
    await page.evaluate(() => ({
      requests: window.workbenchHost.requests.length,
      event: window.workbenchHost.events.at(-1),
      frozen: Object.isFrozen(window.workbenchHost.requests[0]!.context.blocks[0]),
    })),
  ).toEqual({ requests: 1, event: "annotationsSubmitted", frozen: true });
});

test("an external edit disables stale application while retaining proposal differences", async ({
  page,
}) => {
  await mount(page);
  const request = await generated(page);
  await importProposal(page, proposal(request));
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
  await page.evaluate(() => {
    const session = window.workbenchHost.session!;
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "report-demo",
        baseRevision: 0,
        operations: [{ op: "setStyle", nodeId: "n-title", property: "color", value: "red" }],
      }),
    );
  });
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeDisabled();
  await expect(page.getByLabel("提案差异", { exact: true })).toBeVisible();
  await expect(page.getByLabel("协作状态")).toContainText("请求已过期");
  await page.getByRole("button", { name: "拒绝提案", exact: true }).click();
  await importProposal(page, proposal(request));
  await expect(page.getByRole("alert")).toContainText("different document revision");
  expect(
    await page.evaluate(() => window.workbenchHost.session!.snapshot().manifest.revision),
  ).toBe(1);
});

test("one-candidate budgets support sequential reviews without hidden replacement capacity", async ({
  page,
}) => {
  await mount(page);
  await page.evaluate((files) => window.workbenchHost.mount(files, 1), report);
  const request = await generated(page),
    value = proposal(request);
  await importProposal(page, value);
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
  await expect(page.getByLabel("导入提案 JSON", { exact: true })).toBeDisabled();
  const code = await page.evaluate((value) => {
    try {
      window.workbenchHost.view!.loadProposal(window.workbenchHost.view!.request()!, value);
      return "success";
    } catch (error) {
      return (error as { code: string }).code;
    }
  }, value);
  expect(code).toBe("InvalidOperation");
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
  await page.getByRole("button", { name: "拒绝提案", exact: true }).click();
  await importProposal(page, { ...value, proposalId: "second" });
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
  expect(await page.evaluate(() => window.workbenchHost.session!.history().undoSteps)).toBe(0);
});

for (const deferred of [false, true]) {
  test(
    "host callback can return a proposal before submission completes: deferred=" + deferred,
    async ({ page }) => {
      await mount(page);
      await page.evaluate(
        ({ value, deferred }) => {
          window.workbenchHost.submissionProposal = value;
          window.workbenchHost.deferSubmission = deferred;
        },
        { value: exampleProposal, deferred },
      );
      await page.getByRole("button", { name: "统一提交批注" }).click();
      await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
      if (deferred) await page.evaluate(() => window.workbenchHost.release!());
      await expect
        .poll(() =>
          page.evaluate(
            () =>
              window.workbenchHost.events.filter((type) => type === "annotationsSubmitted").length,
          ),
        )
        .toBe(1);
      await expect(page.getByLabel("协作状态")).toContainText("提案已准备");
      expect(
        await page.evaluate(
          () => window.workbenchHost.events.filter((type) => type === "proposalReady").length,
        ),
      ).toBe(1);
      expect(
        await page.evaluate(() => window.workbenchHost.session!.snapshot().manifest.revision),
      ).toBe(0);
    },
  );
}

for (const action of ["整批应用提案", "拒绝提案"]) {
  test(
    "late handoff completion preserves a proposal's final status after " + action,
    async ({ page }) => {
      await mount(page);
      await page.evaluate((value) => {
        window.workbenchHost.submissionProposal = value;
        window.workbenchHost.deferSubmission = true;
      }, exampleProposal);
      await page.getByRole("button", { name: "统一提交批注" }).click();
      await expect(page.getByRole("button", { name: action, exact: true })).toBeEnabled();
      await page.getByRole("button", { name: action, exact: true }).click();
      const before = await page.getByLabel("协作状态").textContent();
      await page.evaluate(() => window.workbenchHost.release!());
      await expect
        .poll(() =>
          page.evaluate(
            () =>
              window.workbenchHost.events.filter((type) => type === "annotationsSubmitted").length,
          ),
        )
        .toBe(1);
      await expect(page.getByLabel("协作状态")).toHaveText(before!);
    },
  );
}

test("malicious, mismatched and out-of-scope proposal files leave state intact", async ({
  page,
}) => {
  await mount(page);
  const request = await generated(page);
  for (const value of [
    proposal(request, { requestId: "wrong" }),
    proposal(request, { operations: [{ op: "removeNode", nodeId: "n-item" }] }),
    proposal(request, {
      operations: [
        {
          op: "replaceFragment",
          nodeId: "n-summary",
          html: '<img src="https://example.com/private" onerror="bad()">',
        },
      ],
    }),
  ]) {
    await importProposal(page, value);
    await expect(page.getByRole("alert")).toBeVisible();
    expect(
      await page.evaluate(() => window.workbenchHost.session!.snapshot().manifest.revision),
    ).toBe(0);
  }
  await expect(page.locator('img[src^="https:"]')).toHaveCount(0);
});

test("unmount ignores late submission results and leaves the external session usable", async ({
  page,
}) => {
  await mount(page);
  await page.evaluate(() => {
    window.workbenchHost.deferSubmission = true;
  });
  await page.getByRole("button", { name: "统一提交批注" }).click();
  await page.waitForFunction(() => !!window.workbenchHost.release);
  expect(
    await page.evaluate(async () => {
      const host = window.workbenchHost;
      host.view!.dispose();
      host.release!();
      await Promise.resolve();
      await Promise.resolve();
      return {
        submitted: host.events.includes("annotationsSubmitted"),
        revision: host.session!.snapshot().manifest.revision,
      };
    }),
  ).toEqual({ submitted: false, revision: 0 });
  await expect(page.locator("iframe")).toHaveCount(0);
});

test("React Playground submits two annotations, loads a fixed proposal and downloads a reopenable result", async ({
  page,
}, info) => {
  await page.goto("/");
  await page.getByRole("button", { name: "打开报告协作样例" }).click();
  await expect(page.locator(".office-app")).toHaveAttribute("data-annotation-count", "2");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await page.getByRole("button", { name: "统一提交批注" }).click();
  await expect(page.getByText("Playground 已接收批注请求", { exact: false })).toBeVisible();
  await page.getByRole("button", { name: "载入固定示例提案" }).click();
  await expect(page.getByRole("button", { name: "整批应用提案" })).toBeEnabled();
  await page.getByRole("button", { name: "整批应用提案" }).click();
  await expect(page.locator(".office-app")).toHaveAttribute("data-revision", "1");
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "下载文档包" }).click();
  const path = info.outputPath("modified.zip");
  await (await download).saveAs(path);
  await page.getByLabel("打开文件").setInputFiles(path);
  await expect(page.locator(".office-app")).toHaveAttribute("data-revision", "1");
  await expect(
    page.frameLocator("iframe").locator('[data-node-id="n-summary"]'),
  ).toContainText("第四季度");
  await expect(
    page.frameLocator("iframe").locator('[data-node-id="n-title"]'),
  ).toHaveCSS("color", "rgb(31, 75, 153)");
});

test("Word metadata proposals show actual chart data and rich replies remain editable in the shared story session", async ({
  page,
}) => {
  const session = createDocumentSession(
    openWordDocument(createWordDocument({ documentId: "word-workbench" }), { kind: "document" }),
  );
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "word-workbench",
      baseRevision: 0,
      operations: [
        {
          op: "replaceText",
          nodeId: "paragraph-1",
          from: 0,
          to: 0,
          expectedText: "",
          text: "正文",
        },
        {
          op: "insertWordDrawing",
          nodeId: "paragraph-1",
          offset: 0,
          geometry: {
            x: 0,
            y: 0,
            width: 300,
            height: 180,
            rotation: 0,
            flipH: false,
            flipV: false,
          },
          layout: { mode: "inline" },
          object: {
            kind: "chart",
            chart: {
              kind: "column",
              legend: "none",
              showLabels: false,
              categories: ["甲"],
              series: [{ seriesId: "s", name: "收入", values: [1] }],
            },
          },
        },
        {
          op: "addAnnotation",
          annotation: {
            annotationId: "a",
            documentId: "word-workbench",
            baseRevision: 0,
            status: "open",
            anchor: { kind: "node", nodeId: "paragraph-1" },
            instruction: "修改图表",
          },
        },
      ],
    }),
  );
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "word-workbench",
      baseRevision: 1,
      operations: [
        {
          op: "addWordCommentReply",
          nodeId: "paragraph-1",
          annotationId: "a",
          html: "<p>回复正文</p>",
        },
      ],
    }),
  );
  await openSdkHost(page);
  await page.addScriptTag({ type: "module", content: hostCode });
  await page.waitForFunction(() => !!window.workbenchHost);
  await page.evaluate(
    (files) => window.workbenchHost.mount(files),
    [...session.serialize()].map(([path, bytes]) => [path, [...bytes]] as [string, number[]]),
  );
  const request = await generated(page),
    chart = request.context.metadata.word!.drawings!.find((drawing) => drawing.kind === "chart")!;
  await importProposal(page, {
    protocolVersion: 1,
    requestId: request.requestId,
    proposalId: "chart",
    documentId: "word-workbench",
    baseRevision: request.baseRevision,
    annotationIds: ["a"],
    summary: "更新收入",
    operations: [
      {
        op: "setWordChart",
        nodeId: chart.nodeId,
        changes: { series: [{ seriesId: "s", name: "收入", values: [8] }] },
      },
    ],
  });
  await expect(page.getByLabel("修改后").filter({ hasText: '"values": [\n        8' })).toHaveCount(
    1,
  );
  await page.getByRole("button", { name: "整批应用提案", exact: true }).click();
  await page.getByRole("button", { name: "撤销", exact: true }).click();
  await page.getByRole("button", { name: "编辑回复富文本", exact: true }).click();
  const frame = page.frameLocator('iframe[title="正文编辑"]');
  await expect(frame.locator("p")).toContainText("回复正文");
  await frame.locator("p").click();
  await page.keyboard.press("End");
  await page.keyboard.insertText("编辑");
  await expect(frame.locator("p")).toContainText("回复正文编辑");
  expect(await page.evaluate(() => window.workbenchHost.errors)).toEqual([]);
});


for (const appearance of ["default", "workspace"] as const) {
  test(`Phase 0 ${appearance}: one canvas, live typing/history and annotations survive repeated switches`, async ({ page }) => {
    await mount(page);
    await page.evaluate(async ({ files, appearance }) => {
      await window.workbenchHost.mount(files, 8, appearance);
    }, { files: report, appearance });
    const result = await page.evaluate(async () => {
      const { view, session } = window.workbenchHost;
      const shadow = view!.element.shadowRoot!;
      const frame = shadow.querySelector<HTMLIFrameElement>(".canvas-host iframe")!;
      const doc = frame.contentDocument!, root = doc.querySelector<HTMLElement>('[data-office-kind="document"]')!;
      const first = root.querySelector('[data-node-id="n-summary"]')!;
      const stage = shadow.querySelector<HTMLElement>(".shared-stage")!;
      stage.scrollTop = 30;
      const initialScroll = stage.scrollTop;
      const initial = session!.snapshot().html, switches: number[] = [];
      view!.setZoom(1.25);
      let parses = 0;
      const parse = DOMParser.prototype.parseFromString;
      DOMParser.prototype.parseFromString = function (...args) { parses++; return parse.apply(this, args); };
      for (let index = 0; index < 6; index++) {
        const start = performance.now();
        await view!.setEditing(index % 2 === 0);
        switches.push(performance.now() - start);
        if (shadow.querySelectorAll(".canvas-host iframe").length !== 1 ||
          frame.contentDocument !== doc || root.querySelector('[data-node-id="n-summary"]') !== first)
          throw new Error("The canvas or its source nodes were replaced on mode switch.");
        if (frame.style.transform !== "scale(1.25)") throw new Error("The shared zoom was lost.");
      }
      DOMParser.prototype.parseFromString = parse;
      const selection = doc.createRange();
      selection.selectNodeContents(first); selection.collapse(false);
      doc.getSelection()!.removeAllRanges(); doc.getSelection()!.addRange(selection);
      await view!.setEditing(true);
      const before = session!.getNode("n-summary")!.text;
      root.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "新增😀" }));
      await view!.setEditing(false);
      const after = session!.getNode("n-summary")!.text;
      session!.undo(); await Promise.resolve(); await view!.ready;
      const undone = session!.getNode("n-summary")!.text;
      session!.redo(); await Promise.resolve(); await view!.ready;
      await view!.setEditing(true);
      doc.querySelector<HTMLElement>('[data-office-kind="document"]')!.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "续" }));
      await view!.setEditing(false);
      const editedAgain = session!.getNode("n-summary")!.text;
      const interaction = shadow.querySelector<HTMLElement>(".interaction-host")!;
      return {
        switches, parses, before, after, undone, editedAgain,
        initialPreserved: initial === session!.snapshot().html,
        initialScroll, scroll: stage.scrollTop,
        sameFrame: frame.contentDocument === doc,
        readonly: doc.querySelector<HTMLElement>('[data-office-kind="document"]')!.contentEditable,
        annotations: interaction.shadowRoot?.querySelectorAll(".card").length ??
          interaction.firstElementChild?.shadowRoot?.querySelectorAll(".card").length,
        errors: window.workbenchHost.errors,
      };
    });
    expect(result.switches.every(ms => ms < 50)).toBe(true);
    expect(result.parses).toBe(0);
    expect(result.after).toBe(result.before + "新增😀");
    expect(result.undone).toBe(result.before);
    expect(result.editedAgain).toBe(result.after + "续");
    expect(result.initialPreserved).toBe(false);
    expect(result.sameFrame).toBe(true);
    expect(result.readonly).toBe("false");
    expect(result.annotations).toBe(2);
    expect(result.errors).toEqual([]);
  });
}


function pinPhase0Font(files: Map<string, Uint8Array>): void {
  const decoder = new TextDecoder(), encoder = new TextEncoder();
  const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
  const path = manifest.styles[0];
  files.set(path, encoder.encode(decoder.decode(files.get(path)) +
    '\narticle,p,h1,h2,h3,h4,h5,h6,span,ins,del{font-family:"Noto Serif CJK SC"!important}'));
}
const phase0Fonts = [{ family: "Noto Serif CJK SC", aliases: [], url: "/phase0-serif.woff2" }];
async function routePhase0Font(page: Page): Promise<void> {
  await page.route("**/phase0-serif.woff2", route => route.fulfill({
    path: "apps/playground/src/assets/word-fonts/serif-regular.woff2", contentType: "font/woff2",
  }));
}

test("Phase 0: inserting a 662-heading TOC evaluates once and paginates only between block rows", async ({ page }, info) => {
  test.setTimeout(60_000);
  const files = new Map(createWordDocument({ documentId: "phase0-toc" }));
  const decoder = new TextDecoder(), encoder = new TextEncoder();
  const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
  files.set(manifest.entrypoint, encoder.encode(decoder.decode(files.get(manifest.entrypoint)).replace("</section>",
    Array.from({ length: 662 }, (_, index) => `<h1 data-node-id="heading-${index}">第${index}章 标题</h1>`).join("") + "</section>")));
  pinPhase0Font(files);
  await routePhase0Font(page);
  await mount(page);
  await page.evaluate(async ({ files, fonts }) => window.workbenchHost.mount(files, 8, "workspace", fonts), { fonts: phase0Fonts, files: [...files].map(([path, bytes]) => [path, [...bytes]] as [string, number[]]) });
  await page.evaluate(async () => {
    await window.workbenchHost.view!.setEditing(true);
    window.workbenchHost.view!.focus();
    window.workbenchHost.view!.executeTextCommand({ type: "word", action: "toc" });
  });
  const start = Date.now();
  await page.getByRole("button", { name: "插入目录", exact: true }).click();
  const result = await page.evaluate(async () => {
    await window.workbenchHost.view!.ready;
    const report = await window.workbenchHost.view!.settled();
    const shadow = window.workbenchHost.view!.element.shadowRoot!;
    const frame = shadow.querySelector<HTMLIFrameElement>(".canvas-host iframe")!, doc = frame.contentDocument!;
    const rows = [...doc.querySelectorAll<HTMLElement>(".sdk-field-line")];
    const gaps = [...doc.querySelectorAll<HTMLElement>(".sdk-field-lines .sdk-page-gap")];
    const origin = doc.querySelector<HTMLElement>('[data-office-kind="document"]')!.getBoundingClientRect().top;
    const badRows = rows.filter(row => {
      const box = row.getBoundingClientRect(), y = (box.top - origin) * .75;
      const page = report.pages.find(page => y >= page.rect.y - .5 && y < page.rect.y + page.rect.height - .5);
      return !page || y < page.rect.y + page.setup.margins.top - 1 ||
        (box.bottom - origin) * .75 > page.rect.y + page.rect.height - page.setup.margins.bottom + 1;
    }).length;
    const state = window.workbenchHost.session!.snapshot();
    return { fontLoaded: [...doc.fonts].some(face => face.family === "Noto Serif CJK SC" && face.status === "loaded"), rows: rows.length, gaps: gaps.length, badRows,
      gapParents: gaps.every(gap => gap.parentElement?.classList.contains("sdk-field-lines")),
      fields: state.metadata.word!.fields.length, revision: state.manifest.revision,
      history: window.workbenchHost.session!.history().undoSteps,
      pages: report.pages.length, errors: window.workbenchHost.errors };
  });
  const elapsedMs = Date.now() - start;
  writeFileSync(info.outputPath("phase0-toc.json"), JSON.stringify({ ...result, elapsedMs }));
  expect(elapsedMs).toBeLessThan(1500);
  expect(result.fontLoaded).toBe(true);
  expect(result.rows).toBe(662);
  expect(result.gaps).toBeGreaterThan(0);
  expect(result.gapParents).toBe(true);
  expect(result.badRows).toBe(0);
  expect(result.fields).toBe(1);
  expect(result.revision).toBe(1);
  expect(result.history).toBe(1);
  expect(result.errors).toEqual([]);
});

test("Phase 0: 600 pages and 220 revisions switch without rebuilding the 73k-node source", async ({ page }, info) => {
  test.setTimeout(90_000);
  const files = new Map(createWordDocument({ documentId: "phase0-600-pages" }));
  const decoder = new TextDecoder(), encoder = new TextEncoder();
  const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
  const metadata = JSON.parse(decoder.decode(files.get(manifest.metadata)));
  metadata.word.revisions = Array.from({ length: 220 }, (_, index) => ({
    nodeId: `change-${index}`, sourceId: String(index), revisionId: `revision-${index}`,
    kind: index % 2 ? "delete" : "insert", author: "甲",
  }));
  const body = Array.from({ length: 600 }, (_, page) => {
    const revision = metadata.word.revisions[page];
    const tracked = revision ? `<${page % 2 ? "del" : "ins"} data-node-id="change-${page}">修订</${page % 2 ? "del" : "ins"}>` : "";
    return `<p data-node-id="page-${page}"${page ? ' style="break-before:page"' : ""}>${tracked}${Array.from({ length: 120 }, (_, run) => `<span data-node-id="run-${page}-${run}">文</span>`).join("")}</p>`;
  }).join("");
  files.set(manifest.entrypoint, encoder.encode(decoder.decode(files.get(manifest.entrypoint)).replace("</section>", body + "</section>")));
  files.set(manifest.metadata, encoder.encode(JSON.stringify(metadata)));
  pinPhase0Font(files);
  await routePhase0Font(page);
  await mount(page);
  await page.evaluate(async ({ files, fonts }) => window.workbenchHost.mount(files, 8, "workspace", fonts),
    { fonts: phase0Fonts, files: [...files].map(([path, bytes]) => [path, Buffer.from(bytes).toString("base64")] as [string, string]) });
  const result = await page.evaluate(async () => {
    const { view, session } = window.workbenchHost;
    const report = await view!.settled(), snapshot = session!.snapshot();
    const frame = view!.element.shadowRoot!.querySelector<HTMLIFrameElement>(".canvas-host iframe")!;
    const doc = frame.contentDocument!, first = doc.querySelector('[data-node-id="page-0"]');
    const editorCreatedBefore = view!.element.shadowRoot!.querySelector(".editing-host")!.childElementCount > 0;
    let parses = 0;
    const parse = DOMParser.prototype.parseFromString;
    DOMParser.prototype.parseFromString = function (...args) { parses++; return parse.apply(this, args); };
    const times: number[] = [];
    try {
      for (const editing of [true, false, true, false]) {
        const start = performance.now();
        await view!.setEditing(editing);
        times.push(performance.now() - start);
      }
    } finally { DOMParser.prototype.parseFromString = parse; }
    return { fontLoaded: [...doc.fonts].some(face => face.family === "Noto Serif CJK SC" && face.status === "loaded"), pages: report.pages.length, times, parses, editorCreatedBefore,
      sameDocument: frame.contentDocument === doc,
      sameSourceNode: doc.querySelector('[data-node-id="page-0"]') === first,
      unchanged: session!.snapshot() === snapshot,
      sourceNodes: doc.querySelectorAll("[data-node-id]").length,
      errors: window.workbenchHost.errors };
  });
  writeFileSync(info.outputPath("phase0-600.json"), JSON.stringify(result));
  await info.attach("phase0-600-pages", { body: JSON.stringify(result), contentType: "application/json" });
  expect(result.fontLoaded).toBe(true);
  expect(result.pages).toBe(600);
  expect(result.sourceNodes).toBeGreaterThan(72_000);
  expect(result.editorCreatedBefore).toBe(false);
  expect(Math.max(...result.times), JSON.stringify(result)).toBeLessThan(50);
  expect(result.parses).toBe(0);
  expect(result.sameDocument).toBe(true);
  expect(result.sameSourceNode).toBe(true);
  expect(result.unchanged).toBe(true);
  expect(result.errors).toEqual([]);
});

test("Phase 0: mode handoff flushes IME, takes the read-only caret and consumes a pending host transaction", async ({ page }) => {
  await mount(page);
  const result = await page.evaluate(async () => {
    const { view, session } = window.workbenchHost;
    const frame = view!.element.shadowRoot!.querySelector<HTMLIFrameElement>(".canvas-host iframe")!;
    const doc = frame.contentDocument!;
    function place(end: boolean): { root: HTMLElement; leaf: Text } {
      const root = doc.querySelector<HTMLElement>('[data-office-kind="document"]')!;
      const paragraph = root.querySelector('[data-node-id="n-summary"]')!;
      const walker = doc.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
      let leaf = walker.nextNode() as Text, next: Node | null;
      if (end) while ((next = walker.nextNode())) leaf = next as Text;
      const range = doc.createRange();
      range.setStart(leaf, end ? leaf.length : 0); range.collapse(true);
      doc.getSelection()!.removeAllRanges(); doc.getSelection()!.addRange(range);
      return { root, leaf };
    }
    const original = session!.getNode("n-summary")!.text;
    await view!.setEditing(true); place(true);
    await view!.setEditing(false); place(false);
    await view!.setEditing(true);
    doc.querySelector<HTMLElement>('[data-office-kind="document"]')!.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "前" }));
    const prefixed = session!.getNode("n-summary")!.text;
    await view!.setEditing(false);
    const snapshot = session!.snapshot();
    session!.commit(session!.prepare({ protocolVersion: 1,
      documentId: snapshot.manifest.documentId, baseRevision: snapshot.manifest.revision,
      operations: [{ op: "replaceText", nodeId: "n-summary", from: 0, to: 0, expectedText: "", text: "宿主" }],
    }));
    await view!.setEditing(true);
    const current = doc.querySelector('[data-node-id="n-summary"]')!.textContent;
    await Promise.all([view!.setEditing(false), view!.setEditing(true), view!.setEditing(false), view!.setEditing(true)]);
    const { root, leaf } = place(true);
    root.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
    root.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, inputType: "insertCompositionText", data: "中文", isComposing: true }));
    leaf.appendData("中文");
    root.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertCompositionText", data: "中文", isComposing: true }));
    await view!.setEditing(false);
    const after = session!.getNode("n-summary")!.text, source = session!.snapshot().html;
    return { original, prefixed, current, after, source,
      readonly: doc.querySelector<HTMLElement>('[data-office-kind="document"]')!.contentEditable,
      errors: window.workbenchHost.errors };
  });
  expect(result.prefixed).toBe("前" + result.original);
  expect(result.current).toBe("宿主" + result.prefixed);
  expect(result.after).toBe(result.current + "中文");
  expect(result.readonly).toBe("false");
  expect(result.source).not.toMatch(/data-office-editor|contenteditable|aria-multiline|user-select/);
  expect(result.errors).toEqual([]);
});


test("Phase 0 review: read-only cold open stays passive and editing restores numbering and accessibility", async ({ page }) => {
  const files = importDocx(new Uint8Array(readFileSync(new URL("../../examples/docx/01-text-numbering.docx", import.meta.url))), { documentId: "passive-preview" });
  await mount(page);
  await page.evaluate(async files => window.workbenchHost.mount(files, 8, "workspace"),
    [...files].map(([path, bytes]) => [path, Buffer.from(bytes).toString("base64")] as [string, string]));
  await expect(page.getByRole("button", { name: "文字划选", exact: true })).toBeVisible();
  await expect(page.getByRole("button", { name: "对象选择", exact: true })).toBeVisible();
  await expect(page.getByRole("button", { name: "矩形框选", exact: true })).toBeVisible();
  await expect(page.getByRole("combobox", { name: "预览缩放", exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const { view, session } = window.workbenchHost;
    const shadow = view!.element.shadowRoot!;
    const frame = shadow.querySelector<HTMLIFrameElement>(".canvas-host iframe")!;
    const doc = frame.contentDocument!;
    const passive = shadow.querySelector(".editing-host")!.childElementCount === 0 &&
      !doc.querySelector('[data-office-editor],[role="textbox"],[aria-multiline="true"],[data-sdk-number-text]');
    const markers = [...doc.querySelectorAll<HTMLElement>(".sdk-number-marker")];
    const before = markers.map(marker => marker.outerHTML);
    const snapshot = session!.snapshot();
    let fullIdScans = 0;
    const prototype = doc.defaultView!.Element.prototype;
    const query = prototype.querySelectorAll;
    prototype.querySelectorAll = function (selector: string) {
      if (selector === "[data-node-id]") fullIdScans++;
      return query.call(this, selector);
    };
    try {
      for (let index = 0; index < 2; index++) {
        await view!.setEditing(true);
        if (!doc.querySelector('[data-office-editor][role="textbox"]')) throw new Error("Input was not activated.");
        await view!.setEditing(false);
        if (doc.querySelector('[data-office-editor],[role="textbox"],[aria-multiline="true"],[data-sdk-number-text]'))
          throw new Error("Editing attributes leaked into the read-only canvas.");
        if (markers.some((marker, index) => marker.outerHTML !== before[index])) throw new Error("Numbering view was not restored.");
      }
    } finally { prototype.querySelectorAll = query; }
    return { passive, fullIdScans, markers: markers.length,
      unchanged: session!.snapshot() === snapshot, sameDocument: frame.contentDocument === doc,
      errors: window.workbenchHost.errors };
  });
  expect(result.passive).toBe(true);
  expect(result.markers).toBeGreaterThan(0);
  expect(result.fullIdScans).toBe(0);
  expect(result.unchanged).toBe(true);
  expect(result.sameDocument).toBe(true);
  expect(result.errors).toEqual([]);
  await expect(page.getByRole("button", { name: "文字划选", exact: true })).toBeVisible();
  await page.evaluate(() => window.workbenchHost.view!.setEditing(true));
  await expect(page.getByRole("button", { name: "文字划选", exact: true })).toBeHidden();
  await page.evaluate(() => window.workbenchHost.view!.setEditing(false));
  await expect(page.getByRole("button", { name: "文字划选", exact: true })).toBeVisible();
});

for (const retainedEditor of [false, true]) {
  test(`Phase 0 review: asynchronous read-only fonts are consumed once before editing (retained=${retainedEditor})`, async ({ page }) => {
    let release!: () => void, requested!: () => void;
    const pending = new Promise<void>(resolve => { release = resolve; });
    const started = new Promise<void>(resolve => { requested = resolve; });
    await page.route("**/phase0-late-serif.woff2", async route => {
      requested(); await pending;
      await route.fulfill({ path: "apps/playground/src/assets/word-fonts/serif-regular.woff2", contentType: "font/woff2" });
    });
    const files = new Map(createWordDocument({ documentId: "late-preview-font" }));
    const decoder = new TextDecoder(), encoder = new TextEncoder();
    const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
    files.set(manifest.entrypoint, encoder.encode(decoder.decode(files.get(manifest.entrypoint)).replace("</p>", "异步字体测试 ABC</p>")));
    await mount(page);
    await page.evaluate(async ({ files, retainedEditor }) => {
      await window.workbenchHost.mount(files, 8, "workspace", [{ family: "Late Phase0 Serif", aliases: [], url: "/phase0-late-serif.woff2" }]);
      if (retainedEditor) {
        await window.workbenchHost.view!.setEditing(true);
        await window.workbenchHost.view!.setEditing(false);
      }
      const session = window.workbenchHost.session!, snapshot = session.snapshot();
      session.commit(session.prepare({ protocolVersion: 1, documentId: snapshot.manifest.documentId,
        baseRevision: snapshot.manifest.revision,
        operations: [{ op: "setStyle", nodeId: "paragraph-1", property: "font-family", value: '"Late Phase0 Serif"' }],
      }));
      await Promise.resolve(); await window.workbenchHost.view!.ready;
    }, { files: [...files].map(([path, bytes]) => [path, [...bytes]] as [string, number[]]), retainedEditor });
    await started;
    release();
    await expect.poll(() => page.evaluate(() => {
      const doc = window.workbenchHost.view!.element.shadowRoot!.querySelector<HTMLIFrameElement>(".canvas-host iframe")!.contentDocument!;
      return [...doc.fonts].some(face => face.family === "Late Phase0 Serif" && face.status === "loaded");
    })).toBe(true);
    const result = await page.evaluate(async () => {
      const { view, session } = window.workbenchHost;
      await view!.ready; await new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
      const frame = view!.element.shadowRoot!.querySelector<HTMLIFrameElement>(".canvas-host iframe")!;
      const doc = frame.contentDocument!, paragraph = doc.querySelector('[data-node-id="paragraph-1"]')!;
      const root = doc.querySelector('[data-office-kind="document"]')!;
      const snapshot = session!.snapshot();
      let parses = 0;
      const parse = DOMParser.prototype.parseFromString;
      DOMParser.prototype.parseFromString = function (...args) { parses++; return parse.apply(this, args); };
      try {
        await view!.setEditing(true);
        view!.focus();
        // A paint and layout read also catch deferred whole-document replacement.
        await new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
        await view!.settled();
      } finally { DOMParser.prototype.parseFromString = parse; }
      return { parses, sameRoot: doc.querySelector('[data-office-kind="document"]') === root,
        sameParagraph: doc.querySelector('[data-node-id="paragraph-1"]') === paragraph,
        font: doc.defaultView!.getComputedStyle(paragraph).fontFamily,
        unchanged: session!.snapshot() === snapshot, errors: window.workbenchHost.errors };
    });
    expect(result.parses).toBe(0);
    expect(result.sameRoot).toBe(true);
    expect(result.sameParagraph).toBe(true);
    expect(result.font).toContain("Late Phase0 Serif");
    expect(result.unchanged).toBe(true);
    expect(result.errors).toEqual([]);
  });
}

// The historical private fixture stays outside Git. Supplying its path runs the
// same shared-canvas checks against the actual imported source and late fonts.
test("Phase 0 original DOCX: lazy first edit and post-font mode switches reuse the canvas", async ({ page }, info) => {
  const path = process.env.DOFFI_PHASE0_DOCX;
  test.skip(!path, "Set DOFFI_PHASE0_DOCX to the authorized stress-600p.docx path.");
  test.setTimeout(120_000);
  const files = importDocx(new Uint8Array(readFileSync(path!)), { documentId: "phase0-original-stress" });
  await routePhase0Font(page);
  await page.route("**/phase0-original-late.woff2", route => route.fulfill({
    path: "apps/playground/src/assets/word-fonts/serif-regular.woff2", contentType: "font/woff2",
  }));
  await mount(page);
  const coldStart = Date.now();
  await page.evaluate(async files => window.workbenchHost.mount(files, 8, "workspace", [
    { family: "Noto Serif CJK SC", aliases: ["宋体", "SimSun", "Calibri", "Cambria"], url: "/phase0-serif.woff2" },
    { family: "Late Phase0 Serif", aliases: [], url: "/phase0-original-late.woff2" },
  ]), [...files].map(([name, bytes]) => [name, Buffer.from(bytes).toString("base64")] as [string, string]));
  const coldMs = Date.now() - coldStart;
  const initial = await page.evaluate(async () => {
    const { view, session } = window.workbenchHost;
    const report = await view!.settled();
    const shadow = view!.element.shadowRoot!, iframe = shadow.querySelector<HTMLIFrameElement>(".canvas-host iframe")!;
    const doc = iframe.contentDocument!, snapshot = session!.snapshot();
    const node = doc.querySelector("[data-node-id]");
    const editorCreatedBefore = shadow.querySelector(".editing-host")!.childElementCount > 0;
    let parses = 0;
    const parse = DOMParser.prototype.parseFromString;
    DOMParser.prototype.parseFromString = function (...args) { parses++; return parse.apply(this, args); };
    const times: number[] = [];
    try {
      for (const editing of [true, false, true, false]) {
        const start = performance.now(); await view!.setEditing(editing); times.push(performance.now() - start);
      }
    } finally { DOMParser.prototype.parseFromString = parse; }
    return { pages: report.pages.length, sourceNodes: [...snapshot.html.matchAll(/data-node-id=/g)].length,
      revisions: snapshot.metadata.word!.revisions.length, times, parses, editorCreatedBefore,
      sameNode: doc.querySelector("[data-node-id]") === node, sameDocument: iframe.contentDocument === doc,
      unchanged: session!.snapshot() === snapshot,
      fontLoaded: [...doc.fonts].some(face => face.family === "Noto Serif CJK SC" && face.status === "loaded") };
  });
  // The inactive retained editor sees the font callback too. Only the active
  // read-only interaction may perform the font-driven update.
  await page.evaluate(async () => {
    const { session, view } = window.workbenchHost, snapshot = session!.snapshot();
    const nodeId = snapshot.metadata.word!.stories.find(story => story.kind === "main")!.rootNodeId;
    session!.commit(session!.prepare({ protocolVersion: 1, documentId: snapshot.manifest.documentId,
      baseRevision: snapshot.manifest.revision,
      operations: [{ op: "setStyle", nodeId, property: "font-family", value: '"Late Phase0 Serif"' }] }));
    await Promise.resolve(); await view!.ready;
  });
  await expect.poll(() => page.evaluate(() => {
    const doc = window.workbenchHost.view!.element.shadowRoot!.querySelector<HTMLIFrameElement>(".canvas-host iframe")!.contentDocument!;
    return [...doc.fonts].some(face => face.family === "Late Phase0 Serif" && face.status === "loaded");
  }), { timeout: 60_000 }).toBe(true);
  const afterFonts = await page.evaluate(async () => {
    const { view, session } = window.workbenchHost;
    await view!.ready; await view!.settled();
    const iframe = view!.element.shadowRoot!.querySelector<HTMLIFrameElement>(".canvas-host iframe")!, doc = iframe.contentDocument!;
    const root = doc.querySelector('[data-office-kind="document"]')!, snapshot = session!.snapshot();
    let parses = 0;
    const parse = DOMParser.prototype.parseFromString;
    DOMParser.prototype.parseFromString = function (...args) { parses++; return parse.apply(this, args); };
    const start = performance.now();
    await view!.setEditing(true);
    const elapsedMs = performance.now() - start;
    try {
      view!.focus();
      await new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
      await view!.settled();
    } finally { DOMParser.prototype.parseFromString = parse; }
    return { elapsedMs, parses, sameRoot: doc.querySelector('[data-office-kind="document"]') === root,
      unchanged: session!.snapshot() === snapshot, errors: window.workbenchHost.errors };
  });
  const result = { coldMs, initial, afterFonts };
  writeFileSync(info.outputPath("phase0-original-docx.json"), JSON.stringify(result, null, 2));
  await info.attach("phase0-original-docx", { body: JSON.stringify(result), contentType: "application/json" });
  expect(initial.pages).toBeGreaterThanOrEqual(600);
  expect(initial.sourceNodes).toBeGreaterThan(73_000);
  expect(initial.revisions).toBe(220);
  expect(initial.fontLoaded).toBe(true);
  expect(initial.editorCreatedBefore).toBe(false);
  expect(initial.parses).toBe(0);
  expect(Math.max(...initial.times), JSON.stringify(result)).toBeLessThan(50);
  expect(initial.sameNode && initial.sameDocument && initial.unchanged).toBe(true);
  expect(afterFonts.elapsedMs).toBeLessThan(50);
  expect(afterFonts.parses).toBe(0);
  expect(afterFonts.sameRoot && afterFonts.unchanged).toBe(true);
  expect(afterFonts.errors).toEqual([]);
});
