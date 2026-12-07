# v3 Wave C / C.5 本地交付与验收

## Wave C.5 收口（2026-12-07）

基于 `origin/feat/v3-wave-c@18943bba`，三个 Track 的清理与修复已实现，代码冻结点为 `ff66f606`。本轮按用户提供的 Apple M5 复测结论聚焦 Bug 与去重，不追逐 i3 跑分。以下记录本工作区的实际验收；**本机全库测试仍有三项性能失败，不能标记为全绿**。

### 实施范围与保留边界

- Core 删除六个孤立源文件，将 `schema-registry.ts` 从 923 行缩至 154 行；数组首错预检仅使用 Zod 公开类，再执行完整 `safeParse`，保留 128 MiB 下拒绝十万条非法批注的能力。
- 拆除 Kernel 投影源与 inline 输出预算的两条全局 WeakMap 通道，恢复隔离投影和统一响应校验。Manifest 使用唯一 Schema；JSON 与普通 KernelValue 共用一个迭代遍历；私有序列化合入 codec，公开入口显式导出原有 16 个 codec 符号。
- 修复表格审阅的宽度样式拼接、零宽缩放、外层删除优先级及存活单元格子树保留。回归覆盖自定义嵌套位置、无孤立 gap、一次撤销/重做整个审阅批次；零宽几何在 Kernel 审阅边界验证，原生元数据仍要求正列宽。
- 修复 section flow 内 words 下划线的段落扫描，以合成原生 DOCX 覆盖预览与编辑后的共享渲染；合并 Workbook Canvas 文字快慢路径的公共布局计算。
- Node 分别传递输入/输出预算，规范转换错误码，并将损坏的包、selector、vector 与转换配置 JSON 转为有类型的错误。测试覆盖 HTTP 400、子进程内输出上限，以及合法 PNG 输出大于输入预算。
- 删除 Playground 死图标文件与类型循环引用。临时消费宿主透传 `packageManager`；十处浏览器调用方接入现有 `scripts/playwright.mjs`，优先使用已安装的 Playwright 固定浏览器；CI 补充 Node 包目录独立分页检查。

Workbook 打印桥 V1 双哈希、Word block projection 的两行早退与对应测试，以及 `WordSharedDataSchema.safeParse(..., { jitless: true })` 均保持不变。根 `scripts/` 仍恰好 16 个文件；公开 `@doffi/core` 入口不含 `serializeOwnedManifest`，真实 tarball 消费也断言这一点。SDK 运行时没有增加系统浏览器探测，性能门槛与既有负载没有调整。

### 最终验证

实测环境：Ubuntu 25.10 x86_64、Intel Core i3-10100、Node.js 24.13.0、pnpm 10.28.2、Playwright Chromium 156.0.8078.4；`fonts/local/` 缺席。验收命令未手动设置 `DOFFI_BROWSER_EXECUTABLE`。

先执行 `tsc --build --clean tsconfig.json`，删除五包旧 `dist/` 与 `.cache/tsbuild`，再构建和检查；最终代码检查结果如下：

| 检查 | 结果 |
| --- | --- |
| `pnpm check:boundaries` | 退出码 0，0 违规 |
| `pnpm build` | 退出码 0，五包、Worker、Render browser 与 Playground 构建通过 |
| `pnpm check:compat` | 退出码 0，0 违规 |
| `NODE_OPTIONS=--max-old-space-size=8192 pnpm typecheck:built` | 退出码 0 |
| `pnpm exec vitest run --maxWorkers=1` | **1212 passed / 3 failed / 0 skipped**，112 个文件，310.40s，退出码 1 |
| 五个指定 Core 测试文件及 128 MiB OOM 断言 | 全部通过，包含于上述全库结果 |
| 真实 tarball 消费 | 4 项通过，包含于上述全库结果；无退役构建残留 |
| `pnpm --filter @doffi/node exec vitest run --maxWorkers=1 tests/v3-word-pagination.test.ts` | 1 passed / 0 failed / 0 skipped，9.83s，退出码 0 |
| `node scripts/v3-wave-b-smoke.mjs` | `passed: true`，三格式打开/编辑/下载、同画布切换、两个 classic Worker、Word 打印一页；页面错误 0，退出码 0 |
| `git diff --check`、Node 基准内层生成代码语法检查 | 通过 |

全库失败仍为以下未放宽的既有性能断言：

| 项目 | 本次实测 | 原门槛 |
| --- | ---: | ---: |
| Kernel 10,024 op / 5 副本 fuzz | 2863.61ms | <2000ms |
| Kernel 5000 次中间编辑 + 200 marks | 443.37ms | <250ms |
| 520 行表格分片测量 | 598.30ms | <400ms |

日志：`/tmp/doffi-c5-{boundaries,build,compat,types,tests,node-cwd,smoke}.log`。本轮没有重跑下方历史记录中的独立大规模基准，也没有将其历史失败改写为通过。变更仅提交在 `feat/v3-wave-c`；未 push、未改动 main、未发布 npm 包。

### Apple M5 独立复测（2026-12-07，`ab00b269` / 代码冻结点 `ff66f606`）

在 Apple M5（macOS arm64、Node.js `v24.16.0`、pnpm `10.28.2`、本机 Chrome `158.0.8127.108`、本地已有 `fonts/local/`）下重测，全程**未设置** `DOFFI_BROWSER_EXECUTABLE` 或 `DOFFI_CHROMIUM_EXECUTABLE`，未改动任何性能门槛与测试负载；外部真实压力文件仅通过仓库外 `DOFFI_STRESS_DOCX` 读取，未入库。仅验证 Chromium 路径；精确 Chrome 109、Firefox 115.40 ESR、原生 Office 与 OS IME 仍未实机验证。

| 检查 | 结果 |
| --- | --- |
| 清理后构建与静态门禁 | `tsc --build --clean tsconfig.json` + 删除 `packages/*/dist` 与 `.cache/tsbuild` → `pnpm check:boundaries`（0 违规）、`pnpm build`（582 个 ES2019 产物、7 个 Schema、2 个 Worker、Playground 356ms）、`pnpm check:compat`（0 违规）、`NODE_OPTIONS=--max-old-space-size=8192 pnpm typecheck:built`（退出码 0）；根 `scripts/` 保留 16 个文件 |
| `pnpm exec vitest run --maxWorkers=1` | **112/112 文件、1,215/1,215 用例全绿（0 失败、0 跳过，181.50s）**；含 `tests/package-consumption.test.ts`（4/4）、128 MiB OOM 检查及全部 21 个浏览器测试套件 |
| Node 包目录独立 `v3-word-pagination.test.ts` | **1/1 通过（4.85s）** |

五项独占串行基准实测（与原有阈值/负载一致）：

| 基准项 | 结果 | Apple M5 实测 |
| --- | --- | --- |
| `v3-wave-b-smoke.mjs` | **passed: true** | `defaultV3: true`，`secureContext: false`，2 个 classic Workbook Worker，`wordPrintPages: 1`，`errors: []` |
| `phase5-1-node-benchmark.mjs` | **passed: true** | 大纲 Word `1.87ms` / PPT `2.01ms` / XLSX `4.05ms`（均 `<10ms`，0 `readChunk`、0 `assetDigest`）；三格式完整闭环 DOCX `778.6ms` / XLSX `718.1ms` / PPTX `905.6ms` |
| `phase4-2-presentation-ui-benchmark.mjs` | **passed: true** | `coldOpenMs: 86.5`、`coldSlide150Ms: 3.0`、`modeSwitchMs: 0.9`、`frameP95Ms: 16.7`、`droppedFrames: 0`、`hotAssetDigestCalls: 0` |
| `phase3-2-workbook-ui-benchmark.mjs` | **passed: true** | `coldMs: 107.8`、`editMs: 3.6`、`modeMs: 0.4`、`frameP95: 16.8`、`dropped: 0`、`peakDom: 15`、`digest: 0` |
| `phase2-4-word-acceptance.mjs`（合成 1760 页） | **passed: true** | `coldMs: 156.5`、`tocMs: 448.0`、`styleMs: 14.0`、`mergeMs: 14.6`、`revisionsMs: 13.7`、`typingMaxMs: 5.6`、`reviewMaxMs: 7.6`、`modeMaxMs: 0.8`、`physicalPages: 1804`、`peakDom: 6396`、`digestCalls: 0` |
| `phase2-4-word-acceptance.mjs`（`stress-600p.docx` 原件） | **passed: true** | `coldMs: 119.9`、`styleMs: 15.9`、`mergeMs: 20.5`、`revisionsMs: 122.6`、`typingMaxMs: 13.2`、`reviewMaxMs: 13.4`、`modeMaxMs: 1.1`、`physicalPages: 598`、`peakDom: 3743`（editor `5134`）、`digestCalls: 0` |
| `phase2-4-word-acceptance.mjs`（`stress-600p.docx` 661 项内存 TOC 变体） | **passed: false** | editor `passed: true`（`typingMaxMs: 7.6`、`reviewMaxMs: 13.5`、`modeMaxMs: 0.9`）；complete `coldMs: 122.7`、`styleMs: 29.0`、`mergeMs: 20.9`、`revisionsMs: 130.4`、`physicalPages: 617`、`peakDom: 7328`、`digestCalls: 0`；**`tocMs: 1075.6`**（661 项 TOC 既有 ~1s 偏差，仍未通过 `<1000ms` 硬门槛，未放宽） |

## Wave C 原始交付记录（18943bba）

状态：公共入口切流和退役代码清理已实现，**Wave C 终极验收未通过，不能标记全部完成**。本轮最终验证结果见下表。未将性能失败改写为通过，未降低阈值或减少负载。按用户要求结束本轮调优。

## 环境与边界

本地实测 Ubuntu **25.10** x86_64、Intel Core i3-10100（4 核 8 线程）、约 22 GiB 内存、Node.js 24.13.0、pnpm 10.28.2。任务目标与 CI 为 Ubuntu 24.04，本次不构成 Ubuntu 24.04 实机验证。浏览器为 Playwright Chromium（Chrome for Testing 156.0.8078.4，build 1248）；私有 `fonts/local/` 缺席，使用仓库 OFL 字体。真实压力文件只通过 `DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx` 读取，未复制或提交进仓库。

精确 Chrome 109、Firefox 115.40 ESR、原生 Office 和 OS IME 本轮未实机验证。静态 ES2019 检查及当前 Chromium/LAN HTTP 结果不替代这些验证。

## 交付与物理清理

- Core 删除退役 Session、编辑契约和死算法，保留 v3 与原生编解码复用基础；表格修订覆盖整表删除、rowspan/colspan、grid gap 和 tableGrid 格式拒绝语义。
- Office 公开三格式 Chunk Codec；删除旧 XLSX HTML-chunk 适配器，保留 DOCX/PPTX 内部编解码基础。
- Render 抽出 decorate 和共享幻灯片绘制器，增加 v3 PPT 打印；Editor 仅公开三格式 v3 与三个 React 薄封装。
- Node 仅保留无状态 v3 API、CLI 和开发转换服务；Playground 默认进入三格式 v3，静态 classic Worker 与不安全 LAN HTTP 路径继续验证。
- 根脚本精确保留任务指定 16 项，根 tests 保留 4 项，原生 DOCX/PPTX/XLSX 示例与开源字体保留。授权文件和 prepack 机制保留。

| 区域 | 删除文件 |
| --- | ---: |
| Core | 222 |
| Office | 394 |
| Render | 84 |
| Editor | 186 |
| Node | 3 |
| Playground | 18 |
| 根 tests | 196 |
| 根 scripts | 138 |
| examples | 34 |
| playwright.config.ts | 1 |
| 合计 | 1276 |

相对起始 main，删除 1276 个文件、新增 18 个文件，**净删除 1258 个文件、187,591 行文本**（二进制不计入行数）。`document/assets.ts` 与 `export function assetDigest(` 签名保持不变；无旧 API 别名、兼容 wrapper 或双轨 URL 开关。无 `.cache/`、`dist/`、`fonts/local/` 或真实压力文件进入版本库。

## 最终代码验证

代码冻结点：`eb1d0429`。之后仅补充本验收文档和入口文档。

| 检查 | 最终结果 |
| --- | --- |
| `pnpm check:boundaries` | 通过，0 违规 |
| `pnpm build` | 通过，含五包、两个 Worker、Render browser 与 Playground |
| `pnpm check:compat` | 通过，0 违规 |
| `NODE_OPTIONS=--max-old-space-size=8192 pnpm typecheck:built` | 通过 |
| 全库 `vitest run --maxWorkers=1` | **1206 passed / 3 failed / 0 skipped**，113 个文件，306.46s |
| Node 包目录独立 `v3-word-pagination.test.ts` | 1 passed / 0 failed / 0 skipped，11.86s |
| 真实 tarball 消费 | 全库中的 4 项消费测试通过 |

最终全库失败均为未放宽的性能断言：

| 失败项 | 实测 | 原门槛 | 超出 |
| --- | ---: | ---: | ---: |
| Kernel 10,024 op / 5 副本 fuzz | 2060.49ms | <2000ms | 60.49ms |
| Kernel 5000 次中间编辑 + 200 marks | 280.56ms | <250ms | 30.56ms |
| 520 行表格分片测量 | 444.30ms | <400ms | 44.30ms |

日志：`/tmp/doffi-c-freeze-{boundaries,build,compat,types,tests,node-cwd}.log`；步骤记录 `.cache/wave-c-final-checks.json`。

Tarball 消费测试通过 `scripts/pack.mjs` 真实打包和安装全部五包，核验三份授权文本、7 个 Schema、两个 classic Worker 出口、三格式原生往返、Node 无状态入口和 CLI，并确认私有路径被 exports 拒绝。独立安装的 Vite 8 JS 宿主与 React 19 宿主构建，连同公开声明与 ES2019 产物扫描，纳入全库测试。

全库检查发现最后的 prepared-unit 缓存候选产生回归，已完整撤回；没有为保留候选而放宽断言。

## 串行烟测与基准

所有脚本独占、串行运行，未设置 `DOFFI_UPDATE_ACCEPTANCE=1`。所有原有性能门槛与负载保持不变。

| 脚本 | 结果 | 最终实测 |
| --- | --- | --- |
| v3-wave-b-smoke | **passed: true** | 默认三格式打开/编辑/下载；同画布切换；2 个 classic Workbook Worker；Word 打印 1 页；页面错误 0；`http://192.168.31.221:37239`，`isSecureContext=false` |
| phase5-1-node | **passed: false** | Word/PPT/XLSX 大纲 9.08 / 6.32 / **11.42ms**；门槛均 <10ms；全部 0 body reads、0 digest |
| phase4-2-presentation-ui | **passed: true** | 首屏 223.3ms、冷跳第 150 页 11.7ms、切模式 1.9ms、frame p95 16.8ms、掉帧 1、媒体峰值 42,211,674B、64 位图/12 缩略图 DOM、1 活跃 slide、digest 0、音视频 Range 播放通过 |
| phase3-2-workbook-ui | **passed: true** | 50 万行 ×20 列，真实 1000 万单元格、5000 公式；首屏 359.5ms、编辑 13.2ms、切模式 0.5ms；120 次 paint 平均 3.81ms / 最大 7.8ms；frame p95 16.8ms、掉帧 0；DOM 15；digest 0 |
| phase2-4-word | **passed: false** | 三组压力结果如下，外部原件实际运行，`stagedCore=false` |

Node 因 XLSX 大纲读取超出 10ms 而在大纲阶段结束，最终运行的 `pipelines=[]`；后续 Node 基准流水线没有执行，不能以此前通过结果代替。三格式 Codec 重开、Node 渲染与宿主打包仍由本轮通过的单测/打包检查分别覆盖。

Word 完整文档实测：

| 负载 | 冷开 ms | TOC ms | 样式 ms | 合并 ms | 全修订 ms | 物理页数 |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| 合成 1760 页，662 项 TOC/220 修订 | 398.9 | **1683.0** | **60.1** | **56.7** | 45.8 | 1803 |
| 外部 stress-600p 原件 | 438.8 | 无原生 TOC | **85.0** | **78.5** | **321.5** | 811 |
| 原件内存 TOC 变体，661 项 | 411.6 | **1298.4** | **101.7** | **93.2** | **413.0** | 839 |
| 原门槛 | <1500 | <1000 | <50 | <50 | <300 | 合成 1500～2000 |

Word Editor 实测：

| 负载 | 输入最大 ms（<50） | 建议审阅最大 ms（<30） | 模式切换最大 ms（<50） |
| --- | ---: | ---: | ---: |
| 合成负载 | 22.1 | **33.3** | 3.1 |
| 外部原件 | **81.4** | **48.3** | 4.9 |
| 内存 TOC 变体 | 23.5 | **48.0** | 3.4 |

三组 Word 均报告锚点、批注线程、修订清零、撤销/重做、剪贴板、选择与组合输入等已检查布尔项通过，页面错误 0、热路径 digest 0；完整文档 DOM 峰值分别 6396/2380/7253，均 <8000。上述仍有多项硬门槛失败，因此本轮没有将 661 项 TOC 结果自动豁免为已允许的“轻微超时”。组合输入是 Chromium 合成事件，不能替代 OS IME。

日志：`/tmp/doffi-c-freeze-bench-{smoke,node,presentation,workbook,word}.log`。原始报告位于 `.cache/v3-wave-b/smoke.json`、`.cache/phase5-1-node/node.json`、`.cache/phase4-2-presentation-ui/metrics.json`、`.cache/v3-phase3-2/metrics.json`、`.cache/v3-phase2-4/metrics.json`；均不入 Git。

## 本地提交

以下均为本地 commit；`main` 与起始 `origin/main` 保持 `a0573aacf72074ed021a24d457335e855fabadb9`，未 push、未发布 npm 包。按 C3 → C1 → C2 → C4 汇合，后续交叉依赖、兼容、打包和性能修复分别提交。

```text
916f93e6 feat(v3): lock Wave C print and React contracts
09c02447 refactor(editor): remove V1 and expose thin v3 React editors
dd2ba51f refactor(node): expose only stateless v3 document APIs and CLI
0f70abed refactor(core): remove retired sessions and keep v3 structural review
486bd4aa refactor(office): expose chunk codecs and retire HTML workbook adapters
8eb9e7be refactor(playground): make v3 the default three-format workspace
e7930619 refactor(render): retire V1 views and share v3 presentation print painting
a18849ed fix(v3): remove cross-track retired contract dependencies
7a8d823f fix(compat): keep exact numeric formatting within ES2019 syntax
121d5f7d refactor(v3): retire repository V1 assets and verify packed public hosts
9117951e chore(v3): retire monolithic document examples
a2024abf perf(render): batch paginated Word units and reuse row projections
34d80264 fix(pack): run real host acceptance through pnpm exec
b6372d29 perf(core): bound text indexing and compact Peritext context work
1e7697c4 fix(render): invalidate subpixel prefixes and separate print page quotas
a53f5867 fix(office): remove the retired monolithic import result type
72bd02fa perf(core): serialize owned manifests without revalidating their indices
accd1c4e perf(core): read typed workbook styles without reparsing the catalog
dd57c3f2 perf(core): avoid cloning parsed manifest entries and cold Word schema JIT
3322d353 perf(node): build outline summaries without temporary spreads
7303afc2 perf(core): avoid repeated Word revision scans
170d4c53 perf(render): compare Word language inputs without JSON serialization
8baebbef perf(editor): reuse Word pages and caret fragment leases
64270712 perf(render): reuse exact Word projection font requests
3cd4c9af perf(render): batch workbook Canvas text state and fitting glyphs
99dc1077 perf(render): preserve unchanged paragraph language projections
3e3b889d perf(core): combine inline projection ownership and transport budgets
e9c1d84b fix(node): honor portable Chromium executable environment options
e1d4551a perf(render): reuse inert prepared Word measurement units
24631d89 Revert "perf(render): reuse inert prepared Word measurement units"
eb1d0429 test(v3): align manifest cache verification with owned serialization
```
