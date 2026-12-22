# doffi v3 Wave B 本地验收

日期：2026-12-05（Asia/Shanghai）。代码基线 `feat/docx-perf-ux@81ec79f`；最终测试代码 `2d3b640b0e3c0c970f29870b775233dcd9490869`。本报告随后单独提交文档与证据，不改变被测运行代码。未 push，未修改 `main`。

## 签收口径

四线实现、共享接线、五项工程门禁、53 文件／405 项定向测试与最终 Playground 冒烟已完成。Node、PPT、XLSX 基准退出 0；Word 原脚本退出 **1**，唯一未达项为真实文档 661 项目录变体 **1,033.7ms**，高于原 `<1,000ms` 目标 **33.7ms**。用户于 2026-12-05 明确“实测多少？不要死磕1秒以内”，因此停止继续优化，将其作为已记录、非阻断偏差；**没有改写原阈值、原始 `passed:false` 或退出码，也没有重复运行挑选通过值**。662 项合成目录为 **856.5ms**。

所有其他本轮 Word 功能／性能断言均通过。两项历史单测仍有既有失败，不宣称全库全绿；本轮不执行 V1 物理切净，也不等同于架构 §7.2 完整矩阵签收。

## 分支、提交与文件清单

Step 0 共享契约独立提交 `6daa42ba`，其 build／boundaries／compat 通过后创建隔离 worktree。各线提交均保留，按 Word → Workbook → Presentation → Node 合入，再由 Lead 统一接线及修复交叉问题，没有 squash。

| 子线 | 分支 | 最后交付提交 | 主要实现提交 |
| --- | --- | --- | --- |
| Word 2.4 | `feat/v3-word-24` | `3579de273dac4e24437be792bbe6b0e4e42d9488` | `68790928`、`970fed98`、`4fda9aee`、`3579de27` |
| Workbook 3.2 | `feat/v3-workbook-32` | `b84c6df9a69400b68838920888c7ce0a495bdd6f` | `3a38ebf5`、`30274415` |
| Presentation 4.2 | `feat/v3-presentation-42` | `411221da62617c4b226b1af2bf0aa40e4893fe24` | `4a04b16a`、`4ed05bd4`、`6d22d55d`、`2bc6d652`、`411221da` |
| Node 5.1 | `feat/v3-node-51` | `f5f848e8978c6b9de656c358125f559cf6c27130` | `c554efde`、`8e95e824`、`e4e84ee3`、`ac3810c4` |

Word 分支因后续诊断已快进到被测合入提交 `2d3b640b`；未交付的 CSS 查询缓存诊断没有合入最终代码。Lead 的共享事务、字体／条件格式、打印桥接、TOC 复用及 Playground 接线也包含在最终代码中。四个 worktree 隔离；运行框架最多允许主代理加三个活跃子代理，因此实际实现按 **3+1 错峰**，没有声称四个子代理同时运行。

完整修改路径见 [文件清单](../evidence/v3-wave-b/files.json)，提交与运行来源见 [运行清单](../evidence/v3-wave-b/run-manifest.json)。冻结 V1 路径、两项历史测试与锁文件零改动，零文件删除；没有提交本地字体、stress 原件、dist 或 .cache。

## 已实现范围

- Word：四字体角色、标点／上下文间距／字符网格、表格例外与重复表头、脚注／尾注／页眉／页脚、原生导出重开；原子 TOC 刷新与保留永久 field ItemId；批量修订、批注高亮／回复／解决、跨虚拟页永久锚点。候选与实时测量共用 DOM 预算；仅在完整几何证明成立时增量回填页码，其他情况正常重排。
- Workbook：Worker 轴 RPC 与 DWV2 视口、双层标准 Canvas 2D、逻辑滚轴与百万行底端跳转、冻结／合并／条件格式与边框、唯一浮动 textarea、IME／TSV／填充／轴尺寸／筛选排序／补偿历史／协作。单元格没有 DOM。原子多单元格提交、原生 rich text／旧版及 x14 数据条和图标规则通过共享契约接线。
- Presentation：只挂当前页，±1 页只预热数据；母版／版式／主题／图片背景／自动适配文本、形状／连接线／表格／图表／组合；独立缩略图 LRU 与图表类型投影；原生音视频流 URL 优先，受控 Range 回退；对象／文本／备注与页操作、原子多对象 Undo、双模式协作与全屏。补充实测全部八向缩放、旋转、框选、对齐／层级、拒绝 hunk／分支、快速模式切换、排队远端输入和 Undo 期间新输入保护。
- Node：三格式导入／原生导出、只读 outline／semantic chunk、受控 Agent Op 与同步帧、合并／安全压缩、受管 Chromium PDF／PNG、无状态 CLI；保留原 converter／protocol。没有新增队列、鉴权、租户态、LLM、数据库或房间服务。

已落实用户两项口径：Word 按页切片必须持有匹配当前版本的精确分页映射，缺失时明确 `DocumentError`，不扫描正文前缀或猜页；旧 iconSet 的显式 cfvo 类型优先，保留 percent 总开关并输出 `legacy-percent-type-ambiguity`。

## 工程门禁与定向测试

以下均在代码 `2d3b640b0e3c0c970f29870b775233dcd9490869` 上退出 **0**，见 [门禁原始结果](../evidence/v3-wave-b/gates.json)：

| 命令 | 结果 |
| --- | --- |
| `pnpm build:packages` | 0 |
| `pnpm check:boundaries` | 0 |
| `pnpm check:compat` | 0 |
| `NODE_OPTIONS=--max-old-space-size=8192 pnpm exec tsc --project tsconfig.tools.json` | 0 |
| `pnpm --filter @doffi/playground build` | 0 |

四组按显式文件路径、`vitest run --maxWorkers=1` 串行执行，[全部文件参数](../evidence/v3-wave-b/target-files.json) 包含本轮所有新增／修改测试，原始报告分列 [Word](../evidence/v3-wave-b/tests-word.json)、[Workbook](../evidence/v3-wave-b/tests-workbook.json)、[Presentation](../evidence/v3-wave-b/tests-presentation.json)、[Node](../evidence/v3-wave-b/tests-node.json)。

| 子线 | 文件 | 测试 | 失败 | skipped |
| --- | ---: | ---: | ---: | ---: |
| word | 21 | 122 | 0 | 0 |
| workbook | 13 | 96 | 0 | 0 |
| presentation | 10 | 120 | 0 | 0 |
| node | 9 | 67 | 0 | 0 |
| 总计 | 53 | 405 | 0 | 0 |

历史两文件单独重跑 **33 项，31 通过，2 失败，0 skipped**，退出 1，见 [原始报告](../evidence/v3-wave-b/historical-tests.json)。`compact-history.test.ts` 的结构停车预算预期 1、实际 0；`workbook-display-locale.test.ts` 的 de-CH 分组直撇号与本机 Node 24 ICU 弯撇号不同。文件保持不变；它们没有混入“405 全过”的统计。

## 串行独占基准

严格按 Node → PPT → XLSX → Word 顺序运行，无其他构建、浏览器、测试或基准并发；每项结束 `git status -s` 均为空。[执行顺序／退出码／干净状态](../evidence/v3-wave-b/benchmarks.json) 保留原值。脚本默认仅写 stdout 与 .cache，本轮没有设置 `DOFFI_UPDATE_ACCEPTANCE=1`，没有使用 staged-core 替身。

冷开指从已准备 v3 分块包的 Session 打开到首帧／舞台就绪；源 fixture、原生导入与浏览器 bundle 准备另计。所有样本完整保留，不以最快值替换。

### Word

负载含 662 项 TOC／220 修订、跨页表格、图片的合成文档，以及用户指定的真实 stress 原件。原件实际有 **661 个标题且无原生 TOC**；第三项只在内存加入原生 TOC，不修改原件、不伪造第 662 项。

| 负载 | 物理页 | 冷开 ms | TOC ms | 打字最大 ms | 样式 ms | 合并 ms | 220 修订 ms | 模式最大 ms | 活跃 DOM 峰值 |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| synthetic-complex-1760-pages | 1805 | 157.2 | 856.5 | 7.9 | 29.1 | 27.2 | 12.7 | 0.9 | 6400 |
| stress-600p.docx | 598 | 134.0 | 不适用（原件无 TOC） | 14.6 | 17.9 | 23.9 | 132.0 | 1.1 | 5134 |
| stress-600p.docx:in-memory-native-TOC-variant | 617 | 117.3 | 1033.7 | 8.5 | 36.8 | 33.7 | 241.6 | 0.9 | 7328 |
| 原目标 | 1500–2000（合成） | <1500 | <1000 | <50 | <50 | <50 | <300 | <50 | <8000 |

热路径 `assetDigest=0`，批注锚点／回复／解决、修订记录清零、同画布零重建、复制／选择／IME／表格拖拽重开／协作与 dispose 均通过。唯一时间偏差按用户最新指示保留不阻断。见 [完整 Word 样本](../evidence/v3-wave-b/word.json)。

### Workbook

500,000×20＝10,000,000 实际单元格、5,000 公式，真实 Worker。冷开 **118.9ms <2000**；编辑＋重算＋重绘 **6.1ms <50**；模式 **0.4ms <50**，同 Canvas。活跃 DOM **15 <100**；帧间隔 p50／p95 **16.7／16.8ms**、360 个间隔／0 掉帧，视口绘制最大 **10.3ms <16**。第 1,048,576 行精确可达，逻辑滚轴没有 CSS 16M 高度撑开。

IME、冻结／合并、颜色／数据条／图标／斜线边框、填充、尺寸、筛选／排序、TSV／Undo、双模式协作与 dispose 全部硬断言通过，热摘要 0。见 [完整 Workbook 样本](../evidence/v3-wave-b/workbook.json)。

### Presentation

200 页、200 个 4096×2304 图片指针与 200 图表、10 音频／10 视频指针、母版继承。冷开 **85.4ms <1000**；冷跳第 150 页 **3.0ms <30**；全部测量切页最大 **3.1ms <30**；模式 **0.5ms**、同舞台。缩略图帧间隔 p50／p95 **16.7／16.7ms**、0 掉帧；受管媒体＋缩略图计费峰值 **42,211,674B <150,000,000B**；LRU **64**、可视缩略图 **12**，只挂一页。

图片指针使用一份去重图片内容，原生媒体样本为 16,044B WAV 与 732B WebM；冷开会读取图片及 poster，音视频正文走可播放 Range URL、整包 `readRange=0`。播放进度、中文 composition、导出重开、所有缓存／DOM 释放为 0、热摘要 0 已断言。缓存计费不等于浏览器 RSS，也不作为大视频 OOM 的实机证明。见 [完整 Presentation 样本](../evidence/v3-wave-b/presentation.json)。

### Node

| outline 负载 | 实测 ms（目标 <10） | 正文 readChunk | assetDigest |
| --- | ---: | ---: | ---: |
| document | 3.3 | 0 | 0 |
| presentation | 2.0 | 0 | 0 |
| workbook | 6.2 | 0 | 0 |

三格式 import → outline → semantic chunk → suggestion／direct Op → merge／compact → native export → PDF 完整闭环通过；只读切片摘要为 0，压缩边界恰好一次摘要。取消／超时／像素及输出预算与隔离 Context／Browser 清理由定向测试覆盖；生命周期关闭平衡。见 [Node 基准](../evidence/v3-wave-b/node.json) 与 [Node 定向报告](../evidence/v3-wave-b/tests-node.json)。

## Node 与浏览器分页对照、最终冒烟

对同一分块包比较实时 `VirtualizedWordCanvas` 与 Node 实际 PDF：复杂原生 TOC／跨页表格／脚尾注样本 **10／10 页**，真实中文字体样本 **1／1 页**。不仅页数相同，每页首尾源块、UTF-16 片段与 1/64 CSS px 几何边界均逐项相同，热摘要为 0；使用同一套授权字体。详见 [逐页原始边界](../evidence/v3-wave-b/node-browser-pagination.json)。此对照没有声称已对 598 页 stress 全本执行 PDF 对拍。

最终冒烟在 LAN HTTP（`isSecureContext=false`）下真实运行 Chromium：默认 V1 保留，`?word-v3=1`／`?workbook-v3=1`／`?presentation-v3=1` 三格式打开／编辑／保存、同画布切换、Word 打印、静态 **classic Worker** 全过，页面错误 0。见 [冒烟原始结果](../evidence/v3-wave-b/smoke.json)。

## 原始失败与验证边界

[优化前性能失败](../evidence/v3-wave-b/word-before-performance-fix.json)、[测量租约修复前失败](../evidence/v3-wave-b/word-before-lease-fix.json)、[最终独占原始结果](../evidence/v3-wave-b/word-final-attempt-1.json) 均保留。最终 1,033.7ms 没有被后来单次诊断／CPU 采样替换；停止的未交付 CSS 缓存诊断未进入最终代码。Word V1 只读切净盘点继续保留在 [2.4 清单](v3-phase2-4-acceptance.md)，供 Wave C 使用。

本机环境为 Apple M5、Node v24.16.0、Chromium 158.0.8127.108，使用现有授权本地字体及 OFL 回退，未下载或提交私有字体。本轮中文 IME 是真实 editable DOM 上的 composition 事件与 UTF-16 验证；没有 OS 输入法硬件实机、精确 Chrome 109／Firefox 115.40 ESR、原生 Word／Excel／PowerPoint／WPS 的实机验证声明。静态 ES2019 兼容门禁与 LAN HTTP 冒烟不替代这些未覆盖环境。既有 Phase 0 历史性能偏差和两项基线单测失败均未被本报告改写。

## Wave B.5 审计修复复验（a952d71f）

- **代码基线**：`feat/docx-perf-ux@a952d71f`（`fix(v3): resolve Wave B.5 audit findings`，共 26 个文件，覆盖 Core/Node/Workbook/Presentation/Word 审计 P0/P1/P2 修复与确定性回归测试；冻结 V1 路径零改动，两项历史基线测试未改动且不纳入统计）。
- **工程门禁与 CWD 独立检查**：`pnpm build:packages`、`pnpm check:boundaries`、`pnpm check:compat`、`NODE_OPTIONS=--max-old-space-size=8192 pnpm exec tsc --project tsconfig.tools.json`、`pnpm --filter @doffi/playground build` 均退出 **0**；`pnpm --filter @doffi/node exec vitest run --maxWorkers=1 tests/v3-word-pagination.test.ts` 通过（1/1）。
- **Wave B 定向测试（`vitest run --maxWorkers=1`，53 文件 / 412 项，0 失败，0 skipped）**：
  - `node`：9 文件 / 70 项通过；
  - `workbook`：13 文件 / 98 项通过；
  - `presentation`：10 文件 / 122 项通过；
  - `word`：21 文件 / 122 项通过。
- **串行独占冒烟与基准**：
  - LAN HTTP 冒烟（`node scripts/v3-wave-b-smoke.mjs`）：`passed: true`（`isSecureContext: false`，三格式打开/编辑/保存、static classic Worker、Word 打印 1 页、`errors: []`）。
  - Node（`node scripts/phase5-1-node-benchmark.mjs`）：`passed: true`，outline 实测 `document` **3.0ms**、`presentation` **1.9ms**、`workbook` **6.3ms**（正文 `readChunk: 0`、`assetDigest: 0`）。
  - Presentation（`node scripts/phase4-2-presentation-ui-benchmark.mjs`）：`passed: true`，冷开 **83.4ms**（<1000）、冷跳第 150 页 **3.1ms**（<30）、切页最大 **3.4ms**（<30）、模式 **0.4ms**、帧间隔 p50/p95 **16.7 / 16.7ms**（0 掉帧）、缓存峰值 **42,211,674B**（<150MB）、LRU **64**、可视缩略图 **12**、只挂 **1** 页、`hotAssetDigestCalls: 0`。
  - Workbook（`node scripts/phase3-2-workbook-ui-benchmark.mjs`）：`passed: true`，冷开 **107.3ms**（<2000）、编辑+重算 **4.3ms**（<50）、模式 **0.3ms**（<50）、帧间隔 p50/p95 **16.7 / 16.8ms**（`dropped: 0`）、活跃 DOM 峰值 **15**、`digest: 0`。
  - Word（`node scripts/phase2-4-word-acceptance.mjs`，退出码 **1**，原始指标见 [Wave B.5 Word 证据](../evidence/v3-wave-b5/word.json)）：

| 负载 | 物理页 | 冷开 ms | TOC ms | 打字最大 ms | 样式 ms | 合并 ms | 220 修订 ms | 模式最大 ms | 活跃 DOM 峰值 |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| synthetic-complex-1760-pages | 1805 | 153.6 | 760.3 | 6.3 | 29.4 | 27.2 | 14.0 | 0.8 | 6400 |
| stress-600p.docx | 598 | 132.0 | 不适用（原件无 TOC） | 15.0 | 19.6 | 26.0 | 134.1 | 1.2 | 5134 |
| stress-600p.docx:in-memory-native-TOC-variant | 617 | 127.7 | 1015.0 | 7.8 | 37.3 | 31.2 | 152.9 | 1.0 | 7328 |

  Word 合成复杂文档与未修改 `stress-600p.docx` 均整体 `passed: true`（热摘要 `digestCalls: 0`、`errors: []`）；原件内存 TOC 变体 `editor.passed: true`，唯一未达原阈值项仍为 661 项真实目录刷新 **1,015.0ms**（原目标 `<1,000ms`，较 Wave B 1,033.7ms 改善 18.7ms，维持用户 2026-12-05 明确认可的非阻断已记录偏差）。
