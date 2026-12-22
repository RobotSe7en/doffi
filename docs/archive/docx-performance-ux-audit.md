# DOCX 性能、资源利用与交互体验审计报告

本文记录对 `doffi` 当前 DOCX 读取、渲染分页、编辑事务、导出以及 Playground 工作台全部已实现功能的实测结果、根因定位、三阶段优化路线与第一至第三阶段优化的完整实测对比。

- 测试基准：`main@9387e1c`
- 覆盖范围：
  - SDK / Node 微基准（20 页、60 页、600 页合成文档）
  - Playground 浏览器真实操作压测（冷启动、样例文档 `01-text-numbering.docx`、`02-table-merges.docx`、`08-comments-revisions.docx`、`09-chinese-fonts.docx`、`季度项目报告` 以及 20 页/60 页/600 页合成文档；包含纯中文输入、中英切换输入、回车换行、退格/Delete 删改、列表缩进、批注锚点内输入、修订模式与审阅操作、表格/公式/排序、分页/连续/大纲/阅读/分屏视图切换、页眉双击、查找替换、Undo/Redo、导出 DOCX/ZIP/PDF/PNG 与 AI 请求/提案）
  - 源码静态链路审计

---

## 1. 测试样本与环境

| 样本 / 用例 | 规模与特征 | 说明 |
| --- | --- | --- |
| `01-text-numbering.docx` | 样例文档（单页级） | 文本、编号、样式；指定字体 `Noto Sans CJK SC` |
| `02-table-merges.docx` | 样例文档 | 合并单元格、表格设计/布局、排序与公式 |
| `08-comments-revisions.docx` | 样例文档 | 批注线程与文本插入/删除修订 |
| `09-chinese-fonts.docx` / `季度项目报告` | 样例文档 | 中文字体、插图、水印、图表、目录、域与长文档布局 |
| `stress-medium-20p.docx` | 9.0 KB ZIP，约 19 页 | 合成中等文档：多节、多段落、表格、批注、修订、页眉页脚与 PNG |
| `stress-large-60p.docx` | 16.6 KB ZIP，约 60 页 | 合成大型文档：更大节/段落/表格/批注密度 |
| `stress-600p.docx` | 82.9 KB ZIP，`word/document.xml` 3.31 MB，600 页级 | 220 节、每节 12 段、每 2 节 1 个 6 行合并单元格表格（共 110 表）、110 条批注、220 条修订、页眉页脚 `PAGE`/`NUMPAGES` 与 PNG 图片 |

---

## 2. 基线实测数据（优化前）

### 2.1 SDK / Node 基准（`main@9387e1c`）

| 指标 | 20 页 (`stress-medium-20p.docx`) | 60 页 (`stress-large-60p.docx`) | 600 页 (`stress-600p.docx`，放宽 limits) |
| --- | --- | --- | --- |
| ZIP 体积 | 9.0 KB | 16.6 KB | 82.9 KB (`document.xml` 3.31 MB) |
| `content.html` 体积 | 0.43 MB | 1.55 MB | **12.03 MB** |
| `styles.css` / `meta` / `ann` | 0.04 / 0.12 / 0.01 MB | 0.14 / 0.43 / 0.03 MB | 0.43 / 1.35 / 0.06 MB |
| HTML 总节点数 | 3,090 | 10,976 | **73,687** |
| 内联 `data-word-script` `style` 数 | 1,529 | 5,403 | **44,692** |
| 空 `style=""` 属性数 | 1,305 | 4,725 | **22,827** |
| 表格上下文规则数 (`.wt-*`) | — | — | **44,000**（110 表） |
| `importDocx` | 91.68 ms | 155.87 ms | 1,013.32 ms（默认 limits 失败） |
| `openDocument` | 35.73 ms | 77.74 ms | 564.88 ms |
| 同脚本叶子快速输入 (`fastLeafType`) | avg 0.80 ms / max 2.80 ms | avg 1.12 ms / max 4.10 ms | avg 3.78 ms / max 6.29 ms |
| 跨脚本回退输入 (`mixedScriptFallback`) | avg 48.76 ms / max 68.61 ms | avg 146.66 ms / max 208.15 ms | **avg 1,253.48 ms / max 1,649.59 ms** |
| 回车插段 (`enterInsertPara`) | avg 26.63 ms / max 27.08 ms | avg 82.91 ms / max 83.81 ms | **avg 759.74 ms / max 781.03 ms** |
| 加粗 (`toggleBold`) | avg 26.95 ms / max 27.59 ms | avg 84.55 ms / max 86.17 ms | **avg 787.57 ms / max 843.04 ms** |
| 批注内输入 (`typeInCommentedPara`) | avg 25.21 ms / max 25.77 ms | avg 86.42 ms / max 86.88 ms | **avg 863.00 ms / max 911.67 ms** |
| 批注内容更新 (`updateComment`) | avg 3.17 ms / max 3.28 ms | avg 9.23 ms / max 9.46 ms | avg 52.39 ms / max 53.39 ms |
| `undo` / `redo`（SDK 事务层） | 0.08 / 0.04 ms | 0.11 / 0.09 ms | 0.26 / 0.25 ms |
| `serialize` | 0.03 ms | 0.07 ms | 1.17 ms |
| `exportDocx` | 139.01 ms (18.8 KB) | 425.25 ms (43.1 KB) | **4,557.75 ms**（默认 limits 失败：`12,616,228 > 8,388,608`；其中二次 `openDocument` 浪费 **582.81 ms**） |
| 15 步撤销历史快照占用 | 4.20 MB | 14.97 MB | **111.05 MB** |
| 进程内存 (`heapUsed` / `rss`) | 185.64 / 394.69 MB | 457.56 / 735.69 MB | **1,811.16 / 2,718.94 MB** |

> 补充基线：在 600 页文档上，`findWordText("段落")` 为 30.31 ms（7,260 命中），`getWordOutline` 为 11.41 ms（661 标题），`getWordTextStatistics` 为 49.99 ms，`buildInteractionRequest` 为 14.18 ms（454,481 字节）。

### 2.2 Playground 浏览器实测数据（两轮操作压测）

| 场景 / 操作 | 实测表现（`main@9387e1c`） |
| --- | --- |
| 首屏冷加载 / 刷新 | 1,563 ms（刷新 506 ms），宿主 DOM 678 节点，50 请求，0 控制台错误 |
| `01-text-numbering.docx` 打开与字体加载 | 打开 1,028 ms；尽管文档仅引用 `Noto Sans CJK SC`，却下载 **7 个字体文件共 27.89 MB**（`yahei.woff` 12.35 MB、`yahei-bold.woff` 10.61 MB、`sans-regular.woff2` 2.52 MB、4 个 `calibri*.woff` 2.41 MB） |
| `01-text-numbering.docx` 基础编辑 | 普通输入 avg 7.8 ms（4–26 ms）；回车 270 ms；退格 143 ms；5 次 Undo avg 368 ms；5 次 Redo avg 370 ms；查找打开/搜索/替换 368/634/232 ms；分页→连续 430 ms、连续→分页 214 ms；草稿 211 ms；沉浸 172 ms；分屏 479 ms |
| 大纲降级 `[H1]` | 点击降级触发报错 `"A paragraph style is missing or has the wrong kind."` |
| `stress-medium-20p.docx`（19 页） | 第 1 轮打开 ~2,500 ms（第 2 轮连续打开 541 ms，切回分页 **5,562 ms**），827 宿主 DOM 节点；纯 CJK 键入 `[76, 10, 11, 6, 7]` ms；CJK↔ASCII 切换首字 **62–71 ms**（后续同脚本 6–14 ms）；回车 380/363/361 ms；退格 **635/629/596 ms**；Delete 121–123 ms；列表 Enter/Tab/Shift+Tab **1,092/861/850 ms**；批注内输入 41–59 ms；开关修订 1,081 ms，修订下键入 478–533 ms，回车 **1,311 ms**；加粗 **1,089–1,890 ms**；Undo avg **745.6 ms**（max 771 ms）；Redo avg **726.8 ms**（max 743 ms）；查找 `"段落"` 775 ms（191 命中）；连续↔分页 3,283 / 6,291 ms；双击页眉 733 ms；滚动 220 ms 总计（max gap 15 ms） |
| `stress-large-60p.docx`（60 页） | 分页视图全量渲染 **~23 s**（宿主 DOM 膨胀至 **50,900**），且分页失败抛出 **`"This inline structure cannot be fragmented safely."`** 并锁定编辑器；切连续视图 **~30,000 ms**；连续视图键入 8 字 `[167, 12, 12, 14, 13, 13, 13, 13]` ms；连续 Undo avg **1,240.7 ms**（max 1,247 ms），Redo avg **1,247.7 ms**（max 1,277 ms）；导出 DOCX 824 ms（文件名硬编码 `document.docx`） |
| `stress-600p.docx`（600 页） | 加载横幅 316 ms，1,386 ms 后在 Worker 中安全拒绝：`ResourceLimitExceeded · Generated HTML exceeds the configured node or byte budget.`，原文档状态保持完好 |
| 含图片文档控制台报错 | 打开含内嵌图片的文档时持续输出 CSP 错误：`Loading the image 'http://localhost:5179/assets/image-1.png' violates the following Content Security Policy directive: "img-src blob:".` |
| `02-table-merges.docx` / `09-chinese-fonts.docx` / `季度项目报告` | 表格输入 11 ms、Tab 283 ms、插行/插列 318/314 ms、拆分/合并 360/291 ms、排序 459 ms、公式 559+269 ms；切换文档后格式刷 `[pressed]` 状态残留；折叠选区下点加粗或粘贴触发 `"The HTML element is outside the supported document structure."`；功能区 Tab 切换不重置水平滚动；PDF/PNG 在无 Chromium 环境返回 `"Chromium rendering failed."` |

---

## 3. 核心问题分类与根因定位

### P0（阻塞 / 严重性能与内存瓶颈）

1. **P0-1：HTML/CSS 严重膨胀与导出二次解析**
   - **现象**：600 页文档 `content.html` 高达 12.03 MB（直接撞破默认 8 MB `maxFileBytes` 限制），总节点 73,687；15 步历史快照占用 111 MB；600 页导出耗时 4.56 s，其中无效二次 `openDocument(serialize())` 占 582.8 ms。
   - **根因**：
     - [docx-import.ts](file:///Users/danny/work/llm/doffi/packages/office/src/docx-import.ts) 与 [edit.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/edit.ts) 为每个非 ASCII `span[data-word-script]` 重复写入 88 字节内联 `style="font-family:var(--word-font-...,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))"`（600 页共 44,692 个，约 3.9 MB HTML + 44k extra style attributes）。
     - [docx-import.ts](file:///Users/danny/work/llm/doffi/packages/office/src/docx-import.ts) 在大量空格式化段落/表格单元上直接赋值 `style: declarations(...)` 产生 22,827 个 `style=""` 空属性（600 页）。
     - `context()` 为每个单元格/段落/运行生成独立 `.wt-<nodeId>`（重复 5 次优先级前缀）与重复样式声明块（600 页 110 张表产生 44,000 条规则）。
     - [document-model.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document-model.ts) 的 `captureContentModel` 只接受默认 `DEFAULT_DOCUMENT_READ_LIMITS`，且 [docx-export.ts](file:///Users/danny/work/llm/doffi/packages/office/src/docx-export.ts) 在传入 `options.limits` 时跳过 `captureContentModel`，强制走 `openDocument(document.serialize())`。

2. **P0-2：每次事务全量序列化 + 完整 DOM 树替换导致编辑器交互 O(N)**
   - **现象**：20 页 Undo ~746 ms、加粗 1.09–1.89 s、回车 361–380 ms；60 页 Undo ~1.24 s；600 页跨脚本输入 / 回车 / 加粗 / 批注输入在 SDK 层即达 760–1,253 ms。
   - **根因**：除局部同脚本文字快速路径外，每次结构化事务或 Undo/Redo 都触发全量 DOM/模型重解析、全量文档重投影与预览 Iframe 全量重建及全量重分页（第二/三阶段重点架构演进）。

3. **P0-3：分页引擎遇到行内原子结构高度不足时抛异常锁死编辑器**
   - **现象**：`stress-large-60p.docx` 在分页视图渲染中抛出 `"This inline structure cannot be fragmented safely."`，随后整个编辑器进入不可编辑锁定状态，切换视图亦受波及。
   - **根因**：[flow.ts](file:///Users/danny/work/llm/doffi/packages/render/src/flow.ts#L534-L555)（以及多栏/分节流中类似断片逻辑）在 `gapHeight < 0.1` 或位于不可拆分行内原子节点内部时直接 `throw new DocumentError("UnsupportedFeature", "This inline structure cannot be fragmented safely.")`，而未检查外层原子包裹体或通过跳过断片/整段顺延到下一页保证前向推进。

4. **P0-4：60 页及以上全量分页一次性构建海量页面 DOM（50,900+ 节点，23–30 s 卡死）**
   - **根因**：[pagination.ts](file:///Users/danny/work/llm/doffi/packages/render/src/pagination.ts) 对全文档所有页面同步进行 `getBoundingClientRect()` 量测与完整投影节点挂载，缺少虚拟化渲染、增量脏页重算与首屏时间切片（第二阶段重点优化）。

---

### P1（显著资源浪费、正确性与控制台问题）

5. **P1-1：连续快速键入在跨脚本切换、退格/回车、表格与修订模式下退化到全量重提交**
   - **根因**：[rich-text.ts](file:///Users/danny/work/llm/doffi/packages/editor/src/rich-text.ts) 快速路径仅覆盖纯同脚本尾部/叶子文本增量；中英文切换、批注选区跨节点或修订标记下直接落入全量事务提交。

6. **P1-2：字体抽取误判触发 27.89 MB 无效下载且缺少跨文档内存缓存**
   - **现象**：打开仅使用 `Noto Sans CJK SC` 的 2.8 KB 文档，却触发下载 `yahei.woff`（12.35 MB）、`yahei-bold.woff`（10.61 MB）、`calibri*.woff`（2.41 MB）与 `sans-regular.woff2`（2.52 MB），且每次切换文档都会重新下载。
   - **根因**：
     - [fonts.ts](file:///Users/danny/work/llm/doffi/packages/render/src/fonts.ts#L53-L92) 中 `extractCssFontNames()` 对 `var(--word-font-eastAsia,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))` 仅过滤 `!lower.startsWith("var(")` 与精确 `=== "inherit"`；按逗号分割后，尾部片段变为 `"inherit))"` 和 `"inherit)))"`，无法命中过滤条件，被当成未知字体名触发 `needSans = true` 并下载 25+ MB 回退字体。
     - `collectDocumentFontNames()` 遍历 `snapshot.html` 所有 `style="..."` 属性前未过滤非字体样式声明。
     - [word-web-fonts.ts](file:///Users/danny/work/llm/doffi/apps/playground/src/word-web-fonts.ts#L7-L25) 在 `.finally(() => { pending = undefined; })` 中清除了已成功的 `Promise<ArrayBuffer>`，导致切换文档重复拉取。

7. **P1-3：预览投影阶段触发 `img-src blob:` CSP 报错**
   - **现象**：含图片文档在控制台持续抛出 `Loading the image 'http://localhost:5179/assets/image-1.png' violates Content Security Policy directive: "img-src blob:"`。
   - **根因**：[projection.ts](file:///Users/danny/work/llm/doffi/packages/render/src/projection.ts) 在投影和范围序列化期间，使用 `node.cloneNode(...)` 直接在当前受限的实时 `iframe.contentDocument`（`about:srcdoc`）上下文中创建元素并恢复 `src="../assets/..."` 相对路径，浏览器立即按照 Iframe 的 `img-src blob:` CSP 发起预加载请求并报错。应改为在隔离的惰性 `HTMLDocument`（`ownerDocument.implementation.createHTMLDocument("")`）中构建、序列化或投影后再由预览宿主注入 `blob:` URL。

8. **P1-4：导出（DOCX / ZIP / PDF）与大文档 Worker 模型**
   - 导出每次全量构建 XML 树与文本转义；600 页导出纯编译阶段仍需 ~3.57 s；HTML 体积过大导致默认 8 MB 预算超限。

---

### UX（交互与视觉体验缺陷）

9. **UX-1：批注侧栏在编辑态下被窄屏媒体查询压扁**
   - **根因**：[interaction.ts](file:///Users/danny/work/llm/doffi/packages/editor/src/interaction.ts#L155) `@media(max-width:1350px)` 硬编码了 `.workspace-body{grid-template-columns:minmax(0,1fr) var(--doffi-annotations-width,220px)}`，覆盖了宿主通过 `--doffi-interaction-columns` 传入的单栏/自适应布局设置，导致 1440px 视口下扣除侧栏后宿主宽度 ≤1350px 时批注栏与画布挤压。

10. **UX-2：大纲视图降级无目标标题样式时直接报错**
    - **根因**：[word-command-router.ts](file:///Users/danny/work/llm/doffi/packages/editor/src/rich-text/word-command-router.ts#L993-L1009) 执行 `setOutlineLevel` 时无条件附带 `styleId: "Heading" + (command.level + 1)`，若文档 `word.styles` 中尚未定义对应 `Heading2..9` 样式，事务校验直接报 `"A paragraph style is missing or has the wrong kind."`。

11. **UX-3：工具栏与工作台小交互细节缺失**
    - 切换文档后功能区「格式刷」保持按下状态（`paint` 未重置）；
    - 切换功能区 Tab 时横向滚动条位置未归零；
    - 点击顶部工具栏 Undo / Redo 后编辑区失焦，需重新点击文档才能继续键入；
    - 导出 DOCX / PPTX / ZIP 固定下载为 `document.docx` / `presentation.pptx` / `document.zip`，未保留源文件名；
    - 折叠选区点击「新建批注」静默无反馈；切换文档时页数统计未立即清零保留旧文档页数。

---

## 4. 三阶段优化路线图

| 阶段 | 目标与范围 | 预期收益 |
| --- | --- | --- |
| **第一阶段（高性价比速赢 & P0/P1 修复）** | 1. 抽出 `[data-word-script]` 内联 `style` 到样式表、省略空 `style=""`、合并表格 `.wt-c*` 重复类；<br>2. `captureContentModel` 支持调用方 `limits` 复用已验证会话状态，消除导出二次解析；<br>3. 修复字体名抽取对 `var(..., inherit)` 的误判，并跨文档缓存 Web 字体 `ArrayBuffer`；<br>4. 修复 `SourceProjection` 在惰性文档中克隆元素以消除 `img-src blob:` CSP 报错；<br>5. 修复 `flow.ts` 行内原子节点断片崩溃 (`This inline structure cannot be fragmented safely.`)；<br>6. 修复批注栏 ≤1350px 媒体查询、大纲降级缺失样式自动补齐及格式刷/滚动/焦点/文件名/提示等 UX 细节。 | HTML 体积与节点大幅瘦身（600 页 HTML 脱离 8 MB 封锁并降内存），消除 27.89 MB 假回退字体下载，消除 CSP 报错与 60 页分页崩溃，修复工具栏与大纲体验问题。 |
| **第二阶段（增量编辑、分页虚拟化与增量 DOM/选区协调）** | 1. 局部 DOM 协调器替代全量 `innerHTML`/整棵文档重挂载，将跨脚本/回车/加粗/Undo-Redo 的全量 DOM 重建改为脏区级更新；<br>2. 分页渲染虚拟化（仅渲染可见视口上下缓冲页，其余页用占位框）与分帧预算调度；<br>3. 扩展富文本快速路径到中英切换点、列表项文本与批注文本，减少 O(N) 事务提交。 | 60 页及以上打开与分页首屏降至秒级，宿主 DOM 维持在千级以内；输入、回车、Undo/Redo 在百页级文档保持流畅响应。 |
| **第三阶段（超大文档可扩展架构）** | 1. 文本/结构存储与增量快照差异化（降低 15 步历史内存占用至数 MB 级）；<br>2. Worker 侧异步/流式 OOXML 解析与导出管线、按需节区加载；<br>3. 样式与字形度量缓存跨编辑/分页周期持久化。 | 稳定支撑 600 页及以上超大 DOCX 在默认安全预算内流畅打开、实时编辑与毫秒级局部重排。 |

---

## 5. 第一阶段改动清单（实现范围）

- 包产物与样式规范：`packages/office/src/docx-import.ts`、`packages/core/src/word.ts`、`packages/core/src/document/source-css.ts`、`packages/core/src/document/edit.ts`、`packages/render/src/preview.ts`、`packages/core/src/session/word-table-styles.ts`、`packages/office/src/docx-revisions-export.ts`
- 模型复用与导出：`packages/core/src/document-model.ts`、`packages/office/src/docx-export.ts`、`packages/office/src/pptx-export.ts`
- 渲染、字体与分页稳定：`packages/render/src/fonts.ts`、`apps/playground/src/word-web-fonts.ts`、`packages/render/src/projection.ts`、`packages/render/src/flow.ts`
- 编辑器与 Playground 交互体验：`packages/editor/src/interaction.ts`、`packages/editor/src/word-dialog-kit.ts`、`packages/editor/src/rich-text/word-command-router.ts`、`packages/editor/src/word-parity-controls.ts`、`packages/editor/src/rich-text.ts`、`packages/editor/src/react-office/OfficeRibbon.tsx`、`packages/editor/src/workbench.ts`、`apps/playground/src/App.tsx`
- 新增自动化回归测试：`packages/office/tests/docx-phase1-optimizations.test.ts`、`packages/render/tests/phase1-regressions.test.ts`、`packages/editor/tests/phase1-regressions.test.ts`

---

## 6. 第一阶段实测对比（已验证）

### 6.1 SDK / Node 基准前后对比（同批 20p / 60p / 600p 合成样本）

| 指标 | 20 页：优化前 → 优化后 | 60 页：优化前 → 优化后 | 600 页：优化前 → 优化后 |
| --- | --- | --- | --- |
| `content.html` 体积 | 0.43 MB → **0.27 MB (-37.2%)** | 1.55 MB → **0.99 MB (-36.1%)** | 12.03 MB → **7.55 MB (-37.2%，回落至 8 MB 默认单文件预算内)** |
| `styles.css` 体积 | 0.04 MB → **~0.00 MB** | 0.14 MB → **~0.00 MB** | 0.43 MB → **~0.00 MB** |
| `metadata.json` 体积 | 0.12 MB → **0.06 MB (-50.0%)** | 0.43 MB → **0.19 MB (-55.8%)** | 1.35 MB → **0.62 MB (-54.1%)** |
| 表格上下文 `.wt-*` 规则数 | — | — | 44,000 → **7 条合并选择器（1.4 组规则）** |
| 内联 `data-word-script` `style` | 1,529 → **0** | 5,403 → **0** | 44,692 → **0** |
| 空 `style=""` 属性数 | 1,305 → **3** | 4,725 → **8** | 22,827 → **11 (-99.95%)** |
| `importDocx` | 91.68 ms → **64.52 ms (-29.6%)** | 155.87 ms → **117.73 ms (-24.5%)** | 1,013.32 ms → **696.43 ms (-31.3%)** |
| `openDocument` | 35.73 ms → **23.41 ms (-34.5%)** | 77.74 ms → **54.05 ms (-30.5%)** | 564.88 ms → **364.49 ms (-35.5%)** |
| 跨脚本回退 (`mixedScriptFallback`) | avg 48.76 → **31.76 ms** | avg 146.66 → **94.59 ms** | avg 1,253.48 → **635.54 ms (-49.3%)** |
| 回车插段 (`enterInsertPara`) | avg 26.63 → **19.72 ms** | avg 82.91 → **61.90 ms** | avg 759.74 → **513.97 ms (-32.3%)** |
| 加粗 (`toggleBold`) | avg 26.95 → **19.16 ms** | avg 84.55 → **61.67 ms** | avg 787.57 → **548.45 ms (-30.4%)** |
| `serialize` | 0.03 ms → 0.04 ms | 0.07 ms → 0.08 ms | 1.17 ms → **0.27 ms (-76.9%)** |
| `exportDocx` 总耗时（600 页含导出模型复用） | 139.01 ms → **124.18 ms** | 425.25 ms → **293.67 ms (-30.9%)** | 4,557.75 ms → **1,982.68 ms (-56.5%)**（其中 `captureContentModel` 复用 **0.02 ms**，消除 582.81 ms 二次解析） |
| 15 步历史快照保留占用 | 4.20 MB → **3.29 MB (-21.7%)** | 14.97 MB → **11.74 MB (-21.6%)** | 111.05 MB → **85.34 MB (-23.2%)** |
| 进程内存 (`heapUsed` / `rss`) | 185.64 / 394.69 MB → 223.44 / 402.92 MB | 457.56 / 735.69 MB → 458.76 / 695.17 MB | 1,811.16 / 2,718.94 MB → **1,721.04 / 2,413.00 MB** |

> 字体抽取修复验证（`examples/docx/01-text-numbering.docx`）：`collectDocumentFontNames()` 输出由 `["noto sans cjk sc", "inherit))", "inherit)))"]` 收敛为 **`["noto sans cjk sc"]`**。

### 6.2 Playground 真实 Chrome 浏览器复测结果

| 验证项 | 优化前 | 优化后（Chrome + Playground `127.0.0.1:5179`） |
| --- | --- | --- |
| `01-text-numbering.docx` Web 字体下载 | 7 个文件共 **27.89 MB**（误触发 YaHei/Calibri/Sans 回退） | **0 次额外下载（0.00 MB）** |
| 切文档后重新打开 `01-text-numbering.docx` | 每次重新触发请求 | **0 次请求（命中内存 `ArrayBuffer` 缓存）** |
| 含图文档控制台 CSP (`img-src blob:`) 报错 | 持续输出阻塞报错 | **`0` 条 CSP 报错、`0` 条控制台错误** |
| 60 页压测文档 (`stress-large-60p.docx`) 分页视图 | ~23 s 后抛出 `"This inline structure cannot be fragmented safely."` 并锁死编辑器 | **5,309 ms 完成，0 报错，编辑器保持可编辑状态** |
| 1200px 视口下批注侧栏宽度 | `@media(max-width:1350px)` 覆盖导致挤压至 ~15px | **完整保留 `280px`（`grid-template-columns: 280px`）** |
| 大纲视图点击「降级」（缺失 `Heading2` 等样式） | 报错 `"A paragraph style is missing or has the wrong kind."` | **`revision 0 → 1` 成功提交，`0` 报错（自动补全缺失标题样式）** |
| 顶部工具栏点击「撤销」后编辑器焦点 | 焦点丢失，无法直接键入 | **直接键入立即上屏（`revision 5 → 6 → 7`，Iframe `[contenteditable="true"]` 保持聚焦）** |
| 切换文档后格式刷 / 切 Tab 横向滚动 / 导出文件名 / 空选区批注 | 格式刷 `[pressed]` 残留；Tab 滚动未归零；导出固定 `document.docx`；无提示 | 格式刷重设为 `"false"`；切换布局 Tab 后 `scrollLeft === 0`；导出保留源文件名 **`09-chinese-fonts.docx`**；折叠选区下「新建批注」正常禁用 |

### 6.3 自动化构建、测试与静态检查

- `pnpm build:packages`：通过（生成 17 个结构 Schema 及浏览器渲染产物）。
- Targeted Vitest 回归集（14 个测试文件、**237 个用例全部通过**）：包含 `docx-phase1-optimizations.test.ts` (3)、`phase1-regressions.test.ts` [render] (2)、`phase1-regressions.test.ts` [editor] (3)、`docx-table-styles.test.ts` (26)、`docx-export.test.ts` (31)、`docx-regressions.test.ts` (50)、`docx-import.test.ts` (42)、`export-review-regressions.test.ts` (24)、`docx-comments.test.ts` (4)、`word-edit.test.ts` (6)、`reconciliation.test.ts` (13)、`source-css.test.ts` (13)、`render-perf-optimizations.test.ts` (9)、`editor-perf-optimizations.test.ts` (11)。
- TypeScript 类型检查（`apps/playground/tsconfig.json` 与 `tsconfig.tools.json`）、包边界检查（`pnpm check:boundaries`）与空白检查（`git diff --check`）：全部通过。

---

## 7. 第二、三阶段改动清单（实现范围）

### 7.1 第二阶段：增量编辑、分页虚拟化与局部 DOM 协调

- 核心增量编辑与样式缓存：
  - [text-revision.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/text-revision.ts)、[document-session.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document-session.ts)：扩展 `replaceTextLeaf` 兼容触及 `text` / `text-set` 批注锚点的增量覆盖并直接映射选区偏移；新增 `setStyleLeaf` 对单节点 `setStyle` 仅替换起始标签并共享子节点与缓冲；移除全树 `Proxy` 遍历，恢复无分配差异对比。
  - [edit.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/edit.ts)、[html.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/html.ts)：新增 `buildParsedHtmlFromTree` 直接复用已校验 AST（支持 `InlineCssEntry` 按节点缓存内联样式校验计数与 `preSerializedHtml` 直传），并用局部分片包装校验替代全篇重解析及零分配 UTF-8 长度统计。
  - [source-css.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/source-css.ts)：`SourceStyleResolver` 按 `(parentResolved, tag, class, style, data-word-script)` 上下文复用解析结果。
- 分页虚拟化与布局剪枝：
  - [page-virtualizer.ts](file:///Users/danny/work/llm/doffi/packages/render/src/page-virtualizer.ts)、[pagination.ts](file:///Users/danny/work/llm/doffi/packages/render/src/pagination.ts)：对 >12 页文档启用 `PageVirtualizer` 按视口 ±4 页缓冲动态挂载/卸载 `.sdk-paper` 装饰页、页眉/页脚、页边框与行号层（保留源 DOM 与精确页面几何，导出/打印前按需 `materializeAll()`）；`nodePages` 基于块级边界二分/剪枝；`flow.ts` 与 [preview.ts](file:///Users/danny/work/llm/doffi/packages/render/src/preview.ts) 跨周期复用 `FontProbeCache` 等渲染缓存。
- 编辑器局部 DOM 协调：
  - [local-reconcile.ts](file:///Users/danny/work/llm/doffi/packages/editor/src/local-reconcile.ts)、[rich-text.ts](file:///Users/danny/work/llm/doffi/packages/editor/src/rich-text.ts)：针对安全范围内的段落属性/样式变更、同父容器兄弟块级增删/Enter 分段/Backspace 合并、Undo/Redo 与列表/带批注段落执行精准局部 DOM 协调与书签恢复，避免整树重建；不安全结构自动整批回退全量刷新。

### 7.2 第三阶段：关键帧历史压缩、OOXML 流水线与常驻 Worker

- 历史字节差量压缩：
  - [history-delta.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/history-delta.ts)、[state.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document/state.ts)、[changes.ts](file:///Users/danny/work/llm/doffi/packages/core/src/session/changes.ts)、[lifecycle.ts](file:///Users/danny/work/llm/doffi/packages/core/src/session/lifecycle.ts)、[document-session.ts](file:///Users/danny/work/llm/doffi/packages/core/src/document-session.ts)：新增单跳关键帧前后缀字节差量 (`computeByteDelta` / `applyByteDelta`) 与 `htmlDelta` 延迟物化，`retainedBytes` 去重统计共享关键帧与差量切片；Word 会话保留 1 棵活跃 AST 并释放历史停泊 AST（回退时按需惰性重解析）。
- OOXML 导入线性序列化与导出缓存：
  - [docx-import.ts](file:///Users/danny/work/llm/doffi/packages/office/src/docx-import.ts)：`serializeInto(node, out)` 线性缓冲累加取代递归字符串拼接。
  - [xml.ts](file:///Users/danny/work/llm/doffi/packages/office/src/export/xml.ts)、[properties.ts](file:///Users/danny/work/llm/doffi/packages/office/src/export/properties.ts)、[docx-export.ts](file:///Users/danny/work/llm/doffi/packages/office/src/docx-export.ts)：单次扫描 `measureXmlChunk`、0/1 节点 `orderedProperties` 快速路径、`WeakMap` 仅针对冻结 `Css` 对象的 `<w:rPr>` / `<w:pPr>` / `<w:tcPr>` / `<w:trPr>` 属性 XML 缓存与差异复用。
- Playground 常驻 Worker 流水线：
  - [open-docx.ts](file:///Users/danny/work/llm/doffi/apps/playground/src/open-docx.ts)、[docx-open-worker.ts](file:///Users/danny/work/llm/doffi/apps/playground/src/docx-open-worker.ts)、[office-export.ts](file:///Users/danny/work/llm/doffi/apps/playground/src/office-export.ts)、[office-export-worker.ts](file:///Users/danny/work/llm/doffi/apps/playground/src/office-export-worker.ts)、[App.tsx](file:///Users/danny/work/llm/doffi/apps/playground/src/App.tsx)：复用闲置打开 Worker（`disposeOfficeOpenWorker` 统一销毁）、按需零拷贝 `Transferable` 传输、120s 导出超时、阶段进度回调及快速切档/中止清理。
- 新增自动化回归测试：
  - [incremental-edit.test.ts](file:///Users/danny/work/llm/doffi/packages/core/tests/incremental-edit.test.ts)、[compact-history.test.ts](file:///Users/danny/work/llm/doffi/packages/core/tests/compact-history.test.ts)、[pagination-virtualization.test.ts](file:///Users/danny/work/llm/doffi/packages/render/tests/pagination-virtualization.test.ts)、[local-reconcile.test.ts](file:///Users/danny/work/llm/doffi/packages/editor/tests/local-reconcile.test.ts)、[docx-phase3-streaming.test.ts](file:///Users/danny/work/llm/doffi/packages/office/tests/docx-phase3-streaming.test.ts)、[playground-worker-pipeline.test.ts](file:///Users/danny/work/llm/doffi/tests/playground-worker-pipeline.test.ts)。

---

## 8. 第二、三阶段实测对比（已验证）

### 8.1 SDK / Node 三阶段对比（同批 20p / 60p / 600p 合成样本）

| 指标 | 20 页：基线 → P1 → **P2+P3** | 60 页：基线 → P1 → **P2+P3** | 600 页：基线 → P1 → **P2+P3** |
| --- | --- | --- | --- |
| `importDocx` | 91.68 → 64.52 → **67.38 ms** | 155.87 → 117.73 → **125.20 ms** | 1,013.32 → 696.43 → **705.82 ms (-30.3%)** |
| `openDocument` | 35.73 → 23.41 → **24.27 ms** | 77.74 → 54.05 → **54.00 ms** | 564.88 → 364.49 → **377.40 ms (-33.2%)** |
| 跨脚本回退 (`mixedScriptFallback`) | 48.76 → 31.76 → **20.04 ms** | 146.66 → 94.59 → **45.60 ms** | 1,253.48 → 635.54 → **364.65 ms (-70.9%)** |
| 回车插段 (`enterInsertPara`) | 26.63 → 19.72 → **15.19 ms** | 82.91 → 61.90 → **37.38 ms** | 759.74 → 513.97 → **277.08 ms (-63.5%)** |
| 加粗 (`toggleBold`) | 26.95 → 19.16 → **0.64 ms** | 84.55 → 61.67 → **0.82 ms** | 787.57 → 548.45 → **3.12 ms (-99.6%，252x)** |
| 批注内输入 (`typeInCommentedPara`) | 25.21 → — → **25.20 ms** | 86.42 → — → **67.83 ms** | 863.00 → — → **523.23 ms (-39.4%)** |
| 批注更新 (`updateComment`) | 3.17 → — → **4.84 ms** | 9.23 → — → **11.48 ms** | 52.39 → — → **67.09 ms** |
| `exportDocx` 总耗时 | 139.01 → 124.18 → **86.31 ms** | 425.25 → 293.67 → **214.88 ms** | 4,557.75 → 1,982.68 → **1,136.21 ms (-75.1%)** |
| 15 步历史快照保留占用 | 4.20 → 3.29 → **0.82 MB** | 14.97 → 11.74 → **2.83 MB** | 111.05 → 85.34 → **17.40 MB (-84.3%)** |
| 进程峰值 (`heapUsed` / `rss`) | 185.64 / 394.69 → 223.44 / 402.92 → **170.33 / 360.45 MB** | 457.56 / 735.69 → 458.76 / 695.17 → **323.76 / 533.81 MB** | 1,811.16 / 2,718.94 → 1,721.04 / 2,413.00 → **1,098.83 / 1,827.20 MB** |

> 注：第三阶段为降低 600 页多步历史内存，Word 会话仅保留 1 棵活跃 AST 并在停泊历史状态释放 DOM 树，因此连续 Undo/Redo 后首次全文查找 (`findMs`) 会触发一次惰性重解析（600 页实测 `253.67 ms`），随后常规浏览与编辑操作继续复用活跃 AST（`outlineMs = 15.31 ms`）。

### 8.2 Playground 真实 Chrome 浏览器复测结果（P2+P3，Vite `127.0.0.1:5179`）

| 验证项 | 基线 (`main@9387e1c`) | P2+P3 实测（Chrome 1440×900） |
| --- | --- | --- |
| `01-text-numbering.docx` 打开与字体请求 | 打开 1,028 ms；误下载 **7 个字体共 27.89 MB** | 打开 1,121 ms；**0 次额外字体请求（0.00 MB）**，二次切回仍 **0 请求** |
| 大纲降级 & 含图 CSP (`img-src blob:`) | 降级报错；图片持续输出 CSP 错误 | 降级 `revision 0 → 1` 成功；**0 条 CSP / 控制台错误** |
| `stress-medium-20p.docx` 打开与编辑 | 打开 ~2,500 ms；加粗 **1,089–1,890 ms**；Undo avg **745.6 ms** | 打开 **527 ms**（**4.7x 提速**）；3 字输入 **107 ms**、Enter **411 ms**、加粗 **363 ms**、Undo **627 ms**；仅挂载 **9 个 `.sdk-paper`**（iframe 8,306 / host 835 节点） |
| `stress-large-60p.docx` 分页视图打开与虚拟化 | **~23 s** 后分页崩溃锁死，总 DOM **50,900** | **2,571 ms** 完成且可编辑（`0` 错误，**~9x 提速**）；顶部与中段滚动 (`352 ms`) 后仅挂载 **9 个 `.sdk-paper`**（host DOM 1,325 节点 / iframe 28,626 节点） |
| `stress-large-60p.docx` 真实分页面板编辑 | 无法在分页视图中编辑；连续视图 Undo **1,240.7 ms** / Redo **1,247.7 ms** | 60p 分页视图直接 Undo **415 ms**（**3.0x 提速**）、Redo **414 ms**（**3.0x 提速**）、Enter **1,624 ms**、整段选区加粗 **2,531 ms** |

### 8.3 最终自动化构建、测试与静态检查

- `pnpm build:packages`：通过（生成 17 个结构 Schema 与渲染浏览器构建产物）。
- Targeted Vitest 回归集（18 个测试文件、**333 个用例全部通过**）：涵盖第一/二/三阶段新增回归（`compact-history.test.ts` (29)、`incremental-edit.test.ts` (11)、`pagination-virtualization.test.ts` (13)、`local-reconcile.test.ts` (29)、`docx-phase3-streaming.test.ts` (20)、`playground-worker-pipeline.test.ts` (24)、`docx-phase1-optimizations.test.ts` (3)、`phase1-regressions.test.ts` [render] (2)、`phase1-regressions.test.ts` [editor] (3)）及原有 Word 核心/渲染/编辑/导入导出测试。
- `tsc --noEmit`（`apps/playground/tsconfig.json` 与 `tsconfig.tools.json`）、`pnpm check:boundaries` 与 `git diff --check`：全部通过。

---

## 9. 浏览器真实全功能审计后的深度优化（Round 4 ～ Round 7 + BFC 批处理修复）

围绕在 Playground 真实浏览器全功能走查与 `stress-600p.docx` 压测暴露出的默认导出限制、跨 Iframe 选区丢失、`Enter -> Backspace` 段落合并、表格操作局部更新及长文档标点批处理失效等问题，在 `feat/docx-perf-ux` 分支通过 Codex orchestrator 连续完成五批专项优化：

### 9.1 已合入提交与 Codex 线程记录

| 批次 | 合并 Commit | 任务与主要改动 | Codex `thread_id` |
| --- | --- | --- | --- |
| **Round 4** (`20261202-152111-doffi`) | `93a0178`、`da4ffdc`、`f479db5`、`abce8e6`、`3831864` | 默认 600p 读取/渲染限额抬升、单脚本合并、公式与域隔离、虚拟化重排去全量物化、TOF/TOC 自包含防发散、跨浏览器交互 Bug（CSP 光标、删除线、格式刷、多级列表、拼音/超链接选区、编辑态批注、图片解码）及本地 Chrome 自动探测与固定示例提案适配 | [`01a235a0-fc67-7380-840b-a407df946226`](codex://threads/01a235a0-fc67-7380-840b-a407df946226)<br>[`01a235a0-fc67-79b1-afe4-5447c7dfc2e9`](codex://threads/01a235a0-fc67-79b1-afe4-5447c7dfc2e9)<br>[`01a235a0-fc67-7293-b568-8f43865ad05f`](codex://threads/01a235a0-fc67-7293-b568-8f43865ad05f)<br>[`01a235a8-0234-7f40-9ab6-e7a318276902`](codex://threads/01a235a8-0234-7f40-9ab6-e7a318276902) |
| **Round 5** (`20261202-161757-doffi`) | `22653a0`、`6444349` | `word-punctuation` 仅悬挂快速路径、`flow.ts` `origin`/`blocksWithBreaks` 缓存、`fonts.ts` 字形审计去重、`preview.ts` 移除 `settled()` 无条件全量物化；修复跨 Iframe 选区丢失（`hostPointerActive`/`lastNonCollapsedFormat`）、虚拟化 `scrollToWordPage` 与 `initialEditing`/`initialSuspended` 延迟挂载 | [`01a235d4-f57e-7ee3-8905-406e2a4e6380`](codex://threads/01a235d4-f57e-7ee3-8905-406e2a4e6380)<br>[`01a235d4-f57e-7421-b797-0f2757c8e3ae`](codex://threads/01a235d4-f57e-7421-b797-0f2757c8e3ae) |
| **Wave 6A** (`20261202-164241-doffi`) | `61fcd3e`、`d61d028`、`cc47a2d` | Core `DocumentEdit.insertSource` + `parseCurrent(files)` 局部分片校验替代全量 `parseHtml`；Render `word-table-*`/`word-row-*` 增加 `scope?: HTMLTableElement` 与 `preview.composeTable()`；Office 导出相邻同脚本普通 TextRun 合并以适应默认 600p 预算 | [`01a235eb-9add-7022-ae3e-4e9d75e89369`](codex://threads/01a235eb-9add-7022-ae3e-4e9d75e89369)<br>[`01a235eb-9add-7bb3-914d-94a4118ff54c`](codex://threads/01a235eb-9add-7bb3-914d-94a4118ff54c)<br>[`01a235eb-9add-7380-a70e-51423eeaa5be`](codex://threads/01a235eb-9add-7380-a70e-51423eeaa5be) |
| **Wave 6B** (`20261202-165653-doffi`) | `6e33089`、`7631422` | `operations.ts` 移除全根 `inputStep`；`rich-text.ts` 增加 `commitLocalParagraphMerge`（`Enter -> Backspace` / 首尾删除）、O(1) 折叠 `align()`；`local-reconcile.ts` 新增 `tryLocalTableUpdate`；`word-table-resize.ts` 局部查询与提交清理；Playground 传入 `initialEditing={editing}` | [`01a235f8-98d8-7772-b6f8-512b1b654404`](codex://threads/01a235f8-98d8-7772-b6f8-512b1b654404)<br>[`01a235f8-98d8-7b60-b6ad-fba3ebe1e255`](codex://threads/01a235f8-98d8-7b60-b6ad-fba3ebe1e255) |
| **Wave 7** (`20261202-172157-doffi`) | `82fa9e1`、`8bca7ca`、`e737ff1`、`0aec9b3` | 修复导出 `captureStory()` 刷新与同 Run 合并边界；`composeTable()` 同步 `<style data-sdk-source-styles>` 与重建 `<colgroup>`；`compatibleTableStyles()` 放行增删尾部 `.wt-edit-*` 规则并修复单测 TS 类型 | [`01a2360f-8d46-70b1-a3ae-f177fb779753`](codex://threads/01a2360f-8d46-70b1-a3ae-f177fb779753)<br>[`01a2360f-8d46-7541-b224-40cb06961520`](codex://threads/01a2360f-8d46-7541-b224-40cb06961520)<br>[`01a2360f-8d46-7830-aaec-380de6c8d0cf`](codex://threads/01a2360f-8d46-7830-aaec-380de6c8d0cf) |
| **BFC 批处理修复** (`20261202-194951-doffi`) | `e6f5275` | 修复 `word-punctuation.ts` 将 `.sdk-number-marker`（`position: absolute`）及内联 `[data-sdk-word-object]`（`position: relative`）误判为 BFC 浮动元素而关闭 `fitParagraphs` 批处理的问题 | [`01a23696-f1de-73b3-96db-f956ff1b07ee`](codex://threads/01a23696-f1de-73b3-96db-f956ff1b07ee) |

### 9.2 Wave 7 与 BFC 修复后关键定量结果

| 验证项 | 优化前 / 基线状态 | 修复后实测（`0aec9b3` / `e6f5275`） |
| --- | --- | --- |
| `stress-600p.docx` 默认 limits `importDocx` + `exportDocx` | 默认预算直接报错超限 | **全部通过**（`defaultExportError: null`，导出耗时 **1,044.2 ms**，输出 **153.8 KB**） |
| `stress-600p.docx` 表格核心 `prepare` 耗时 | `insertWordTable` `897.6 ms`；列宽 `548.6 ms`；行高 `757.5 ms` | `insertWordTable` **465.4 ms (-48.2%)**；列宽 **305.5 ms (-44.3%)**；行高 **299.2 ms (-60.5%)** |
| headless Chrome `stress-600p.docx` 冷开 | **24.4s ～ 25.6s**（其中 `word-punctuation.js` 单项占 **14,510 ms**） | **10,719 ～ 11,085 ms (-58%，2.4x)**；`word-punctuation` 降至 **1,777 ms**；`1` 个 iframe，虚拟化挂载 **9 个 `.sdk-paper`**，`0` 报错 |
| Wave 7 全量测试 (`packages/office`、`render`、`editor`) | — | **189 / 189 测试文件、1,819 / 1,819 用例全部通过** |
| Wave 7 `packages/core/tests`（排除既有未改动的 Node 24 ICU `de-CH` 用例） | — | **131 / 131 测试文件、1,729 / 1,729 用例通过**（注：`workbook-display-locale.test.ts:32` 因 Node 24 ICU 撇号 `1’234’567.50` vs `1'234'567.50` 既有失败，与 DOCX 无关） |
| `e6f5275` 构建与 `render-perf-optimizations.test.ts` | — | `pnpm build:packages`、`tsc --noEmit`（Playground + tools）、`pnpm check:boundaries` 均通过；**42 / 42 用例通过** |

---

## 10. 600 页文档真实浏览器实测（Pass 1）与 CDP 热点诊断（`e6f5275`）

在 `e6f5275` 上通过可见 Chrome + Playground（`http://127.0.0.1:5179/`，`1440×900`）运行完整 Pass 1 验证（browser subagent `15ba9961-1226-4c5c-8f03-85e98412ea39`，经宿主 `BROWSER_HOST_FACTS` 核验访问源为 `http://127.0.0.1:5179`、无被拒源、终端截图 `final_step_310.png`），并配合 headless Chrome CDP 采样定位逐项耗时来源：

### 10.1 Part A — 小文档选区失焦与编辑/预览模式批注回归

| 验证项 | 样本 | 实测结果与耗时 |
| --- | --- | --- |
| 中段拖拽选中后点选功能区格式 | `01-text-numbering.docx`（段落索引 4 `"第二项"`） | **PASS** — `加粗` **284 ms**、`删除线` **262 ms**、`居中` **292 ms**、`拼音指南…` **251 ms**、`插入 -> 链接…` **356 ms**；选区全程保持在第 4 段，未跳回第 0 段 |
| 编辑模式 (`编辑`) 新建批注 | `08-comments-revisions.docx` | **PASS** — 打开 **222 ms**，选中 `"第三季度完成项目"` 后 `新建批注` 可用，打开 **142 ms**、提交 **719 ms**，批注增加至 `2 条` |
| 切换只读预览 (`查看`) 新建批注 | `08-comments-revisions.docx` | **PASS** — 切换视图 **713 ms**（无崩溃/重挂载异常），选中 `"第三季度完成项目"` 后 `新建批注` 可用，提交 **606 ms**，批注增加至 `3 条` |

### 10.2 Part B — `stress-600p.docx` 真实浏览器 Pass 1 全功能实测结果（`共 614 页`，`110 条批注`，`1` iframe，`0` 控制台/CSP 报错）

| 类别 | 操作场景 | 实测耗时 / 表现 | 结果与备注 |
| --- | --- | --- | --- |
| 冷开与切编辑 | 上传冷开 & 切到 `编辑` | 冷开 >30s `OP_TIMEOUT`（落于 `查看` 态 `共 614 页`）；切 `编辑` 连续 2 次 `OP_TIMEOUT`（>40s）后就绪 | **SLOW**（双 Iframe 启动顺序与非编辑态启动叠加） |
| 高频键入与合并 | 键入 `Hello测试输入` | **955 ms** | **PASS**（偏慢，CDP 测 5 字 `Hello` `585 ms`） |
| 高频键入与合并 | `Enter` 分段 + 键入 `第二段` | **1,612 ms** | **PASS** |
| 高频键入与合并 | `Backspace × 3` 删字 | **983 ms** | **PASS** |
| 高频键入与合并 | `Enter -> Backspace` 段落合并 | **682 ms**（首下至 offset 0，再按一次合并回前段） | **PASS**（需注意两次 Backspace 体验） |
| 高频键入与合并 | 段末 `Delete` 前向合并 + 等 1.2s 重排 | **1,097 ms** | **PASS**（0 报错） |
| 历史撤销重做 | `撤销 × 3` / `重做 × 3` | 撤销 **`3,605–4,031 ms`**；重做 **`3,437–4,032 ms`** | **SLOW**（历史 AST 仅保留 1 棵，每次回退重解析整篇 HTML） |
| 字符格式 | `加粗`/`斜体`/`下划线`/`删除线`/`增大字号`/`高亮`/`字色` | **`694–1,102 ms`**（加粗 `1,102 ms`） | **PASS** |
| 格式刷/清格式 | `格式刷` 选中应用（单次 / 锁定） / `清除所有格式` | 单次 **15,872 ms**、锁定 **15,212 ms**（`Esc` **259 ms**）；清除格式 **15,735 ms** | **SEVERE LAG**（触发整篇 `refresh()`） |
| 表格高频操作 | `插入 -> 表格 -> 3×3` | **15,968 ms**（出现 `表格设计`/`表格布局`、`共 615 页`） | **SEVERE LAG**（`LOCAL_FAIL_15` + `LOCAL_FAIL_18` 回退整篇 `refresh()`） |
| 表格高频操作 | 单元格输入 `R1C1` -> `Tab` -> `R1C2` -> `Tab×7` -> 末格 `Tab` 增行 | `R1C1` **391 ms**、`Tab` **137 ms**、`R1C2` **14,103 ms**、后续 `Tab` `[4514, 143..160] ms`、末格 `Tab` 增行 >30s `OP_TIMEOUT`（第 4 行已插入） | **SEVERE LAG** |
| 表格拖拽调宽/高 | 拖拽列分割线 `[data-sdk-table-resize="column"]`（`+40px`） | **16,172 ms**（列边界 `469 -> 509 px`，`+40px` 生效） | **SEVERE LAG**（同样命中 `LOCAL_FAIL_15` 回退全量 `refresh()`） |
| 表格拖拽调宽/高 | 拖拽行分割线 `[data-sdk-table-resize="row"]`（`+24px`） | **16,865 ms**（第 0 行高 `55 -> 79 px`，`+24px` 生效） | **SEVERE LAG** |
| 表格撤销重做 | 表格调整后 `撤销 × 2` / `重做 × 2` | 撤销每次 **~16s**（两次合并 >30s）；重做 **17,459 / 19,943 ms**（尺寸准确还原/重应用） | **SEVERE LAG** |
| 虚拟化页码跳转 | 跳转到第 `300` / `600` / `1` 页 | **301 / 275 / 260 ms** | **PASS（快速）** |
| 段落/列表/样式 | 对齐/缩进/间距 | 居中 **779 ms**、左对齐 **545 ms**、增缩进 **1,184 ms**、减缩进 **527 ms** | **PASS** |
| 段落/列表/样式 | `项目符号` / `编号` / `Shift+Tab` 升级 | **20,913 / 21,383 / 20,306 ms** | **SEVERE LAG** |
| 段落/列表/样式 | `更多样式 -> 标题 2` / `拼音指南…` / `¶ 显示编辑标记` | 标题 2 **20,828 ms**；拼音面板 **795 ms**；`¶` **4,545 ms** | **SEVERE LAG**（`p -> h2` 标签切换未走局部协调） |
| 插入控件 | `图片` / `形状` / `文本框` / `图表` / `分页符` / `公式` | 图片 **~29s**、矩形 **23,469 ms**、文本框 **26,334 ms**、图表 **26,980 ms**、分页符 **28,818 ms**、公式 >30s `OP_TIMEOUT`（均插入成功） | **SEVERE LAG**（均触发全量 `refresh()`） |
| 插入控件 | `链接…` / `书签…` / `页码（底端居中）` | **710 ms** / **634 ms** / 插入页码 **1,375 ms** | **PASS** |
| 引用/版式/视图 | `查找`（`"108.2"`）/ `缩放` / `字数统计` | 查找 **407 ms**（14 命中跳至 108.2 节）；缩放 **346/375 ms**；字数统计 **393 ms** | **PASS（快速）** |
| 引用/版式/视图 | `插入目录`（662 个标题） | 阻塞约 120s 后报错：**`"Document exceeds the render page budget."`**（`撤销` 恢复至 615 页） | **FAIL**（单栏 `.sdk-field-display` TOC 被当成不可分块原子体） |
| 引用/版式/视图 | `题注` / `表目录` / `脚注` / `页边距` / `页面边框` / 视图切换 | 脚注 **25,330 ms**；Web/大纲/草稿 **10,980 / 1,243 / 9,466 ms**；页边距/边框/页面视图切回 >30s（第 525 页生效） | **PASS / SLOW** |
| 审阅与协作 | `新建批注` / `上/下一条批注` / `载入固定示例提案` | 提交批注 **28,595 ms**（110→111）；导航 **323 / 486 ms**；载入提案 **1,973 ms** | **新建批注严重卡顿** |
| 审阅与协作 | `开启修订` + 键入 + **`接受所有修订`** | 开启修订 **28,761 ms**；`接受所有修订` 报错：**`"Document input exceeds maxCssNodes (100003 > 100000) in CSS."`** | **FAIL**（600p 修订审阅盲目重刷全篇 135 张表样式导致 CSS 节点爆炸） |
| 保存与导出 | `另存为文档包` / `导出 DOCX` | ZIP **644 ms**；DOCX **1,249 ms**（`保留原生批注 111 条`，0 警告） | **PASS（快速）** |
| 保存与导出 | **`导出 PNG`** / **`导出 PDF`** | 报错：**`"Word text run projection exceeds the render node budget."`**（PDF 耗时 **4,618 ms** 失败） | **FAIL**（Node 转换服务沿用默认 `maxNodes: 50_000 / maxPages: 256`） |

### 10.3 Headless Chrome CDP 热点定量剖析（同版本 `e6f5275`）

通过 Playwright + Chrome CDP `Profiler` 对 `stress-600p.docx` 逐操作采样实测，精确定位耗时占比：

| 操作 | CDP 总耗时 | 主要耗时栈与根因 |
| --- | --- | --- |
| **冷开 (`stress-600p.docx`)** | `10,777 ～ 11,085 ms` | `preview.render` **8,379 ms**（`pagination.measure` 5,034 ms = `flow.layout` 2,873 ms + `word-punctuation` 1,777 ms；`resolvePreviewFonts` 965 ms；`composeWordNumbering` 877 ms；`openDocument` 331 ms；editor mount 476 ms） |
| **键入 `Hello`** | `585 ms` | `commitLocalText` 453 ms → `DocumentEdit.ensureIndex` 单独二次遍历 73k 节点 **242 ms (41%)** + `apply` 289 ms |
| **`Enter + Backspace` 合并** | `1,191 ms` | `commitLocalParagraphBreak` 523 ms + `commitLocalParagraphMerge` 316 ms → `apply` 294 ms + `verifyHtml` 188 ms + `compareStates` 158 ms |
| **延迟重排 (`flushLayout`)** | `951 ms` | `preview.reflow` 950 ms → `pagination.measure` 727 ms (`flow.layout` 405 ms + `word-punctuation` 261 ms) |
| **`Undo (Meta+Z)`** | `449 ms` | `tryLocalParagraphUpdate` → `getNode` **280 ms (62%)** 因 Word 会话只保留 1 棵 AST 导致 `Undo` 时重新解析 5.5 MB HTML |
| **插入 `3×3` 表格** | `14,109 ms` | `rich-text` 日志命中 **`LOCAL_FAIL_18`** 与 **`LOCAL_FAIL_15`**，`tryLocalTableUpdate` 被迫回退至整篇 **9,885 ms** 全量 `refresh()` |
| **拖拽列宽 (`+40px`)** | `9,920 ms` | 同上命中 **`LOCAL_FAIL_18` + `LOCAL_FAIL_15`**，回退全量 `refresh()` |

---

## 11. Pass 1 暴露的 7 项根因与 Wave 8 整改计划（待实施）

根据以上 CDP 与实测诊断，Pass 1 暴露的卡顿与 4 个报错均可收口为 7 个明确根因，并规划为 **Wave 8（4 个零文件重叠并行 Codex 任务）** 予以根治，随后执行 **Pass 2 600 页高频日常编辑全场景真机测试**：

| 序号 | 问题与报错根因 | Wave 8 对应修复任务 |
| --- | --- | --- |
| **1** | `tryLocalTableUpdate` 在分页包装 DOM（含无 `data-node-id` 的 `.sdk-flow`/`.sdk-section-box` 或 `.sdk-auxiliary`）下触发 `LOCAL_FAIL_15`，使 `insertWordTable`、列宽/行高拖拽、单元格编辑及表撤销退化为 10–19s 全量 `refresh()` | `fix-editor-local-reconcile-and-fast-ops` |
| **2** | `tryLocalParagraphUpdate` 拒绝 `p <-> h1..h6` 标签切换、未放行 `data-word-line-rule`/`data-word-reset-text` 与尾部单类 `.wr-*`/`.word-user-*` 规则，且 `composeParagraph` 未同步 `<style data-sdk-source-styles>`，导致 `标题 2`、`格式刷`、`清除格式` 触发 15–21s `refresh()` | `fix-render-toc-pagination-and-sync-styles`<br>`fix-editor-local-reconcile-and-fast-ops` |
| **3** | `session.subscribe` 对仅改元数据或正文外辅属故事的事务（`开启修订`、`新建批注`）未做无刷新快路径，导致 ~29s 全量 `refresh()` | `fix-editor-local-reconcile-and-fast-ops` |
| **4** | `wordTableStyleTargets` 在 `reviewWordRevisions` / `setWordStyle` 时盲目把全部 135 张表纳入重刷，且 `refreshWordTableStyles` 未在单表内去重等价 CSS，直接产出 `100004 > 100000` (`maxCssNodes`) 崩溃 | `fix-core-perf-and-table-css` |
| **5** | `DocumentEdit` 构造仍做独立 73k 节点 `ensureIndex()`（~242 ms/操作），且 `document-session` 只保 1 棵热 AST 拖慢连续 `Undo`/`Redo` | `fix-core-perf-and-table-css` |
| **6** | `flow.ts` `atomicInlineAncestor()` 把单栏块级 `.sdk-field-display` 当成不可拆原子体，导致 662 项目录在分页时无限顺延直至命中 1,024 页限制 | `fix-render-toc-pagination-and-sync-styles` |
| **7** | Playground Vite 转换中间件与请求未配置 600 页级别渲染限额，导致 PNG/PDF 导出沿用默认 `maxNodes: 50_000 / maxPages: 256` 而失败 | `fix-playground-conversion-limits` |

> 下一步：提交当前报告检查点后，立即执行 Wave 8 并行修复、Headless Chrome 耗时复验、以及基于 `stress-600p.docx` 的 **Pass 2 高频日常编辑全场景真机浏览器验证**（覆盖连续中英文/IME 键入、10× 退格、普通/列表段落 `Enter -> Backspace` 合并、跨多段选区删除/覆盖替换、复制/剪切/多行粘贴、5× `Undo/Redo`、`Shift+Enter`、多段对齐与标题切换、列表 `Enter`/`Tab`/`Shift+Tab`/空行退出、表格 `3×3` 全套增删行列/合并拆分/拖拽列宽行高/删除恢复、查找替换、第 300/600 深页直接编辑及全部 4 项原报错项复验）。

---

## 12. Wave 8 实施、复验结果与架构演进衔接（`d40b3a2`）

Wave 8 通过 Codex orchestrator 并行实施了第 11 节规划的 4 个任务，并在回归检查后补齐了共享表类保护与测试严格类型标注。

### 12.1 已合入提交与 Codex 线程

| 任务 / 提交 | Merge Commit | 核心改动范围 | Codex `thread_id` |
| --- | --- | --- | --- |
| `fix-core-perf-and-table-css` (`20261202-211133-doffi`) | `175047f` | 收窄 `wordTableStyleTargets`（修订审阅仅定位含变更修订的祖先表，新建非默认样式不重刷既有表）、单表内按 `canonical(properties)` 去重生成 `wt-<id>-<slot>`、`ParsedHtml.cloneTreeWithIndex()` 消除 `DocumentEdit` 二次 73k 树遍历、热历史 AST 下限抬高至 `MIN_WARM_HISTORY_TREES = 4` | [`01a236e1-c159-7161-85ab-b98740df8597`](codex://threads/01a236e1-c159-7161-85ab-b98740df8597) |
| `fix-render-toc-pagination-and-sync-styles` | `640c090` | `flow.ts` `atomicInlineAncestor()` 放行单栏块级 `.sdk-field-display`（避免多栏 `INDEX` 外的大型域被整体视为不可拆分）；`preview.ts` `composeParagraph()` 在样式变更时同步 `<style data-sdk-source-styles>` | [`01a236e1-c159-71a1-b36a-4cd69ba6fefd`](codex://threads/01a236e1-c159-71a1-b36a-4cd69ba6fefd) |
| `fix-editor-local-reconcile-and-fast-ops` | `695ed7d` | 修复 `tryLocalTableUpdate` 在 `.sdk-flow`/`.sdk-section-box`/`.sdk-auxiliary` 分页 DOM 下的 `LOCAL_FAIL_15`、放宽 `wt-*` 单类增量匹配、支持 `p <-> h1..h6` 与 `.wr-*`/`.word-user-*` 局部协调；`rich-text.ts` 为纯元数据或正文外辅属故事提交增加零 `refresh()` 快路径 | [`01a236e1-c159-7cc1-b4f5-6ecf1f57ce96`](codex://threads/01a236e1-c159-7cc1-b4f5-6ecf1f57ce96) |
| `fix-playground-conversion-limits` | `eb5320f` | Playground Vite 开发转换中间件与 `downloadRendered()` 对 `/__doffi/convert` 显式配置 600 页预算（`maxNodes: 300_000`、`maxPages: 1024`、`maxPrintNodes: 1_500_000`、`timeoutMs: 120_000`、`maxMessageBytes/maxOutputBytes: 64 MiB`） | [`01a236e1-c159-7481-b906-4da9588bf29e`](codex://threads/01a236e1-c159-7481-b906-4da9588bf29e) |
| 回归补修 | `d40b3a2` | 修复 [word-table-styles.ts](file:///Users/danny/work/llm/doffi/packages/core/src/session/word-table-styles.ts) 仅在文档没有任何表仍引用旧 `wt-*`（如导入共享 `wt-c*`）时才清零声明；修复 [word-table-prepare-perf.test.ts](file:///Users/danny/work/llm/doffi/packages/core/tests/word-table-prepare-perf.test.ts) 与 [local-reconcile.test.ts](file:///Users/danny/work/llm/doffi/packages/editor/tests/local-reconcile.test.ts) 在 `exactOptionalPropertyTypes` 下的严格 TS 标注 | — |

### 12.2 构建与自动化回归检查（`d40b3a2`）

- `pnpm build:packages`、`npx tsc --noEmit -p apps/playground/tsconfig.json`、`npx tsc --noEmit -p tsconfig.tools.json`、`pnpm check:boundaries`、`git diff --check`：全部通过。
- 6 个核心回归测试文件共 **204 / 204 用例通过**（耗时 `3.49s`）：
  - `packages/office/tests/docx-phase1-optimizations.test.ts`（14）、`packages/office/tests/docx-table-styles.test.ts`（26）、`packages/core/tests/word-table-prepare-perf.test.ts`（21）、`packages/core/tests/document-session.test.ts`（33）、`packages/render/tests/render-perf-optimizations.test.ts`（46）、`packages/editor/tests/local-reconcile.test.ts`（64）。

### 12.3 `stress-600p.docx`（614 页）Wave 8 前后实测对比

在 Chrome Headless（`1440×900`，Playground `http://127.0.0.1:5179/`）与 Node 环境下对同一份 `stress-600p.docx` 复测结果如下：

| 验证项 | Wave 8 前（Pass 1 / `e6f5275`） | Wave 8 后（`d40b3a2`） | 变化 / 结论 |
| --- | --- | --- | --- |
| **冷开 (`coldOpen`)** | `10,719 ～ 11,085 ms`（Headless CDP） | **`10,553 ms`**（`frameCount: 1`、`papers: 9`、`tables: 134`、`alert: null`） | 基本持平（全量 614 页首屏同步排版下限） |
| **连续键入 `Hello` / `Enter` / `Backspace` 合并** | `Hello` `585 ms`；`Enter+BS` `1,191 ms` | `Hello` **`599 ms`**；`Enter` **`586 ms`**；`BS 合并` **`488 ms`** | 保持稳定（主要受 Core 全树克隆底噪约束） |
| **重排后撤销 (`Meta+Z`)** | `449 ms`（未重排前）～ `4.0 s` | **`2,265 ms`** | **仍偏慢**（前次布局变化触发延迟整篇重排开销） |
| **插入 `3×3` 表格** | `14,109 ～ 15,968 ms` | **`550 ms`**（表格数 `134 → 135`） | **25x ～ 29x 提速**（命中局部表格协调） |
| **拖拽调整列宽 (`+40px`)** | `9,920 ～ 16,172 ms` | **`347 ms`**（`201 → 241 px`） | **28x ～ 46x 提速** |
| **拖拽调整行高 (`+24px`)** | `16,865 ms` | **`440 ms`**（`38 → 62 px`） | **38x 提速** |
| **应用段落样式 `标题 2`** | `20,828 ms` | **`712 ms`**（`P → H2`） | **29x 提速** |
| **开关修订模式 (`trackChanges`)** | `28,761 ms` | **`273 ms`** | **105x 提速** |
| **接受所有修订（220 条）** | 报错 `maxCssNodes (100003 > 100000)` | **零报错通过**（`remainingRevisions: 0`、`stylesheetCssNodes: 527`；Chrome **`12,773 ms`**，Node **`17,312 ms`**） | **CSS 节点爆炸根治**，批量遍历耗时仍待结构优化 |
| **导出 PNG（第 0 页 `/__doffi/convert`）** | 报错 `Word text run projection exceeds the render node budget.` | **HTTP 200 / `ok: true` / `13,708 ms`**（`image/png`、`357,152` base64 字符、`614` 页） | **节点预算报错根治**（整本 614 页 PDF 共用同限额配置，本轮未单独执行全本 PDF 转换） |
| **插入目录（662 个标题）** | 阻塞约 120s 后报 `render page budget` | **>120,075 ms 超时**（未再报页预算错，但主线程仍在单段大量行内文本布局循环内阻塞） | **仍阻塞**（需在架构改造中行级块化） |

### 12.4 遗留结构性问题与架构演进衔接

Wave 8 已验证局部修补能够消除 600 页场景下的具体 Bug 与核心表格/标题/修订开关回归，但同时也暴露出必须由架构升级解决的剩余瓶颈：
1. 未进局部白名单的块级功能（列表、图片、形状、文本框、图表、脚注、分页符等）与高度变化后的 `preview.reflow()` 仍退化为全文档扫描（导致 `Undo 2.26s` 及未入白名单操作十几秒卡顿）；
2. 662 项目录在单一 `white-space: pre-wrap` 的 `.sdk-field-display` 内由 `flow.ts` 逐行二分回溯，需转为扁平行块并搭配早停分页；
3. Core 结构事务每步仍克隆整棵 73k 节点 parse5 树、`reviewWordRevisions` 批量耗时 `12.7～17.3s`，且冷开/切编辑态仍受 614 页同步全量排版与双 Iframe 重建限制。

完整的三阶段架构改造详细设计（里程碑 **A → C → B** 及其接口草案、文件边界、Parallel 任务拆分与 600 页验收矩阵）见 [docx-large-document-architecture.md](docx-large-document-architecture.md)。
