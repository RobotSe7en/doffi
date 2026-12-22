# 超长 DOCX 文档演进架构设计 v2（经代码深审的直接可实施蓝图）

> [!IMPORTANT]
> **文档状态：DOCX 专题演进方案（经逐行代码审查修订 v2；本文档中标注为目标改动的新接口、数据结构与性能优化均属规划设计，尚未合入当前运行时代码）**。
>
> **统一架构升级指引**：覆盖 **>1,000～3,000 页 DOCX、多媒体百页 PPTX、50 万+行 XLSX 与多人类/多 Agent 实时协作** 的全格式蓝绿重构蓝图已整合至 [v3-unified-architecture.md](v3-unified-architecture.md)——按最新决策，本文将作为 **Phase 0（直接落地零浪费的 `A0 + A3 + B1`）** 的详细技术规范，原第 5 节里程碑 C（`parse5` 私有 CoW）已由 v3 第 1 阶段统一分块 CRDT 内核取代并跳过。
>
> 前置实测基线（Round 4～Wave 8）见 [docx-performance-ux-audit.md](docx-performance-ux-audit.md)；现有架构与模块契约见 [architecture.md](architecture.md)、[document-session.md](document-session.md) 与 [pagination-rendering.md](pagination-rendering.md)。

---

## 0. v1 方案代码审查结论与 7 项必须修订项

在把 v1 草案（commit `4c795f8`）逐模块对照现有源码核对后，结论如下：**总体三支柱方向（增量渲染重构 `A` + Core 写时复制块池 `C` + 单画布与渐进分页 `B`）以及 `A → C → B` 优先级排序完全合理；但 v1 存在 7 处直接影响可实施性与真实收益的遗漏/陷阱，必须在本 v2 蓝图中修正后再动工：**

| # | v1 遗漏或判断偏差 | 代码核实定位（精确行号与符号） | v2 修订方案与直接改动动作 |
| --- | --- | --- | --- |
| **1** | **把 `reviewWordRevisions` 17.3s 优化错误延后到里程碑 C** | [packages/core/src/session/word-revisions.ts](../../packages/core/src/session/word-revisions.ts#L466-L590) 中 `for (const revision of selected)` 每次调用 `edit.removeSource()` / `edit.unwrapSource()` 后都会清空 `edit.cachedHtml`，紧接着 L468 与 L580 的 `parse().peekNode(...)` 触发 `edit.parseCurrent(files)`——**220 条修订连续重解析整篇 73k 节点 220 次**（`220 × ~78 ms ≈ 17.16 s`） | **前移至 1 天可见效的预备阶段 `A0`**：在 `DocumentEdit`（[edit.ts](../../packages/core/src/document/edit.ts#L151-L215)）新增只读 `peekSource(nodeId)` 直查实时 `nodeIndex`，不失效也不重解析整篇；仅 30 余行即可把 `接受所有修订` 从 `17.3 s` 压至 `~150–250 ms` |
| **2** | **v1 `A2` 只改造 `flow.ts`，遗漏了 `flow.ts` 之外 6 处全篇 O(N) 扫描** | (a) **双重 `source.reindex()`**（[preview.ts:1044](../../packages/render/src/preview.ts#L1044) + [pagination.ts:459](../../packages/render/src/pagination.ts#L459)，~760 ms）且 `pagination.ts:92` `sourceElements` 与 `source-index.ts:204` `mainOrder` 会在局部 DOM patch 后陈旧；(b) `preview.ts:537-538` 无条件全篇跑 `composeWordContextualSpacing`（全扫 `*` 166k 节点）与无作用域 `composeWordTypography`；(c) `pagination.ts:420-432` 无条件 `virtualizer?.dispose()` + `paginator.reset()` + 全量 `punctuation`/`runWidths`/`tabs` 重测；(d) `pagination.ts:480-488,838-845` 全量清空 `layer`/`front`、跑 `document.querySelectorAll("*").length`、重建 614 页 `clipPath`；(e) `pagination.ts:876-944` `mapNodePages()` 对 **8,907 个块逐个读 `getBoundingClientRect()`** 且被 `preview.ts:601` 每次无条件调用；(f) `preview.ts:613-619` `resolvePreviewFonts` 在大域更新后扫全表 | 将 A2 升级为**全链路脏区重排**：删除重复 `reindex()`，为 `PreviewSource` 增加 `patchSubtree()`，为 `composeWordContextualSpacing`（[word-contextual-spacing.ts](../../packages/render/src/word-contextual-spacing.ts#L10-L24)）和 `word-punctuation`/`runWidths`/`tabs` 增加脏块作用域，把 `mapNodePages` 改为基于 `checkpoints` 的纯内存推导（零 DOM 读取），实现 `PageVirtualizer` 局部窗口更新与纯数学平移 |
| **3** | **v1 对 662 标题 TOC `>120 s` 超时的机理描述不够精确** | [fields.ts:142](../../packages/render/src/fields.ts#L142) 中 `TOC`/`TOF`/`BIBLIOGRAPHY` 落入 `displayText(document, target, value)`，把 662 行拆成约 **3,300 个内联 `<span data-word-script>`** 塞进单一 `<p>` 内 `<span class="sdk-field-display">`；随后 [flow.ts:539-650](../../packages/render/src/flow.ts#L539-L650) 在**内联 `<span>` 内部**插入块级 `.sdk-page-gap` 并反复对全部 3,300 个 `span` 执行 `visualLines()` 与从头重启 `overflow()`（`O(页数 × span数 × 轮次)`）；同时 [word-parity-controls.ts:351-367](../../packages/editor/src/word-parity-controls.ts#L351-L367) 在 `insertWordField` 后立刻 `queueMicrotask(onUpdateFields)` 触发背靠背双刷新 | **细化 A3**：复用 `fields.ts:107-140` 已验证的 `TOA` `.sdk-toa-entry` 扁平双栏结构，为 `TOC`/`TOF`/`BIBLIOGRAPHY` 输出 `<div class="sdk-field-line">`；在 `flow.ts:468` `paragraph()` 为只含行块的单栏 `.sdk-field-display` 提供**单遍前向 `O(L)` 分页分支**（零 `visualLines`、零内联 `span` 内部拆断）；在 `word-parity-controls.ts` 合并插入与首轮求值 |
| **4** | **v1 里程碑 C（CoW）遗漏了 `@doffi/core` 5 项硬不变量** | (a) [html.ts:260-285](../../packages/core/src/document/html.ts#L260-L285) 的 `maxCssNodes` 对重复 `style="..."` 字符串只首见计全量 `N`、复用仅计 `1`（直接累加各块 `cssNodes` 会高估导致单测失败）；(b) `html.ts:308-326` 校验全局 `id` 与 `data-node-id` 跨块唯一性；(c) [edit.ts:1969-2029](../../packages/core/src/document/edit.ts#L1969-L2029) `verifyHtml()` 每次提交仍整树序列化并重解析 73k 节点；(d) 需明确**仅作用于 `kind === "document"`**，且必须与 `text-revision.ts`（`replaceTextLeaf`/`setStyleLeaf` `< 1 ms` 快路径）以及 `<section>`/`<article>` 壳属性编辑共存；(e) `html.ts:522-556` `textOffset()`/`textScope()` 需要前缀和数组 | 为 `FrozenBlock` 增加 `inlineStyleCounts: ReadonlyMap<string, { uses: number; nodes: number }>` 与 `domIds`；用全局引用计数差分更新替代简单累加；将 `verifyHtml()` 替换为仅校验脏块的 `verifyDirtyBlocks()`；用 `Int32Array` 块文本前缀和实现 `O(1) + 块内局部扫描` 的 `textOffset()` |
| **5** | **v1 里程碑 B1 未解耦「画布宿主」与「右侧批注侧栏宿主」** | [workbench.ts:250,353](../../packages/editor/src/workbench.ts#L250) 在 `appearance: "workspace"` 下并未隐藏 `interactionHost`（`interactionHost.hidden = !workspace`），因为 `interactionHost` 还承载右侧**批注侧栏与审阅面板** | 由 `workbench.ts` 托管唯一 `SharedPreviewHost`（单 `mountPreview` iframe + 缩放舞台 + `SourceProjection`），向 `mountDocumentInteraction`（保留批注栏与只读选区控制）和 `mountDocumentTextEditor`（通过 `AbortController` 挂载/卸载 `contenteditable`、输入事件、拖拽手柄与格式状态）注入 `{ sharedPreview }` |
| **6** | **v1 里程碑 B2 遗漏 3 个渐进分页陷阱，且 `< 2 s` 冷开缺少 `B3` 支撑** | (a) [pagination.ts:838-845](../../packages/render/src/pagination.ts#L838-L845) `clipPath` 仅裁切 `0..count-1` 已排页，会把渐进态下方未排段落直接裁隐形；(b) 跳转到第 300 页若先 `scrollTo` 再排版会导致坐标漂移；(c) `@doffi/node` 与 `printDocument()`、`hasStoryFloats`、分栏均衡节必须同步，后台完成后需调 `fields.repeat(pages)` 更新 `NUMPAGES`；(d) 按 CDP 数据拆分，仅删去 `flow+punctuation+fonts+numbering`（`~6.5 s`）后，**`openDocument` + iframe 解析 + `source-index` + `projection.capture` + `word-languages` + `decorate` + `rich-text` 仍占 `~2.5–3.2 s`** | 补齐 3 个运行时防守门禁；并**坦诚修正冷开预期并新增 `B3`**：**`B1 + B2` 单做冷开真实落点为 `~2.5–3.5 s`**，只有叠加 **`B3`**（`projection.capture` 惰性化、`word-languages` 快速跳过与单遍 `source-index`）才可稳定达到 **`~1.8–2.5 s`** |
| **7** | **执行顺序需细化并定义零冲突 Codex 并行清单** | v1 未区分预备零风险收益与跨包强依赖边界，也缺少可直接派发给 Codex worktree 的文件白名单与精确门禁命令 | 确立四段式路线 **`A0 → (A1 / A2 / A3) → (C1 / C2 / C3) → (B1 / B2 / B3)`**，并为每个子阶段提供精确 `allowed_files`、非目标约束与 Vitest 验证指令 |

---

## 1. 基线、约束与不可破坏的系统不变量

截至 `feat/docx-perf-ux@d40b3a2`（Wave 8 完成后，详见 [docx-performance-ux-audit.md 第 12 节](docx-performance-ux-audit.md)），`stress-600p.docx`（614 页、73,137 个源码 HTML 节点、166,539 个 DOM 元素、134 张表格、110 条批注、220 条修订）的实测基线为：

- **已达标项（Wave 8 成果）**：默认限额冷开（`10,553 ms`）、常规局部键入/回车/段落合并（`488–599 ms`）、插表（`550 ms`）、列宽拖拽（`347 ms`）、行高拖拽（`440 ms`）、样式切换 `标题 2`（`712 ms`）、修订开关（`273 ms`）、`接受所有修订` CSS 节点不越界（`527` 节点）、第 0 页 PNG 转换正常返回（`13,708 ms`，HTTP 200）。
- **仍受架构天花板限制项**：未入白名单编辑退回 `refresh()`（10～29 s 卡顿）、高度变化后 `Undo` 延迟重排（`2,265 ms`）、662 标题 `插入目录`（`>120,075 ms` 超时）、220 条 `接受所有修订`（Chrome `12,773 ms` / Node `17,312 ms`）、冷开整本同步排版（`10,553 ms`）、`查看 ↔ 编辑` 重建双 Iframe（`> 40 s`）、`MIN_WARM_HISTORY_TREES = 4` 热历史上限。

### 1.1 五项系统硬不变量（全阶段不得破坏）

1. **单一版本化真相源**：持久化载体始终是版本化 HTML 文档包（`manifest.json`、`content.html`、`styles.css`、`metadata.json`、`annotations.json` 及受控资产），任何增量块池或编辑器 DOM 都不得成为第二套竞争性权威副本。
2. **人机统一事务边界**：人类编辑与 AI 模型提案始终经由同一 `DocumentEditingSession` 事务边界、静态边界校验、UTF-16 锚点映射与撤销栈。
3. **纯第一方实现**：所有正文排版、分页、富文本协调、CoW 块树与 OOXML 读写均保持本仓库纯第一方 TypeScript 实现，不引入第三方排版或富文本内核。
4. **安全隔离**：预览与编辑 `iframe` 保持无脚本禁用执行（`sandbox` + CSP），工作台交互覆盖层与临时视口节点通过 `SourceProjection` 与 `viewNodeRole` 隔离，不进入源码持久化。
5. **离线导出与中文排版全量等价**：所有首屏渐进与脏区早停策略仅作用于交互视口；`printDocument()`、`@doffi/node` PDF/PNG、`updateFields()` 汇总以及中文字符脚本（`ascii`/`hAnsi`/`eastAsia`/`cs`）、标点挤压、行网格与页边距对齐必须 100% 与全量精确结果等价。

---

## 2. 总体架构演进总览

```mermaid
flowchart LR
  subgraph S0["阶段 A0 (1 天见效)"]
    A0_REV["edit.peekSource(id) O(1)\n消除 220 次 73k 树重解析"]
    A0_IDX["去掉 preview.reflow() 中\n重复的 source.reindex()"]
  end

  subgraph SA["阶段 A (@doffi/render + @doffi/editor)"]
    A1["A1: 通用块区间协调\ncomposeSubtree + 局部列表编号"]
    A2["A2: 全链路脏区早停重排\n局部排版 + checkpoint + 纯内存 nodePages"]
    A3["A3: TOC/TOF 行块化\n.sdk-field-line 单遍 O(L) 分页"]
    A1 --> A2
    A3 --> A2
  end

  subgraph SC["阶段 C (@doffi/core 内部)"]
    C1["C1: FrozenBlock CoW 块池\n含全局内联 CSS 去重计数与前缀和"]
    C2["C2: verifyDirtyBlocks()\n增量 HTML 校验与按需拼接"]
    C3["C3: compareStates() 引用跳过\n移除 MIN_WARM_HISTORY_TREES=4 上限"]
    C1 --> C2 --> C3
  end

  subgraph SB["阶段 B (@doffi/editor + @doffi/render)"]
    B1["B1: SharedPreviewHost 单 Iframe\n解耦画布宿主与右侧批注栏"]
    B2["B2: 渐进分页控制器\n首屏 12 页 + <=12ms 分帧 + 尾区 clipPath"]
    B3["B3: 冷开二次提速\n惰性 projection + 脚本快跳过 + 单遍索引"]
    B2 --> B3
  end

  S0 --> SA --> SC --> SB
```

### 四阶段职责与风险矩阵

| 阶段 | 主责包范围 | 解决的核心瓶颈 | 预估改动量与风险 | 里程碑级核心收益（`stress-600p.docx`） |
| --- | --- | --- | --- | --- |
| **A0** | `@doffi/core` + `@doffi/render` | `reviewWordRevisions` 循环重解析 220 次；`reflow()` 双重 `reindex()` | ~80 行；**极低风险** | 220 条修订 `17,312 ms → ~200 ms`；单次 `reflow` 直接少 `~380 ms` |
| **A (A1/A2/A3)** | `@doffi/render` + `@doffi/editor` | 662 项 TOC 超时；未入白名单编辑刷新悬崖；2.2s 全篇同步重排 | 中等改动；**低～中风险** | TOC `>120s → < 1.5s`；日常编辑全部走增量 `< 500ms`；高度变化 `reflow < 150ms` |
| **C (C1/C2/C3)** | `@doffi/core`（内部封闭） | 73k 节点每次克隆与校验底噪（~400–550ms）；4 步热历史驱逐上限 | 核心结构改造；**中风险**（靠契约全测护栏） | 结构编辑与任意深度 `Undo`/`Redo` 的 Core 耗时压至 **`< 15 ms`**，整体键入/合并 **`< 80 ms`** |
| **B (B1/B2/B3)** | `@doffi/editor` + `@doffi/render` | `>40s` `查看 ↔ 编辑` 重建 Iframe；`10.55s` 首屏全本同步冷开 | 宿主与调度重构；**中风险**（`@doffi/node` 强制走同步路） | 模式切换 **`< 50 ms`**；首屏冷开 `B1+B2` 达 **`2.5–3.5 s`**，叠加 `B3` 达 **`1.8–2.5 s`** |

---

## 3. 预备里程碑 A0（独立立即可做：消除 17.3s 修订瓶颈与重复全树扫描）

### 3.1 A0-1：`DocumentEdit.peekSource(nodeId)` 消除 `reviewWordRevisions` 220 次重解析

- **修改文件**：
  - [packages/core/src/document/edit.ts](../../packages/core/src/document/edit.ts#L151-L240)
  - [packages/core/src/session/word-revisions.ts](../../packages/core/src/session/word-revisions.ts#L455-L595)
- **问题根因**：[word-revisions.ts:466-590](../../packages/core/src/session/word-revisions.ts#L466-L590) 在外层每次调用 `edit.removeSource()` / `edit.unwrapSource()` 后，都会触发 `edit.invalidateHtml()`（清空 `this.cachedHtml`）。紧接着下一条迭代执行 `const node = parse().peekNode(revision.nodeId)`（L468）以及尾部的 `move` 清理循环执行 `const source = parse(); source.peekNode(id)`（L580），迫使 `edit.parseCurrent(files)` 对整篇 `stress-600p.docx` 重新序列化与 `parse5` 解析 **220 余次**。
- **直接改动规范**：
  1. 在 [packages/core/src/document/edit.ts](../../packages/core/src/document/edit.ts#L151) 为 `DocumentEdit` 增加轻量只读快照读取接口（直接复用 `this.ensureIndex()` 实时同步的 `Map<string, Element>`，该索引已由 `indexSubtree`/`unindexSubtree` 在每次 DOM 变更时维护，**零整树遍历与零 `cachedHtml` 依赖**）：

```ts
export interface LiveSourceNodeView {
  readonly nodeId: string;
  readonly tagName: string;
  readonly attributes: Readonly<Record<string, string>>;
  readonly parentNodeId?: string;
  readonly childNodeIds: readonly string[];
  readonly hasTextContent: boolean;
}

// 在 DocumentEdit 中新增：
peekSource(nodeId: string): LiveSourceNodeView | undefined
```

  2. 在 [word-revisions.ts:468](../../packages/core/src/session/word-revisions.ts#L468) 用 `const node = edit.peekSource(revision.nodeId);` 替代 `parse().peekNode(revision.nodeId)`。主循环中 `node` 仅用于存在性判断；仅当进入极罕见的 `operation.decision === "reject"` 且 `revision.property === "tableException"`（L507）或 `before.grid`（L533）分支时才按需调用 `parse()`（且即使进入 `before.grid`，也可仅用 `edit.peekSource(row)` / `edit.peekSource(cellId)` 完成网格补齐单元更新）。
  3. 在 [word-revisions.ts:577-595](../../packages/core/src/session/word-revisions.ts#L577-L595) 的 `word.moves` 清理循环中，全部改用 `edit.peekSource(id)` 读取 `parentNodeId`、`tagName`、`childNodeIds`、`attributes` 与 `hasTextContent`（空白辅助判定可再配一个 O(subtree) 递归检查 `hasNonEmptyText(element)`），完全消除循环内的 `parse()` 调用。
  4. 注：`reviewWordRevisions` 的外层（L411 附近）在 `selected` 之前仍保留初始 `word.tables` / `sections` 校验；本改动完全不改变任何修订语义，只去掉冗余重解析。

### 3.2 A0-2：消除 `preview.ts:1044` 冗余全树 `source.reindex()`

- **修改文件**：
  - [packages/render/src/preview.ts](../../packages/render/src/preview.ts#L1038-L1052)
- **直接改动规范**：
  - 在 `reflow(next)` 中，当前 L1044 无条件调用 `source?.reindex()`，随后 `measure()` 在 L548（若启用 `centeredWrap` 或 `continuousPunctuation`）又调用一次 `source.reindex()`，且 `pagination.measure()` 在 [pagination.ts:459](../../packages/render/src/pagination.ts#L459) **再调用一次 `source.reindex()`**——正常一次按键触发 `reflow()` 至少连续全扫 166,539 个节点 **2～3 次**！
  - A0 阶段先保留「当无 `pagination`（流式连续布局）时才由 `reflow` 执行 `source?.reindex()`」，有 `pagination` 时先移交给 A1/A2 的局部索引更新与单一索引入口；并在 `preview.ts:548` 避免重复扫表（紧邻 L544 的 `continuousPunctuation.measure` 若未拆分或删除 DOM 节点，不应无条件触发第二次 `source.reindex()`）。

---

## 4. 里程碑 A：统一块协调 + 全链路脏区早停重排 + TOC 行块化分页

> **前置依赖**：建议在 `A0` 合入后或与 `A0` 并行（零文件冲突）推进 `A1`、`A2`、`A3`。

### 4.1 A1：通用块区间协调（`reconcileSectionBlocks` + `composeSubtree` + 局部列表编号）

- **修改文件**：
  - [packages/render/src/preview.ts](../../packages/render/src/preview.ts)
  - [packages/render/src/source-index.ts](../../packages/render/src/source-index.ts)
  - [packages/render/src/word-numbering.ts](../../packages/render/src/word-numbering.ts)
  - [packages/editor/src/rich-text/local-reconcile.ts](../../packages/editor/src/rich-text/local-reconcile.ts)
  - [packages/editor/src/rich-text.ts](../../packages/editor/src/rich-text.ts)

#### 4.1.1 Render 层导出增量协调原语

1. 在 `preview.ts` 扩展 `PreviewController`（内部共享句柄，同时供只读与编辑态使用）：

```ts
export interface SubtreeComposeOptions {
  readonly scope?: "block" | "table";
  readonly changedStyles?: boolean;
  readonly refreshTypography?: boolean;
}

export interface IncrementalReflowRequest {
  readonly dirtyBlocks: readonly HTMLElement[];
  readonly removedNodeIds?: readonly string[];
  readonly beforeHeights?: ReadonlyMap<HTMLElement, number>;
  readonly numberingChangedIds?: ReadonlySet<string>;
}
```

   - `composeBlockSubtree(hostBlock: HTMLElement, rawElement: Element, nextModel: ContentDocumentModel, options?: SubtreeComposeOptions): HTMLElement`：统一处理顶层段落 `p`/`h1..h6`、表格 `table`、独立插图/形状/文本框包装 `div[data-word-object]` / `figure`、图表/公式/脚注容器与分页符 `div[data-word-page-break]`：
     - 清除旧 `.sdk-page-gap`（先在调用前记录基线）；
     - 统一完成脚注/批注徽章绑定、脚本拆分（`composeWordLanguages` 限定在 `hostBlock`）、空段 `<br>` 与表格列宽 `colgroup` + `word-table-*` 合成；
     - 仅以 `hostBlock` 为 `scope` 调用 `composeWordTypography(frame, nextModel, limits, hostBlock)`；
     - 若 `options?.changedStyles` 为真，则更新 `<style data-sdk-source-styles>`（按样式规则文本增量对比/替换，不重跑全本字号探测）并按需要调用 `syncWordTypographySnapshot`。
2. 在 [source-index.ts](../../packages/render/src/source-index.ts#L37-L210) 为 `PreviewSource` 新增增量更新方法 `patchBlocks(addedOrUpdated: readonly HTMLElement[], removedNodeIds: readonly string[])`：
   - 利用现有的 `root` 主文档顺序，只更新受影响顶层块对应的 `elements`、`blocksById`、`order` 与 `mainOrder`（使用二分或相邻锚点在有序数组中局部 splice，替代全篇 `root.querySelectorAll("[data-node-id]")` 扫描 166k 节点）。
3. 在 [word-numbering.ts](../../packages/render/src/word-numbering.ts#L52-L168) 新增局部编号重算 `updateWordNumberingChain(document, word, startBlock, hostedFonts, probes, assetUrls)`：
   - 通过 `word.paragraphs` / DOM 前驱节点反向读取进入 `startBlock` 时的当前 `numberingId` 计数器快照（或从该 `numberingId` 在同 `story` 内首个前驱断点起始，不需扫描无关表格/段落）；
   - 仅沿 `startBlock` 向后扫描同 `story` 后续节点直到无后续同 `numberingId` 关联块（若存在跨级重启则扫描到下一个明确 `startOverride` 或该 `numberingId` 链表尾部）；
   - 对非列表常规编辑（例如段落缩进、插图、插表、撤销某非列表段）直接跳过。

#### 4.1.2 Editor 层统一块区间协调器 `reconcileAffectedBlockRange`

将 [local-reconcile.ts](../../packages/editor/src/rich-text/local-reconcile.ts#L352-L460) 的「先查段落白名单、再查表格白名单、其余直接失败回落 `refresh()`」重构成统一的两步协调流：

1. **受影响顶层块解析**：对 `event.affectedNodeIds` 中每个 `nodeId`，沿现有 DOM 与 `nextSnapshot` 向上解析到其所属直接顶层宿主（`section` 或 `data-office-story` 下的直系块元素；若同时修改了表格内多个单元格，归并到同一所属 `<table>`；若修改仅在单单元格内连续 1～2 段且不改表格属性，归并到单元格内局部段落区间，沿用现有单元格局部快路径）。
2. **保护阈值与严格 `refresh()` 白名单**：满足以下任一条件时直接返回 `false` 走全量 `refresh()`：
   - `<section>` 数量变化、任何节 `pageSetup`/`columns`/页眉页脚引用集合变化；
   - `metadata.word` 视图开关变化（修订显示模式 `all`/`simple`/`original`、`showMarks`、`theme`/样式定义整体替换）；
   - 受影响顶层块总数 **`> 200`**（例如全文一次性替换 1000 段）；
   - 新增/删除的节点跨越多个不相邻节且无法稳定定位共享父容器。
3. **精确 DOM Diff & 编号联动**：
   - 确定父容器（`<section>` 或 `<td>`/`<th>`）内的最小连续块窗口 `[firstIdx .. lastIdx]`，记录旧窗口首块 `beforeTop` 与高度（清理 `.sdk-page-gap` 之前记录）；
   - 对照 `nextSnapshot.html` 中的对应子元素序列化片段（或复用 `parseHtmlFragment` 导入的节点列表），按 `data-node-id` 做就地对齐：新增插入、删除移除、`tagName`/内容变化通过 `composeBlockSubtree()` 替换；
   - 若窗口内有 `data-word-numbering` 或列表样式变更，在向后最近一个块处触发 `updateWordNumberingChain()`；
   - 通过 `source.patchBlocks(dirtyBlocks, removedIds)` 同步索引，最后一次性提交给 `scheduleReflow(request)`。

> **效果覆盖范围**：`Undo`/`Redo`、项目符号与编号切换、`Tab`/`Shift+Tab` 多级列表升降级、插入分节外对象（插图/形状/文本框/图表/公式/脚注引用/分页符）、清除所有格式、格式刷，全部进入增量块通道，不再触发全量 `refresh()`。

---

### 4.2 A2：全链路脏区早停重排（消除 `flow.ts` 内外全量 O(N)）

- **修改文件**：
  - [packages/render/src/flow.ts](../../packages/render/src/flow.ts)
  - [packages/render/src/pagination.ts](../../packages/render/src/pagination.ts)
  - [packages/render/src/page-virtualizer.ts](../../packages/render/src/page-virtualizer.ts)
  - [packages/render/src/word-contextual-spacing.ts](../../packages/render/src/word-contextual-spacing.ts)
  - [packages/render/src/word-punctuation.ts](../../packages/render/src/word-punctuation.ts)
  - [packages/render/src/preview.ts](../../packages/render/src/preview.ts)

#### 4.2.1 必改的 6 项 `flow.ts` 外部隐藏 O(N) 瓶颈（v1 遗漏项全补齐）

| 序号 | 现状位置与隐藏 O(N) 行为 | A2 必须落地的新接口/局部化改造 |
| --- | --- | --- |
| **1** | `preview.ts:537` `composeWordContextualSpacing(frame, model)` 遍历 `root.querySelectorAll("*")` 166k 节点并全篇跑 `getComputedStyle` | 为 `composeWordContextualSpacing` 新增可选第 3 参 `scopeBlocks?: readonly HTMLElement[]`：仅遍历每个脏块及其前后各 1 个同流段落兄弟节点 |
| **2** | `preview.ts:538` `composeWordTypography(frame, model, limits)` 全量未传 `scope` | `composeWordTypography` 本身已支持第 4 参 `scope?: HTMLElement`（[word-typography.ts:55](../../packages/render/src/word-typography.ts#L55)）；增量重排时仅对 `dirtyBlocks` 逐块调用 |
| **3** | `pagination.ts:420-432` 全量 `virtualizer?.dispose()`、`group.paginator.reset()`、`punctuation.reset()`/`measure(group.flow)`、`runWidths`/`tabs` 全扫 | 在 `pagination.ts` 新增 `measureDirty(request: IncrementalReflowRequest): readonly RenderedPage[]`：`punctuation.measureDirty(scopeBlocks)`、`runWidths?.measureScope(scopeBlocks)`、`tabs?.measureScope(scopeBlocks)` 仅处理脏块；未触及页的 `PageVirtualizer` 纸张铬（paper chrome）保留原位 |
| **4** | `pagination.ts:480-488,838-845` 全量 `layer.replaceChildren()`、`document.querySelectorAll("*").length`、重建全部 614 页 `clipPath` 字符串 | 保存可变 `pageContours: string[]`、`pageRects: RenderedPage[]` 与增量节点计数；早停后仅重建受修改页区间 DOM 节点，后续未变页通过 `virtualizer.shiftAfter(anchorPage, deltaPages, deltaYPx)` 仅更新坐标样式；`clipPath` 仅更新变更页的数组项后拼接 |
| **5** | `pagination.ts:876-944` `mapNodePages()` 调 `source.singlePageElements()` 对全部 8,907 块跑 `getBoundingClientRect()`；`preview.ts:601` 每次无条件调用 | 用**纯内存推导**取代 DOM 测量：每个 `BlockFlowCheckpoint` 记录该块所属 `[startPage .. endPage]` 以及块内后代 `nodeIds`（首次/局部 patch 时收集）；`nodePages` 基于页 ID 映射表中直接派生，`0` 次 `getBoundingClientRect()`！若只编辑无 `TOC`/`PAGEREF`/`REF` 等跨页体域的文档，`fields.evaluate()` 也跳过全量体域遍历 |
| **6** | `preview.ts:548,1044` + `pagination.ts:459` 连续多次 `source.reindex()`；`pagination.ts:92` `sourceElements` Map 陈旧 | 移除冗余 `reindex()`，统一使用 `source.patchBlocks()`，并在 `pagination` 中暴露 `syncSourceElements(dirtyBlocks, removedIds)` 同步块映射 |

#### 4.2.2 `PageFlow` 断点检查点与早停算法（`flow.ts`）

```ts
export interface BlockFlowCheckpoint {
  readonly block: HTMLElement;
  readonly startPage: number;       // 在所属 PageFlow 分组中的起始页下标
  readonly endPage: number;         // 在所属 PageFlow 分组中的结束页下标
  readonly relTopPx: number;        // 相对 startPage 内容区顶部偏移
  readonly relBottomPx: number;     // 相对 endPage 内容区底部偏移（height + 跨页位置校验）
  readonly marginTopPx: number;
  readonly marginBottomPx: number;
  readonly splitAcrossPages: boolean;
  readonly keepWithNext: boolean;   // computedStyle.breakAfter === "avoid"
  readonly keepTogether: boolean;   // computedStyle.breakInside === "avoid"
}
```

**执行步骤（`layoutFromDirty(group, dirtyBlocks)`）**：
1. **向后/向前锁定安全锚点 `anchorIdx`**：
   - 在当前 `Group` 的顶层直系块序列中找到最小脏块下标 `firstDirtyIdx`；
   - 若 `firstDirtyIdx` 之前存在与它通过 `keepWithNext`（`break-after: avoid`）粘连的段落、跨多页拆分的表格/段落、或与前驱存在外边距塌陷跨页，则向前安全回退最多直到「**前一个非跨页、且非 `keepWithNext` 末尾、或本页首个完整非跨页块**」`anchorIdx`（通常回退 0～2 个块）；若涉及新删块导致所属节发生变化或回退越过浮动锚定块，安全标记本 `Group` 走普通局部终点。
2. **仅清理脏区后的已有分页断点**：
   - 将 `pageStarts`、`checkpoints` 截断回 `anchorIdx` 前一稳定态；
   - 仅移除 `anchorIdx` 及其后续兄弟块内部与紧邻后方的 `.sdk-page-gap` 与临时分页节点（`anchorIdx` 之前所有块、页头与已排版页完全零读取、零 DOM 写入）。
3. **恢复游标并逐块向后排版**：
   - 恢复进入 `anchorIdx` 之前的物理页下标 `p` 与行内底部参考坐标（从上一完整块的已知页偏移推导，或仅对 `anchorIdx` 所在页首读一次容器边界）；
   - 向后依次排版 `block = blocks[i]`，记录新的 `BlockFlowCheckpoint`；
   - 若存在旧检查点数组 `oldCheckpoints` 且该块未在 `dirtySet` 中、且在旧流中的索引映射存在 `oldCp`：
     - **早停判定条件（5 项须同时满足）**：
       1. `i >= lastDirtyIdx`（已越过最后一个脏块）；
       2. `newCp.splitAcrossPages === oldCp.splitAcrossPages` 且两者均为单一完整块（无跨页拆分残留态）；
       3. `Math.abs(newCp.relTopPx - oldCp.relTopPx) < 0.5 && Math.abs(newCp.relBottomPx - oldCp.relBottomPx) < 0.5`；
       4. `anchorIdx` 到当前页区间未引入跨页浮动体状态变化（`!hasFloatImpact`）且无外边距跨越新旧页边界改变（`!marginCollapseShift`）；
       5. 若是受相同 `marginBottomPx` 约束的结尾，确保无 `keepWithNext` 牵连下一块跨越页边界。
     - **早停动作**：一旦满足，记 `deltaPages = newCp.startPage - oldCp.startPage`。如果 `deltaPages === 0`，直接复用 `i + 1` 至末尾的全部 `oldCheckpoints`（**总页数零变化、0 ms 结束剩余 600 页**）；如果 `deltaPages !== 0` 且当前块恰与旧位置对齐到整数页平移，仅对 `i + 1` 至末尾全部 `oldCheckpoints` 批量更新 `startPage += deltaPages, endPage += deltaPages`（纯数字加法 `< 1 ms`），然后保留现有 `.sdk-page-gap` 元素不动！
4. **若未在当前分组内收敛**：自然继续扫完本 `Group` 即可（退化上界等于单组全扫，绝不留下断层 `.sdk-page-gap`）。

---

### 4.3 A3：大型块级域（TOC / TOF / TOA / BIBLIOGRAPHY）行级块化分页

- **修改文件**：
  - [packages/render/src/fields.ts](../../packages/render/src/fields.ts#L100-L143)
  - [packages/render/src/flow.ts](../../packages/render/src/flow.ts#L468-L658)
  - [packages/editor/src/word-parity-controls.ts](../../packages/editor/src/word-parity-controls.ts#L351-L367)

#### 4.3.1 精确根因（经代码核实）
- 当前 [fields.ts:107-143](../../packages/render/src/fields.ts#L107-L143) 仅对 `kind === "TOA" && value.includes("\t")` 生成扁平 `.sdk-toa-entry` 子行 `div`；而 `TOC`、`TOF`、`BIBLIOGRAPHY` 等全部落入 L142 `displayText(document, target, value)`。对于 662 个标题（每个包含中文、数字、`TOC` 制表页码与换行），`displayText` 在**单个内联 `<span class="sdk-field-display">` 内塞入 ~3,300 个 `<span data-word-script>`**。
- 在 [flow.ts:539-650](../../packages/render/src/flow.ts#L539-L650) 中，`paragraph()` 面对一个跨越多页（~20 页）的大段落：
  1. 在每处跨页断点处收集整个要素的 `visualLines(element)`（扫 3,300 个 span 的全部 `getClientRects()`）；
  2. 把块级 `.sdk-page-gap` **直接插入到内联 `<span>`（`.sdk-field-display`）内部**；
  3. 再重新回到 `overflow(element)` 再次检测是否还有下一次溢出——形成 `20 次溢出 × 3,300 span × 最多 8 轮域收敛` 的复杂度灾难（实测 `> 120,075 ms` 超时）。

#### 4.3.2 直接可实施改动方案

1. **在 [fields.ts:100-143](../../packages/render/src/fields.ts#L100-L143) 推广行块模型 `.sdk-field-line`**：
   - 将 `TOA` 现有的双栏点线/Flex 排版范式扩展至 `(kind === "TOC" || kind === "TOF" || kind === "TOA" || kind === "BIBLIOGRAPHY" || (kind === "INDEX" && value.includes("\n")))` 且包含 `\n` 或 `\t` 的域显示容器：
   - 设置外层 `.sdk-field-display` 拥有标记类 `.sdk-field-lines`（样式：`display: block; width: 100%;`）；
   - 按 `value.split("\n")` 生成扁平行子元素 `<div class="sdk-field-line">`（保留 `TOA` 的 `.sdk-toa-entry` / `.sdk-toa-heading` 向后兼容别名）。若含 `\t`，拆成左标题 `<span class="sdk-field-line-label">` + 中间自动延展点线前导符 `<span class="sdk-field-line-leader" aria-hidden="true">`（`flex: 1; min-width: 12pt; border-bottom: 1pt dotted currentColor` 或使用继承段落 TabLeader 样式）+ 右侧页码 `<span class="sdk-field-line-page">`；若不含 `\t`，保留纯文本行 `<div class="sdk-field-line">`；
   - **关键点**：`evaluate()` 时对比 `view.display.dataset.sdkFieldValue !== result`，且仅当各行字符串数组对应位置变化时才局部 patch 变更行，**第 2 轮页码回填只更新发生变化页码的 `.sdk-field-line-page` 文本节点，不推倒重建 662 个行 `<div>`**！

2. **在 [flow.ts:468](../../packages/render/src/flow.ts#L468) 新增单遍 `O(L)` 行块直排快速路径**：
   - 在 `paragraph(element)` 进入 `visualLines()` 与二分前，检查是否为**单栏可块切分域宿主**（无 `multi-column` 截断限制，且 `.sdk-field-display.sdk-field-lines` 是段落唯一有效行容器，直接子元素全部为 `.sdk-field-line` / `.sdk-toa-entry` / `.sdk-toa-heading` 且不存在跨行内混排原子框）：
   - 执行**单遍前向扫描**：一次读取容器内所有子行的 `top`/`bottom`（利用单次遍历缓存矩形或只读一次后按累计页高比较）：
     - 若某行 `childRect.bottom > currentPageLimit + 0.5`，直接在 `child` **正前方**插入 `.sdk-page-gap` 占位盒，高度等于从前一行底部推至下一页内容顶部的精确差值，页游标加 1 并将累计 `gapOffset` 加到后续行坐标比对中；
     - 整棵 662 行 TOC 的首次分页复杂度由 `O(页数 × 3300 × 8)` 降为 **`O(662)` 单次遍历（`< 15 ms`）**，且 `.sdk-page-gap` 直接在块级 `div` 之间插入，彻底杜绝内联 `span` 内部插入 `div` 带来的浏览器重布局震荡！
   - 若行块数量极少且受多栏均衡或单行 `widows`/`orphans` 特殊约束，保留回落原通用 `paragraph()` 路径。

3. **合并 [word-parity-controls.ts:351-367](../../packages/editor/src/word-parity-controls.ts#L351-L367) 的双刷新开销**：
   - 当前点击「插入目录」后先 `commit(insertWordField)` 触发一轮 DOM 更新与排版，紧接着 `queueMicrotask(() => callbacks.onUpdateFields?.())` 又触发一次完整提交与全篇排版；
   - 修改为：优先在同一操作链中由扩展事务或一次性 `onInsertAndEvaluateField`（先提交插入，在微任务前完成一次受控页码解析与单次重排写回缓存文本），消除插入目录的背靠背双刷新，并避免 [preview.ts:613-619](../../packages/render/src/preview.ts#L613-L619) 在第 2 轮重复全量扫 `.sdk-field-display [data-word-script]`。

### 4.4 里程碑 A 并行任务拆解与验收指令（Codex Ready）

| Worker ID | `allowed_files`（零文件重叠） | 核心任务与严禁事项 | 定向验证命令 |
| --- | --- | --- | --- |
| **`ms-a0-revisions-and-reindex`** | `packages/core/src/document/edit.ts`, `packages/core/src/session/word-revisions.ts`, `packages/core/tests/word-revisions.test.ts` | 新增 `DocumentEdit.peekSource` 并替换 `word-revisions.ts` L468/L580；不改 `ParsedHtml` 结构 | `pnpm --filter @doffi/core exec vitest run tests/word-revisions.test.ts tests/word-edit.test.ts tests/document-session.test.ts` |
| **`ms-a1-fields-toc-lines`** | `packages/render/src/fields.ts`, `packages/editor/src/word-parity-controls.ts`, `packages/render/tests/word-fields-wave2.test.ts`, `packages/render/tests/word-tof-convergence.test.ts` | `TOC`/`TOF`/`BIBLIOGRAPHY` 改为 `.sdk-field-line` 扁平行并局部 patch 页码；合并插入目录双微任务 | `pnpm --filter @doffi/render exec vitest run tests/word-fields-wave2.test.ts tests/word-tof-convergence.test.ts` |
| **`ms-a2-incremental-reflow`** | `packages/render/src/flow.ts`, `packages/render/src/pagination.ts`, `packages/render/src/page-virtualizer.ts`, `packages/render/src/word-contextual-spacing.ts`, `packages/render/src/word-punctuation.ts`, `packages/render/src/preview.ts`, `packages/render/src/source-index.ts` | `flow.ts` 单遍 `.sdk-field-line` 快路径 + `BlockFlowCheckpoint` 早停；补齐 6 处局部化（含纯内存 `nodePages`、`patchBlocks`、去重复 `reindex`） | `pnpm --filter @doffi/render exec vitest run tests/pagination-virtualization.test.ts tests/preview-dirty-flag.test.ts tests/render-perf-optimizations.test.ts tests/phase1-regressions.test.ts` |
| **`ms-a3-unified-reconcile`** | `packages/editor/src/rich-text/local-reconcile.ts`, `packages/editor/src/rich-text.ts`, `packages/render/src/word-numbering.ts` | 通用 `reconcileAffectedBlockRange` + `updateWordNumberingChain`；收窄 `refresh()` 阈值；对接 A2 `scheduleReflow(request)` | `pnpm --filter @doffi/editor exec vitest run tests/local-reconcile.test.ts tests/editor-perf-optimizations.test.ts tests/editor-browser-audit-fixes.test.ts tests/phase1-regressions.test.ts` |

> 注：`ms-a2` 与 `ms-a3` 需共享 `preview` 增量化句柄接口类型时，建议先定义公共类型签名（`composeBlockSubtree`、`patchBlocks`、`updateWordNumberingChain`），或在合入 `ms-a1` + `ms-a2` 后执行 `ms-a3` 接线；四者均可完全脱离 `packages/core` CoW 改动独立合入并验证。

---

## 5. 里程碑 C：Core 持久化块级 Copy-on-Write 文档树 + 批量与历史零驱逐

> **范围硬边界**：本里程碑的持久化分块存储**严格仅对 `kind === "document"`（Word 文档包）启用**；Presentation（PPTX）与 Workbook（XLSX）维持各自现有原生管线。`@doffi/core` 对外公开的类型与序列化 `content.html` 字节保持 100% 等价契约。

### 5.1 精确针对 `@doffi/core` 5 项不变量的数据结构设计

```ts
export interface BlockInlineStyleUsage {
  readonly styleText: string;
  readonly uses: number;  // 该块内具有此完全相同 style 属性字符串的元素数量
  readonly nodes: number; // 解析该单个 style 属性字符串得到的 CSS AST 节点数
}

export interface FrozenBlock {
  readonly blockId: string;                     // 顶层块 data-node-id
  readonly parentId: string;                    // 所属 <section> 或 [data-office-story] 节点的 data-node-id
  readonly root: Tree.Element;                  // 不可变 parse5 子树（均摊 ~8 个节点）
  readonly html: string;                        // 已过白名单与规范校验的外部 HTML 切片
  readonly byteLength: number;                  // UTF-8 精确字节长
  readonly textLength: number;                  // 该块 UTF-16 逻辑文本长度（与 textPositions 口径一致）
  readonly nodeIds: readonly string[];          // 块内全部 data-node-id
  readonly domIds: readonly string[];           // 块内全部原生 HTML id 属性值（用于全局唯一校验）
  readonly elementById: ReadonlyMap<string, Tree.Element>;
  readonly inlineStyleUsage: ReadonlyMap<string, BlockInlineStyleUsage>;
}

export interface ChunkedHtmlState {
  readonly shellTree: Tree.Document;                  // 仅保留 body / article / section / story 骨架
  readonly shellPrefixHtml: string;
  readonly shellSuffixHtml: string;
  readonly containerOrder: readonly string[];         // 有序顶层容器 ID（section / story 等）
  readonly blockOrder: ReadonlyMap<string, readonly string[]>; // containerId -> ordered blockIds
  readonly blocks: ReadonlyMap<string, FrozenBlock>;  // 跨 Revision 共享未变块引用
  readonly ownerBlock: ReadonlyMap<string, string>;   // 任意后代 data-node-id -> 所属 blockId
  readonly domIdOwner: ReadonlyMap<string, string>;   // 全局 HTML id -> 所属 blockId（维护唯一性）
  readonly globalInlineStyles: ReadonlyMap<string, { readonly nodes: number; readonly uses: number }>;
  readonly totalBytes: number;
  readonly totalCssNodes: number;
  readonly dirtyBlockIds?: ReadonlySet<string>;       // 相对直接前驱状态变更的块
}
```

### 5.2 逐条落实 5 项 Core 不变量（消除 v1 隐患）

1. **不变量 1：`maxCssNodes` 内联样式全局去重计费（[html.ts:260-285](../../packages/core/src/document/html.ts#L260-L285)）**：
   - 现有规则：全局维护 `inlineCssStyles: Map<string, { nodes, uses }>`。同一个 `styleText` 字符串首次出现计 `nodes` 个节点，后续每多出现 1 次仅加 **`+1`**，总计费公式为：
     `styleCost(nodes, uses) = uses > 0 ? nodes + (uses - 1) : 0`（总 inlineCssNodes 为全局所有条目 `styleCost` 之和，再加上 `<style>` 样式表规则节点数）。
   - **CoW 增量提交算法**：提交脏块 `B_new`（替代旧块 `B_old`，若新增则 `B_old = null`，删除则 `B_new = null`）时，克隆受影响样式键集合（通常仅 1～5 个）：
     - 先扣除 `B_old.inlineStyleUsage` 每个键的 `uses`（若 `globalUses` 从 `> 1` 降为 `1` 或 `0`，按公式精确差分调整 `totalCssNodesDelta`）；
     - 再加入 `B_new.inlineStyleUsage` 每个键的 `uses`；
     - 校验 `totalCssNodes <= limits.maxCssNodes`，完全精准等价于全量从头扫描 73k 节点！
2. **不变量 2：全局 `id` 与 `data-node-id` 唯一性约束（[html.ts:308-326](../../packages/core/src/document/html.ts#L308-L326)）**：
   - 提交时只检查每个 `dirtyBlock` 的 `nodeIds`（对照全局 `ownerBlock` 确认未被其他非本脏块占用）和 `domIds`（对照全局 `domIdOwner` 确认无重复 `id`，且不与 `shellTree` 内保留的 `id`/`nodeId` 冲突）。
   - 时间复杂度严格锁定为 **`O(脏块节点数)`**，完全兼容重复 `id` / 重复 `data-node-id` 安全测试。
3. **不变量 3：用 `verifyDirtyBlocks()` 替代全篇 `DocumentEdit.verifyHtml()`（[edit.ts:1969-2029](../../packages/core/src/document/edit.ts#L1969-L2029)）**：
   - 现有 `DocumentEdit.verifyHtml()` 每次提交都执行全篇 `serialize(this.tree)` + `parseHtml(source, limits)`（73,137 节点反复重跑！）。
   - **改造策略**：
     - 构造 `DocumentEdit` 时：当 `state.html` 支持 `ChunkedHtmlState` 时，不克隆全树，仅复制轻量 `blockOrder` 与空 `draftBlocks = new Map<string, MutableBlock>()`（**`0` 节点深拷贝**）。
     - 读写入口：保留 `text-revision.ts` 中同脚本单字符替换 `replaceTextLeaf` / `setStyleLeaf` 的 `< 1 ms` 文本层快路径，不走块克隆；一旦调用任何 DOM 写入 API（如 `insertAfter`、`removeSource`、`unwrapSource`、`attributes`、`sourceStyle`、`mergeSourceParagraphMark`），通过 `ownerBlock.get(nodeId)` 定位 `FrozenBlock`，**仅深拷贝该 1～2 个 `FrozenBlock.root`** 入 `draftBlocks`。
     - 若某次操作修改的是 `<section>`、`[data-office-story]` 或 `<body>` 等骨架壳属性，仅克隆 `shellTree` 并保留所有未变 `FrozenBlock` 引用不拷贝。
     - `verifyDirtyBlocks()`：仅对 `draftBlocks` 与新增块执行标签白名单校验（复用 `supportedTags`）、事件属性/禁用协议安全检查、内联 CSS 规范校验、`serializeHtmlOuter` 生成 `block.html`，并用 `totalBytes + Σ(new.byteLength - old.byteLength)` 精确校验 `maxHtmlBytes`。
     - 返回 `ChunkedParsedHtml`（实现现有 `ParsedHtml` 接口），其 `snapshot.html` 通过 `lazyHtml()` 在首次被外部读取（如全量导出或持久化写盘）时线性拼装 `<section>` 壳与各 `block.html`，**日常编辑周期内根本不需要全篇拼接字符串**！
4. **不变量 4：O(1) + 块内局部扫描的 `textOffset()` / `textScope()`（[html.ts:522-556](../../packages/core/src/document/html.ts#L522-L556)）**：
   - 在 `ChunkedParsedHtml` 内部按需延迟构造一次全文档有序块偏移前缀和 `blockTextOffsets: Int32Array`（8,750 块仅占 ~35 KB，构造耗时 `< 0.1 ms`）和块序号索引 `blockPosition: Map<string, number>`；
   - 查询任意 `nodeId` 的 `textOffset` / `textScope` 时：`O(1)` 读出 `blockTextOffsets[blockIdx]`，然后只扫描该 `FrozenBlock.root` 约 ~8 个子节点算出块内局部 UTF-16 偏移相加，彻底消灭 `textPositions()` 全树遍历。
5. **不变量 5：`compareStates()` 块引用跳过与移除 `MIN_WARM_HISTORY_TREES = 4`（[changes.ts:16-134](../../packages/core/src/session/changes.ts#L16-L134)、[document-session.ts:246-270](../../packages/core/src/document-session.ts#L246-L270)）**：
   - `compareStates(before, after)` 检测双方是否均为 `ChunkedParsedHtml`：对 `before.blocks.get(id) === after.blocks.get(id)`（同一 `FrozenBlock` 引用指针相等）的块 **直接 100% 跳过，不分配任何节点 diff 对象**，只对新增、删除或引用不同的块做子级 diff 与 `affectedNodeIds` 归并。
   - 在 `document-session.ts` 中，当文档使用共享 `FrozenBlock`（每步真实增量内存仅为修改的那几个块，数 KB 而非十几 MB 全树）时，撤销栈每一版本保留的 `ChunkedHtmlState` 天然共享未变块对象，**可安全取消 Word 文档上 `MIN_WARM_HISTORY_TREES = 4` 的冷树驱逐阈值与连续 Undo 触发整篇 HTML 重解析的延迟尖峰**（同时继续遵守 `retainedBytes()` 总内存配额保护）。

### 5.3 里程碑 C 并行/有序拆解与验收指令（Codex Ready）

由于 `edit.ts`、`html.ts`、`state.ts` 之间类型紧耦合，建议 C1/C2/C3 按以下文件边界划分（先落地 C1 基础结构，再并行 C2 与 C3）：

| Task ID | `allowed_files` | 核心职责与兼容要求 | 定向验证命令 |
| --- | --- | --- | --- |
| **`ms-c1-cow-block-store`** | `packages/core/src/document/html.ts`, `packages/core/src/document/state.ts`, `packages/core/src/document/chunked-html.ts` (新增内部模块) | 实现 `FrozenBlock`、`ChunkedHtmlState`、全局内联样式去重差分、`id`/`data-node-id` 冲突检查、`Int32Array` 局部 `textOffset`；`kind !== "document"` 零改动 | `pnpm --filter @doffi/core exec vitest run tests/html-character-references.test.ts tests/document-model.test.ts tests/anchor-mapping.test.ts tests/compact-history.test.ts` |
| **`ms-c2-edit-verify-dirty`** | `packages/core/src/document/edit.ts`, `packages/core/src/document/text-revision.ts`, `packages/core/src/session/word-revisions.ts` | `DocumentEdit` 支持 CoW 块草稿与 `verifyDirtyBlocks()`；兼容 `replaceTextLeaf`/`setStyleLeaf`；壳修改回落安全分支 | `pnpm --filter @doffi/core exec vitest run tests/incremental-edit.test.ts tests/word-edit.test.ts tests/word-block-content.test.ts tests/word-inline-content.test.ts tests/word-revisions.test.ts tests/word-table-prepare-perf.test.ts` |
| **`ms-c3-session-diff-history`** | `packages/core/src/session/changes.ts`, `packages/core/src/session/lifecycle.ts`, `packages/core/src/document-session.ts` | `compareStates` 跳过相同 `FrozenBlock` 引用；Word 历史共享块释放 `MIN_WARM_HISTORY_TREES=4` 驱逐瓶颈并维持 `retainedBytes` 护栏 | `pnpm --filter @doffi/core exec vitest run tests/document-session.test.ts tests/core-optimizations.test.ts tests/reconciliation.test.ts tests/word-interaction.test.ts` |

---

## 6. 里程碑 B：单画布一体化 + 渐进分帧分页 + 冷开二次提速（B3）

### 6.1 B1：单画布 `SharedPreviewHost` 共享（解耦画布宿主与右侧批注栏宿主）

- **修改文件**：
  - [packages/editor/src/workbench.ts](../../packages/editor/src/workbench.ts#L160-L360)
  - [packages/editor/src/interaction.ts](../../packages/editor/src/interaction.ts#L36-L150)
  - [packages/editor/src/rich-text.ts](../../packages/editor/src/rich-text.ts#L109-L300)
- **架构要点（修正 v1 未处理的 `workspace` 批注栏约束）**：
  - 在当前 [workbench.ts:250,353](../../packages/editor/src/workbench.ts#L250) 中，`appearance: "workspace"` 模式下 `interactionHost` 并不被隐藏，因为它负责右侧**批注流、锚点定位跳转与审阅卡片**；同时又因为编辑态需要另一个 Iframe，每次 `查看 ↔ 编辑` 都要隐藏/销毁重建一整套 600 页预览 DOM（`> 40 s` 阻塞）。
  - **准确方案**：
    1. `workbench.ts` 创建并唯一拥有一个画布舞台容器 `canvasHost` 与单一 `SharedPreviewHost`（内含唯一的 `mountPreview` 实例、缩放控制器与 `SourceProjection`）；而 `interactionHost` 在 `workspace` 模式下保留作为**右侧批注/审阅侧栏宿主**，不再挂载第二个预览 iframe；
    2. 扩展 `DocumentInteractionOptions` 与 `DocumentTextEditorOptions` 新增可选 `readonly sharedPreview?: SharedPreviewHost`；未传该选项时（独立组件调用或既有单测）维持原自建预览兼容路径，零破坏；
    3. `SharedPreviewHost` 接口抽象：

```ts
export interface SharedPreviewHost {
  readonly preview: DocumentPreview;
  readonly root: HTMLElement; // iframe.contentDocument.querySelector('[data-office-kind="document"]')
  readonly iframe: HTMLIFrameElement;
  readonly projection: SourceProjection;
  setInteractiveMode(mode: "readonly" | "editing"): void;
  acquireMutationLock(owner: "interaction" | "editor"): void;
  updateLayoutMode(next: DocumentModel): void;
}
```

    4. **`setEditing(true/false)` `< 50 ms` 状态切换机**：
       - `true → false`（退出编辑回查看）：先立即 flush 未提交的本地 typing debounce 与局部重排；取消本次编辑会话专用的 `AbortController`（立即卸载全部 `keydown`/`beforeinput`/`composition*`/`word-table-resize` 拖拽监听器与选区栏，保留已排版 614 页 DOM 原封不动）；将 `root.contentEditable` 置为 `"false"`，激活只读 `interaction` 选区监听；
       - `false → true`（进入编辑）：取消只读选区模式监听，创建新一轮 `AbortController` 挂载输入法/快捷键/格式状态与表格列宽行高拖拽，将 `root.contentEditable = "true"` 并把焦点/选区平滑交接给 `currentRange`（**全程 0 次 HTML 重解析、0 次 iframe 重建、0 次 `mountPreview()`**）。

### 6.2 B2：首屏优先渐进式分页 + 3 大运行时陷阱防守

- **修改文件**：
  - [packages/render/src/pagination.ts](../../packages/render/src/pagination.ts)
  - [packages/render/src/page-virtualizer.ts](../../packages/render/src/page-virtualizer.ts)
  - [packages/render/src/preview.ts](../../packages/render/src/preview.ts)
  - [packages/render/src/fonts.ts](../../packages/render/src/fonts.ts)

#### 6.2.1 渐进控制器契约与必守 3 大陷阱

```ts
export type PaginationProgressState = "initial" | "progressive" | "complete";

export interface ProgressivePaginationController {
  readonly state: PaginationProgressState;
  readonly measuredPages: number;
  readonly estimatedTotalPages: number;
  measureInitial(limitPages?: number): readonly RenderedPage[];
  resumeBackground(): void;
  pauseBackground(): void;
  finishThroughPageSync(pageIndex: number): readonly RenderedPage[];
  finishAllSync(): readonly RenderedPage[];
}
```

1. **陷阱 1（`clipPath` 裁切隐形，[pagination.ts:838-845](../../packages/render/src/pagination.ts#L838-L845)）**：当前 `group.flow.style.clipPath` 拼装 `0 .. paginator.count - 1` 页的 `polygon(...)` 多边形轮廓，若只排了前 12 页而直接应用该 `clipPath`，第 13 页及以后的未排内容会被 CSS 裁掉变成一片空白，用户滚轮下翻也会先看到空白！
   - **防护**：只要 `progress.state !== "complete"`，在 `measuredBottomPx` 之下额外追加一个覆盖 `estimatedTotalHeight` 的**临时尾区包容矩形（provisional tail polygon rect）**，直到 `complete` 状态后再收紧为精确全本 `clipPath`。
2. **陷阱 2（深页跳转坐标漂移）**：用户通过页码框或导航大纲点击跳转到第 300 页或第 600 页时，若先用估算高度 `scrollTo`，后续真实分页会引起视口上下剧烈抖动。
   - **防护**：`goToPage(n)` / 书签/大纲定位锚点进入未完成页区间时，必须先 `pauseBackground()` 并同步运行 **`finishThroughPageSync(n + 4)`** 取得精确页面坐标与纸张矩形，**然后再执行 `scrollTo()`**。
3. **陷阱 3（特殊排版与离线导出同步回退 + `NUMPAGES` 延迟回填）**：
   - `@doffi/node` PDF/PNG 导出与 `printDocument()` 固定传入 `progressive: false`，强制同步直达终点；
   - 文档包含 `hasStoryFloats`（浮动锚定正文框/跨页绕排）或存在多栏均衡（balanced columns）节时，当前组或前序组安全回退为同步完整测量，避免浮动体错位；
   - 后台推进期间，收到任意 `pointerdown` / `keydown` / `beforeinput` / `scroll` 即刻暂停切片（单切片时间预算硬限 `<= 12 ms`），交互静默 `200 ms` 后恢复；若在渐进期用户直接在第 5 页编辑，先暂停后台、在已排前缀上跑 A2 增量重排、再恢复后台推进；
   - 全部后台切片完成后进入 `complete` 时，利用现有的 `fields.repeat(pages)`（`< 2 ms`，[fields.ts:964-1005](../../packages/render/src/fields.ts#L964-L1005)）一键刷新全部已挂载 `.sdk-paper` 页眉页脚中的 `NUMPAGES` / 总页数与脚注计数！

### 6.3 B3：冷开二次提速（为何仅有 B1+B2 不够 `< 2.5 s`）

根据实测 CDP 热点剖析（614 页冷开 `10,553–11,085 ms`），把整篇 `flow.layout` (`2,873 ms`) + `word-punctuation` (`1,777 ms`) + `fonts` (`965 ms`) + `word-numbering` (`877 ms`) 切到首屏 12 页同步 + 后台分帧，可节省约 `~6.2 s`；但仍剩下 **`~2.5–3.2 s`** 固定开支分布在非分页阶段：
- `openDocument` / `parseHtml` (`~330 ms`) + iframe DOM 解析（~450 ms）
- `source-index.ts` 全量构建（`383 ms`）
- `projection.capture()` 逐节点保存原始 `innerHTML`/样式快照（`368 ms`）
- `word-languages.ts` `composeWordLanguages` 遍历全部字符拆分脚本 span（`337 ms`）
- `preview.ts` `decorate()` 批量查询（`338 ms`）
- `rich-text.ts` 挂载与事件绑定（`476 ms`）

因此，**只有 B1+B2 时 600 页冷开的诚实落点是 `~2.5–3.5 s`**；叠加以下 **3 项轻量 `B3` 改造**后可压入 **`~1.8–2.5 s`**：
1. **惰性 `projection.capture()`**（[projection.ts:12](../../packages/render/src/projection.ts#L12)）：冷开阶段不再对全部 8,907 个未编辑块提前克隆序列化原节点，改为仅在块即将进入预览装饰改写或首次编辑前对该块惰性调用 `capture(block)`（省去 `~350 ms` 冷开 CPU 与大量内存分配）。
2. **`composeWordLanguages` 快速跳过已标记节点**（[word-languages.ts:12](../../packages/render/src/word-languages.ts#L12)）：对已有完整 `data-word-script` 或由导入器明确标记语言角色且纯文本不含东亚字符与混排边界的叶子直接 O(1) 跳过（省去 `~220 ms`）。
3. **单遍合并 `decorate()` 与 `PreviewSource` 构建**（[preview.ts:69](../../packages/render/src/preview.ts#L69)、[source-index.ts:37](../../packages/render/src/source-index.ts#L37)）：挂载时通过单次 DOM 前序遍历同时填充 `PreviewSource` 与需要装饰的元素集合，消除多重全表 `querySelectorAll`（省去 `~300 ms`）。

### 6.4 里程碑 B 并行任务拆解与验收指令（Codex Ready）

| Task ID | `allowed_files`（零文件重叠） | 核心职责与验收门禁 | 定向验证命令 |
| --- | --- | --- | --- |
| **`ms-b1-shared-preview-host`** | `packages/editor/src/workbench.ts`, `packages/editor/src/interaction.ts`, `packages/editor/src/rich-text.ts` | `SharedPreviewHost` 单 iframe；解耦 `canvasHost` 与 `interactionHost` 批注侧栏；`setEditing` 零重建切换 | `pnpm --filter @doffi/editor exec vitest run tests/office-appearance-commands.test.ts tests/local-reconcile.test.ts tests/editor-perf-optimizations.test.ts tests/editor-browser-audit-fixes.test.ts` |
| **`ms-b2-progressive-pagination`** | `packages/render/src/pagination.ts`, `packages/render/src/page-virtualizer.ts`, `packages/render/src/preview.ts`, `packages/render/src/fonts.ts` | 12 页首屏同步 + `<= 12ms` 可抢占分帧；尾区 `clipPath`；深页门禁；`@doffi/node` 与 `printDocument` 强制同步 | `pnpm --filter @doffi/render exec vitest run tests/pagination-virtualization.test.ts tests/font-probe-cache.test.ts tests/font-scripts.test.ts tests/render-perf-optimizations.test.ts` |
| **`ms-b3-cold-open-secondary`** | `packages/render/src/projection.ts`, `packages/render/src/word-languages.ts`, `packages/render/src/source-index.ts` | 惰性 `SourceProjection.capture`；`composeWordLanguages` 快跳过；单遍 `PreviewSource` 初始化 | `pnpm --filter @doffi/render exec vitest run tests/phase1-regressions.test.ts tests/preview-dirty-flag.test.ts` + `@doffi/node` PNG/PDF 导出对比测试 |

---

## 7. 综合量化目标、阶段门禁与 600 页真机 Pass 2 验收矩阵

### 7.1 四阶段全量量化演进预期（`stress-600p.docx`，诚实拆账口径）

| 核心指标 | Wave 8 基线 (`d40b3a2`) | + A0 之后 | + A (A1/A2/A3) 之后 | + C (C1/C2/C3) 之后 | + B1/B2 之后 | + B3 最终目标 |
| --- | --- | --- | --- | --- | --- | --- |
| **600p 冷开首屏可读可编辑** | `10,553 ms` | `~10.2 s` | `~10.0 s` | `~9.6 s` | **`2,500–3,500 ms`** | **`1,800–2,500 ms`** |
| **`查看 ↔ 编辑` 切模式** | `> 40,000 ms` | `> 40 s` | `> 40 s` | `> 40 s` | **`< 50 ms`** | **`< 50 ms`** |
| **日常键入 / Enter / 合并** | `488–599 ms` | `~450 ms` | `< 450 ms` | **`< 60 ms`** | **`< 60 ms`** | **`< 60 ms`** |
| **`Undo`（含高度变化重排）** | `2,265 ms` | `~1,850 ms` | **`< 450 ms`** | **`< 80 ms`** | **`< 80 ms`** | **`< 80 ms`** |
| **未入白名单编辑（列表/插图/框/清除格式）** | `10～29 s` (`refresh`) | `10～29 s` | **`< 550 ms`** (`0 refresh`) | **`< 100 ms`** (`0 refresh`) | **`< 100 ms`** | **`< 100 ms`** |
| **662 标题 `插入目录` + 更新** | `> 120,075 ms` 超时 | `> 120 s` | **`< 1,500 ms`** | **`< 1,000 ms`** | **`< 1,000 ms`** | **`< 1,000 ms`** |
| **220 条 `接受所有修订`** | Node `17,312 ms` / Chrome `12,773 ms` | Node **`< 350 ms`** / Chrome **`< 900 ms`** | 同左 | Node **`< 250 ms`** / Chrome **`< 650 ms`** | 同左 | 同左 |
| **深页（p300）单行打字/调表** | 视口偏移同步耗时 | 同基线 | **`< 450 ms`** | **`< 80 ms`** | **`< 80 ms`**（跳转先行补页） | **`< 80 ms`** |

### 7.2 每个里程碑合入前的强制静态与单测门禁

每个里程碑合入 `feat/docx-perf-ux` 前必须依次全部通过（局部提交，未获授权前不推远端、不直接动 `main`）：

1. **构建、类型、边界与格式门禁**：
   ```bash
   pnpm build:packages
   npx tsc --noEmit -p apps/playground/tsconfig.json
   npx tsc --noEmit -p tsconfig.tools.json
   pnpm check:boundaries
   git diff --check
   ```
2. **跨包全量/回归测试门禁**：
   - 运行 `@doffi/core`、`@doffi/office`、`@doffi/render`、`@doffi/editor` 相关 DOCX 测试以及根目录 `tests/playground-proposal-and-export.test.ts`、`tests/playground-worker-pipeline.test.ts`、`tests/boundaries.test.ts`、`tests/package-consumption.test.ts`。
   - 环境说明记录规则：当前宿主 Node 24 ICU 环境下 `packages/core/tests/workbook-display-locale.test.ts`（`de-CH` 撇号差异）属既有的不相关测试，报告全包运行结果时必须按实情单独说明作用域，严禁掩盖或伪造通过。
3. **Node 导出对齐与防退化门禁**：
   - 验证 `@doffi/node` 对 `stress-600p.docx` 导出第 0 页、中间页（如第 300 页）与末页的 PNG/PDF 页数一致（`614` 页，若因目录增删而改变需精确记录）、无 `ResourceLimitExceeded`。

### 7.3 600 页真机 Chrome 日常高频编辑 Pass 2 完整验收矩阵

在可见 Chrome + Playground 上使用 `stress-600p.docx` 执行并留存全部耗时与 DOM/控制台证据：

| 类别 | 真机必测场景清单 | 阶段 A 后通过线 | 最终 (A0+A+C+B) 通过线 | 正确性与交互铁律 |
| --- | --- | --- | --- | --- |
| **冷开与切态** | 600p 冷开；`查看 ↔ 编辑` 连续切换 3 次 | 冷开 `< 11s` | 冷开 `< 2.5s`；切换 `< 50ms` | 单 Iframe、`0` 控制台/CSP 报错、右侧批注侧栏无闪烁丢失 |
| **键入与 IME** | 20 字连续英文、中文 IME 拼音选词提交、段首/段中/段尾、选中覆盖打字 | `< 500 ms/步` | **`< 60 ms/步`** | 无漏字/重字、输入法候选框位置稳定、不跳页首 |
| **删改与合并** | 连续 `Backspace × 10`、常规/列表 `Enter -> Backspace` 合并、段首 `Backspace` 合并、段末 `Delete` 合并、**跨 2～3 段拖选删除并打字替换** | `< 600 ms/步` | **`< 80 ms/步`** | 无明显掉帧、段落/列表编号一次性正确合并与重算 |
| **剪贴板与撤销** | 选中复制 `Cmd+C`/`Cmd+V`、剪切粘贴、多行纯文本粘贴、**连续 10～20 步深度 `Undo` / `Redo`** | `< 500 ms/步` | **`< 80 ms/步`** | 第 20 步撤回无需整篇重解析、光标与格式完整恢复 |
| **段落、列表与对象** | `Shift+Enter` 软换行、对齐/行距/缩进、**项目符号/数字编号/`多级列表`/`Tab`/`Shift+Tab`**、`正文 ↔ 标题1/2`、格式刷（单次/锁定/Esc）、清除所有格式、**插图/形状/文本框/分页符/脚注** | `< 550 ms/步` | **`< 100 ms/步`** | **0 次全量 `refresh()`**、局部编号链连续准确 |
| **表格高频操作** | `插入 3×3 表格`、格内 `Tab`/`Shift+Tab`/末格 `Tab` 增行、格内回车与合并、**增删行列**、**合并/拆分单元格**、**拖拽列宽 (`+40px`)**、**拖拽行高 (`+24px`)**、表撤销重做 | `< 550 ms/步` | **`< 100 ms/步`** | 实测列宽/行高变化像素严格符合、跨页表头重复正确 |
| **查找替换与深页** | 查找跳转与全部/单次替换；页码框直跳 **第 300 页与第 600 页** 点击正文连续打字、`Enter -> Backspace` 与 `Undo` | `< 600 ms/步` | **`< 100 ms/步`** | 跳转先精确同步再滚动、编辑绝不跳回第 1 页 |
| **大域、修订与导出** | **662 标题 `插入目录` + 更新**、**220 条 `接受所有修订`**、`新建/回复/删除批注`、**导出 DOCX 重新打开 & 导出 PNG/PDF** | TOC `< 1.5s`；修订 `< 900ms` | TOC `< 1.0s`；修订 `< 650ms`；导出全页一致 | 原 4 项 `ResourceLimitExceeded` 彻底清零 |
