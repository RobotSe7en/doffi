# 超长 DOCX 文档演进架构设计（里程碑 A / C / B）

> [!IMPORTANT]
> **文档状态：规划设计方案（待审批、尚未实现）**。本文档描述针对 500～1000+ 页超长 Word 文档的性能与交互瓶颈所设计的三阶段架构演进方案（推荐顺序 **A → C → B**）。在各里程碑正式开发与合入前，本文中的新接口、数据结构与目标指标均属规划内容，不代表当前已发布运行时行为。

前置审计基线与 Round 4～Wave 8 实测依据见 [docx-performance-ux-audit.md](docx-performance-ux-audit.md)；现有系统总览、会话状态与分页机制见 [architecture.md](architecture.md)、[document-session.md](document-session.md) 与 [pagination-rendering.md](pagination-rendering.md)。

---

## 1. 背景、基线约束与架构天花板

截至 `feat/docx-perf-ux@d40b3a2`（Wave 8 合入后），在 `stress-600p.docx`（614 渲染页、73,137 个源码 HTML 节点、166,539 个 DOM 元素、134 张表格、110 条批注、220 条修订）上：

- **已通过局部修补解决的问题**：默认限额导入/导出、表格插入（`550 ms`）、列宽拖拽（`347 ms`）、行高拖拽（`440 ms`）、样式切换 `标题 2`（`712 ms`）、修订开关（`273 ms`）、`接受所有修订` CSS 节点超限崩溃（样式表保持 `527` 节点）、第 0 页 PNG 转换节点超限报错（`13,708 ms` 返回 HTTP 200）。
- **仍受架构天花板限制的 4 项瓶颈**：
  1. **编辑器白名单式局部协调**：未覆盖的操作（列表、插图、形状、文本框、图表、脚注、分页符等）直接退回全量 `refresh()`（10～29 s 卡顿）。
  2. **O(总页数) 全量同步重排与单段 TOC 阻塞**：高度变更触发的 `preview.reflow()` 从第 1 页全扫描到第 614 页（如 `Undo` 后重排仍 `2,265 ms`）；662 标题 `插入目录` 在单一 `.sdk-field-display` 块内逐行二分 `Range`，超过 `120 s` 超时。
  3. **Core 全树深拷贝与全篇序列化**：结构化编辑每步克隆 73,137 节点 `parse5` AST；会话仅保留 4 棵热树；220 条 `reviewWordRevisions` 在 Node / Chrome 仍需 `17.3 s` / `12.8 s`。
  4. **首屏全量 614 页同步排版 + 预览/编辑双 Iframe 重建**：600 页冷开锁定在 `~10.55 s`；`查看 ↔ 编辑` 销毁并重建整套 Iframe 造成 `> 40 s` 主线程阻塞。

### 1.1 不可破坏的系统不变量

1. **单一版本化真相源**：持久化载体始终为版本化 HTML 文档包（`manifest.json` + `content.html` + `styles.css` + `metadata.json` + `annotations.json` + 资产），渲染器与编辑器不得另立竞争性权威副本。
2. **人机统一事务边界**：人类编辑与 AI 模型提案继续共用同一 `DocumentEditingSession` 事务协议、静态校验、UTF-16 锚点映射与撤销栈，不做静默模糊合并。
3. **纯第一方实现**：所有布局、分页、富文本输入、增量块池与 OOXML 适配均为本仓库第一方 TypeScript，不引入第三方富文本或排版引擎。
4. **安全隔离**：渲染 `iframe` 继续保持脚本禁用（`sandbox` + CSP），工作台 DOM 不作为源码直接持久化。
5. **打印与离线导出全量一致**：预览渐进/早停优化绝不放宽 `printDocument()` 与 `@doffi/node` PDF/PNG 导出的全量精确几何要求，且保持中文字符脚本（ascii/hAnsi/eastAsia/cs）与标点压缩规则不变。

---

## 2. 总体架构演进总览

```mermaid
flowchart TD
  subgraph CUR["当前架构 (Wave 8 基线)"]
    C_DOM["全量 73k parse5 树深拷贝 (edit.ts / html.ts)"] --> C_DIFF["全树遍历 compareStates"]
    C_DIFF --> C_REC["白名单 tryLocalParagraph / tryLocalTable (未命中即 refresh)"]
    C_REC --> C_FLOW["每次从第 1 页全扫描 614 页 + 双 Iframe 模式重建"]
  end

  subgraph TARGET["目标架构 (里程碑 A -> C -> B)"]
    T_COW["C: 持久化 FrozenBlock 块池 (仅 CoW 拷贝脏块)"] --> T_SUB["A1: 统一块区间 Diff + composeSubtree + 局部编号"]
    T_SUB --> T_FLOW["A2/A3: 脏页起点 + 0.5px 自然收敛早停 + TOC 行块化"]
    T_FLOW --> T_HOST["B1/B2: 单 Iframe 共享控制器 + 首屏 12 页同步/后台分帧"]
  end
```

### 三大里程碑职责矩阵

| 里程碑 | 主责包范围 | 解决的核心瓶颈 | 推荐优先级原因 |
| --- | --- | --- | --- |
| **里程碑 A** | `@doffi/render` + `@doffi/editor` | 15～29s 未入白名单刷新悬崖、`Undo 2.26s` 延迟重排、662 项目录 `>120s` 超时 | 直接把日常高频功能全部拉回亚秒级，风险最低、见效最快 |
| **里程碑 C** | `@doffi/core`（内部封闭重构） | 500～600ms 结构编辑底噪、4 步热历史限制、220 条批量修订 `12.7～17.3s` | 零破坏 `@doffi/core` 公开 API，把核心事务与批量修订压低 10x+ |
| **里程碑 B** | `@doffi/render` + `@doffi/editor` | `10.55s` 600p 首屏冷开、`>40s` `查看 <-> 编辑` 切模式重建 Iframe | 建立在 A 的增量重排基础上，实现首屏 `< 2s` 与切模式 `< 100ms` |

---

## 3. 里程碑 A：统一块级增量协调 + 脏块早停增量分页 + TOC 行级分页

### 3.1 A1：统一块级增量 DOM Patch（替代零散白名单）

- **目标文件**：
  - [packages/render/src/preview.ts](../packages/render/src/preview.ts)
  - [packages/editor/src/rich-text/local-reconcile.ts](../packages/editor/src/rich-text/local-reconcile.ts)
  - [packages/editor/src/rich-text.ts](../packages/editor/src/rich-text.ts)
- **接口与机制设计**：
  1. **通用子树合成入口 `composeSubtree(element, rawElement, next, dirtyStyleChanged?)`**：在 `preview.ts` 扩展共享预览句柄，统一涵盖段落、标题、表格、图片、形状/文本框、图表、公式、分页符与脚注引用；检测到 `styles` 变化时按增量或等值比较同步 `<style data-sdk-source-styles>`，并只对受影响节点作用域调用字体审计与样式合成。
  2. **通用块区间协调器**：将 `tryLocalParagraphUpdate` 与 `tryLocalTableUpdate` 重构为统一的 `reconcileSectionBlocks(context, affectedNodeIds)`：
     - 根据 `event.affectedNodeIds` 映射到 `section`（或跨 `td`/`th`）内连续脏块区间，最多允许扩展前后各若干相邻同编号块；
     - 对区间内新增、删除、替换的顶层块直接做精确 DOM Diff/Patch，并清理孤立的 `.sdk-page-gap`（先记录首个受影响块的顶部基线后再清理，交由 A2 重排）；
     - 将被修改或新增的块元素收集为 `dirtyBlocks: HTMLElement[]` 传给 `scheduleReflow(dirtyBlocks)`。
  3. **列表编号链局部重算**：切换项目符号/编号/`多级列表`/`Tab` 升降级时，不再退回整篇刷新；在 `word-numbering.ts` 暴露按 `numberingId` 从首脏块起向后扫描、直到该 `numberingId` 链表结束的局部更新能力。
  4. **严格收窄 `refresh()` 白名单**：仅在 `section` 数量/页面设置变更、全局主题或样式集整体替换、修订视图模式（`all` / `simple` / `original`）切换、`showMarks` 切换或安全检查失败（例如受影响顶层块超过保护阈值）时才执行全量 `refresh()`。

### 3.2 A2：脏块起点 + 页边界早停增量分页（Dirty-Block Early-Stop Reflow）

- **目标文件**：
  - [packages/render/src/flow.ts](../packages/render/src/flow.ts)
  - [packages/render/src/pagination.ts](../packages/render/src/pagination.ts)
  - [packages/render/src/word-punctuation.ts](../packages/render/src/word-punctuation.ts)
  - [packages/render/src/preview.ts](../packages/render/src/preview.ts)
- **核心数据结构草案**：

```ts
export interface BlockFlowCheckpoint {
  readonly block: HTMLElement;
  readonly startPage: number;
  readonly endPage: number;
  readonly relTopPx: number;      // 相对 startPage 内容区顶部的位移
  readonly heightPx: number;
  readonly marginBottomPx: number;
  readonly marginTopPx: number;
  readonly splitAcrossPages: boolean;
}
```

- **算法流程**：
  1. 首次全量排版或全量重排时，按顶层块顺序在 `PageFlow` 中记录 `checkpoints: BlockFlowCheckpoint[]` 与页末底部 `pageBottomsPx: number[]`。
  2. `preview.reflow(next, dirtyBlocks)` 收到 `dirtyBlocks` 时：
     - 先在 `dirtyBlocks`（及其相邻受影响兄弟块）作用域内运行 `word-punctuation`、`word-typography` 与 `word-line-spacing`，避免扫描未变化段落；
     - 寻找首个脏块下标 `startIdx`；若其前驱存在 `keep-with-next`（`break-after: avoid`）或跨页状态，则向前安全回退至最近一个未分页完整块或页首块 `anchorIdx`；
     - 删除 `anchorIdx` 之后的脏区已有 `.sdk-page-gap`，保持 `anchorIdx` 之前的全部页边界与 `gap` 完全不动（零 `getBoundingClientRect()` 读取）；
     - 从 `anchorIdx` 起恢复 `last` 游标与页号，逐块排版；在每个旧边界块处检查：**若当前块落在新页上的相对页顶位移与旧 `relTopPx` 误差 `< 0.5 px`，同一页内后续页外无跨页表格/浮动体牵连，且后续连续块无外边距塌陷跨页变动，则触发早停（Early Stop）**；
     - 若总页数仅发生了整数平移 `deltaPages`：更新被触及页的 `RenderedPage` 矩形，对早停点之后全部 `RenderedPage` 只做纯数学 `y += deltaPages * pitch` 平移并增量刷新 `PageVirtualizer`，**绝不调用 `flow` 全量遍历**；若触发浮动对象定位变化、节内分栏平衡变更或连续块未收敛，则安全回退从当前位置扫完本 `PageFlow` 分组。

### 3.3 A3：大型块级域（TOC / TOF / TOA / BIBLIOGRAPHY）行级块化分页

- **目标文件**：
  - [packages/render/src/fields.ts](../packages/render/src/fields.ts)
  - [packages/render/src/flow.ts](../packages/render/src/flow.ts)
- **设计要点**：
  1. 在 `fields.ts` `displayFieldValue()` 中，对 `TOC`、`TOF`、`TOA`、`BIBLIOGRAPHY`（以及多行超长 `INDEX`）的多行结果改为生成扁平原子行子块 `<div class="sdk-field-line">`（每行一条目录/图目录文本 + 制表页码，禁止把 662 行全部塞入单个 `white-space: pre-wrap` 的混合脚本 `span` 流）。
  2. 在 `flow.ts` `paragraph()` 中识别仅包含 `.sdk-field-line` 的单栏 `.sdk-field-display`：直接按 `.sdk-field-line` 的 `getBoundingClientRect()` 分页切分与插 `.sdk-page-gap`，**不再进入 `Range` 逐字符二分定位循环**。
  3. 配合第 2 轮页码回填优化：`evaluate()` 缓存当前各页 `[startTop, endBottom]` 区间，将 662 个标题的归属页码查询降为基于 `nodePages` / 二分查表的一次性 O(H log P) 操作，消除 `8` 轮发散。

### 3.4 里程碑 A 并行任务拆分与验收指标

- **建议 Codex 并行拆分（3 任务，零文件重叠）**：
  1. `ms-a1-fields-toc-lines`：`packages/render/src/fields.ts`（TOC 行级 `.sdk-field-line` 与快速求值）
  2. `ms-a2-dirty-early-stop-flow`：`packages/render/src/flow.ts`、`packages/render/src/pagination.ts`、`packages/render/src/word-punctuation.ts`、`packages/render/src/preview.ts`
  3. `ms-a3-unified-block-reconcile`：`packages/editor/src/rich-text/local-reconcile.ts`、`packages/editor/src/rich-text.ts`、`packages/render/src/word-numbering.ts`
- **量化验收指标（`stress-600p.docx`）**：
  - 662 标题 `插入目录`：`> 120s` 超时 → **`< 2,000 ms`，0 报错**；
  - 任意未入此前白名单的常见编辑（`Undo`、`Redo`、列表项目符号/编号/多级升降级、插图、形状、文本框、图表、脚注、分页符、清除格式、格式刷）：全部走增量路径，**`< 600 ms`**，全量 `refresh()` 触发次数为 `0`；
  - 高度变化后触发的延迟 `reflow`（第 1 页或第 300 页）：**`950 ms → < 150 ms`**。

---

## 4. 里程碑 C：Core 持久化块/节级 Copy-on-Write 文档树 + 批量修订优化

> **核心原则**：所有结构改动严格收敛在 `@doffi/core` 内部；对外暴露的 `DocumentModel`、`DocumentSession`、`ParsedHtml`、`ContentDocumentSnapshot` 契约与现有序列化 bytes 保持 100% 等价。

### 4.1 C1：持久化分块存储（Copy-on-Write Block Store）

- **目标文件**：
  - [packages/core/src/document/html.ts](../packages/core/src/document/html.ts)
  - [packages/core/src/document/edit.ts](../packages/core/src/document/edit.ts)
  - [packages/core/src/document/state.ts](../packages/core/src/document/state.ts)
  - [packages/core/src/session/changes.ts](../packages/core/src/session/changes.ts)
  - [packages/core/src/document-session.ts](../packages/core/src/document-session.ts)
- **数据结构草案**：

```ts
export interface FrozenBlock {
  readonly blockId: string;            // 顶层可复用块根节点的 data-node-id
  readonly parentId: string;           // 所属 section 或 auxiliary root 的 nodeId
  readonly root: Tree.Element;         // 该块的不可变 parse5 子树
  readonly html: string;               // 已通过标签与规范校验的 HTML 切片
  readonly byteLength: number;
  readonly cssNodes: number;           // 该块内联 style 验证节点计数
  readonly textLength: number;         // 该块 UTF-16 纯文本长度（含 br/img 映射）
  readonly nodeIds: readonly string[]; // 块内所有 data-node-id（含根与后代）
  readonly elementById: ReadonlyMap<string, Tree.Element>;
}

export interface ChunkedHtmlState {
  readonly shellTree: Tree.Document;           // 仅含 body/article/section 壳与块占位或顺序引用
  readonly blockOrder: ReadonlyMap<string, readonly string[]>; // sectionId -> blockIds
  readonly blocks: ReadonlyMap<string, FrozenBlock>;           // 跨历史版本共享未变块对象引用
  readonly ownerBlock: ReadonlyMap<string, string>;            // nodeId -> blockId
  readonly dirtyBlockIds?: ReadonlySet<string>;                // 相对上一状态变化/增删的块集合
}
```

- **关键机制**：
  1. **块粒度划分**：每个 `<section>` 或辅助 story 容器下，所有直接子块（`p`、`h1..h6`、`table`、顶层 `div` 等）各自作为一个 `FrozenBlock`。614 页文档共 ~8,750 个轻量块，每个块平均仅 ~8 个节点。
  2. **写时复制 `DocumentEdit`**：
     - 构造时零拷贝复用 `state.blocks` 与 `state.ownerBlock` 映射（**0 节点克隆开销**）；
     - 仅当某个 `nodeId` 被写入（文本替换、属性修改、插入子片段、合并段落）时，CoW 复制其所属的 1～2 个 `FrozenBlock.root`（几十个节点而非 73,137 个节点）并写入局部 `draftBlocks: Map<string, MutableBlock>`；
     - 若执行整段增删或跨块合并，仅更新对应 `parentId` 的 `childBlockIds` 数组；
     - 提交解析阶段只对 `dirtyBlockIds` 执行标签白名单校验、内联 CSS 节点计数与局部 HTML 序列化（`< 2 ms`）；全局 `cssNodes` 由各块 `cssNodes` 求和增量算出，总字节限额由增量 `byteLength` 精确检查。
  3. **按需全篇序列化与局部 `textOffset`**：
     - `snapshot.html` 与 `serialize()` 通过各块预先验证的 `block.html` 切片按 `blockOrder` 线性 `join` 拼接；
     - `textOffset(nodeId)` 基于 section 分段前缀和数组计算块起始偏移，再仅扫描目标 `FrozenBlock` 内几十个节点即可拿到精确全局 UTF-16 偏移。
  4. **历史共享与增量对比**：
     - `compareStates(before, after)` 首先比较两者的 `blocks` Map 值引用；跳过全部引用的未变块，仅对新增/移除/引用不同的 `dirtyBlockIds` 计算变更、映射 `affectedNodeIds`；
     - 撤销/重做历史天然共享未变 `FrozenBlock`（内存增量仅等于单次改动的块大小），可移除 `document-session.ts` 中的 `MIN_WARM_HISTORY_TREES` 驱逐妥协与历史重新解析整篇 HTML 的延迟尖峰。

### 4.2 C2：批量修订审查优化（`reviewWordRevisions`）

- **目标文件**：
  - [packages/core/src/session/word-revisions.ts](../packages/core/src/session/word-revisions.ts)
- **优化方式**：
  - 在「接受/拒绝全部修订」中利用 `ChunkedHtmlState` 将 220 条修订按所属 `blockId` 分组批处理，每块只解包/合并/重编样式一次，复用外层 `parse()` 与块内局部偏移计算，消除每次操作后重扫全篇 73k 节点 `textPositions()` 的平方复杂度。

### 4.3 里程碑 C 并行任务拆分与验收指标

- **建议 Codex 并行拆分（2 任务 + 1 收口测试）**：
  1. `ms-c1-cow-block-store`：`packages/core/src/document/html.ts`、`packages/core/src/document/edit.ts`、`packages/core/src/document/state.ts`
  2. `ms-c2-incremental-session-and-revisions`：`packages/core/src/session/changes.ts`、`packages/core/src/session/lifecycle.ts`、`packages/core/src/document-session.ts`、`packages/core/src/session/word-revisions.ts`
- **量化验收指标（`stress-600p.docx`）**：
  - 跨脚本键入、`Enter` 分段、`Backspace` 合并、插表、改列宽/行高、标题切换的 Core `prepare` + `commit` 耗时：**`300～750 ms → < 20 ms`**；
  - 连续 20 步任意深度 `Undo` / `Redo`（Core + 状态比对）：**`< 10 ms/步`**；
  - 一键 `接受所有修订`（220 条）：Node **`17,312 ms → < 500 ms`**，Chrome **`12,773 ms → < 1,000 ms`**。

---

## 5. 里程碑 B：预览/编辑单画布一体化 + 首屏渐进式分帧分页

### 5.1 B1：预览态与编辑态单画布共享（消除 >40s Iframe 重建）

- **目标文件**：
  - [packages/editor/src/workbench.ts](../packages/editor/src/workbench.ts)
  - [packages/editor/src/interaction.ts](../packages/editor/src/interaction.ts)
  - [packages/editor/src/rich-text.ts](../packages/editor/src/rich-text.ts)
- **设计要点**：
  1. 在 `workbench.ts` 内由工作台生命周期统一托管唯一的 `mountPreview` 实例与缩放/分页容器（`SharedPreviewCanvas`），不再区分 `editingHost` 与 `interactionHost` 两套 Iframe DOM。
  2. `interaction` 控制器始终维护批注锚点选区、批注高亮气泡与导航控制；`setEditing(true/false)` 切换时，仅切换内部编辑根目录 `contenteditable` 状态并启用/停用输入拦截器、光标保活、`word-table-resize` 拖拽手柄与格式状态派发。
  3. 保留 `mountDocumentInteraction()` 与 `mountDocumentTextEditor()` 单独对外调用的向后兼容性：未传入 `sharedPreview` 选项时维持原有自建 Iframe 行为，确保既有单测与独立组件宿主无破坏性变更。

### 5.2 B2：首屏优先渐进式分页（Progressive Time-Sliced Pagination）

- **目标文件**：
  - [packages/render/src/pagination.ts](../packages/render/src/pagination.ts)
  - [packages/render/src/page-virtualizer.ts](../packages/render/src/page-virtualizer.ts)
  - [packages/render/src/preview.ts](../packages/render/src/preview.ts)
  - [packages/render/src/fonts.ts](../packages/render/src/fonts.ts)
- **接口与调度状态机**：

```ts
export type PaginationProgressState = "initial" | "progressive" | "complete";

export interface ProgressivePaginationController {
  readonly state: PaginationProgressState;
  readonly measuredPages: number;
  readonly estimatedTotalPages: number;
  /** 首屏同步测量前 N 页（默认 12 页），立即返回可交互快照。 */
  measureInitial(limitPages?: number): readonly RenderedPage[];
  /** 后台分帧推进剩余页（单帧时间预算 <= 12ms），收到用户输入立即让出主线程。 */
  resumeBackground(): void;
  pauseBackground(): void;
  /** 跳转到未排完深页或执行目录更新/打印/PDF导出前的强同步完成门禁。 */
  finishThroughPageSync(pageIndex: number): readonly RenderedPage[];
  finishAllSync(): readonly RenderedPage[];
}
```

- **调度与一致性保障**：
  1. **首屏快通道（`< 2,000 ms`）**：打开 `stress-600p.docx` 时，只对前 `12` 页覆盖范围的段落/表格/节运行同步 `fonts` 检测、`word-punctuation`、`word-numbering` 与 `flow.layout`；其余未排版段落在外层占高盒中以段落/行高估算值预留滚动条总高度与预计页数（状态栏显示估算或实时推进页码），并直接 resolve `view.ready`。
  2. **可抢占分帧预算调度**：利用 `MessageChannel` / `requestAnimationFrame` 空闲窗口每次推进约 15～25 页（硬限单切片执行不超过 `12 ms`）；在收到用户 `pointerdown` / `keydown` / `beforeinput` / `scroll` 时立即暂停后台推进，待交互静默 200 ms 后继续。
  3. **按需强同步门禁**：
     - 用户通过页码输入框直接跳转到第 300 页或第 600 页时，触发 `finishThroughPageSync(targetPage + 4)` 只补齐至目标区间；
     - 调用 `updateFields()`（更新页码与目录）、`printDocument()`、`exportPdf` / `exportPng`（Node `renderDocument()` 默认仍同步直达终态）时强制走 `finishAllSync()`，100% 保证最终页码与跨页像素与现状一致。

### 5.3 里程碑 B 并行任务拆分与验收指标

- **建议 Codex 并行拆分（3 任务）**：
  1. `ms-b1-shared-preview-canvas`：`packages/editor/src/workbench.ts`、`packages/editor/src/interaction.ts`、`packages/editor/src/rich-text.ts`
  2. `ms-b2-progressive-pagination`：`packages/render/src/pagination.ts`、`packages/render/src/page-virtualizer.ts`、`packages/render/src/preview.ts`
  3. `ms-b3-scoped-font-and-numbering-warm`：`packages/render/src/fonts.ts`、`packages/render/src/word-numbering.ts`（配合首屏分批审计与编号懒挂）
- **量化验收指标（`stress-600p.docx`）**：
  - 600 页文档冷开首屏可阅读/可编辑时间：**`10,553 ms → < 2,000 ms`**；
  - `查看 ↔ 编辑` 模式切换：**`> 40,000 ms → < 100 ms`**；
  - 后台分帧排版期间连续打字不丢键、无光标跳回第 1 页或第 0 段，PDF/PNG 导出页数与视觉比对与现有基线完全一致。

---

## 6. 实施顺序、阶段门禁与综合 600 页验收矩阵

### 6.1 实施顺序建议

- **推荐路线 `A → C → B`**：
  - 阶段 1 完成 **里程碑 A** 后，先跑通第 6.3 节完整的 **600 页日常高频编辑 Pass 2 真机测试**（消灭所有剩余 10～120 s 阻塞与刷新悬崖）；
  - 阶段 2 完成 **里程碑 C** 后，结构化键入与 `Enter -> Backspace` 延迟彻底从百毫秒级压入 `< 50 ms`（含本地协调），并解除 4 棵热 AST 上限；
  - 阶段 3 完成 **里程碑 B** 后，解决最后两项体验天花板（冷开 `10.5s → < 2s` 与 `查看 ↔ 编辑` `>40s → < 100ms`）。
- **备选路线 `A → B → C`**：若产品最优先诉求是冷开首屏秒开与查看/编辑无感切换，且当前 400～600 ms 的单次键入可先接受，则可先做 B 再做 C；但 B2 需要 A2 的脏区边界模型以避免渐进排版与编辑重排冲突，因此 **A 必须严格先于 B**。

### 6.2 每阶段强制验证门禁

每个里程碑合入 `feat/docx-perf-ux` 前必须全部通过：
1. `pnpm build:packages`、`npx tsc --noEmit -p apps/playground/tsconfig.json`、`npx tsc --noEmit -p tsconfig.tools.json`、`pnpm check:boundaries`、`git diff --check`；
2. 相关及跨包回归测试（`@doffi/core`、`@doffi/office`、`@doffi/render`、`@doffi/editor` 与 Playground E2E 流水线测试；若含 Node 24 ICU 既有环境差异如 `workbook-display-locale.test.ts` 需显式注明作用域）；
3. Chrome Headless + Playground 对 `stress-600p.docx` 的定量微基准脚本验证（记录精确 ms 与 0 控制台/CSP 报错）。

### 6.3 600 页真机浏览器日常高频编辑 Pass 2 验收矩阵（目标阈值）

在里程碑 A（及后续 C / B）完成后，于可见 Chrome Playground 对 `stress-600p.docx` 执行以下完整日常编辑验收：

| 类别 | 高频编辑场景清单 | 里程碑 A 后目标 | 全量 (A+C+B) 目标 | 正确性与交互门禁 |
| --- | --- | --- | --- | --- |
| **冷开与切态** | 600p 冷开；`查看 ↔ 编辑` 切换 | `< 11s`（含编辑入口） | 冷开 `< 2s`；切换 `< 100ms` | 单 Iframe、`0` CSP/控制台错 |
| **键入与输入法** | 20 字连续英文、中文 IME 组合输入、段首/段中/段尾插入、选中文本直接打字覆盖 | `< 600 ms/步` | **`< 50 ms/步`** | 无漏字/重复字/选区跳回页首 |
| **删改与段落合并** | 连续 `Backspace × 10`、普通/列表段落 `Enter -> Backspace` 合并、段首 `Backspace` 合并、段末 `Delete` 合并、**跨 2～3 段选中删除及替换输入** | `< 700 ms/步` | **`< 80 ms/步`** | 无明显卡顿、一次合并成功且编号正确重算 |
| **剪贴板与撤销** | 选中复制 `Cmd+C`/粘贴 `Cmd+V`、剪切粘贴、多行纯文本粘贴、**连续 5～20 次 `Undo` / `Redo`** | `< 500 ms/步` | **`< 50 ms/步`** | 状态/选区/编号精确还原、不失焦 |
| **段落与格式** | 连续回车与 `Shift+Enter` 软换行、多段对齐/行距/缩进、`正文 ↔ 标题 1 ↔ 标题 2`、格式刷（单次/锁定/Esc）、清除所有格式、列表 `Enter`/`Tab`/`Shift+Tab`/空行退出 | `< 600 ms` | **`< 100 ms`** | `0` 全量 `refresh()`、样式即时生效 |
| **表格高频操作** | `插入 3×3 表格`、格内 `Tab`/`Shift+Tab`/末格 `Tab` 增行、格内回车与合并、**增删行列**、**合并/拆分单元格**、**拖拽列宽 (`+40px`)**、**拖拽行高 (`+24px`)**、表撤销重做、删除表格+撤销恢复 | `< 600 ms` | **`< 100 ms`** | 列宽/行高实测像素变化准确、`0` 错位 |
| **查找替换与深页** | 全文查找跳转与替换；直接跳转到**第 300 页与第 600 页**点击正文打字、`Enter -> Backspace` 与 `Undo` | 查找 `< 500ms`；深页 `< 700ms` | **`< 100 ms`** | 编辑后不跳回第 1 页、虚拟化页码同步 |
| **原 4 项报错与导出** | **662 标题 `插入目录` + 更新**、**220 条 `接受所有修订`**、`新建批注`、`导出 DOCX / PNG / PDF` | TOC `< 2s`；修订 `< 13s`；导出 0 报错 | TOC `< 1s`；修订 `< 1s`；全本导出 0 报错 | 彻底消除全部 4 项 `ResourceLimitExceeded` 报错 |
