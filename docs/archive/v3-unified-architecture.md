# doffi v3 统一演进架构设计：超大规模文档 × 实时人机协作 × 宿主零损伤接入

> [!IMPORTANT]
> **文档状态：v3 目标架构与阶段交付记录。Phase 1、Word/Workbook/Presentation v3 及无状态 Node 主链已实现；Wave C 已完成公共入口切流、V1 公开编辑/协议退役和物理清理，最终性能验收尚未全绿，见 [Wave C 验收](v3-wave-c-acceptance.md)。精确旧浏览器、原生 Office 与 OS IME 的未验证边界继续保留，历史阶段测量不等同于本轮签收。**
>
> 前置 600 页 DOCX 基线评估与止血细节（`A0`/`A3`/`B1`）见 [docx-large-document-architecture.md](docx-large-document-architecture.md) 与 [docx-performance-ux-audit.md](docx-performance-ux-audit.md)；当前系统总览见 [architecture.md](architecture.md) 与 [editing-protocol.md](editing-protocol.md)。

---

## 0. 架构总决策清单（10 项已锁定设计决议）

以下 10 项约束构成后续全部代码重构、包切净与验收的唯一基线：

| 编号 | 决策主题 | 锁定结论 |
| --- | --- | --- |
| **D1** | **交付节奏与衔接** | **Phase 0 先落地零浪费止血包**（`A0` 批量修订 O(1) 视图 + `A3` 行块 TOC + `B1` 单 Iframe 共享画布），**跳过原 v2 里程碑 C（私有 CoW AST）**；随后按 v3 底座逐格式蓝绿替换。 |
| **D2** | **并发同步模型** | **分块 OpLog + 轻量 CRDT**：Fugue 文本序列 + Peritext 富文本标记 + Movable Tree + LWW Map + 稀疏列存 Tile；永久 `ItemID` 锚点永不漂移；支持离线合并与确认向量后的定期快照压缩。 |
| **D3** | **内核语言与边界** | **按「路线 C 的 Worker 清晰边界」设计，第 1 版 100% 纯 TypeScript 第一方实现**（严格遵守 [check-boundaries.mjs](../../scripts/check-boundaries.mjs) 无第三方富文本/Office 库边界）；Worker 边界只收发结构化 RPC 与 `Transferable` 二进制帧，预留未来无痛插拔单线程 Rust/WASM 1.0 算力核；强制配备随机并发 Fuzz 属性测试。 |
| **D4** | **人机实时协作模式** | **双模式可配置**：默认 `suggestion_overlay`（Agent 流式写入挂载在主干永久 `ItemID` 上的分支建议覆层，实时显示呼吸光标与差异，不阻塞人类编辑，支持逐块或一键 Accept/Reject）；宿主显式授权时允许 `direct_commit`（携带 `agentRunId`，支持按单次 Agent 任务生成反向补偿 Op 一键撤回）。 |
| **D5** | **唯一持久化格式** | **彻底废弃 V1 单 HTML 包历史兼容**（外部宿主 `dagent-enterprise` 尚未接入且 SDK 尚未发布）；唯一持久化载体改为 **「分块协同包（Chunked Package）+ CAS 媒体指针」**；DOCX/PPTX/XLSX OOXML 退居双向无损编解码层（完整保留并复用 `packages/office` 3.2 万行适配器及未建模原生残余保留语义）；HTML 仅作局部渲染/交换投影。 |
| **D6** | **三格式渲染与虚拟化** | **DOCX（1,500～3,000+ 页）**：正文内容级 DOM 虚拟化（视口永远只挂载 `< 8,000` 个 DOM 节点）+ 离屏复用测量池 + 高度 Fenwick/B-Tree；<br>**XLSX（50 万～100 万行）**：256×32 稀疏列式 `TypedArray` Tile + 字符串池 + `BitSet` 行可见性 + **Canvas 2D 网格 + 逻辑虚拟滚轴 + 单浮动 DOM 编辑框**；<br>**PPTX（200～500 页多媒体）**：Slide 独立分片 + 单页活跃画布（DOM/SVG）+ 虚拟缩略图 `OffscreenCanvas`/`createImageBitmap` 位图 LRU 缓存 + 按需流式 `<video>`/`<audio>`。 |
| **D7** | **宿主与 `@doffi/node` 边界** | SDK **绝不内置 Agent 运行时、房间调度或网络网关**（全归外部 Agent Harness 宿主如 `dagent-enterprise`）；`@doffi/core` 与 `@doffi/node` 仅提供**无状态/轻量纯文档库**（`OOXML <-> 分块包` 编解码、大纲/局部块读写与生成 Op、纯函数式 OpLog 合并与快照压缩、PDF/PNG 渲染）。 |
| **D8** | **蓝绿替换顺序** | **`Phase 0 (A0+A3+B1)` → `Phase 1 (统一底座)` → `Phase 2 (DOCX)` → `Phase 3 (XLSX)` → `Phase 4 (PPTX)` → `Phase 5 (@doffi/node 纯文档库 & 全链路验收)`**。 |
| **D9** | **兼容与 Worker 交付** | 兼容 **`es2019`**（Win7 Chrome 109 + **Firefox 115.40 ESR** + 局域网非 HTTPS HTTP `isSecureContext === false`）；禁用 `crypto.subtle`（改纯 JS SHA-256）、`SharedArrayBuffer`、`Atomics`、`WebGPU`、`WebCodecs`、`content-visibility: auto`、CSS `:has()`、CSS 嵌套、`Object.groupBy`、`Promise.withResolvers`；导出预构建 classic/IIFE Worker 静态路径（兼容 Vite/Webpack 与 `blob:`/`self`）并开放 `workerUrl`/`createWorker()` 注入及单测 `inline` 模式。 |
| **D10** | **切净退场铁律** | 逐格式蓝绿切流期间双轨对拍并迁移测试。Wave C 已切换公共入口并物理删除退役的 V1 Session、Editor、全 DOM 预览和 CLI 协议；保留 OOXML 编解码与 Workbook 打印仍复用的只读 HTML、公式、样式与几何底座。无旧 API 别名、废弃包装或 URL 双轨开关。 |

---

## 1. 全景五层架构与包边界

```mermaid
flowchart TB
  subgraph Host["宿主环境 (dagent-enterprise / 任意 Web 或 Node 宿主)"]
    H_APP["React 19 / Vue / 原生 JS 宿主应用"]
    H_HARNESS["外部 Agent Harness + 存储/鉴权 + 可选 WebSocket/SSE 网关"]
  end

  subgraph L5["5. 主线程视图与交互层 (@doffi/render + @doffi/editor)"]
    R_DOC["DOCX: VirtualizedWordCanvas + 正文虚拟 DOM (<8k 节点) + Fenwick 高度索引"]
    R_XLS["XLSX: Canvas 2D 网格 + 逻辑虚拟滚轴 + 单浮动 DOM 输入框"]
    R_PPT["PPTX: 单页活跃 Slide 画布 + 虚拟缩略图 Bitmap LRU + 流式音视频"]
    ED_UI["人机协作 UI: Suggestion Overlay 差异/逐块接受 + 呼吸光标 + 永久 ItemID 批注"]
  end

  subgraph L4["4. 路线 C Worker 算力与协同步调边界 (DOFFI_KERNEL_PROTOCOL = doffi/kernel/2)"]
    W_BRIDGE["Typed RPC + Transferable ArrayBuffer 二进制帧\n(无 SharedArrayBuffer；classic Worker / workerUrl / inline 三态交付)"]
  end

  subgraph L3["3. 统一分块 CRDT 核心引擎 (packages/core/src/kernel/) —— 第 1 版 100% 纯 TS，可无痛插拔单线程 WASM"]
    K_CRDT["Fugue 文本 + Peritext 富文本 + Movable Tree + LWW Map + 稀疏列存 OpLog"]
    K_OVR["SuggestionOverlayBranch (分支覆层 / direct_commit agentRunId 逆操作)"]
    K_CALC["XLSX 公式依赖图/计算 + 倒排索引 + 快照压缩与 Tombstone GC"]
  end

  subgraph L2["2. 纯净分块协同包与 CAS 资产层 (ChunkStore + AssetStreamProvider)"]
    S_PKG["formatVersion 2 ChunkedPackage:\nmanifest.json + outline + chunks/*.bin + overlays/*.json"]
    S_CAS["CAS 媒体仓库: assets/<sha256> (纯 JS SHA-256 + Range 按需拉取 + 前端 Blob LRU)"]
  end

  subgraph L1["1. 无状态纯文档库与双向 OOXML Codec (@doffi/office + @doffi/node)"]
    O_IO["流式 SAX DOCX/PPTX/XLSX <-> ChunkedPackage（保留未建模原生残余）"]
    N_LIB["Stateless Node API: readOutline/readChunk/buildOps/mergeOpLogs/compact/renderToPdfPng"]
  end

  H_APP --> L5
  H_HARNESS <-->|"可选 SyncTransport / AssetStreamProvider / ChunkStore"| L4
  H_HARNESS --> L1
  L5 <--> L4 <--> L3 <--> L2 <--> L1
```

### 1.1 Monorepo 包边界延续与扩展

严格遵守 [check-boundaries.mjs](../../scripts/check-boundaries.mjs) 既定依赖方向与根 `LICENSE` / `NOTICE` / `COMMERCIAL-LICENSE.md` 规范：

- `packages/core`：无框架/无 DOM 依赖；新增 `src/kernel/`（第一方分块 CRDT、Suggestion Overlay、列存 Tile 与 `KernelEngine` 接口）、`src/chunk-package/`（`formatVersion: 2` 分块包校验与编解码）、`src/worker/`（`DOFFI_KERNEL_PROTOCOL` 客户端与 Worker 入口）；只读 `src/document/html.ts` 等模块保留在 Office 编解码边界，编辑状态由分块包与 Kernel 拥有。
- `packages/office`：仅依赖 `@doffi/core`；复用现有 [docx-import.ts](../../packages/office/src/docx-import.ts)、[docx-export.ts](../../packages/office/src/docx-export.ts)、[pptx-import.ts](../../packages/office/src/pptx-import.ts)、[pptx-export.ts](../../packages/office/src/pptx-export.ts)、`xlsx-v3/*`，公共读写目标已切换为分块协同包；Word/PPT 的原生 HTML 中间模型只在包内复用。
- `packages/render`：依赖 `@doffi/core`；按格式分别演进为 `VirtualizedWordCanvas`、`CanvasWorkbookSurface`、`VirtualizedPresentationStage`，兼容 **ES2019 + Firefox 115 ESR + Chrome 109**，严禁 `:has()` / `content-visibility` / `WebGPU` / `WebCodecs`。
- `packages/editor`：依赖 `@doffi/core` + `@doffi/render`；三格式编辑器挂载对应的 v3 虚拟画布，提供永久 `ItemID` 批注/选区映射、多 Actor 光标（Presence）与分支建议审阅器；通过 Kernel Session 与 classic Worker 客户端接入宿主，React 入口仅包装挂载与清理。
- `packages/node`：依赖 `@doffi/core` + `@doffi/office` + `@doffi/render`；定位明确收口为**纯函数/轻量无状态文档库**，严禁引入任务队列、LLM 调用、WebSocket Server 或权限系统。

---

## 2. Phase 0 — 零浪费止血包（`A0 + A3 + B1`，直接复用资产）

**实现状态（2026-12-03）：三项代码已实现，严格性能验收尚有未通过项。** 固定字体合成负载已验证批量修订、目录分页与单画布切换；随后补做用户提供的原始 `stress-600p.docx`：首次编辑切换及异步字体后切换低于 50ms，但首轮完整修订事务约 397ms，未达到 350ms。实测口径、命令和既有失败见 [Phase 0 交付与验收](v3-phase0-acceptance.md)。下文历史基线与目标保持不变。

在启动 Phase 1 新内核前，先用最短周期合入 3 项完全正交、在 v3 中 100% 复用的止血改动，**立即解决当前 600 页 DOCX 仅剩的 3 个卡死点，并直接跳过原 v2 中的里程碑 C（避免在即将退役的 `parse5` 树上做短命 CoW 重构）**。详细行号与单测指令直接沿用 [docx-large-document-architecture.md](docx-large-document-architecture.md)：

1. **`A0`（Core 批量修订 O(1) 视图 + Render 去重 `reindex`）**：
   - 在 `edit.ts`（历史路径） 为 `DocumentEdit` 暴露只读 `peekSource(nodeId)`（走实时维护的 `nodeIndex`），改写 `word-revisions.ts`（历史路径） 消除 220 条修订触发的 220 次 73k 树重解析（Node `17,312 ms → < 350 ms`）；
   - 移除 `preview.ts#L1044`（历史路径） 在有 `pagination` 时的冗余全树 `source.reindex()`。
2. **`A3`（大型 TOC/TOF 行块化单遍分页）**：
   - 在 `fields.ts`（历史路径） 将 `TOA` `.sdk-toa-entry` 扁平双栏结构推广至 `TOC`/`TOF`/`BIBLIOGRAPHY`，生成 `<div class="sdk-field-line">`（并在第 2 轮仅局部 patch 页码文本）；
   - 在 [flow.ts](../../packages/render/src/flow.ts#L468-L658) 增加仅含 `.sdk-field-line` 的单遍前向 `O(L)` 分页快路径（消除内联 `<span>` 内插 `.sdk-page-gap` 与 `visualLines` 二分爆炸）；
   - 在 `word-parity-controls.ts`（历史路径） 合并插入目录后的双微任务刷新（662 标题 TOC `>120s → < 1.5s`）。
3. **`B1`（`SharedPreviewHost` 单画布共享，直接沿用至 Phase 2）**：
   - 在 `workbench.ts`（历史路径） 创建唯一 `SharedPreviewHost`（单 `mountPreview` iframe + zoom stage + `SourceProjection`），保留 `workspace` 模式下右侧批注侧栏的 `interactionHost`；
   - 向 `interaction.ts`（历史路径） 与 `rich-text.ts`（历史路径） 注入 `{ sharedPreview }`，通过 `AbortController` 热切换编辑监听器与 `contenteditable`（`查看 ↔ 编辑` `>40s → < 50ms`）。

---

## 3. Phase 1 — 统一底座：第一方分块 CRDT 内核 + 路线 C Worker + 分块协同包 + 兼容门禁

### 3.1 第一方纯 TS 分块 CRDT 内核（`packages/core/src/kernel/`）

完全第一方实现，零第三方富文本或同步库，核心不变量如下：

```ts
export type ActorKind = "human" | "agent" | "system";
export type BranchId = "main" | `sug:${string}`;

export interface ItemId {
  readonly actor: string; // 紧凑整数字典映射到 64-bit peerId，减少序列化体积
  readonly seq: number;   // 单调递增 Lamport/序列号
}

export interface OpEnvelope {
  readonly opId: ItemId;
  readonly clock: number;
  readonly chunkId: string;
  readonly branchId: BranchId;
  readonly actorKind: ActorKind;
  readonly agentRunId?: string; // 仅 direct_commit / suggestion_overlay 归因与一键撤回用
  readonly payload: KernelOpPayload;
}

/** 跨段/跨节点永久文本与范围锚点：批注和修订不再因任意位置插删而偏移失效。 */
export interface ItemRangeAnchor {
  readonly kind: "item-range";
  readonly chunkId: string;
  readonly start: ItemId;      // 包含起点的永久 ItemID
  readonly end: ItemId;        // 包含终点的永久 ItemID
  /** 为 true 时，两端改为插点左右相邻的永久边界；范围始终投射为 from===to。 */
  readonly collapsed?: true;
  readonly bias: "after" | "before";
  readonly quoteFallback: string;
}

export interface MovableContainerAnchor {
  readonly kind: "node-item";
  readonly nodeId: string;     // 创建期分配且全局唯一的不变节点 ID
}
```

2026-12-12 的 macOS 批注回归补充了点锚点：`collapsed: true` 使用同一 Kernel 锚点与 OpLog，`start`／`end` 保存插点左右的永久 ItemId；`before`／`after` 决定并发插入文字前后的投射。Word 段首、段尾和空段使用既有永久段落哨兵，导入与导出均保持原生零长度文字范围；压缩保留两侧身份。普通范围仍为包含两端的 ItemId 区间，整体目标被删除时继续保留原有 `needs_reanchor` 语义。该表示不保存可漂移的静态 offset。

#### 核心 CRDT 子结构设计
1. **FugueMax 文本序列 + Peritext 内联标记（DOCX 正文、表格单元格与 PPT 文本框共用）**：
   - 每个字符（或无格式连续同块扩展 run，按连续插入合并为一个 multi-char Item Run 并在中段分裂时精确切分）拥有 `(actor, seq)` 与 Fugue 左右父指针，彻底避免协同交错乱序（interleaving）；
   - Peritext 将加粗、斜体、颜色、字体四角色（`ascii`/`hAnsi`/`eastAsia`/`cs`）、超链接与修订标记挂载在**起点/终点 `ItemId` 边界**上，而非静态 UTF-16 下标；提供 `itemAnchorToUtf16Range(block, anchor)` 实时投影到浏览器 `Range` 与 OOXML 导出。
2. **Movable Tree + LWW Map（章节/段落/表格/幻灯片层次与对象属性）**：
   - 段落、表格行/格、形状/组采用带时间戳优先级与防环检查（cycle detection with safe undo-parent rollback）的 Movable Tree；属性、页设置、样式引用采用按属性键细粒度的 LWW-Register Map，避免两人分改同一段落「对齐」与「行距」互相覆盖。
3. **稀疏列式 Tile（XLSX 专属高密度子核心）**：
   - 与文本块共用统一 `OpEnvelope` / `VersionVector` / `BranchId` 外壳，内部数据改用 `256 × 32` 的有序 `TypedArray` Tile（第 5 节详述），禁止把百万单元格写成上百万个通用 CRDT Map 节点。
4. **Tombstone GC 与快照压缩（Compact Snapshot）**：
   - 当各已注册协作者或离线锚点不需要历史全序，或全局版本向量（Confirmed Version Vector）已覆盖某阶段所有未决分支后，在 Worker 空闲时段（或通过 `@doffi/node` `compactChunkSnapshot`）安全合并连续 Run 并折叠已确认墓碑；若存在指向已删除字符的活跃批注，将其状态精确升级为归因清晰的 `needs_reanchor` 并保留 `quoteFallback`。
5. **随机并发 Fuzz 属性测试套件（Phase 1 必过硬门禁）**：
   - 在 `packages/core/tests/kernel-crdt-fuzz.test.ts` 构建固定随机种子驱动的多 Actor（3～5 个人类 + Agent 混合节点）并发模拟器，覆盖 **乱序投递、网络分区后重连合并、同位置并发键入与跨边界 Peritext 标记、同节点移动成环冲突、建议覆层在主干并发改写下的 Rebase**——强制验证任意 10,000+ 随机操作后所有节点 **强最终一致（SEC）** 与 **零悬空树节点**。

---

### 3.2 路线 C Worker 协议与可插拔算力核边界（`packages/core/src/worker/`）

统一 [Kernel 消息协议](../../packages/core/src/worker/protocol.ts) 定义 **`DOFFI_KERNEL_PROTOCOL = "doffi/kernel/2"`**，隔离主线程 DOM/Canvas 与底层计算/存储内核：

```ts
export type KernelCodecKind = "ts-pure" | "wasm-single-thread";

/**
 * 路线 C 核心契约：第 1 版由纯 TS 实现，未来可完全透明替换为单线程 Rust/WASM 1.0 实现。
 * 约束：方法参数与返回值严禁携带 DOM 节点、函数闭包或 SharedArrayBuffer；
 * 大体量结果必须支持通过 Transferable ArrayBuffer 零拷贝回传主线程。
 */
export interface KernelEngine {
  readonly codecKind: KernelCodecKind;
  openPackage(manifestBytes: Uint8Array): Promise<OpenKernelSummary>;
  loadChunk(chunkId: string, bytes: Uint8Array): Promise<ChunkProjectionSnapshot>;
  readOutline(): Promise<DocumentOutline>;
  querySemanticSlice(query: SemanticSliceQuery): Promise<SemanticSliceResult>;
  applyLocalOps(ops: readonly OpEnvelope[]): Promise<KernelApplyResult>;
  applyRemoteFrame(frameBytes: Uint8Array): Promise<KernelSyncDelta>;
  manageSuggestionBranch(cmd: SuggestionBranchCommand): Promise<KernelApplyResult>;
  revertAgentRun(agentRunId: string): Promise<KernelApplyResult>;
  /** 为 DOCX 视口切片生成轻量化局部虚拟 DOM/样式映射片段；为 XLSX 生成视口二进制网格帧。 */
  projectViewport(request: ViewportProjectionRequest): Promise<ViewportProjectionTransfer>;
  exportChunkSnapshot(chunkId: string): Promise<Uint8Array>;
  compact(): Promise<CompactionStats>;
  dispose(): Promise<void>;
}
```

#### 三层兼容 Worker 交付（无需修改 `dagent-enterprise` 安全策略）
1. **构建产物**：在 `@doffi/core`（或 `@doffi/editor`）导出预打包、零运行时依赖的 **`es2019` classic/IIFE Worker 文件**（如 `@doffi/core/worker/kernel-worker.js`），单文件自包含，既兼容 Vite 8 / Webpack 5，也兼容 `blob:` 与 `worker-src 'self'`。
2. **宿主配置入口**：挂载选项支持 `{ worker?: { url?: string; createWorker?: () => Worker; inlineFallback?: boolean } }`；默认先解析静态 URL（适配标准打包器），`blob:` 受限时支持传入自定义工厂，Vitest Node 单测走 `in-process` 同接口直调。

---

### 3.3 纯净分块协同包与 CAS 媒体协议（逐格式切换后替代 V1 单 HTML 包）

历史实施顺序为 Phase 1 新增独立底座、Phase 2～4 按格式迁移；Wave C 已删除 V1 `DocumentSession`。`openDocument` 只读基础仍在 Office 原生编解码中复用。宿主按路径读取分块，完整 ZIP 交换仍需后续适配。

#### Wave 2 持久化与重连契约

| 数据 | 版本 | 宿主要求 |
| --- | --- | --- |
| `manifest.json` | 2 | 每个块的 `compactedVector` 按 actor 记录压缩过的最大序号，写回旧目录时逐项保留较大值。Workbook 的 Tile 格式保持原样。 |
| Word 与 Presentation 的 `KernelChunkSnapshot` | 3 | `stateCheckpoint` 包含共享 actor 表、精确的 `seen` 区间、基态时钟以及文本、树、属性、格式。尾部操作的整个身份区间均须与基态不相交。 |
| `tokens.word` | 2 | `nodeChunkIndex` 按块保存数字后缀闭区间与单点。查询用 `wordNodeChunk`。显式读取运行时 `nodeChunks` 才展开完整映射。 |

旧版 v2 Kernel 快照与 v1 Word 样式载荷会被拒绝。持有旧实验包的宿主需要从原始 Office 文件重新导入，保留原包以免丢失尚未导回 Office 的编辑。

二进制帧内的字符串值与排序后的对象键共享一张表。首次出现且长度为 2～256 个 UTF-16 码元的字面量依次入表，最多 65,536 项。值使用标签 5 写入字面量，标签 8 写入从 0 起算的索引。标签 9 的对象键用 0 引出字面量，正数表示索引加 1。原标签 7 的对象键始终按字面量读取，不入表。编码和解码均按展开后的键和值累计码元数，受同一字节预算限制。拼接的 OpLog 各帧独立建表，累计使用同一份码元与值数量预算。

宿主只在全局因果稳定时提交 `confirmedVector`。树只折叠时间戳严格早于所有保留树操作的前缀，因而后续移动仍按完整顺序检查成环。会话将活动批注和撤销、重做的区间传入压缩器。调用底层内核的宿主自行传入 `activeAnchors`、`protectedSpans`。已清空正文的墓碑只保留身份和因果关系。

接收向量只确认连续区间，压缩水位可以跨过空洞。落后端收到 `chunkSnapshot` 时在候选状态中合入本地未覆盖操作，验证后发布。冷块通过独立内核合并并写回存储，直到导航到该块才进入编辑器。单帧超过 32 MiB 时发送 `resyncRequired`，宿主需经授权存储重新取得相应快照。导入 actor 由双方共享的原始包提供。

```text
<document>.doffi-pkg/
  manifest.json            # formatVersion: 2, documentId, kind, outline, chunkIndex, assetIndex, versionVector
  styles/
    tokens.json            # 颜色/字体四角色/编号/样式继承图元数据
    theme.css              # 文档级样式规则（独立于具体正文分块）
  chunks/
    <chunkId>.snap.bin     # 紧凑二进制/JSON 分块快照 + 原生 OOXML 残余包（仅本块引用）
    <chunkId>.oplog.bin    # 尚未压缩进快照的尾部增量 OpLog
  overlays/
    <branchId>.json        # 活跃尚未合入或拒绝的 Agent Suggestion Overlay 分支
  assets/
    <sha256>               # 内容寻址媒体字节（图片、音频、视频、嵌入式图表原数据）
```

```ts
export interface ChunkStore {
  readManifest(): Promise<Uint8Array>;
  readChunk(chunkId: string): Promise<{ snapshot?: Uint8Array; opLog?: Uint8Array }>;
  writeChunkDelta(chunkId: string, opLogAppend: Uint8Array): Promise<void>;
  commitChunkSnapshot(chunkId: string, snapshot: Uint8Array, compactedClock: number): Promise<void>;
  listOverlays?(): Promise<readonly string[]>;
  readOverlay?(branchId: string): Promise<Uint8Array | undefined>;
  writeOverlay?(branchId: string, bytes: Uint8Array): Promise<void>;
}

export interface AssetStreamProvider {
  /** 小资源字节按需拉取（不要求一次性装入内存 Map）。 */
  readRange(sha256: string, offset: number, length: number): Promise<Uint8Array>;
  /** 优先返回支持 HTTP Range 的受控 URL（用于 <video>/<audio>/大图流式播放）；不可用时退回分片读取构造 Blob URL。 */
  resolvePlayableUrl?(sha256: string, mimeType: string): Promise<string | undefined>;
  /** 写入本地上传新媒体并返回纯 JS 计算得到的 sha256。 */
  putAsset(bytes: Uint8Array, mimeType: string): Promise<{ readonly sha256: string; readonly byteLength: number }>;
}
```

- **LAN 非 HTTPS 安全上下文件约束**：在局域网 `http://` 下（`window.isSecureContext === false`）`crypto.subtle` 不可用；浏览器侧计算媒体 `sha256` 一律走第一方 **纯 JS SHA-256（含 ES2019 typed array 实现）**，前端缓存管理器配置总字节预算上限（如 `128 MB`），超限时按 LRU 回收并调用 `URL.revokeObjectURL`。

---

### 3.4 双模式人机实时协作协议（`SyncTransport` + `Presence` + `Suggestion Overlay`）

- **`SyncTransport`（纯可选宿主注入，零网络依赖）**：

```ts
export interface SyncTransport {
  connect(documentId: string): Promise<void>;
  sendSyncFrame(frame: Uint8Array): void;      // Op batch / VersionVector / Chunk 增量请求
  sendPresence(presence: ActorPresence): void; // 人/Agent 呼吸光标与正在修改的块/Range/Slide
  onSyncFrame(listener: (frame: Uint8Array) => void): () => void;
  onPresence(listener: (presence: ActorPresence) => void): () => void;
  disconnect(): void;
}
```

- **双模式协同行为规范**：
  1. **`suggestion_overlay`（默认）**：外部 Agent（经宿主路由或实时推送帧）通过 `branchId: "sug:<agentRunId>"` 写入操作；内核将同一段落上的主干 CRDT 基准与分支增量实时叠加投影到视口，保留人类随时在其他位置或相邻字符输入的能力，完稿后人类点击触发 `acceptBranch(branchId)` / `acceptHunk(hunkId)`（转成带自己 `actorId` 的正式 Op 提交主干）或 `rejectBranch(branchId)`。
  2. **`direct_commit`（宿主显式授权）**：Agent 操作携带 `{ branchId: "main", actorKind: "agent", agentRunId }` 直接合入主干；`KernelEngine.revertAgentRun(agentRunId)` 精确扫描该 `agentRunId` 对应的历史操作生成补偿逆操作（保留后续人类叠加 edit 的无冲突局部保留，不简单回滚整本版本）。

---

### 3.5 自动化 `ES2019` + `Firefox 115.40 ESR` + `Chrome 109` 兼容门禁

鉴于宿主 `dagent-enterprise/web/vite.config.ts` 已实锤锁死 `LEGACY_SAFE_TARGET = 'es2019'`（覆盖 Win7 Chrome 109 + Firefox 115.40 ESR + LAN HTTP），在 `Phase 1` 第一步落盘兼容工程门禁：

1. **构建产物降级策略**：保持开发期 `tsconfig.base.json` 严格类型检查不变，所有对外发布的浏览器 bundle 与包编译输出（`@doffi/core`、`@doffi/render`、`@doffi/editor`、`@doffi/office` 及 [build-render-browser.mjs](../../scripts/build-render-browser.mjs)）显式配置降级转译至 **`es2019`**；
2. **新增 `scripts/check-compat.mjs`（接入根目录 `pnpm check`）**：在 AST + 正则双层静态扫描所有浏览器包源码与生成产物，**硬性拦截以下禁用 API 与 CSS 特性**：
   - JS/Web API：`crypto.subtle`、`SharedArrayBuffer`、`Atomics`、`navigator.gpu`、`VideoDecoder`、`VideoEncoder`、`ImageDecoder`、`Object.groupBy`、`Map.groupBy`、`Promise.withResolvers`、`Array.prototype.findLast` / `toSorted` / `toSpliced`、`Array.prototype.at` / `Object.hasOwn`（未 polyfill 时）、`Set.prototype.union` / `intersection` / `difference`；
   - CSS 特性：`content-visibility`、`:has(`、CSS 原生嵌套选择器。

---

## 4. Phase 2 — DOCX 蓝绿替换（正文内容级 DOM 虚拟化，目标 1,500～3,000+ 页）

### 4.1 块级数据模型与原生保真（`Section / Block Chunk`）

- **自动分块**：按 `<section>` 及固定块容量阈值（如每 ~50 个顶层 `<p>`/`<table>`/对象块切为一个 `WordChunk`，约合 15～30 页；超过阈值的超大跨百页单表格单独占一个 Chunk 并在行级别分段映射），全文档只先加载 `manifest + styles + outline + 首屏 Chunk`。
- **完整保留已有 Word 高级特性**：中文字体四角色（`ascii`/`hAnsi`/`eastAsia`/`cs`）、`word-punctuation` 标点挤压、`word-contextual-spacing`、`word-character-grid`、表格行级例外 `--word-row-exception-*` 与 `gridBefore`/`gridAfter`、经典批注、现代修订追踪容器、`TOC`/`TOF`/`TOA` 行块域及每对象挂载的 `nativeResidual`，保证通过 [docx-import.ts](../../packages/office/src/docx-import.ts) 与 [docx-export.ts](../../packages/office/src/docx-export.ts) 无损往返。

#### Sub-Phase 2.1 交付状态（2026-12-03）

- [x] Word v3 分块模型、四通道映射、单块投影、共享语义与 CAS 原生残余。
- [x] 复用现有完整 DOCX 导入/导出器的双向分块 Codec。
- [x] 基于 KernelClient 的懒加载、Word 语义命令、永久批注、补偿 Undo/Redo、人机协作与 Worker RPC。
- [x] 指定门禁、100-chunk 冷开与热路径基准；结果及既有失败见 [Sub-Phase 2.1 验收](v3-phase2-1-acceptance.md)。默认容量为 64 个顶层块；超大表单独成块并记录行区间。
- [x] Sub-Phase 2.2：独立内容 DOM 窗口、临时离屏批测、行/页切片和共享打印入口已通过 2.2.5 任务单的硬门槛，见 [2.2 验收记录](v3-phase2-2-acceptance.md)。2026-12-04 用户明确流式冷跳为“估算滚轴即时定位目标块/目录 + 后台秒级收敛精确全局页号”，不增加宿主预计算布局索引契约；原有高级排版未声明范围继续保留。
- [x] Sub-Phase 2.3：同画布只读／编辑、原生输入与Word命令、永久逻辑选区、跨虚拟边界片段pin、双模式建议／直写／Presence已实现；2000页合成与真实原件专项基准通过，见[2.3验收](v3-phase2-3-acceptance.md)。保留全量测试两项基线失败与旧浏览器／OS IME实机边界。
- [x] Sub-Phase 2.4：Word v3 功能回归、压力与打印对照已完成本地验收，见 [Wave B 总验收](v3-wave-b-acceptance.md)。真实目录变体 TOC 1,033.7ms 未达原 <1s 目标，2026-12-05 用户明确不再为此继续优化，作为已记录偏差；V1 物理切净留到 Wave C。

### 4.2 正文内容级 DOM 虚拟化与离屏测量池（`VirtualizedWordCanvas`）

彻底解决现行 `PageVirtualizer` 只卸载纸张外框而正文全挂在 DOM 中的天花板：

1. **真·视口 DOM 窗口（`MountedPageWindow`）**：
   - 主舞台外层维持按真实总高撑开的滚轴容器，内部**任何时刻只真实挂载 `[visibleStart - 8 .. visibleEnd + 8]` 页的正文 DOM 与纸张装饰**；
   - 无论文档 600 页还是 5,000 页，主线程活跃 DOM 节点数永远稳定在 **`~3,000 – 8,000` 个**。
2. **离屏复用测量池 + 高度 Fenwick / B-Tree**：
   - 未进视口的后台分块排入 `OffscreenMeasurePool`：使用一个单页宽、`visibility: hidden` 的隔离测量容器（每次仅载入 1 个 Chunk，用 `<= 10 ms` 时间切片结合 Phase 0 的 `.sdk-field-line` 行块直排量出各块精准高度与跨页断点），将 `{ blockId, startPage, endPage, relTopPx, heightPx }` 写入内存 **Fenwick / B-Tree 高度索引**，随即将该 Chunk DOM 从测量容器中立即卸载销毁！
   - 估算阶段未量完的尾部分块以预设默认行高计入 B-Tree 总高，随后台量完精确替换；跳转到第 1,800 页时先优先级插队加载并同步量完 `1790..1810` 附近邻近锚定页，再瞬间定位滚动条。
3. **跨虚拟边界的编辑、IME、选区与导出等价**：
   - **活跃编辑钉住（Pinned Block Protection）**：当前正处于聚焦输入、`compositionstart` 输入法组合或拖拽表格列宽/行高中的块及上下各 2 页强制钉在 DOM 窗口内，绝不被虚拟卸载回收；
   - **跨数百页 `Shift+Click` / 全选**：鼠标跨越未挂载页面拉选或 `Ctrl+A` 时，逻辑选区在 `KernelEngine` 中以 `{ start: ItemId, end: ItemId }` 维护，DOM 只按交叉区间投影高亮，复制 `Cmd+C` 从 Kernel 读取完整跨块范围（不依赖 DOM 里是否挂齐 3,000 页节点！）；
   - **`@doffi/node` 与打印零退化**：Node PDF/PNG 与 `printDocument()` 禁用视口剔除，按相同测量规则顺序生成每一物理页，与浏览器分页边界像素级一致。

### 4.3 Phase 2 蓝绿切净标准
- 现有 `packages/core/tests/word-*.test.ts`、`packages/office/tests/docx-*.test.ts`、`packages/render/tests/*`、`packages/editor/tests/*` 全量通过并迁移测试契约至分块包后，Wave C 已删除 V1 `DocumentSession`、`DocumentEdit` 与全 DOM 分页/预览；只读 HTML/CSS 包模型继续服务原生编解码，`document/assets.ts` 路径及 `assetDigest` 签名保持稳定。

---

## 5. Phase 3 — XLSX 蓝绿替换（列式 `TypedArray` 存储 + Canvas 2D 网格，目标 50 万～100 万行）

### Sub-Phase 3.1 交付状态（2026-12-04）

- [x] 稀疏TypedArray Tile、BitSet／Fenwick、第一方公式与引用桥接、真实Worker、Transferable视口、双模式协作、补偿历史及SAX双向原生Codec已实现；500000×20／5000公式专项通过，Worker heap+external采样峰值327.47MB，完整进程RSS另列，见[3.1验收](v3-phase3-1-acceptance.md)。
- [x] Sub-Phase 3.2：双层标准 Canvas 2D、逻辑滚轴、浮动输入与双模式协作完成本地验收，见 [Wave B 总验收](v3-wave-b-acceptance.md)。
- [x] Wave C：默认 Playground、公共 Editor 与 React 入口切流；退役 Workbook HTML 编辑/预览路径物理清理。最终验收见 [Wave C](v3-wave-c-acceptance.md)。

### 5.1 稀疏列式存储引擎（`ColumnarWorkbookStore`，运行于 Kernel Worker）

替换现有 HTML 单元格分块表示，采用按 **`256 行 × 32 列 = 8,192 格` 划分的稀疏列式 Tile**（空 Tile 根本不分配内存）：

```ts
export const TILE_ROWS = 256;
export const TILE_COLS = 32;

export const enum CellValueType {
  Blank = 0,
  Number = 1,
  String = 2,
  Boolean = 3,
  Error = 4,
  Formula = 5,
}

export interface ColumnarTile {
  readonly tileRow: number;
  readonly tileCol: number;
  readonly types: Uint8Array;         // 8,192 bytes —— 主类型标记
  readonly numbers: Float64Array;     // 65,536 bytes —— 数字/日期序列号/错误或布尔载荷
  readonly stringIds: Uint32Array;    // 32,768 bytes —— 指向 Sheet/Book 级全局 StringInternPool
  readonly styleIds: Uint32Array;     // 32,768 bytes —— 指向去重 StyleTable
  readonly formulaAstIds?: Uint32Array; // 仅含公式的 Tile 按需分配
  readonly cachedValues?: Map<number, string | number | boolean>; // 缓存结果与有效态
}
```

- **辅助结构**：
  - **行隐藏与筛选位图（`BitSet` `Uint32Array`）**：100 万行仅占用 **125 KB** 内存；筛选、排序置换表在 Worker 内基于 `numbers` / `stringIds` 完成，耗时控制在百毫秒级；
  - **可变行高 / 列宽 Fenwick Tree**：O(log R) 像素坐标 ↔ 逻辑行号换算（精确保留 Excel 原生字符列宽与自动换行行高语义）；
  - **公式引擎复用**：将现有第一方 `packages/core/src/workbook/formula*.ts`、[dependency-index.ts](../../packages/core/src/workbook/dependency-index.ts) 与 [number-formatter.ts](../../packages/core/src/workbook/number-formatter.ts) 直接挂接到 `ColumnarWorkbookStore`，在 Worker 内完成依赖拓扑重算，主线程只接收当前视口渲染帧；
  - **OOXML 编解码**：[xlsx-v3/codec.ts](../../packages/office/src/xlsx-v3/codec.ts) 通过 SAX 读取填充分块工作簿，复用保留的原生样式、规则与 XML 模块；退役 HTML-chunk 导入导出入口已删除。

### 5.2 Canvas 2D 分层网格渲染器（`CanvasWorkbookSurface`，兼容 Chrome 109 & FF115）

彻底替换 `window-dom.ts`（历史路径）：
1. **逻辑虚拟滚轴**：自绘或代理超限比例尺滚动条，摆脱浏览器 ~16,777,216 px 元素的高度截断限制，轻松映射到 1,048,576 行；
2. **双层标准 Canvas 2D（可选 `OffscreenCanvas` 字形预热）**：
   - 底层网格画布：按 Worker 传回的紧凑视口切片帧，依次绘制底纹渐变/图案、条件格式色阶/数据条、斜线/优先级合并边框、文字旋转与竖排文本、合并单元格及冻结窗格；
   - 顶层交互画布：绘制选区框、拖拽填充柄、协同光标与批注角标、筛选/表格按钮命中区；
3. **单浮动 DOM 编辑框**：仅当用户双击/键入激活某单元格编辑时，在精确矩形位置挂载唯一一个 `<textarea>` / `contenteditable` 编辑浮层（支持完整中文 IME、公式高亮与单元格内富文本片断格式）。

### 5.3 Phase 3 蓝绿切净标准
- 跑通全部 `packages/core/tests/workbook-*`、`packages/render/tests/workbook-*`、`packages/editor/tests/workbook-*` 及根目录 `workbook-*-native.test.ts` 与百万规模基准门禁后，Wave C 已删除旧 XLSX HTML-chunk 入口、V1 Session、选区/预览与 `window-dom.ts`，保留分块工作簿与打印使用的公式、规则及渲染底座。

---

## 6. Phase 4 — PPTX 蓝绿替换（Slide 独立分片 + CAS 流式多媒体 + 缩略图位图 LRU）

### Sub-Phase 4.1 交付状态（2026-12-04）

- [x] 独立SlideChunk、CAS媒体／残余、完整会话命令与双模式协作、原生PPTX双向Codec已实现；200页高清媒体指针专项通过，冷开仅读首页且0媒体读取，见[4.1验收](v3-phase4-1-acceptance.md)。
- [x] Sub-Phase 4.2：单页舞台、缩略图 LRU、流式原生媒体与编辑交互完成本地验收，见 [Wave B 总验收](v3-wave-b-acceptance.md)。
- [x] Wave C：默认 Playground、公共 Editor 与 React 入口切流；退役 Presentation 编辑/预览路径物理清理，并共用 v3 舞台/打印绘制器。最终验收见 [Wave C](v3-wave-c-acceptance.md)。

1. **Slide 分片与对象协同存储（`SlideChunkPresentationStore`）**：
   - 将母版（Master）、版式（Layout）、主题（Theme）存为共享只读/LWW 样式分片；每张幻灯片（`SlideChunk`）成为**完全独立的同步与加载边界**；
   - 对象层（文本框、形状、连接线、表格、支持图表、组合 `Group`）通过 Movable Tree + LWW 变换属性（`x/y/width/height/rotation/flipH/flipV`）管理，文本框内部直接复用 Phase 1 统一的 `Fugue + Peritext` 富文本 CRDT，形状/图表保留未建模原生残余供 [pptx-import.ts](../../packages/office/src/pptx-import.ts) / [pptx-export.ts](../../packages/office/src/pptx-export.ts) 无损往返。
2. **媒体外置与流式调度**：
   - 高清图像、音视频彻底剥离出 Slide JSON/二进制快照，仅保存 `{ sha256, mimeType, byteLength, posterSha256 }`；
   - 左侧缩略图导航条使用虚拟滚动列表，由 Worker / 离屏 `OffscreenCanvas` 或 `createImageBitmap` 生成低清缩放位图并进入 **LRU 缓存（限额例如 40～80 张图 / 64 MB）**；
   - 主舞台只挂载当前活跃幻灯片（预热前后 ±1 页），视频与音频直接消费 `AssetStreamProvider.resolvePlayableUrl()` 返回的 Range 流地址交由浏览器原生 `<video>`/`<audio>` 解码，零 WebCodecs 依赖且不引发标签页 OOM。
3. **Phase 4 蓝绿切净标准**：
   - 跑通 `packages/core/tests/presentation-*`、`packages/office/tests/pptx-*` 与 `tests/pptx-fixtures.test.ts` 后，Wave C 已删除旧 Session、Editor 与整套预览入口；只读原生模型、几何与文本/图表绘制基础继续用于 Codec 和 v3 输出。

---

## 7. Phase 5 — `@doffi/node` 无状态纯文档库、全量验收矩阵与 Codex 启动清单

### 7.1 `@doffi/node` 精简纯文档库 API 面（严格零宿主耦合）

- [x] Sub-Phase 5.1：三格式分块编解码、只读切片、受控 Agent Op、压缩、PDF/PNG 与无状态 CLI 已完成本地验收，见 [Wave B 总验收](v3-wave-b-acceptance.md)。Word 页范围读取必须提供与当前文档版本匹配的精确分页映射；缺少映射明确报错，不扫描正文前缀或猜页。此状态不代表 §7.2 旧浏览器、原生 Office 或完整宿主矩阵已签收。

外部宿主（例如 `dagent-enterprise` Python 后端）通过 CLI / 本地子进程 / N-API 形态直接调用，SDK 内部绝不持有任务、用户权限、LLM 密钥或 WebSocket 房态：

- **格式双向无损编解码**：`importOfficeToChunkedPackage(bytes, assetsOut)` / `exportChunkedPackageToOffice(pkgStore)`（支持 DOCX / PPTX / XLSX）；
- **面向外部 Agent Harness 的文档切片与生成 Op 接口**：
  - `readDocumentOutline(pkgStore)`：毫秒级只读返回目录树 / Slide 列表 / Sheet 清单与块摘要；
  - `readSemanticChunk(pkgStore, selector)`：按块、页范围、Slide 或单元格窗口返回结构化只读切片与已有 `ItemId`；
  - `buildOpsFromAgentPatch(pkgStore, patch, options)`：校验结构、样式与引用合法性，按需产出带 `branchId: "sug:..."` 或 `agentRunId` 的合法 `OpEnvelope[]` 二进制帧（由宿主自行通过其房间信道推送）；
- **纯函数式协同压缩**：`mergeOpLogs(snapshot, opLogs)` 与 `compactChunkSnapshot(pkgStore, confirmedVector)`；
- **高精度全量渲染导出**：`renderToPdfPng(pkgStore, renderOptions)`（DOCX/PPTX/XLSX 全本精确导出，禁用视口裁剪，与浏览器 1:1 等价）。

### 7.2 全格式 + 实时协同 + 兼容终极验收矩阵

| 验收维度 | 目标测试负载 | 硬指标门禁 | 正确性与兼容性铁律 |
| --- | --- | --- | --- |
| **DOCX 超长文档** | 1,500～3,000 页真实复杂文档（含表格、图片、公式、662+ 目录、220+ 修订） | 冷开 `< 1.5 s`；打字/合并/切样式 `< 50 ms`；`查看↔编辑` `< 50 ms`；662 项 TOC `< 1.0 s`；220 条修订 `< 300 ms`；活跃 DOM `< 8,000` 节点 | 中文四字体角色、标点挤压、跨页表头重复、原生 DOCX 导出重开零丢失；`@doffi/node` 导出总页数与浏览器 100% 一致 |
| **XLSX 十万～百万行** | 500,000 行 × 20 列（含公式、合并、筛选、条件格式、斜线边框） | 冷开 `< 2.0 s`；惯性滚动 **60 fps**；排序/筛选 `< 300 ms`；单元格编辑+公式重算 `< 50 ms`；Worker 内存 `< 350 MB` | 原生 Excel 1900 日期、Locale 数字格式、条件格式与 XLSX 往返全回归通过 |
| **PPTX 多页多媒体** | 200+ 页含高分辨率图/音视频/图表 | 冷开 `< 1.0 s`；切换幻灯片 `< 30 ms`；缩略图滚动 **60 fps**；前端活跃媒体缓存 `< 150 MB` | 母版/布局继承、自定义几何、图表与原生 PPTX 往返零丢失 |
| **人机/多 Agent 协作** | 人类 + 2 个 Agent 并发压测 + 10,000 次随机操作 Fuzz | 并发合并 `0` 报错；`suggestion_overlay` 零阻塞人类打字、逐块/一键采纳 `< 30 ms`；`direct_commit` 一键 `revertAgentRun` | 10,000 op 随机 Fuzz **100% 收敛一致**；永久 `ItemID` 批注在前后大量插删后锚点零漂移 |
| **宿主与旧浏览器兼容** | **Firefox 115.40 ESR** + **Chrome 109** + **Chromium/WebKit** + LAN HTTP (`!isSecureContext`) | `check-compat` 0 违规；Worker 静态/Blob/工厂三态均可拉起；`pnpm pack:packages` 打包后模拟宿主 vite build & mount 验证无报错 | **0 次 `crypto.subtle`/`SharedArrayBuffer`/WebGPU/WebCodecs/CSS `:has()`/`content-visibility` 依赖** |

### 7.3 立即可派发的 Phase 0 & Phase 1 Codex 并行清单

#### 第一波：Phase 0（`A0 + A3 + B1`，无冲突并行）

1. [x] `p0-a0-edit-peek`：`packages/core/src/document/edit.ts`, `packages/core/src/session/word-revisions.ts`, `packages/core/tests/word-revisions.test.ts`（`DocumentEdit.peekSource` 消除 220 次重解析；删除映射改为局部计算，保留精确 UTF-16 映射）。
2. [x] `p0-a3-toc-lines`：`packages/render/src/fields.ts`, `packages/render/src/flow.ts`, `packages/render/src/preview.ts`, `packages/editor/src/word-parity-controls.ts`（`.sdk-field-line` 行块化 + `flow.ts` 单遍直排 + 去重 `reindex`；目录插入一次提交，页码增量回填）。
3. [x] `p0-b1-shared-host`：`packages/editor/src/shared-preview.ts`, `packages/editor/src/workbench.ts`, `packages/editor/src/interaction.ts`, `packages/editor/src/rich-text.ts`（`SharedPreviewHost` 单画布，保留工作区批注侧栏；同一 session 内交接监听器、选区、缩放与 IME）。

#### 第二波：Phase 1（统一底座，零冲突新模块并行开发）
1. [x] `p1-kernel-crdt`：`packages/core/src/kernel/*`, `packages/core/tests/kernel-crdt-fuzz.test.ts`, `packages/core/tests/kernel-suggestion-overlay.test.ts`（第一方纯 TS Run 压缩 FugueMax、Peritext、Movable Tree、逐属性 LWW、双模式协作、永久锚点、确认向量压缩、10,000-op Fuzz）。
2. [x] `p1-chunk-pkg-cas`：`packages/core/src/chunk-package/*`（严格 `formatVersion: 2` 契约、紧凑二进制帧、懒加载、CAS、128MiB LRU、内存三客户端联调；摘要直接复用 `document/assets.ts` 的 `assetDigest`，未新增哈希实现）。
3. [x] `p1-worker-compat`：`packages/core/src/worker/*`, `scripts/build-kernel-worker.mjs`, `scripts/check-compat.mjs`, `scripts/build-render-browser.mjs`, `package.json`（路线 C 数据 RPC、预算/取消/超时、Transferable、classic/IIFE 静态 Worker、URL/工厂/inline、四包 ES2019 输出与 FF115/Chrome 109 静态兼容门禁）。

共享类型先收口于 `kernel/types.ts`，公共 API 经 `core/src/index.ts` 导出。实测、既有失败与兼容验证边界见 [Phase 1 验收](v3-phase1-acceptance.md)。精确旧浏览器版本未实机运行，Phase 2～5 的渲染器/OOXML/宿主目标没有据此勾选。分块 manifest 的可选 `allocationHighWater` 单独保存持久化身份和 Lamport 分配高水位，接收 `versionVector` 仍保留乱序空洞；确认向量压缩保留永久身份与恢复需要的轻量骨架。


### Wave C 交付收口

- [x] 公共三格式 v3、React 与 CLI 入口切流，PPT v3 共享打印链完成。
- [x] 退役 V1 Session、Editor、预览、协议及根测试/脚本/示例物理清理。
- [x] 五包真实 tarball、独立 JS/React 宿主与授权文件验收实现。
- [ ] 最终源全部单测及原始性能门槛同时通过。剩余失败按原阈值记录于 [Wave C 验收](v3-wave-c-acceptance.md)，本轮不再扩展调优。
