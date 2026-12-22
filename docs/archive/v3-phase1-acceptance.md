# v3 Phase 1 统一底座验收

2026-12-03，从 `feat/docx-perf-ux` 基线 `43f79c0` 增量实现。[统一架构](v3-unified-architecture.md)第 3 节、第 7.3 节对应的底座已实现；下文分别记录实现、测量和验证限制。Phase 1.5 收口基于 `c570689`，新增结果见对应小节。

## 范围与边界

新增第一方 TypeScript 分块 CRDT、建议覆层与显式授权直接提交、版本 2 分块包、CAS 媒体缓存，以及可替换算力核的 Worker 数据边界。现有 V1 `openDocument`、`DocumentSession` 和 DOCX/PPTX/XLSX 契约及存储路径保留。没有进行 Phase 2～5 的格式切换、内容虚拟化、列式 Tile、OOXML 分块转换、协作 UI 或宿主部署。

宿主负责身份、授权、传输、正式存储和 Agent 执行。内存 relay 用于离线与联调，不是网络服务器。SDK 没有 Agent 任务循环、LLM 调用、WebSocket Server 或房间调度器。

## 公共契约与实现

[共享类型](../../packages/core/src/kernel/types.ts)定义时钟、操作信封、永久锚点、Presence、存储/同步接口和纯数据 `KernelEngine`。新 API 经 [core 入口](../../packages/core/src/index.ts)导出，与 V1 并存：

- `createDocumentKernel`：同步文档状态；`insertText` / `deleteText` 生成并应用操作，`createLocalOp` 与 `applyLocalOps` 分开生成/提交；远程走 `applyRemoteOps`。
- `FugueText`：两侧来源的 FugueMax 序列；连续同 Actor 输入合为 Run，中段插删按边界分裂。包含 AXYBC 异常、正向/反向并发输入和逆序因果链回归。算法依据 [FugueMax 论文 IV-C / IV-E](https://arxiv.org/html/2305.00583v2)，实现为本项目 TypeScript。
- `KernelPeritext`：按永久 ItemId 记录逐属性标记，覆盖四种边界扩展、中文四字体角色、超链接和修订。标记的因果 `context` 区分已有邻接文本与并发新输入。
- `KernelMovableTree` / `KernelLwwMap`：按全序回放安全移动、禁止成环或悬空；属性独立竞争，`map-delete` 保留“缺失”和值 `null` 的区别。
- `utf16RangeToItemAnchor` / `itemAnchorToUtf16Range`：UTF-16 双向投影；`originalSpans` 保留原目标成员，原文全部删除时返回 `needs_reanchor`，不会把后来插入的替代文本当作原目标。
- `AssetCacheManager`、分块/协同帧 codec、`InMemoryChunkStore`、`InMemorySyncRelay` 和 `readChunkPackage`：支持只读 manifest 与指定分块；没有冷开媒体预取。
- `createKernelEngine` / `createKernelClient` / `createKernelWorkerServer`：协议 `doffi/kernel/2`；`wasm-single-thread` 是显式注入位，未加载时返回 `UnsupportedFeature`。

每个写入实例由宿主分配独立 `actorId`；Actor 身份不授予权限。宿主可用 `initialSequence` / `initialClock` 恢复自己的分配器。文档接收向量只推进连续收到的区间，不把乱序空洞或尚未加载的块当作已收到。manifest 的可选 `allocationHighWater: { actors, clock }` 单独保存已持久化操作的身份与 Lamport 高水位；存储写入时推进，懒加载重开据此分配新身份，避免把接收确认与分配器混用。

## 人机协作与压缩

Agent 默认写入 `sug:<agentRunId>`，即使设置 `allowDirectCommit: true`，也必须显式指定 `branchId: "main"` 和 `agentRunId` 才能直接提交。`projectChunk(chunkId, branchId)` 返回当前主干叠加该分支的文本/标记/树投影和操作级差异 hunk。多 Agent 分支、主干打字、逐 hunk/整支接受与拒绝均经过同一操作边界。

采纳记录 `acceptedOps` 身份映射。流式后续 hunk、跨 Run 删除以及两个人并发采纳同一 hunk 时，人工输入、删除和永久锚点跟随明确的身份映射。接受/拒绝竞争不会重复插入或继续应用已拒绝的删除。`revertAgentRun` 生成局部补偿，覆盖文本、标记、属性和树操作；人类后续输入、重叠删除和部分格式覆盖保留。

确认向量后的压缩会把普通已确认文本操作信封移入 Run checkpoint。Phase 1.5 起，已确认、没有活跃锚点/建议分支或 Agent 撤回引用的墓碑清空 `text`，用显式 `length` 保留身份和来源关系；仍读取旧快照中由 `text.length` 表示的长度。活跃引用与 Agent 前镜像保留正文，后续修改先分离共享删除映射；`tombstonesRemoved` 统计退休的重型 Run。宿主提交确认向量时，使无保护的普通删除历史退出恢复窗口；需要继续恢复的内容须保留活动引用。永久身份骨架继续支持离线插入，原目标全删仍返回 `needs_reanchor`。部分恢复区间合并去重，重复重载/压缩不会增长。快照载入检查身份区间、父关系、来源和可达性，恶意环或重叠失败时不改动文档。

新增热路径不计算摘要，不做全文 JSON 重序列化或递归冻结。新存储仅在 `putAsset` 与 `commitChunkSnapshot` 边界复用原有 `assetDigest`；投影只处理请求的块。授权消息边界保留结构和预算校验。

## Phase 1 基线性能实测（c570689）

环境：Apple M5、10 核、16 GiB、arm64、Node.js `24.16.0`、pnpm `10.28.2`。以下是本机显式微基准，不是旧浏览器实机性能声明。

| 负载 | 实测结果 | 门槛 |
| --- | --- | --- |
| 固定种子 `0x51f0a23`，5 副本（3 人类、2 Agent）、10,024 次混合操作，含乱序、重复、分区恢复、标记、成环移动、覆层与主干演进 | 1,092.99ms；所有块投影语义和编码快照逐字节相同，无环无悬空 | 100% 收敛，<2s |
| 10,000 次连续单字符插入 + 100 次中段插删，随机种子 `0x7347` | 32.04ms，均摊 0.003173ms/op；连续输入 1 个 Run，中段操作后 200 个 Run | 均摊 <0.1ms，节点数远小于字符数 |
| 100 步本地操作与投影，摘要 spy | `assetDigest` 调用 0；另验证媒体入库和快照提交各调用一次 | 热路径 0 次 SHA |
| 128MiB 缓存顺序写入 20×10MiB 媒体，pin 首个资源 | 常驻峰值不超过 128MiB，最终 120MiB；8 次淘汰/释放，pin 保留，dispose 释放余项 | 常驻 <=128MiB |

Fuzz 计时包含生成、合并、语义对比和精确字节对比。快照压缩回归另验证 10,000 个逐字符操作可压缩为少量 Run，并在二进制重开、后续合并、锚点投影和选择性恢复后保持等价。

## Phase 1 基线构建、类型与兼容检查（c570689）

| 指定检查 | 最终结果 |
| --- | --- |
| `pnpm build:packages` | 通过，默认环境，无额外 Node 参数 |
| `pnpm check:boundaries` / `pnpm check:compat` | 均通过，兼容扫描零违规 |
| Playground / tools 的 `tsc --noEmit` | 均通过 |
| 五份 Phase 1 测试 | 55/55 通过，包含量化门槛断言 |
| 根目录 compat / boundaries 测试 | 61/61 通过 |
| `git diff --check` / 新增文档链接 | 通过 |
| Playground 生产构建 | 通过（沿用既有大 chunk 提示） |

四个浏览器包的生成 JS、渲染 IIFE 和 Worker 均降至 ES2019。构建从已通过严格检查的 TS 内联 source map 重新生成 JS，并内联编译 helper；不会引入 `@oxc-project/runtime`。独立 core 构建用 `--core-only`，不依赖其他包产物。首次强制清空增量缓存的全仓重建曾需要 8 GiB Node 堆；最终普通 `pnpm build:packages` 在默认环境通过。

兼容扫描使用 TS AST 和 CSS 解析/规则，覆盖源码与两份 IIFE 产物，拦截所列 Web API、新集合 API、父选择器和原生 CSS 嵌套。每条禁用规则有正反例；注释、文案、普通伪类和顶层 `@media` 不算违规。

扫描发现的既有兼容隐患做了最小清理：Word 上传和 workbook 授权图片校验复用纯 JS 摘要；修订简洁视图、复选框、功能区 launcher/禁用/展开状态改用拥有明确生命周期的视图属性或类。没有改动 Office 导入导出、V1 事务或包契约。图片变异隔离、取消、LAN HTTP、窗格/对话框和预览/编辑修订标记均有对应回归。

## Worker 与模拟 LAN HTTP

真实 Chrome `158` 使用 `http://doffi.test`（映射至本机）运行标准 Vite ESM 宿主，CSP `worker-src 'self' blob:`；实测 `isSecureContext === false`、摘要安全 API 不可用。默认、静态 URL、宿主工厂、Blob 和 inline 五种模式均完成 manifest 打开、UTF-16 文本块载入和视口帧返回（154 字节）。四种 Worker 模式的完整输入缓冲区均已转移。Worker 产物为单文件、带许可 banner 的 classic/IIFE，不依赖主线程 DOM。

完整帧使用 Transferable 零拷贝；子视图先隔离为自己的 ArrayBuffer，避免传输/分离无关底层字节。RPC 覆盖预算、循环/深嵌套、初始化期间取消、超时、迟到响应丢弃、重复身份和两种内核选择。取消不替代已完成操作的补偿撤回。

默认静态路径的 `?no-inline` 防止 Vite 把 Worker 变成受 CSP 拒绝的 `data:`；另有实际公开 dist 消费构建回归。标准 ESM Vite/Webpack 宿主可用默认路径。若宿主再把**客户端**改包为没有 `import.meta` 的原始 IIFE，应传 `workerUrl` 或 `createWorker`；交付的 **Worker** 仍然是 classic/IIFE。

Firefox 115.40 ESR 和 Chrome 109 本次通过目标版本静态门禁，**没有在这两个精确版本实机运行**。真实非安全 HTTP 验证使用 Chrome 158，不替代旧版本运行或 Phase 5 的完整宿主验收。

## 既有运行时回归与既有失败（Phase 1 基线记录）

固定基线的 322 份 core/office/render/editor 测试文件，基线 3,596 项通过、2 项失败。最终 3,598 项通过、同样 2 项失败，逐项与基线对比零新增失败；增加的两项为 LAN 图片回归。没有修改或跳过以下断言：

| 既有失败 | 同环境基线现象 |
| --- | --- |
| `compact-history.test.ts`：parking large structural states | `releaseTree` 期望调用一次，实际零次。 |
| `workbook-display-locale.test.ts`：regional separators | `de-CH` 分组字符期望 `’`，Node 24 本机 ICU 返回 `'`。 |

扩展的 Word 修订上标几何浏览器用例也失败：段高 `44.734375px`，参考段 `49.0625px`。将 `43f79c0` 的 `preview.ts` 和 `word-text-runs.ts` 临时编译为同目标生成产物，同环境得到完全相同的失败，然后恢复产物；本次没有调整该既有几何断言。独立新增的简洁修订 gutter 用例在预览和编辑均通过，窗格和对话框兼容回归亦通过（3/3）。

## Phase 1.5 收口（基线 c570689）

改动限于 Phase 1 内核、Worker、分块契约和构建门禁；本次为单独本地提交。

- 本地类型化信封带实例内身份标记，生成/应用不再跑 `OpEnvelopeSchema`。不可信远程或外部本地批次只解析一次；codec 已验证的操作/快照走内部接收路径。Worker/inline 边界继续检查循环、深度、稀疏数组和字节预算，检查完成的标记只在本次同步调用内有效。传输归一化同时收集缓冲区，减少整包遍历。
- `apply()` 回执复用 SDK 构造的 readonly 操作记录，取消整批深拷贝；调用方遵循既有 readonly 契约。可变投影继续隔离，外部不可信输入仍经解析取得独立记录。回归分别验证零重复解析、本地操作身份、外部输入和投影隔离。
- Run 同步维护顺序号与可见前缀数组，常规使用 `Int32Array`，大偏移保留宽整数容量。中段修改增量 splice 和刷新偏移；比较不再 `order.indexOf`，`itemAt` 二分定位，右来源直接按顺序号取。Peritext 按文本 revision 和标记版本缓存，沿邻接 Run 扩展边界，使用优先队列处理标记覆盖。没有冲突审阅的块直接使用 `state.text`。
- 确认墓碑清除正文，保留长度骨架；GC 边界分离仍需保留的 UTF-16 字符串片段，避免存活切片继续引用被退休的输入。Agent 删除的前镜像、活跃锚点/建议仍可精确恢复。`mark.context` 只含目标块的已见区间；分配高水位使用骨架长度。
- 门禁增加 `toSorted` / `toSpliced` / `toReversed`，包括点号、括号及方法别名，并保留注释、文案和普通自定义对象的反例。
- ES2019 降级缓存同时核对 source map 原始源、编译器/配置、输出大小和 mtime。干净输出会转译；未变化输出不重新转译或写文件；单文件修改只重做该文件。构建脚本中的摘要用于开发期缓存，不进入 SDK 编辑路径。

同一 Apple M5 / Node 24 环境，固定种子实测：

| 回归负载 | 结果 | 断言 |
| --- | --- | --- |
| 单块 5,000 次随机中段插删 + 200 条 Peritext 标记，种子 `0x15f00d`，含普通字符串参考结果及缓存检查 | 69.07ms，5,930 个 Run | <250ms，文字/标记正确 |
| 删除 50KiB 普通正文后确认压缩，保留同段 Agent 删除前镜像 | 快照 51,763 → 830 字节；二进制及解码快照均不含原正文子串 | 离线插入与 `revertAgentRun` 精确无损 |
| 5 副本、10,024-op 原 Fuzz | 682.22ms | <2s，字节/语义一致，无环无悬空 |
| 原 10,100 次连续/中段输入 | 10.64ms，0.001054ms/op | <0.1ms/op |
| 一文件变更 / 无文件变更的 `pnpm build:packages` | 3.406s / 1.051s；降级计数 1 改变+824 跳过 / 0 改变+825 跳过 | clean/单改/不变三态产物 ES2019 正确 |

Phase 1.5 最终源检查：

| 检查 | 结果 |
| --- | --- |
| `pnpm build:packages` | 通过；增量跳过及 ES2019 产物均验证 |
| `pnpm check:boundaries` / `pnpm check:compat` | 通过，浏览器源码与产物零违规 |
| Playground / tools `tsc --noEmit` | 均通过 |
| 五份 core Phase 1 测试 | 59/59 通过 |
| 根目录 compat / boundaries 测试 | 69/69 通过 |
| `git diff --check` / 本文相对链接 | 通过 |

前述基线运行时与精确旧浏览器版本的验证限制继续保留；本轮没有重跑历史的四包完整回归或旧版浏览器实机验收。

## 复现

```bash
pnpm build:packages
pnpm check:boundaries
pnpm check:compat
npx tsc --noEmit -p apps/playground/tsconfig.json
npx tsc --noEmit -p tsconfig.tools.json
pnpm --filter @doffi/core exec vitest run \
  tests/kernel-crdt-fuzz.test.ts tests/kernel-suggestion-overlay.test.ts \
  tests/chunk-package.test.ts tests/sync-transport-e2e.test.ts tests/kernel-worker.test.ts
npx vitest run tests/compat-gate.test.ts tests/boundaries.test.ts
git diff --check
```

相关 V1 回归：`pnpm exec vitest run packages/core/tests packages/office/tests packages/render/tests packages/editor/tests`。浏览器兼容回归：

```bash
pnpm --filter @doffi/playground build
DOFFI_BROWSER_CHANNEL=chrome node scripts/playwright.mjs test \
  tests/browser/pagination.spec.ts tests/browser/workspace.spec.ts \
  --project=chromium \
  --grep 'Phase 1 simple review gutters|Word preview exposes find|native paragraph dialog shows'
```

仅在当前功能分支本地提交；未推送、未操作 main、未发布 npm 包。
