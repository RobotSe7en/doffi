# v3 Sub-Phase 2.1：Word 分块模型、原生 Codec 与会话验收

2026-12-03，基于 `feat/docx-perf-ux@53c7d9a`。对应[统一架构第 4 节](v3-unified-architecture.md)的数据与会话子阶段。V1 仍为现有编辑器的运行路径；本次不接线 render/editor，不声明 Sub-Phase 2.2～2.4 或整个 Phase 2 完成。

## 交付与契约

- [word-v3](../packages/core/src/word-v3/index.ts) 提供 `createWordChunkPlan`、`projectWordChunk`、`assembleWordPackage`、`WordKernelSession` / `createWordKernelSession` 和 Word 视图/存储类型。
- [DOCX 分块边界](../packages/office/src/docx-chunk-codec.ts)提供 `importDocxToChunkedPackage` / `exportChunkedPackageToDocx`。原生导入、样式/表格/域/绘图/修订映射、原生残余恢复和报告仍使用既有 `importDocxWithReport`、`exportDocx` 及 `restoreDocxNative`。
- Phase 1 的 CRDT 操作、内核和 Worker 协议不改动。版本 2 styles 增加可选、带格式标识的 `word` 语义区；Word 入口用独立严格 Schema 校验，避免把整个 V1 Word Schema 装入通用 Worker。
- `WordPackageStore` 在原有 `ChunkStore & AssetStreamProvider` 上补充 `writeManifest`、`readStyles`、`writeStyles`。内存适配器已实现；宿主需提供同等能力。已有 ChunkStore/包仍可照原契约使用。
- V1 `openDocument`、`DocumentSession`、`importDocx` / `exportDocx` 及 PPTX/XLSX 入口不改算法。V1 修订模块只增加既有纯函数 `nativeReview` 的模块导出，供分块导出复用。

## 分块表示与原生保真

正文按节切块，默认每块最多 64 个顶层块，可配置。超过行阈值的单表独占一个块，记录 `tableRows: { tableId, from, to, total }`；本阶段保存完整表格与行区间，行内容虚拟化属于 2.2。页眉、页脚、脚注、尾注、批注和文本框 story 独立存储。共享区保存样式继承、编号、每块编号起算状态、节设置、字体角色、目录和节点/修订/批注索引。

每块使用原有四通道：Movable Tree 保留结构/稳定节点身份，LWW Map 保存逐属性语义，FugueText 保存 UTF-16 文本，Peritext 保存字符格式。段落用两枚 U+001E 永久哨兵界定，空段落也有稳定范围；嵌入对象用 U+FFFC 和永久 ItemId 关联描述。原始行内节点路径、样式类和非文本对象保留；重复格式用块内 profile 复用，连续相同 Peritext 标记在导入时合并。未改动格式不再生成冗余包裹 span。

分块包不保存另一份整篇正文 HTML。原生 XML 片段、OPC 依赖和媒体按原有摘要去重写入 CAS。导出复用已校验索引顺序读取当前快照与尾部 OpLog，只读取最新内容/共享语义实际引用的 CAS 字节，再在原生边界拼装 HTML/元数据并交给原有导出器。调用方的导入/导出资源限额继续传入 V1 边界。

跨块合段使用前向 `continuationNext` / `continuationOf` 连接，保留两侧原有文本流及 ItemId；迟到的离线编辑不会落入被丢弃的副本。`projectWordChunk` 仍只处理传入块；`readParagraph` 是显式的完整逻辑段落读取，编辑命令据其片段拆为局部 Op，原生导出才拼为一个段落。单枚 `ItemRangeAnchor` 仍只属于一个 chunk；跨块原生批注拆为同一 thread 的多个永久锚点，导出时合回 text-set。`getAnnotations()` 返回已加载 thread 的投影，正文全部删除时明确 `needs_reanchor`。批注 body story 可按其 `original.bodyNodeId` 和节点索引另行加载，冷开不预取批注正文。

## 会话行为

`open()` 读取 manifest、styles、首块和所选节引用的页眉/页脚，不请求其他正文块或媒体。`ensureChunksLoaded` 去重加载快照与 OpLog；`readOutline()` 直接返回缓存目录。跨 Worker 的投影逐块请求，遵守原有消息预算。内容操作自动写入尾部 OpLog；`flush()` 是共享目录/索引与分块快照的显式保存边界。原生导出直接读取尾部 OpLog，未 flush 的正文及新图片也可导出。

文本、清除/设置字符格式及四字体角色、拆段/合段、标题 1～6、段落属性、已有编号、表格增删行列/合并拆分/尺寸、CAS 图片、分页符、域、修订审阅和永久批注均生成 Phase 1 Op。缺失的 Heading 样式在首次使用时增量定义，未采纳的 Agent 样式定义保留在建议分支。图片尺寸由 PNG/JPEG/WebP 字节头推导，也可由宿主显式指定；不依赖 DOM 解码。表格结构修订在受影响表格上复用既有 `DocumentEdit` 和 `removeWordRows` / `removeWordCells` / `rejectWordGridInsertion`，沿用纵向合并迁移和行尾省略语义；不打开整本 V1 模型或读取媒体字节。

Undo/Redo 只记录触及的属性前值、树关系、插入 ItemSpan、删除归属等补偿数据，不保存整篇树快照。Agent 默认建议覆层；多 Op 的 Word 命令作为一个可审阅组。采纳产生的文本身份转换作为 Word 语义别名保存，按胜出的内核决策投影，不改变通用 CRDT 对 map 值的不透明约定。授权 direct_commit 通过宿主提供的 `allowDirectCommit` 开启，撤回复用内核的选择性补偿。

可选 SyncTransport 同步 OpLog 与 Presence。冷块收到的操作先持久化，加载时合并；断线本地编辑重连后补发。没有传输时为纯本地模式。正式授权、CAS 跨客户端可用性、网络服务和 Agent 执行由宿主提供。

## 量化结果

环境：Apple M5 / arm64，Node.js 24.16.0，pnpm 10.28.2。命令：

```bash
node scripts/phase2-1-word-benchmark.mjs
# 可选的宿主授权原件，不提交外部大文件：
DOFFI_STRESS_DOCX=/absolute/path/stress-600p.docx node scripts/phase2-1-word-benchmark.mjs
```

本次没有提供 `DOFFI_STRESS_DOCX`。使用可复现的 2,000 个显式分页块、220 条原生修订，经 V1 导出为 DOCX 后重新走分块导入。100 个 chunk 是真实分块存储；页数为分页块模拟规模，没有据此宣称浏览器或 Word 实机分页验收。

| 检查 | 实测 | 门槛 |
| --- | --- | --- |
| 100-chunk 冷开 | 67.940 ms；仅 `s0.c0`，已加载 1 块，媒体读取 0 | <150 ms；仅首块 |
| 120 步文本/格式/段落/表格编辑 | 均摊 2.568 ms/步 | <5 ms/步 |
| 连续 25 步 Undo / 25 步 Redo | 均摊 2.547 / 2.519 ms/步 | <5 ms/步 |
| 本地文本/格式/表格/Undo/Redo 热路径 | 自动测试 spy：`assetDigest` 调用 0 | 0 |
| 220 条修订批量审阅 | 417.473 ms；导出重开后剩余修订 0 | 正确生效、按影响块处理 |
| 原生分块导入 / 导出 / 重开 | 4,385.869 / 2,716.426 / 681.553 ms | 边界基准记录 |

417.473 ms 是本次模拟负载的完整修订批量结果，没有把它标为 Phase 0 原件 350 ms 门槛通过。缓存测试另覆盖显式按需读取、LRU 淘汰和 revoke；原有 Phase 1 的 128MiB/200MiB 媒体预算回归保持。

## 测试与门禁

[会话测试](../packages/core/tests/word-v3-session.test.ts)覆盖 100 块冷开、幂等加载、UTF-16/代理对、四字体角色、拆合段、标题目录、表格全部命令、25 步补偿 Undo/Redo、0 次热路径摘要、CAS/LRU、永久批注、真实序列化与 Transferable 的 Worker RPC、人类+双 Agent、冷块协作、离线重连、复合建议采纳和跨块合段后的迟到编辑。

[原生往返测试](../packages/office/tests/docx-chunk-roundtrip.test.ts)覆盖九份既有 DOCX、多节/页眉页脚、字体角色、合并表格及行区间、gridBefore/After、tblPrEx、编号、批注、插删/格式/行/单元格修订、图片、TOC/跨节域/书签、兼容 nativeContent、局部修改与撤销后导出重开。未修改结果与相同 V1 原生导出重开对照，避免把既有原生规范化（如表后必要空段落）误报为分块回归。

| 验收命令 | 最终结果 |
| --- | --- |
| `pnpm build:packages` | 通过；ES2019 产物与 classic Worker 构建 |
| `pnpm check:boundaries` / `pnpm check:compat` | 通过；零违规 |
| Playground / tools `tsc --noEmit` | 通过 |
| 指定 core 六份测试 | 68/68 通过；独立运行 |
| 指定 office 六份测试 | 149/149 通过 |
| 根目录 compat / boundaries 两份测试 | 69/69 通过 |
| core / office / render / editor 全量 | 329 份文件：3,691 项通过，仅下列 2 项既有失败；零新增失败 |
| `git diff --check` / 文档链接 | 通过；两份文档本地链接零缺失 |

首次同时运行类型检查、门禁与测试时，既有 Fuzz 的 2 秒性能断言因并行负载超时（2,700.62 ms）；独立重跑指定 core 六份测试全部通过。性能基准采用独立进程顺序运行，不放宽阈值。

全量命令为 `npx vitest run packages/core/tests packages/office/tests packages/render/tests packages/editor/tests`。本次新增会话 9 项、原生往返 25 项，均通过。

已知基线失败单列，不修改其预期：

1. `packages/core/tests/compact-history.test.ts`：parking 用例预期 `releaseTree` 调用 1 次，实际 0 次。
2. `packages/core/tests/workbook-display-locale.test.ts`：Node 24 ICU 的 de-CH 分组引号差异（`'` 与 `’`）。

本次保留 ES2019 / Firefox 115 ESR / Chrome 109 / LAN HTTP 静态门禁，未新增旧浏览器实机测试，也未把数据层 Worker RPC 测试当成 2.2 的画布/IME/打印验收。宿主部署、真实网络和 Agent 运行时均不在本子阶段内。
