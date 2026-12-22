# Presentation v3 Sub-Phase 4.1 验收记录

日期：2026-12-04。基点：`feat/docx-perf-ux@714b72a` → 共享契约 `cdd144b`。Worker 3 使用独立 worktree 和 `feat/v3-presentation` 分支。下文保留独立 worktree 检查口径，末节记录主代理合入源的200页独占实测；工程总门禁与基线失败见最终整体验收。

## 实现与隔离边界

新增运行时代码位于 [presentation-v3](../../packages/core/src/presentation-v3/index.ts)、[PPTX chunk codec](../../packages/office/src/pptx-chunk-codec.ts) 和 [PPTX v3 容器适配](../../packages/office/src/pptx-v3/media-codec.ts)。未修改 V1 算法、三个包共享入口、Playground 或统一架构文档。

- 每张幻灯片为独立 `slide.<id>` chunk，拥有单独快照、OpLog、加载和同步边界。主题、母版、版式、备注母版、字体角色与轻量页索引放在 `tokens.presentation` / `themeCss`。
- 对象树使用 Phase 1 MovableTree，变换属性逐项 LWW；顺序键只使用 ASCII 33–126，永不以 `!` 结尾。文本框、单元格、备注和原有批注正文保留源结构，以永久边界连接 Fugue/Peritext；偏移均为 UTF-16。
- 默认只读 manifest、styles 和首页；冷页原始快照字节直接交给 `KernelClient.loadChunk()`。会话不做 snapshot decode → encode → decode。媒体仅存 CAS 指针；格式校验在 `putAsset` 之前完成，LRU 默认 128 MiB、接受的缓存上限 150 MiB；支持 `readRange` / `resolvePlayableUrl`。
- 新增／删除／复制／重排页面，对象增删、移动、缩放、旋转、层级、组合／解组，文字与四字体角色格式，表格行列／合拆／尺寸／内容，图表常量和备注编辑，经同一操作与补偿历史边界提交。复制页重新分配节点、图表和数据集身份，保留数据字面字符串。
- 协作默认 `suggestion_overlay`；多操作命令的 hunk 按组原子采纳／拒绝，保留新文本身份别名。`direct_commit` 需要宿主授权并支持 `revertAgentRun`。握手只交换 version vector，并按缺失区间补发，内存重发窗口为 1,024 条、每帧最多 256 条；冷页操作持久化但不强制加载。冷页重排和删除更新轻量导航 LWW 索引。Presence 与传输全部由宿主注入，无网络服务、房态或 Agent Runtime。
- 原生 OOXML 基础映射继续调用已有 `importPptx` / `exportPptx`。关系无关的残余 XML 在导入时进 CAS，输出时按当前对象／页面身份回放；动画目标按当前 native ID 重写。覆盖 transition、animation、theme defaults/formats、tags、table styles、handout master/theme 与原生 EMF。媒体容器扩展只拆装带 poster 的 embedded audio/video 关系，图片、形状、文字等继续交给既有映射器。输出默认复用一份当前源导出模型；仅显式 `verifyReopen: true` 执行兼容模式的原生重开校验，独立往返测试始终保留重开验证。

## 定向单测与原生往返

Worker 3 本地最终定向结果：**2 文件、58 项通过**。测试入口：

- [核心会话测试](../../packages/core/tests/presentation-v3-session.test.ts)：17 项，覆盖原字节冷加载、0 热路径 SHA、UTF-16、补偿 Undo/Redo、页操作、100 次密集分数索引、非法图拒绝 CAS、永久批注、冷页差量／导航、双模式协作、完整命令 hunk 原子采纳、并发变换属性、表格／图表／备注、Worker RPC Transferable、非法远端新页整批拒绝与销毁。
- [原生 chunk 往返测试](../../packages/office/tests/pptx-chunk-roundtrip.test.ts)：32 个既有独立来源／生产者 fixture，另 9 项检查当前编辑源输出、残余 CAS 回放、WAV poster + CAS 原生往返、四字体 DrawingML XML 与 v3 重开、永久 UTF-16 批注、不同 Latin 角色显式拒绝、表格／图表／备注复制、table style/tags、theme format/handout 回放。

共享入口受锁期间，worktree 使用未提交的临时测试导出 shim 和编译产物导出连接新 API；未修改共享源码入口。主代理统一接线后应使用常规 Vitest 命令重新运行上述两个文件。

## 构建检查

`tsc --build packages/core/tsconfig.json` 和 `tsc --build packages/office/tsconfig.json` 通过。此处没有宣称已执行主代理要求的完整 `pnpm build:packages`。

## 架构边界检查

`node scripts/check-boundaries.mjs` 通过。

## 兼容检查

`node scripts/check-compat.mjs` 通过。新增代码未依赖禁止的 API／CSS；这里没有将静态检查扩大为 Chrome 109 或 Firefox 115 ESR 的实机验收。

## 工具类型检查

worktree 的完整 `tsconfig.tools.json` 检查在默认约 4 GiB Node heap 触顶退出 134。未修改检查配置或断言；主代理将在串行工程总门禁中核验。该编译器内存不作为 SDK 运行期内存数据。

## 200 页独立基准

[基准脚本](../../scripts/phase4-1-presentation-benchmark.mjs) 由主代理在合入源独占运行：

```bash
DOFFI_PRESENTATION_V3_REPORT=docs/evidence/v3-phase4-1/metrics.json \
  node scripts/phase4-1-presentation-benchmark.mjs
```

负载实际生成有效的 4096 × 2304 PNG，200 页／200 个高清媒体指针共用一个 CAS 资源。资源创建、快照准备和运行包加载位于计时之外。脚本给真实 `assetDigest` 实现插入 spy，在准备后清零；记录实际 `readChunk` / `readRange`，不使用代理计数或硬编码 0。执行模式为 `KernelClient inlineFallback`，Worker RPC Transferable 另由上述集成测试覆盖，不冒充真实 Worker 线程性能。

| 指标 | 硬门槛 | 最终源实测 |
| --- | ---: | --- |
| 冷开：首页且 0 媒体读取 | <150 ms | 4.183 ms |
| 冷切到第 150 页（index 149） | <30 ms | 0.348 ms |
| 移动／文字编辑／Undo／Redo 均摊 | 各 <2 ms | 0.187 / 0.135 / 0.148 / 0.143 ms |
| 热路径 `assetDigest` | 0 | 0 |
| 冷开／热路径媒体读取 | 0 | 0 |
| dispose 后加载页／缓存字节 | 0 / 0 | 0 / 0 |

JSON 保留全部原始样本、环境、源文件 SHA-256、高清资源 SHA-256 和未放宽的阈值。本次运行于 2026-12-04 16:46:19 +08:00，Node v24.16.0 / Apple M5，全部基准硬断言通过；[原始JSON](../evidence/v3-phase4-1/metrics.json)包含100次各类操作原始样本。SHA监控延伸至dispose后仍为0，首次仅加载slide.0，第150页使用零基149。计时从已准备内存包的session.open起，不含原生导入、磁盘I/O、渲染和媒体解码。

## 原生可表达性与验收保留

DrawingML 只有一个 Latin 字体槽。v3 内可保存独立 ASCII/HANSI 角色，但两者不同的原生导出明确 `UnsupportedFeature`，不会静默丢失 HANSI。四字体成功往返使用 ASCII = HANSI，另保留不同的东亚与复杂文字字体。

解组复用第一方矩阵组合；需要剪切或奇异矩阵的组保留原组并明确拒绝。新的媒体容器适配不执行音视频解码；自动往返已验证实际 PCM WAV 字节和 poster/关系，未宣称 PowerPoint/WPS 的实际播放验收。EMF 回放沿用既有受限完整帧 DIB 支持，额外图形仍受既有导入契约约束。

当前这些检查不等同于视频播放器、PPT v3 渲染器／缩略图 UI、实际 PowerPoint/WPS 或后续蓝绿切净阶段完成。

<!-- integrated-engineering -->
## 最终集成工程检查

最终运行时代码 `af42e2f`：包构建、边界、ES2019／旧浏览器静态兼容、工具类型（Node编译器heap 8GiB）和Playground构建通过。完整测试 406 文件、4,451 通过、2项起点已有失败、零跳过；新增功能无失败。4项独立packed消费全部实际执行通过。完整命令、两个基线失败、各线commit、公共入口与三线原始证据见[三线本地验收](v3-parallel-acceptance.md)。整体测试退出1，未宣称全库全绿。


## Wave A.5 审计修复（2026-12-04）

生产 `exportChunkedPackageToPptx()` 复用一份 openDocument 模型及 fragments 供原生导出、残余回放和媒体装配；默认不再 detach→importPptx→openDocument 整包重开。可选 `verifyReopen` 默认 false，显式开启才执行原校验。带图像的回归 spy 严格断言默认只 open 一次、0 次 importPptx，显式校验增加的媒体摘要调用单独验证；41 项原有 native chunk 往返重开继续通过。无剥离音视频的导入直接提交原始快照，回归确认不再逐页构造内核。

`SlideTransaction.remove()` 读取并更新事务内 register 缓存；初值存在／不存在的 set→remove、remove→set 均精确核对多轮 Undo/Redo。投影复用同一个 SlideTextIndex，按 parent 建索引替代每节点扫描全树；有 tail 的冷开仅 cache 一次，并验证尾部编辑结果。flush 使用会话 clock，存储边界验证仍保留；branch/run 新增 chunk 时才置 collaboration 脏标记和写共享元数据，不再每次 persist 双次 stringify。

最终 Core 定向 7 文件／62 项、Office 定向 3 文件／70 项通过，PPTX chunk 往返为 43 项（原有 41 项加 2 项回归）。200 页高清媒体指针串行重测、工程门禁及原始 JSON 见 [Wave A.5 集成记录](v3-parallel-acceptance.md#wave-a5-审计修复验收2026-12-04)。未扩大 PowerPoint/WPS、播放 UI 或 V1 切净的验收声明。
