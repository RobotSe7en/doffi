# v3 Sub-Phase 5.1：Node 无状态文档库

> 2026-12-05 集成验收：最终代码 `2d3b640b` 的门禁、定向测试、独占基准及实机边界统一见 [Wave B 总验收](v3-wave-b-acceptance.md)；以下保留各线局部记录。真实 Word 目录变体 1,033.7ms 未达原 <1s 目标，按用户最新指示不再作为阻断，原始失败标志与退出码均保留。

日期：2026-12-04（Asia/Shanghai）。独立分支 `feat/v3-node-51`，共享起点 `6daa42b`。本文件记录本线实现、局部验证及主代理在集成源 `59ddce21a031030b52b9eb0abb39a0cbedaa950a` 上的 Node 专项实测；Node 定向测试与独占基准已通过。**Wave B 整体尚未签收：最终 Word 基准暴露的取消竞态仍在修复。** 未 push，未修改 main、V1 冻结路径、依赖、锁文件或两项历史基线测试。

## API 与边界

`@doffi/node` 保留 `createDocumentConverter`、`serveConversionProtocol` 和既有零参数字节协议。新增 `importOfficeToChunkedPackage` / `exportChunkedPackageToOffice`、`readDocumentOutline` / `readSemanticChunk` / `buildOpsFromAgentPatch`、`mergeOpLogs` / `compactChunkSnapshot`、`renderToPdfPng`，以及显式有界包交换 envelope。所有运行时实现位于 `packages/node/src/v3/`；没有队列、鉴权、租户态、数据库、LLM、房间连接或网络服务。

三格式导入使用已有第一方原生 Codec；自动识别只读有界 ZIP 中央目录和 Content Types，支持重命名根 part。解压／XML／资源的完整校验仍归原生 Codec。导出默认不回读；仅 `verifyReopen:true` 显式执行原生回读。`documentId` 和 CAS 摘要均不构成访问授权。

大纲仅读 manifest 与共享样式，既不创建 Kernel／Session，也不读取正文块或资源。语义读取支持块、Word 节点／章节、Slide 范围、单元格窗口，返回现存节点身份与精确 ItemId 文本 run。默认最多 32 块，显式可提高到 256；坐标窗口默认硬限 25,000 格。**用户在本任务决定：Word 物理页选择缺少精确、同 documentId／versionVector 的已测映射时明确抛 DocumentError；不扫描前置正文或返回估算。** 可选映射是调用期测量结果，不是新增强制宿主持久化索引。

Agent Patch 在 DetachedStore 中调用同一三格式 Session 命令，原宿主 store 的写能力不被调用。完整 Patch 失败后不会暴露中间写入。结构、节点／坐标、样式、格式、公式语法与引用均由第一方规则和 Session 校验；返回 `OpEnvelope[]`、`encodeOpLogFrame` 和 `encodeSyncFrame` 结果。建议模式为 `sug:<agentRunId>`；主干 Agent 写入要求显式 `allowDirectCommit:true`，保留 run 归因与补偿撤回能力。没有编码后丢弃的二进制预检帧。

合并支持 Word／PPT 的文本、树与属性快照及 XLSX Tile。乱序和重复帧归并，冲突重用同一操作身份明确拒绝；向量保留空洞。Tile 合并同时返回更新后的字串／样式池及公式目录，调用者不能只保存 Tile 而丢弃共享池。压缩只折入宿主确认向量覆盖的增量，保留永久文本骨架、未确认尾部及 Tile 的非 cell／覆层增量；每块仅由 `commitChunkSnapshot` 计算一次摘要。宿主提交能力必须原子保留快照没有表示的并发尾部；Node 会核验并补回已捕获但提交后缺少的尾部，不能替代宿主并发提交契约。

## 全量渲染与 CLI

Word 直接调用 Step 0 `mountWordV3`／`renderWordV3Print`，不走原生导出再重导入。XLSX／PPT 将当前 v3 源组装成完整 HTML 投影，再调用同一隔离 Chromium 打印入口，保留工作表打印设置、主题、对象、图表、批注与字体规则。XLSX 仅在当前文本匹配且坐标没有编辑 stamp 时使用原生 `richTextCells` run；编辑后打印当前 cell 源。原生数据条／图标集按实际打印坐标调用当前 Session 的 `readVisualRules`，通过 `paintWorkbookV3Visuals` 复用第一方 Canvas 绘制和主题／tint 解析；重复打印标题去重读取、逐实例绘制，不冻结导入期阈值，不复制图标算法。PDF 先完成 `preparePrint` 再添加图层；Canvas backing 与输出纸张像素共用总预算。缺少新桥接时明确失败。

每次调用独占 Browser／BrowserContext，路由仅允许本次授权字体和内部离线文档；其余请求拒绝。超时、取消、输入／纸张像素／PNG 像素／输出字节预算均显式执行；正常、失败、并发取消均在 finally 关闭上下文与 Browser。源读取累计 manifest／样式／去重 chunk／媒体 range／字体字节；媒体指针在调用宿主 `readRange` 前准入，两格式组装也先计入累计媒体预算，返回长度不符明确失败。PNG 可指定单页或返回全部页数组。完整源组装和输出存在显式预算，超限失败，不改用视口裁剪。全量源准入的摘要与压缩提交摘要是边界工作；只读切片／大纲热路径摘要必须为 0。

CLI 新增 `outline`、`chunk`、`import`、`export`、`compact`、`render`，仅处理有界 stdin/stdout 或显式文件。包交换使用 `doffi-chunked-envelope` v1 JSON；这是显式全包交换格式，正常 JS API 继续消费懒加载 store。CLI 处理 SIGTERM／SIGINT 并将取消传入渲染器；没有常驻服务或监听端口。

## 局部验证

- Node 源码包 TypeScript 构建、`tsconfig.tools.json`、边界、兼容性及 `git diff --check` 通过。
- 三格式 Codec／Agent／永久身份／压缩／CLI 29 项、当前源完整组装 17 项、动态数据条／图标集投影 2 项，共 5 文件 48 项使用主代理正式 `build:packages` 生成的 core／office dist 复跑通过，0 失败／0 跳过。最初基线的 3 项共享依赖失败日志保留；本次正式产物已验证只读 Agent 载入和 Tile compact 后重算修复。日志：`.cache/v3-node/nonbrowser-formal-dist.log`（4.44 秒）。
- 组装回归包括 11 份原生 XLSX 夹具、公式、PPT 母版／图表／批注、轴尺寸修改保留原格式，以及未编辑富文本与编辑后当前 cell 源。新原生规则用例断言动态 min/max／百分比阈值、编辑后重新求值、重复坐标去重、真实 `assetDigest=0`／源写入 0、取消和坐标预算。
- 真实 Chromium 渲染及 CLI 共 2 文件 12 项通过、0 失败／0 跳过：三格式 PDF／PNG、Word 3 个物理页与实际 PDF 页数、全页 PNG、取消／并发隔离、超时／预算、已打开 Context 的挂起字体读取清理、一次性 CLI 退出；XLSX 基础条件格式与新原生数据条／图标集均以 PNG 解码后的真实颜色像素断言，原生规则 PDF 还断言存在 Canvas 的 Image XObject。日志：`.cache/v3-node/render-latest-visual.log`（14.39 秒）。
- 浏览器测试使用主代理正式构建的 `packages/render/dist/browser-script.js`，SHA-256 为 `0c42445de58ef771042bf87433cfe83cfc90fbde6dcfb5477b743c3e14425df2`，复制到本 worktree 的忽略 dist；首次新图层验证后，最终预算修复又以正常默认 Vitest、正式 core／office dist（无 alias）将 12 项完整重跑通过，耗时 11.75 秒，日志 `.cache/v3-node/render-final-input-budget.log`。首轮 XLSX 缺主题类的失败日志保留。
- 额外 4 项回归验证 XLSX／PPTX 超大媒体指针在宿主 range 读取前拒绝、截断 range 拒绝，Chromium 尚未打开。最终非浏览器 6 文件 52 项通过，日志 `.cache/v3-node/nonbrowser-final-input-budget.log`。
- 以上共 64 项开发期局部测试；其后增加两项轴 reset／隐藏列测量宽度回归，主代理集成验证见下文。
- 本线开发期间没有占用主代理的完整压力基准时段；Node 独占基准现已由主代理完成。未运行远程 CI，历史 `compact-history.test.ts` 与 `workbook-display-locale.test.ts` 各一项失败保留，不声称全库全绿。

局部原始日志位于本 worktree `.cache/v3-node/`，最终原始 JSON 由主代理收集到 `docs/evidence/v3-wave-b/`。

## 主代理集成专项验证

集成源 `59ddce2` 的正式定向 Node 测试为 **9 文件、67 项通过，0 失败、0 跳过、0 todo**。原始结果为主工作区 `.cache/v3-wave-b/tests-node.json`，日志为 `.cache/v3-wave-b/tests-node.log`。显式文件清单为 `v3-assembly.test.ts`、`v3-cli-render.test.ts`、`v3-cli.test.ts`、`v3-codec-agent.test.ts`、`v3-compaction.test.ts`、`v3-render-input.test.ts`、`v3-render.test.ts`、`v3-visual-rules.test.ts`、`v3-word-pagination.test.ts`，均位于 `packages/node/tests/`。

其中主代理新增的跨线用例对两份原生来源直接比较 `VirtualizedWordCanvas` 与 `renderToPdfPng`：

| 原生来源 | Canvas 总页数 | Node PDF 页数 | 每页全部片段身份／边界／几何 |
| --- | ---: | ---: | --- |
| 复杂 TOC／跨页表格／注释源 `complex-native-toc-table-notes` | 10 | 10 | 完全相等 |
| 中文字体源 `native-chinese-fonts` | 1 | 1 | 完全相等 |

两份源的 Node report 页数也分别为 10／1；原始逐页片段位于 `.cache/v3-wave-b/node-browser-pagination.json`。此结果包括所有页和片段，未以只比较首页或总页数代替边界一致性。

## 独占基准

主代理按任务单顺序独占运行 `node scripts/phase5-1-node-benchmark.mjs`，已退出 0。脚本默认只写 stdout 和 `.cache/phase5-1-node/`，不会改本文件；仅显式 `DOFFI_UPDATE_ACCEPTANCE=1` 更新下方标记区。本次由授权文档补录记录结果；没有重新执行基准。100 块 Word、200 页 PPT、**实际填充 500,000×20 数值** XLSX 大纲均硬断言 `<10ms`、`readChunk=0`、真实 `assetDigest=0`；另执行三格式 import→切片→双模式 Patch→merge／compact→原生 export／reopen→实际 PDF 闭环，并核对真实 PDF 页数与报告。

<!-- phase5-1-node-metrics:start -->

实测来源：集成源 `59ddce2`；2026-12-04 22:13:05（Asia/Shanghai）；Node `v24.16.0`；Apple M5。原始 JSON：主工作区 `.cache/phase5-1-node/node.json`，`passed:true`；主代理将统一归档至 `docs/evidence/v3-wave-b/`。

| 大纲负载 | 实测耗时 | 阈值 | readChunk | assetDigest | 结果 |
| --- | ---: | ---: | ---: | ---: | --- |
| DOCX：100 个正文块 | 3.135750 ms | <10 ms | 0 | 0 | 通过 |
| PPTX：200 页／200 块 | 1.996833 ms | <10 ms | 0 | 0 | 通过 |
| XLSX：500,000×20，实际 10,000,000 格／1,954 Tiles | 6.193792 ms | <10 ms | 0 | 0 | 通过 |

三格式原生夹具的完整闭环均通过建议／直提归因、幂等合并、确认向量压缩（每块恰好一次摘要）、显式原生回读、实际 PDF 页数与资源清理硬断言：

| 格式 | 闭环总耗时 | 原生导出字节 | PDF 字节 | PDF 页数 |
| --- | ---: | ---: | ---: | ---: |
| DOCX | 784.432875 ms | 5,888 | 80,415 | 1 |
| XLSX | 616.776000 ms | 4,538 | 44,623 | 1 |
| PPTX | 733.312125 ms | 6,197 | 56,880 | 1 |

每次均为 `browser-open → context-open → context-close → browser-close`，无生命周期缺项。闭环总耗时仅作实测记录，没有为其添加未声明的速度门槛；这三个一页原生夹具的输出不冒充上述大规模负载的全量 PDF 渲染。

<!-- phase5-1-node-metrics:end -->

## 验证边界

本线实际浏览器是本机 Chromium，不冒充 Chrome 109、Firefox 115.40 ESR、原生 Word／Excel／PowerPoint／WPS 或 OS 输入法实机验证。跨线分页证据仅覆盖上述两份原生来源，不能外推为所有 DOCX 排版均已完成。当前结论为 **Node Sub-Phase 5.1 专项通过**，不代表 §7.2、全库或 Wave B 整体验收通过；Word 最终取消竞态仍在修复。V1 仍完整保留，切净属于 Wave C。
