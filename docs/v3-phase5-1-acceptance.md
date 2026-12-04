# v3 Sub-Phase 5.1：Node 无状态文档库

日期：2026-12-04（Asia/Shanghai）。独立分支 `feat/v3-node-51`，共享起点 `6daa42b`。本文件记录本线实现与局部验证；Wave B 最终源的独占基准、公共入口接线与复杂 Word Node／Browser 对照由主代理统一运行后补充。未 push，未修改 main、V1 冻结路径、依赖、锁文件或两项历史基线测试。

## API 与边界

`@doffi/node` 保留 `createDocumentConverter`、`serveConversionProtocol` 和既有零参数字节协议。新增 `importOfficeToChunkedPackage` / `exportChunkedPackageToOffice`、`readDocumentOutline` / `readSemanticChunk` / `buildOpsFromAgentPatch`、`mergeOpLogs` / `compactChunkSnapshot`、`renderToPdfPng`，以及显式有界包交换 envelope。所有运行时实现位于 `packages/node/src/v3/`；没有队列、鉴权、租户态、数据库、LLM、房间连接或网络服务。

三格式导入使用已有第一方原生 Codec；自动识别只读有界 ZIP 中央目录和 Content Types，支持重命名根 part。解压／XML／资源的完整校验仍归原生 Codec。导出默认不回读；仅 `verifyReopen:true` 显式执行原生回读。`documentId` 和 CAS 摘要均不构成访问授权。

大纲仅读 manifest 与共享样式，既不创建 Kernel／Session，也不读取正文块或资源。语义读取支持块、Word 节点／章节、Slide 范围、单元格窗口，返回现存节点身份与精确 ItemId 文本 run。默认最多 32 块，显式可提高到 256；坐标窗口默认硬限 25,000 格。**用户在本任务决定：Word 物理页选择缺少精确、同 documentId／versionVector 的已测映射时明确抛 DocumentError；不扫描前置正文或返回估算。** 可选映射是调用期测量结果，不是新增强制宿主持久化索引。

Agent Patch 在 DetachedStore 中调用同一三格式 Session 命令，原宿主 store 的写能力不被调用。完整 Patch 失败后不会暴露中间写入。结构、节点／坐标、样式、格式、公式语法与引用均由第一方规则和 Session 校验；返回 `OpEnvelope[]`、`encodeOpLogFrame` 和 `encodeSyncFrame` 结果。建议模式为 `sug:<agentRunId>`；主干 Agent 写入要求显式 `allowDirectCommit:true`，保留 run 归因与补偿撤回能力。没有编码后丢弃的二进制预检帧。

合并支持 Word／PPT 的文本、树与属性快照及 XLSX Tile。乱序和重复帧归并，冲突重用同一操作身份明确拒绝；向量保留空洞。Tile 合并同时返回更新后的字串／样式池及公式目录，调用者不能只保存 Tile 而丢弃共享池。压缩只折入宿主确认向量覆盖的增量，保留永久文本骨架、未确认尾部及 Tile 的非 cell／覆层增量；每块仅由 `commitChunkSnapshot` 计算一次摘要。宿主提交能力必须原子保留快照没有表示的并发尾部；Node 会核验并补回已捕获但提交后缺少的尾部，不能替代宿主并发提交契约。

## 全量渲染与 CLI

Word 直接调用 Step 0 `mountWordV3`／`renderWordV3Print`，不走原生导出再重导入。XLSX／PPT 将当前 v3 源组装成完整 HTML 投影，再调用同一隔离 Chromium 打印入口，保留工作表打印设置、主题、对象、图表、批注与字体规则。XLSX 仅在当前文本匹配且坐标没有编辑 stamp 时使用原生 `richTextCells` run；编辑后打印当前 cell 源。

每次调用独占 Browser／BrowserContext，路由仅允许本次授权字体和内部离线文档；其余请求拒绝。超时、取消、输入／纸张像素／PNG 像素／输出字节预算均显式执行；正常、失败、并发取消均在 finally 关闭上下文与 Browser。PNG 可指定单页或返回全部页数组。完整源组装和输出存在显式预算，超限失败，不改用视口裁剪。全量源准入的摘要与压缩提交摘要是边界工作；只读切片／大纲热路径摘要必须为 0。

CLI 新增 `outline`、`chunk`、`import`、`export`、`compact`、`render`，仅处理有界 stdin/stdout 或显式文件。包交换使用 `doffi-chunked-envelope` v1 JSON；这是显式全包交换格式，正常 JS API 继续消费懒加载 store。CLI 处理 SIGTERM／SIGINT 并将取消传入渲染器；没有常驻服务或监听端口。

## 局部验证

- 源码包 TypeScript 构建、`tsconfig.tools.json`、边界、兼容性及 `git diff --check` 通过。
- 三格式 Codec／Agent／永久身份／压缩与 CLI 共 3 文件 29 项在主代理共享补丁镜像下通过，0 失败／0 跳过；真实基线 dist 的 3 项失败已准确定位为共享 Office 只读 Agent 载入 flag 和 Tile compact 后公式重算，修复归主代理 Step 2。最终必须使用正式集成 dist 复跑，镜像结果不替代最终门禁。日志：`.cache/v3-node/shared-unit-final.log`。
- 当前源完整组装 17 项通过，包括 11 份原生 XLSX 夹具、公式、PPT 母版／图表／批注、轴尺寸修改保留原格式，以及未编辑富文本与编辑后当前 cell 源。日志：`.cache/v3-node/assembly-tests-final-contracts.log`。
- 真实 Chromium 渲染及 CLI 共 2 文件 11 项通过、0 失败／0 跳过：三格式 PDF／PNG、Word 3 个物理页与实际 PDF 页数、全页 PNG、取消／并发隔离、超时／预算、已打开 Context 的挂起字体读取清理、一次性 CLI 退出；XLSX 条件格式使用 PNG 解码后真实 `#ffc7ce` 填充像素数量断言。首轮 XLSX 缺主题类的失败日志保留，修复后完整文件重跑通过。日志：`.cache/v3-node/render-and-cli-final.log`。
- 以上共 57 项局部测试，不包含仍待主代理新共享契约接线的数据条／图标集打印覆盖。
- 没有运行完整压力基准或远程 CI；此前两项历史基线失败保留，不声称全库全绿。

局部原始日志位于本 worktree `.cache/v3-node/`，最终原始 JSON 由主代理收集到 `docs/evidence/v3-wave-b/`。

## 独占基准

主代理按任务单顺序运行 `node scripts/phase5-1-node-benchmark.mjs`。脚本默认只写 stdout 和 `.cache/phase5-1-node/`，不会改本文件；仅显式 `DOFFI_UPDATE_ACCEPTANCE=1` 更新下方标记区。100 块 Word、200 页 PPT、**实际填充 500,000×20 数值** XLSX 大纲均硬断言 `<10ms`、`readChunk=0`、真实 `assetDigest=0`；另执行三格式 import→切片→双模式 Patch→merge／compact→原生 export／reopen→实际 PDF 闭环，并核对真实 PDF 页数与报告。

<!-- phase5-1-node-metrics:start -->

最终源独占样本待主代理运行后填入；没有使用规划值或局部微样本冒充实测。

<!-- phase5-1-node-metrics:end -->

## 验证边界

本线实际浏览器是本机 Chromium，不冒充 Chrome 109、Firefox 115.40 ESR、原生 Word／Excel／PowerPoint／WPS 或 OS 输入法实机验证。复杂 Word 排版和跨线物理页边界一致性需待 Track 1 及主代理总验收；单份简单 3 页 PDF 通过不证明复杂文档已完成。V1 仍完整保留，切净属于 Wave C。
