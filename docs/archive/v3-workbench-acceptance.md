# 三格式 v3 交互编辑与 Playground 工作台验收

本轮基于 `origin/main@12dc35fb67fbc71ba1b39e816b8f816ca7e8f7cf`，集成分支为 `feat/v3-workbench`。按 Wave 0 → Wave 1 三轨 → Wave 2 三轨 → Wave 3 顺序实施；并行轨各用独立 worktree，合回后清理。未推送、未合并 main、未发布包。

按时间保留前一轮 Wave 0～3、Ubuntu 审查收口与 Apple M5 独立复测记录；最新实现源码为 `69a248c1`。

## 环境与结果口径

Ubuntu x86_64、Intel Core i3-10100、Node.js 24.13.0、pnpm 10.28.2。真实压力文件仅从 `/home/danny/stress-600p.docx` 读取，不进入仓库。Chromium 156.0.8078.4；`fonts/local/` 不存在，使用仓库现有 OFL 回退字体，没有下载字体。

用户在实施中明确：当前 i3 的处理器瓶颈应如实记录，后续由 MacBook M5 复测。本轮保留全部原有阈值与负载；性能失败单列，不冒充通过。当前 Chromium 与静态兼容门禁不替代精确 Chrome 109、Firefox 115 ESR、原生 Office 或 OS IME 实机验证。

## Wave 0：公共前置

提交 `c2f9d59a`：

- Word 为 `doffi-bullet` / `doffi-decimal` 按需写入 Kernel 编号定义记录，缓存、flush 与包组装共同保留定义；未知自定义编号仍拒绝。
- Presentation 验证并持久化填充、透明度和描边 CSS；原子克隆文本、图形、表格、图表与 CAS 媒体子树，重分配身份、保留 marks 与未 flush 的图片引用。
- Vite 根据实际 `examples/xlsx/*.xlsx` 目录映射全部顶层示例。
- 新增两个 Office 原生重开测试文件，扩充 Word / Presentation Kernel 会话回归测试。

| 检查 | 本机结果 |
| --- | --- |
| core / office build | 通过 |
| `tsc --project tsconfig.tools.json` | 通过 |
| 全 core + 两个 Office fidelity 文件 | 808 passed / 2 failed；仅既有 Kernel CPU 性能断言失败 |
| 最终前置源码：Word / Presentation session + 两个 fidelity 文件 | 49 passed / 0 failed，7.86s |
| 单独复测 Kernel fuzz | 10,024 op / 5 副本 2213.10ms（要求 <2000ms）；5000 中间编辑 + 200 marks 363.35ms（要求 <250ms） |

日志：`/tmp/doffi-wave0-tests.log`、`/tmp/doffi-wave0-fuzz-recheck.log`、`/tmp/doffi-wave0-final-targeted.log`、`/tmp/doffi-wave0-types.log`。前置全测的两项性能失败与 [Wave C 的 i3 记录](v3-wave-c-acceptance.md) 同类；不调整测试断言。

## Wave 1：编辑层与补充事务契约

三轨在 `wt-wave1-word` / `wt-wave1-workbook` / `wt-wave1-presentation` 基于同一个前置提交实施，编辑导出均带格式前缀，未修改 `packages/editor/src/index.ts`。发现的真实会话缺口由集成分支单独补齐：

- `8fd6415e`：Word / Presentation 历史只读状态、Word 删除线/高亮标记及共享 HTML 投影；PPT 剪切粘贴可在一次克隆事务中删除源对象。
- `e998946c`：空白表格段落保留选区锚点，样式关联列表可显式关闭。
- `7fea6ba8`：Workbook 行列、合并、冻结与工作表目录通过 Kernel Op 批次和同一历史边界保存；classic Worker 公开接口和增量状态同步；冻结和新增空表不拉取冷 tile。原生 XLSX 输出链路同步扩展，避免仅保存 UI 状态。

补充 Workbook 验证覆盖无冷读取、结构批次 Undo/Redo、已删除工作表恢复、公式引用重写、筛选列移动、非法目录批次原子拒绝、远端冷 tile 合并与并发公式继续重算。七个 core Workbook 文件共 46 项通过；两个独立读审发现的问题已修复，复核脚本均保留在 `/tmp/`，没有新增根脚本。

Word 轨实际测试文件与计划略有差异：基线不存在 `word-v3-fields-browser.test.ts` / `word-v3-clipboard-browser.test.ts`。执行了现有 `word-v3-clipboard.test.ts`、`word-v3-complete-interaction.test.ts`、选区与 TOC 套件。Word 轨 40 项通过，滚动保持 `mutations === 0` / `spanBounds === 0`；Workbook 轨 10 项 classic Worker 浏览器用例通过；Presentation 轨 38 项通过。集成后 `@doffi/editor build`、boundaries、compat 全部通过；全 Editor 17 文件 / 100 用例通过，87.97s（`/tmp/doffi-wave1-all-editor.log`）。

## Wave 2：三格式工作台

Word `af35b04c`、Workbook `c8488146`、Presentation `280ad8fc` 按独占文件合回；各轨自己的 CSS 使用格式前缀。公共补丁均单独提交，避免 UI 调用不存在或无法落盘的接口：

- `fe7cbd1a`：公开 ZIP writer 提供经过路径和资源预算验证的 OPC 输出选项，空白 XLSX 无需网络或第三方转换库。
- `2846f1e7`：Workbook 结构编辑同步编译回原生 worksheet、OPC 关系、公式、名称、表格与绘图部件；14 个结构重开用例与 13 个现有 fidelity 用例通过。
- `4745e27b` / `de84bd3f` / `86f831a2`：Word 光标格式随下一次输入一起形成单步历史；缩放由共享页面布局执行；编辑后重绘复用同一页容器。补充删除线/高亮、冷批注索引与元数据所有者删除修复。
- `0f21d4b8`：Workbook 宿主导航等待原生输入提交，避免 Enter 提交后立即跳转名称框时旧提交覆盖新选区；浮层和公式栏双向同步保留 composition 缓冲。
- `143c09f8`：Presentation 空白幻灯片的共享渲染纸面为白色，原生不透明背景仍按来源绘制。

三轨浏览器流程使用真实 Playground/Vite 与 HTTP：Word 验证列表、格式、查找替换单步撤销、表格结构、图片/批注、目录刷新、打印及模式/缩放页面身份；Workbook 验证零 XLSX 请求、1000×26 空白网格、六个原生样式、公式栏/IME/相对公式复制、结构操作与导出重开；Presentation 验证五类对象、表格、图表数据、视觉样式、未 flush 图片克隆与单步撤销、批注、备注、放映和原生重开。

汇合后的 `pnpm --filter @doffi/playground build` 和 `node scripts/v3-wave-b-smoke.mjs` 通过。LAN smoke 使用 `http://192.168.31.221`，经典 Workbook Worker，无页面异常，三格式模式切换均保留 Canvas，Word 打印一页。Workbook 专项探针的编辑器内部仅 8 节点 / 2 Canvas / 0 单元格 DOM；外部功能区、公式栏、工作表标签和状态栏均位于编辑器外部。

## Wave 3：统一样式与端到端回归

`c695b612` 将中性色、间距、边框、圆角、按钮和焦点基类抽到 `styles.css`，严格限制在三个工作台根元素内；保留 Word 蓝、Workbook 绿、Presentation 橙的格式强调色。

根测试 `tests/playground-v3-workbench.test.ts` 使用真实 Vite `createServer` 与 Chromium，DNS 将 `doffi.lan` 映射到本机，确认 `isSecureContext === false`；不直接导入任何 Playground TSX，也不使用隐藏会话钩子：

1. Word：正文/标题、两种列表、表格行列与合并拆分、替换全体后一次 Undo、Ctrl+Shift+V 不阻止原生粘贴且只接收纯文本；下载 DOCX 后原生重开验证文本、标题、列表和表格。
2. Workbook：零文档网络新建、真实公式读写与样式、公式剪贴板相对改写和 Undo/Redo、排序/筛选；原生 XLSX 重开验证逻辑尺寸、公式与样式。
3. Presentation：文本、rightArrow、表格、图表及待保存 PNG、填充/透明度/描边、图表选中与数据编辑、五对象克隆后单步 Undo 和图片可见、批注与备注、从文本/备注中 F5 及按钮放映，退出不复活隐藏工具栏；PPTX 重开验证对象、文本、数据、样式、批注和备注。

三格式端到端预验收 3/3 通过（15.49s）；描边重开的 `2.25pt` 与输入 `3px` 按物理尺寸等价断言。Word 随后增加真实链接 UI → DOCX 下载 → native source marks 断言，以及新表格编辑/查看和 DOCX 重开后的宽度与网格断言。

`89353b87` / `5c54c44a` 修复 Word 外链落盘：惰性 span 与 metadata.hyperlinks 配对；native 容器与跨冷分片 marker ranges 投影精确 UTF-16 marks；原 owner provenance 独立于格式，避免误删同 URL 的其他对象链接；重建后清除孤立范围属性，生成的 span 身份保持唯一。8 项回归通过，覆盖局部修改/清除、Undo/Redo、连续原生重开与内部 bookmark 保留。最终 Word LAN 专项完整流程通过：DOCX 6822 bytes，重开批注 1、含链接 runs 2，目录真实刷新、打印 1 页、零页面错误。

`185400b9` 修复新建空表格缺少 authored CSS 导致的约 10px 宽不可用网格：在同一次 Kernel 插入事务中保存百分比宽度、fixed 布局、collapse 和单元格边框/内边距；新增行列沿用既有单元格直接样式。端到端验证编辑态、查看态及真正下载重开 DOCX 后宽度 >200px、网格边框 >0，未依赖仅 Playground 的视觉补丁。

Node CWD 独立测试显式采用根套件相同的 120s 功能超时：从包目录运行时 Vitest 默认 5s 不足以完成三格式浏览器启动；此超时不属于性能基准阈值，基准限值未调整。该精确命令最终通过（1 项，5.13s）。

`8572f557` 修复首轮全仓测试发现的三项回归。页面 surface 复用时，CSSOM 序列化会损失小数精度，现从测量 band 重新赋予纸面宽高，保留预览/编辑/打印严格一致的几何；输入 reconcile 根据内部内容身份识别 retained buffer，并在 retained morph 后刷新派生字段。原有三个失败文件的五项用例通过（20.91s）；扩展测试同时检查纸面尺寸、复用页面身份、未 pin 与 pin 的 PAGE 值。没有修改几何或性能断言容差。

### 新增测试清单

| 文件 | 核验内容 |
| --- | --- |
| [core Word hyperlink projection](../../packages/core/tests/word-v3-hyperlink-projection.test.ts) | UTF-16 容器/跨分片外链、冷片不读取、原 owner、bookmark 与组包验证 |
| [core Workbook structure](../../packages/core/tests/workbook-v3-structure.test.ts) | Kernel 原子结构批次、目录/历史/远端/冷 tile/公式 |
| [Word editor workbench](../../packages/editor/tests/word-v3-workbench.test.ts) | 状态、命令、完整续段查找替换、边界和光标格式 |
| [Workbook editor workbench](../../packages/editor/tests/workbook-v3-workbench.test.ts) | classic Worker、零 getCell 选区、统计、公式/样式剪贴板、IME/提交导航 |
| [Presentation editor workbench](../../packages/editor/tests/presentation-v3-workbench.test.ts) | 外部 chrome、对象/图表/表格/文本状态和原子克隆 |
| [DOCX v3 fidelity](../../packages/office/tests/docx-v3-fidelity.test.ts) | 内建列表、外链局部改写/清除与连续 native reopen |
| [PPTX v3 fidelity](../../packages/office/tests/pptx-v3-fidelity.test.ts) | 持久化 paint、完整对象克隆及 native reopen |
| [XLSX v3 structure](../../packages/office/tests/xlsx-v3-structure.test.ts) | 原生 OPC 结构、公式/名称/表格/规则/绘图与两次重开 |
| [OPC ZIP writer](../../packages/office/tests/document-zip.test.ts) | 原生 XLSX、路径/资源预算与非法 container 拒绝 |
| [Node render CWD](../../packages/node/tests/render-service.test.ts) | 从独立临时 cwd 运行三格式托管 PDF 和生命周期 |
| [Playground E2E](../../tests/playground-v3-workbench.test.ts) | 三格式真实 HTTP 工作台、事务历史与原生下载重开 |

另扩充 `core/tests/word-v3-session.test.ts`、`presentation-v3-session.test.ts`、`workbook-v3-worker.test.ts`、`editor/tests/word-v3-layout-refresh.test.ts`、`render/tests/word-v3-complete-layout.test.ts`。根 E2E 被原生 Vitest / tsconfig.tools 覆盖，无新增根 scripts。

## 最终 Ubuntu 验收

验收源码为 `8572f557`；本文件的最终记录提交只增加验收证据。首轮 130 文件 / 1376 用例，127 文件 / 1373 用例通过，其余三个功能问题已修复后完整重跑。最终命令与原阈值保持如下。全量功能检查通过，两项性能脚本因 i3 本机时延超限退出 1；性能门禁尚未全部通过，按用户决定记录后留待 M5 复测。

| 命令 | 最终结果 | 本机墙钟时间 |
| --- | --- | --- |
| `pnpm exec tsc --build --clean` 后 `pnpm run build` | 通过 | 0.45s + 65.38s |
| `pnpm run check:boundaries` | 通过，无新增第三方编辑/转换依赖 | 1.95s |
| `pnpm run check:compat` | 通过 | 3.52s |
| `pnpm run typecheck:built` | 通过 | 31.28s |
| `ls -1 scripts \| wc -l` | **16**，根 scripts 未改动 | — |
| `pnpm exec vitest run --maxWorkers=1` | **130 文件 / 1376 用例全通过**，含 Playground E2E | 351.02s |
| `(cd packages/node && npx vitest run tests/render-service.test.ts)` | 1 项通过 | 4.62s |
| `node scripts/v3-wave-b-smoke.mjs` | 通过，三格式原生下载/重新打开，`sameCanvas=true`，classic Worker，零页面错误 | 7.05s |
| `DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | **退出 1：时延门槛未全通过**；三样本功能/资源/零热哈希全部通过 | 264.31s |
| `node scripts/phase5-1-node-benchmark.mjs` | **退出 1：Workbook 大纲 10.58ms，要求 <10ms**；原脚本提前停止 | 14.00s |

日志前缀 `/tmp/doffi-workbench-acceptance-`，分别为 `build` / `boundaries` / `compat` / `types` / `vitest` / `node-cwd` / `smoke` / `stress` / `node-benchmark`；命令、退出码与耗时汇总在 `/tmp/doffi-workbench-final-results.json`。全量通过包括 Word 滚动 `mutations === 0 && spanBounds === 0`、Workbook `select()` 零 `getCell`、Canvas 零 cell DOM、Presentation 放映/对象/批注及三格式下载重开。Vite 只有既有打包体积提示，不影响构建退出码。

### Word 压测实测（2026-12-08 13:44，Chromium 156）

单位 ms；星号表示超过原阈值。三组依次独立运行，无并行测试负载；没有下调负载、阈值或编辑步骤。`stress-600p.docx` 名称保持原样；实际物理分页受本轮 OFL 字体和工作流影响，应读取下面的实测页数。

| 指标 / 阈值 | 1760 页合成源 | 600p 原文件 | 原文件 TOC 内存变体 |
| --- | ---: | ---: | ---: |
| 冷首屏 <1500 | 476.20 | 437.10 | 403.80 |
| TOC <1000 | **1457.20*** | 不适用（无原生 TOC） | **1733.80*** |
| 样式 <50 | **59.70*** | **107.90*** | **146.40*** |
| 段落合并 <50 | **52.40*** | **110.30*** | **135.70*** |
| 修订批处理 <300 | 48.50 | **409.40*** | **560.20*** |
| 模式切换 max <50 | 3.40 | 3.40 | 3.90 |
| 输入 max <50 | 25.90 | **77.10*** | 28.70 |
| 建议审阅 max <30 | **33.80*** | **52.00*** | **50.40*** |
| complete / editor 峰值 DOM <8000 | 6397 / 2139 | 2388 / 3963 | 7254 / 4121 |
| complete 物理页 / editor measuredPages | 1803 / 1803 | 811 / 811 | 839 / 852 |
| TOC 项 / 修订数（全部清理） | 662 / 220 | 0 / 220 | 661 / 220 |
| 热路径 digest / 模式 childList mutation | 0 / 0 | 0 / 0 | 0 / 0 |

三组均满足：样式 Undo 恢复、合并文本 Undo 恢复、精确批注锚点/回复/解决状态、修订记录清零；保留冷片的全选、精确跨冷片复制、拆分/合并/Undo/Redo、IME buffer/选区与原生对象、跨分片 Shift 选区、表格拖动与 native reopen、建议接受/拒绝/并发/撤销、释放 pin/DOM/listener；所有 `errors=[]`。时延失败据实保留，不能写成“压测全通过”。原始结果：`.cache/v3-phase2-4/metrics.json`。

### Node 5.1 与提前停止后的独立功能补测

| 实际数据规模 | 大纲读取 ms（要求 <10） | readChunk / assetDigest |
| --- | ---: | ---: |
| Word 100 chunks | 6.069 | 0 / 0 |
| Presentation 200 slides | 5.439 | 0 / 0 |
| Workbook 500000×20，10000000 实际单元格、1954 tiles | **10.581，未通过** | 0 / 0 |

原脚本在上述时间断言停止，因此其 `pipelines=[]`；未把原基准标为通过，也未重复跑到绿或改断言。为完成后半段功能验证，从生成的脚本单独提取原有三格式 pipeline 循环，并补测千万单元格末格语义读取；没有运行或替换大纲计时断言。此独立探针不替代性能门禁：

- 末格 `(499999,19)` 实际值 `9999999`，assetDigest=0。
- DOCX / XLSX / PPTX 全部通过建议分支隔离、显式直接提交、op log 合并、压缩只计算一次摘要、可编辑原生导出重开、PDF 页数和 browser/context 生命周期断言。
- 三格式 pipeline 各耗时 1071.39 / 793.34 / 791.03ms，均导出 1 页 PDF。补测 1 项通过（10.74s）。

原始基准 `.cache/phase5-1-node/node.json` 保留 `passed=false`；补充功能结果单独为 `.cache/phase5-1-node/functional.json`，日志 `/tmp/doffi-workbench-node-functional.log`，临时测试仅在 `.cache/`，没有改根 scripts 或基准脚本。


## 已知边界与 M5 复测

- 性能阈值、压力负载和测试断言未放宽。i3 上的时延超限单独列出，MacBook M5 尚未测试，不声明其结果。
- 浏览器事件 composition 自动化用于验证缓冲和事务，不能替代真实中文 OS IME；当前 Chromium 与 ES2019 静态门禁不能替代精确 Chrome 109 / Firefox 115 ESR 实机。
- Office 导出由项目原生 importer 再次打开验证；不据此声称本轮经过 Microsoft Office / WPS 实机验收。
- 查找默认仅扫描已加载分片；Word 可显式全文加载并取消，Workbook 不加载全表冷 tile。Workbook 统计和同会话富剪贴板上限为 1024 格，RPC 读取并发最多 16。

## 审查收口复验（2026-12-08）

基于 `d251dbd5`，直接在 `feat/v3-workbench` 实施。最终实现源码为 `ceafd344`；本节的后续提交只更新验收文档。未合并 main、未推送、未发布包，也未使用子代理。环境仍为上述 Ubuntu / i3-10100 / Node 24.13.0 / pnpm 10.28.2 / Chromium 156；无本地 Office 字体，使用现有 OFL 回退字体。

### 修复与回归

| 本地提交 | 实现与验证范围 |
| --- | --- |
| `4a9c6d2f` | Workbook 表格列公式、空排序键及重复 visual rule ID 校验；本地 catalog 单次语义预检，远端和持久化 delta 保留严格预检；按局部范围、公式索引或受影响工作表裁剪结构扫描；合并后重算冷依赖；空表筛选及删除首表落盘；批量轴尺寸的单步历史及 Worker 接口 |
| `1bc0e9a9` | 原生 XLSX 表格公式插列、重命名、删表后导出重开；坐标批次仅刷新一次计数；共享字符串按需解析一次；按轴/工作表变化或实际单元格编辑刷新 sst count |
| `80f11e6d` | Word 空 marks 快路径、装饰与脚本字体无逐 run 数组/展开；缩放页码按逻辑/物理高度比例换算；纯滚动复用选区格式与表格上下文 |
| `8ba34a63` | Workbook 滚动帧不广播外部状态；乱序加载、跨列 tile 的查找按行优先返回；选择多行/多列设置尺寸只用一次 RPC 和一步历史；Presentation 状态读取移除离屏 DOM，保留引号、括号及 important 优先级 |
| `c04a7a1d` | Playground 浅比较状态去重、Workbook 命令串行队列、导航/命令等待剪贴板缓冲；Word 表格命令保留后续用户选区；PPT 示例 generation 防护及缩略图复用广播快照；E2E 等待结构和选区完成 |
| `ceafd344` | catalog-only delta 不预加载写入目标的 tile；即使存活表将普通冷 tile 放在 `tileIds[0]`，删除首表仍仅加载删除表数据与存活表公式 tile |

新增 **12 项回归**，全仓共 1388 项。核心结构测试覆盖 AutoFilter 删除唯一排序列、公式索引冷读、局部合并与冷依赖重算、空表筛选 flush/reopen、空白区域合并、删除首表后的有效 chunk 与批量行列尺寸 Undo/Redo；Office 覆盖表格 calculated/total 公式和删除含共享字符串工作表的 sst count；Editor 覆盖 zoom 1.5/缩小/高度 cap、纯滚动零样式重算、乱序跨 tile 查找、多行尺寸单步 Undo、frame 零额外广播和 PPT 状态零 DOM 分配。相关五文件先通过 52 项定向回归，最后的 catalog-only 补丁另通过全部 13 项核心结构测试，再运行下表的最终源全量验收。

未新增热路径 assetDigest / SHA-256 或跨模块 WeakMap；未放宽任何既有测试或性能断言阈值，未降低负载。根 scripts 文件数保持 **16**，相对基线该目录无差异。

### 最终源命令与结果

全部顺序实跑，性能脚本没有并行测试负载。全仓测试通过之后，额外连续独立运行三次 E2E，三次各 3 项全部通过。墙钟耗时包含命令启动。

| 命令 | 结果 | 耗时 |
| --- | --- | ---: |
| `pnpm exec tsc --build --clean && pnpm run build` | 通过，clean 后完整构建 | 69.32s |
| `pnpm run check:boundaries` | 通过 | 2.15s |
| `pnpm run check:compat` | 通过，ES2019 与既有兼容静态门禁 | 3.66s |
| `pnpm run typecheck:built` | 通过 | 32.98s |
| `ls -1 scripts \| wc -l` | **16** | 0.01s |
| `pnpm exec vitest run --maxWorkers=1` | **130 文件 / 1388 项全通过** | 373.23s |
| `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 第 1 次：3/3 通过 | 16.81s |
| `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 第 2 次：3/3 通过 | 17.07s |
| `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 第 3 次：3/3 通过 | 16.74s |
| `(cd packages/node && npx vitest run tests/render-service.test.ts)` | 1/1 通过 | 4.72s |
| `node scripts/v3-wave-b-smoke.mjs` | 通过，LAN HTTP、classic Worker、三格式下载重开及 Canvas 复用、errors=[] | 6.86s |
| `node scripts/phase5-1-node-benchmark.mjs` | **退出 1：Workbook 大纲 10.49ms，要求 <10ms** | 13.81s |
| `DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | **退出 1：时延门槛未全部通过** | 255.48s |
| `pnpm exec vitest run --config .cache/phase5-1-node/functional.config.mjs` | 独立功能补测 1/1 通过，不替代失败基准 | 9.55s |

命令/退出码/墙钟汇总为 `/tmp/doffi-review-final-results.json`；各命令日志为 `/tmp/doffi-review-acceptance-{build,boundaries,compat,types,scripts,vitest,e2e-1,e2e-2,e2e-3,node-cwd,smoke,node-benchmark,stress,node-functional}.log`。LAN 实际 origin 为 `http://192.168.31.221:40107`，`secureContext=false`，Word 打印 1 页，三格式均 `sameCanvas=true`。当前 Chromium 和静态门禁仍不替代精确 Chrome 109 / Firefox 115 ESR、OS IME 或原生 Office 实机验证。

### Word 压测实测（2026-12-08 15:46，i3）

单位 ms，星号表示未达到原阈值。原始 `stress-600p.docx` 无 TOC，目录指标取显式加入原生 TOC 的内存变体；原文件未修改，也未提交。三样本均按原脚本完整运行一次，没有重复计时直到通过。实际物理页数受本轮固定 OFL 字体影响，以表中实测为准。

| 指标 / 原阈值 | 1760 页合成源 | 600p 原文件 | 原文件 TOC 内存变体 |
| --- | ---: | ---: | ---: |
| 冷首屏 <1500 | 367.30 | 415.30 | 390.40 |
| TOC <1000 | **1454.30*** | 不适用（无原生 TOC） | **1377.90*** |
| 样式 <50 | **55.90*** | **108.60*** | **129.00*** |
| 段落合并 <50 | **63.00*** | **112.60*** | **107.90*** |
| 修订批处理 <300 | 40.50 | **378.60*** | **468.30*** |
| 模式切换 max <50 | 4.90 | 4.10 | 4.20 |
| 输入 max <50 | 28.40 | **77.40*** | 28.80 |
| 建议审阅 max <30 | **33.00*** | **49.70*** | **50.90*** |
| complete / editor 峰值 DOM <8000 | 6397 / 2139 | 2388 / 3963 | 7254 / 4121 |
| complete 物理页 / editor measuredPages | 1803 / 1803 | 811 / 811 | 839 / 852 |
| TOC 项 / 修订数（全部清理） | 662 / 220 | 0 / 220 | 661 / 220 |
| 热路径 digest / 模式 childList mutation | 0 / 0 | 0 / 0 | 0 / 0 |

三样本均通过全部功能、资源上限和零热哈希断言：样式/文本 Undo、批量修订清理、批注锚点/回复/解决状态、冷片全选与复制、跨片选区、IME buffer/原生嵌入、表格拖动及重开、建议接受/拒绝/并发/撤销、pin/DOM/listener 释放，所有 `errors=[]`。**时延门禁未通过**；600p TOC 内存变体为 **1377.90ms**，不能记成 `<1000ms` 达标。原始报告：`.cache/v3-phase2-4/metrics.json`。

### Node 5.1 实测与独立功能补测

| 原负载 | 大纲读取 ms（要求 <10） | readChunk / assetDigest |
| --- | ---: | ---: |
| Word 100 chunks | 5.534 | 0 / 0 |
| Presentation 200 slides | 5.760 | 0 / 0 |
| Workbook 500000×20，10000000 实际单元格、1954 tiles | **10.494，未通过** | 0 / 0 |

原基准在 Workbook 大纲时间断言处停止，原始 `.cache/phase5-1-node/node.json` 保持 `passed=false`、`pipelines=[]`。随后独立运行既有 `.cache/phase5-1-node/functional.test.mjs`；其三格式 pipeline 断言与本次原基准生成的循环逐字一致，使用本轮构建产物，没有运行、修改或替代大纲时间断言：

- 千万实际单元格末格 `(499999,19)` 读取值 `9999999`，assetDigest=0。
- DOCX / XLSX / PPTX 均通过建议分支隔离、显式直接提交、OpLog 合并、压缩仅一次摘要、可编辑原生导出重开及 PDF 页数与 browser/context 生命周期断言。
- 三格式 pipeline 各耗时 1139.95 / 811.61 / 747.02ms，均输出 1 页 PDF。独立补测 1 项通过，墙钟 9.55s；结果单独保存于 `.cache/phase5-1-node/functional.json`，不将原基准改记为通过。

### 性能结论与 M5 复测

用户于本轮复验后要求按 i3 环境如实记录。i3 的 CPU 性能很可能对上述时延有明显影响，但尚无相同负载、字体和浏览器条件下的 M5 对照，不能据本轮将所有超限都归因于硬件。保留原始失败值、退出码、负载与阈值；当前 Ubuntu i3 功能与静态验收通过，性能验收仍未全部通过；Apple M5 同源复测及竞态修复复验见下一节。

## Apple M5 独立复测与竞态修复（2026-12-08）

环境：Apple M5（macOS arm64）、Node.js `v24.16.0`、pnpm `10.28.2`、Chromium `158.0.8127.108`、本地已有 `fonts/local/`（不入库）。外部真实压力文件仅经仓库外 `DOFFI_STRESS_DOCX` 读取、不入库；未放宽任何性能门槛、测试负载或断言容差；当前 Chromium 与 ES2019 静态门禁仍不替代精确 Chrome 109 / Firefox 115 ESR、原生 Office 或系统中文 OS IME 实机验证。所有脚本均顺序独占执行，无并行测试负载。

### 一、审查收口源码 `5ec692af`（源码等同 `ceafd344`）M5 全量实测

| 命令 | M5 结果 | 耗时 / 关键实测 |
| --- | --- | --- |
| `pnpm run build` + `check:boundaries` + `check:compat` + `typecheck:built` | **通过** | 23s，`scripts/` = **16** |
| `pnpm exec vitest run --maxWorkers=1` | **130 文件 / 1388 项全通过** | 168.83s |
| 连续 3 次 `tests/playground-v3-workbench.test.ts` | 第 1 次 3/3 通过；**第 2 次 2/3 失败** | 暴露 Workbook 双队列粘贴竞态（`tests/playground-v3-workbench.test.ts:145`，`expected '' to be '=SUM(B1:B2)'`） |
| `(cd packages/node && npx vitest run tests/render-service.test.ts)` | **1/1 通过** | 3.03s |
| `node scripts/v3-wave-b-smoke.mjs` | **passed: true** | LAN HTTP (`secureContext: false`)、`defaultV3: true`、2 个 classic Worker、三格式 `sameCanvas: true`、`wordPrintPages: 1`、`errors: []` |
| `node scripts/phase5-1-node-benchmark.mjs` | **passed: true** | Word 100 chunks `1.80ms` / Presentation 200 slides `2.03ms` / **Workbook 500,000×20（10,000,000 单元格、1,954 tiles）4.10ms**（均 `<10ms`，`readChunk: 0`、`assetDigest: 0`）；三格式完整闭环 DOCX `783.2ms` / XLSX `753.0ms` / PPTX `933.0ms`，均 1 页 PDF 且 browser/context 生命周期完整 |

#### Word 600p 压力验收（`phase2-4-word-acceptance.mjs`，M5 顺序独占实跑两次）

单位 ms；星号表示未达到原 `<1000ms` 硬门槛。

| 指标 / 原阈值 | 1760 页合成源（第1次 / 第2次） | 600p 原文件（第1次 / 第2次） | 原文件 661 项 TOC 内存变体（第1次 / 第2次） |
| --- | ---: | ---: | ---: |
| 冷首屏 `<1500` | 159.2 / 172.3 | 130.4 / 126.9 | 117.5 / 114.1 |
| TOC `<1000` | **448.4 / 455.2** | 不适用（无原生 TOC） | **1082.5\* / 1040.3\*** |
| 样式 `<50` | 14.6 / 14.5 | 16.0 / 15.2 | 28.1 / 29.8 |
| 段落合并 `<50` | 13.0 / 12.9 | 23.3 / 20.7 | 22.1 / 25.6 |
| 修订批处理 `<300` | 14.3 / 15.5 | 124.7 / 125.6 | 134.7 / 129.7 |
| 模式切换 max `<50` | 0.8 / 0.8 | 1.2 / 1.2 | 1.1 / 1.0 |
| 输入 max `<50` | 8.3 / 7.4 | 13.3 / 13.8 | 9.6 / 8.4 |
| 建议审阅 max `<30` | 9.2 / 8.9 | 14.0 / 14.4 | 13.3 / 13.3 |
| complete / editor 峰值 DOM `<8000` | 6397 / 2139 | 3752 / 5147 | 7329 / 5255 |
| complete 物理页 / editor 页数 | 1804 / 1804 | 598 / 598 | 617 / 633 |
| 热路径 `digestCalls` / `errors` | 0 / `[]` | 0 / `[]` | 0 / `[]` |
| 单样本状态 | **passed: true** | **passed: true** | `editor.passed: true`，仅 `tocMs` 超限，保留 `passed: false` |

说明：`stress-600p.docx:in-memory-native-TOC-variant` 的 `1082.5ms / 1040.3ms`（保留原始 `passed: false` 与脚本退出码 1）与 Wave B 基线 `2d3b640b` 的 `1033.7ms`（[v3-phase2-4-acceptance.md](v3-phase2-4-acceptance.md)）及 Wave C.5 `ff66f606` 的 `1075.6ms`（[v3-wave-c-acceptance.md](v3-wave-c-acceptance.md)）持平，属既有非阻断偏差，并非本分支退化。

### 二、竞态最小修复 `69a248c1` 后 M5 复测

提交 `69a248c1` 仅改动 `apps/playground/src/WorkbookV3Playground.tsx`（画布 `onPasteCapture` 将在途宿主命令期间的原生粘贴串行排入宿主 `queue.current`）与 `tests/playground-v3-workbench.test.ts`（`workbookAddress` / `workbookFormula` 等待焦点回落与操作完成），未改动 Core / Office / Render / Node。

| 命令 | M5 结果 | 耗时 / 关键实测 |
| --- | --- | --- |
| `pnpm --filter @doffi/playground build && pnpm run check:boundaries && pnpm run check:compat && pnpm run typecheck:built` | **全部通过** | Vite 构建 `400ms`，边界、ES2019 兼容与类型检查均通过 |
| `tests/playground-v3-workbench.test.ts`（连续 5 次，`--maxWorkers=1`） | **5/5 全通过（每次 3/3）** | `8.04s / 7.40s / 7.49s / 7.57s / 7.59s` |
| `node scripts/phase3-2-workbook-ui-benchmark.mjs` | **passed: true** | 500,000×20（10,000,000 单元格）：`coldMs 110.9`、`editMs 3.3`、`modeMs 0.4`、`frameP95 16.7`、`dropped 0`、`peakDom 15`、`digest 0` |
| `node scripts/phase4-2-presentation-ui-benchmark.mjs` | **passed: true** | 200 页：`coldOpenMs 85.5`、`coldSlide150Ms 3.2`、`modeSwitchMs 0.9`、`frameP95Ms 16.8`、`droppedFrames 0`、`hotAssetDigestCalls 0` |

### M5 结论

Ubuntu i3 上超限的 **Node 5.1 千万格大纲（`10.49ms` → `4.10ms`）**、**1760 页合成 TOC（`1454.3ms` → `448.4–455.2ms`）** 及 **样式 / 合并 / 修订 / 输入 / 审阅时延** 在 Apple M5 上均全部达标；除既有 600p 内存 TOC 变体（`1040.3ms`）保持非阻断原样记录外，全部功能、端到端与性能基准闭环均已通过。
