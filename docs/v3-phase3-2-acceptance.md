# Workbook v3 Sub-Phase 3.2

> 2026-12-05 集成验收：最终代码 `2d3b640b` 的门禁、定向测试、独占基准及实机边界统一见 [Wave B 总验收](v3-wave-b-acceptance.md)；以下保留各线局部记录。真实 Word 目录变体 1,033.7ms 未达原 <1s 目标，按用户最新指示不再作为阻断，原始失败标志与退出码均保留。

共同起点：`6daa42b`，独立分支 `feat/v3-workbook-32`。本线只新增 render/editor 的 `workbook-v3` 目录、独立测试及本阶段脚本／本文。共享入口、Playground、V1 文件和两项历史失败测试均未改动；没有 push。

## Canvas 与 Worker 几何

`DecodedWorkbookViewport` 以 DataView 直接读取 DWV2 转移背板（含非对齐 subarray），只有 label 表执行必要的 UTF-8/JSON 解码。旧 DWV2 格式保持原样。完整行高／列宽 Fenwick 数组留在 Worker，主线程仅读视口轴窗口与单元格矩形。

`CanvasWorkbookSurface` 只有底层网格与顶层交互两个标准 Canvas 2D。冻结四象限分别裁剪；隐藏和筛选后的零尺寸行列由轴窗口跳过；合并格使用原始锚点和完整逻辑几何。滚动、resize、选区和协作标记不创建单元格 DOM。逻辑滚轴用双精度数保存完整像素位置，轨道始终为视口大小；末行 1,048,575 与末列 16,383 可精确跳转，未构造超过 CSS 高度限制的撑高元素。滚轮、惯性、自绘轨道拖拽和 rAF 合帧共用同一位置；异步返回通过代次校验丢弃过期帧。

绘制复用第一方源 CSS、数字格式／1900 日期／locale、边框 stroke、图案与颜色算法。填充支持纯色、线性渐变和四梯形矩形等色线 path 渐变，图案相位随完整单元格保持；文字支持对齐、换行、旋转、竖排与邻接空格溢出；共边按 native 线型优先级合并，支持斜线。条件格式从 Worker 的 `readConditionalRules` 获取既有第一方规则结果；不可计算项通过 `onDiagnostic` 显式报告，不另建公式引擎或用视口样本冒充全范围统计。

原生数据条／图标规则由共享 `visualRules` 保存完整来源定义，Canvas 向 Worker 调用 `readVisualRules` 取得本 revision 的数值端点／阈值与按优先级筛选的命中格。渲染层不缓存原始数据统计或解释公式；异步过期响应被丢弃，规则预算／公式问题经 `onDiagnostic` 显式报告。查询包含视窗内合并区的离屏锚点。宿主也可显式注入已解析的 `options.visualRules`。原生 codec 与 Worker 实现由主代理在 Step 2 落共享路径；本线已用其隔离 core／office 镜像验证原生 XML 导入到真实 Worker 与 Canvas、编辑和导出重开的完整闭环，正式集成门禁由主代理执行。

`native-visual-rules.ts` 保留 legacy 10%／90% 条长、渐变／实心、边框、正负独立颜色、轴自动／居中／无轴、LTR／RTL、showValue 与精确 gte 等号。图标为全部 17 种标准族和 x14 的 Stars／Triangles／Boxes／NoIcons，共 21 枚举：箭头、旗、圆灯及黑色灯箱、形状标志、带圈／裸符号、红黑渐进圆、评级柱、四分扇区、半星与分块方框均用第一方 Canvas 路径绘制。图标保留原生 `{set,index}`，反转／custom 已由 Worker 决定，Canvas 不重复反转；图标与文本各留独立空间。主题变量在 `.xlsx-theme` 祖先下解析，复用第一方 HLS tint。用户已选择 legacy percent 与显式 cfvo 类型冲突时以每个 cfvo 的显式类型计算，保留 percent 并报告歧义；该 nonblocking issue 不屏蔽有效规则绘制。

阈值／图标身份依据 Microsoft [CFVO](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.conditionalformatvalueobject?view=openxml-2.9.1)、[x14 IconSet](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bbfd40cc-3cc9-4159-91f7-ff1f37d93375)、[全部图标族与参考图](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bfdf00a5-4e49-4b00-8803-32250e1683c2)，条长与符号轴依据 [legacy DataBar](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.databar?view=openxml-3.0.1)、[x14 DataBar](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/88c5ca0a-3a34-4fad-8c91-fdb4550d3fe1) 及 [Excel axis](https://learn.microsoft.com/en-us/office/vba/api/excel.xldatabaraxisposition)。这些第一方矢量保持族身份与阈值语义，未做原生 Office 图标逐像素等价验证；同值端点和混合正负非零 minLength 的原生细节仍须集成显式诊断／补充原生参考。

## 输入与协作

`WorkbookV3Editor` 将唯一 textarea 仅在编辑时挂载，提交／取消后移除。composition 缓冲期间 Enter 不提交，滚动与重绘只移动同一输入节点；公式引用提示在交互画布绘制。方向／扩选、Ctrl/Cmd 跳连续数据边界、Page/Home/End、TSV copy/cut/paste、Delete、Undo/Redo、填充柄、行列尺寸拖动、筛选／排序、工作表切换均通过会话命令。

批量粘贴、清空、序列／公式填充接 `setCells` 原子事务；尺寸接 `setAxisSize`；数据边界接 `findCellEdge`；四项共享契约由主代理在 Step 2 集成。UI 不保有第二份可变 Tile 数据或几何真源。剪贴板走同步 ClipboardEvent/DataTransfer，适用于 LAN HTTP，不依赖安全上下文 clipboard API；后台复制有 100,000 格显式预算，并取消过期选区读取。该预算限制复制／批量编辑，不限制选区本身。

交互画布显示远端 Presence 呼吸框、建议格与批注角标；审阅支持整支及精确 hunk，会话补偿 direct_commit 的 revertAgentRun。只读／编辑切换保留相同画布。dispose 清理输入节点、订阅、监听、rAF、ResizeObserver、纹理缓存，两个 Canvas 尺寸归零并移除全部挂载 DOM；仅 `disposeSession:true` 时处置宿主会话。

## 定向检查

- `packages/render/tests/workbook-v3-viewport.test.ts`：DWV2 零拷贝／类型／恶意帧与百万行短轨道映射，4 项通过。
- `packages/render/tests/workbook-v3-canvas-browser.test.ts`：真实 Chromium 中两画布、冻结／隐藏／合并／末行、标准 2D 图案／渐变／边框／条形／图标、高 DPR 与销毁，及 sparse richTextCells 逐 run 字体／色彩和正文变更后拒绝陈旧 rich 记录。
- `packages/render/tests/workbook-v3-native-visual.test.ts`：全部标准／扩展图标身份、精确等号／custom／reverse、条长／轴／RTL 与原生主题变量继承，4 项通过。
- `packages/editor/tests/workbook-v3-editor-browser.test.ts`：真实 composition 事件、同输入节点、公式／TSV、原子粘贴／填充补偿、尺寸／数据边界及双模式建议，包含实际 Playwright pointer/keyboard 的双击输入、行列尺寸拖拽和填充柄。
- `packages/editor/tests/workbook-v3-clipboard.test.ts`：多行／Tab／双引号保真与完整批次预算／畸形输入拒绝，2 项通过。

本线 render 类型编译、editor 临时声明映射类型编译、工具 tsc、boundaries、compat 均通过。临时声明只在忽略的 dist 中添加 v3 公共导出，受控共享 index 未改；最终公共接线与正式构建由主代理执行。基础真实 Chromium＋classic Worker 局部样本：100×20 实际源，冷首帧 73.5ms，首读 1 Tile，DOM 13，输入“中文”精确写回，无 pageerror。该样本不是 500,000 行压力验收。

随后使用主代理隔离 staged-core 镜像（仅临时 Vite alias，不覆盖实际 core）运行最终 2 文件／6 项真实 Chromium 回归，全部通过；另 2 文件／6 项纯单元全部通过、0 skipped。固定 OFL Doffi Sans SC（SHA-256 `c56c2b7c06b08610a65bbf52f63bcdffcb8033779c9c671af381613fd260c268`，SIL-OFL-1.1）后，100×20／20 公式的小负载脚本功能闭环通过：冷首帧 76.3ms、编辑重算重绘 3.1ms、模式切换 0.3ms、DOM 15、rAF p95 16.8ms／>25ms 0 帧、热路径主线程＋Worker digest=0；所有 IME／协作／尺寸／填充／筛选排序／末端／销毁布尔断言为真。此小负载样本只证明脚本和交互闭环，未填入 500k 容量指标。

初次小负载中 `scroller.scrollTo()` 尚在 rAF 合帧时 `surface.settled()` 提前返回旧轴窗口，导致新像素断言为空、overall=false。已修为先 flush 当前逻辑位置再等待重绘，并加入末行→原点立即 settled 回归。失败 JSON 保留于本 worktree `.cache/v3-phase3-2/functional-before.json`，最终小负载 JSON 为 `.cache/v3-phase3-2/metrics.json`，交主代理收集。固定字体探针另发现 General 数字被共享 CSS 初始左对齐覆盖，已按第一方 resolver 的 authored／inherit 来源区分，数字右对齐／布尔居中／文本左对齐回归通过；保留 `functional-font-before.json` 与 `functional-general-before.json`。测试公共桥接设为 pre 以确保编辑器与绘制器均读同一最新源，避免 Vite 默认包 dist 抢先解析。缓存仅本实例所有：格式化文字／度量 ≤8192 项且 ≤4Mi UTF-16 单位，图案 ≤128 项；字体加载完成清缓存，dispose 全部清理。

新增原生投影后，纯单元 3 文件／10 项与真实浏览器 2 文件／9 项全部通过、0 skipped。新增浏览器回归硬断言全部 76 个图标实例与 NoIcons 零绘制，theme/tint／正负色／axis／RTL 像素、隐藏行列恰为冻结边界、真实 classic Worker min/max 与 percent 阈值在原子编辑及 Undo 后像素动态恢复。首次接新版 canonical 校验器时，旧测试源把宿主已解析规则存进 shared，8 项因 `Invalid workbook visual rule` 正确拒绝；已将测试源与默认基准统一为 canonical 定义，宿主规则仅由显式 Canvas options 注入。该失败摘要保留于 `.cache/v3-phase3-2/native-contract-before.json`，最终完整浏览器 JSON 为 `native-browser.json`。新版 native-rule 小样本为 100×20／20 公式：冷首帧 90.0ms，编辑重算重绘 5.4ms，模式 0.2ms，DOM 15，rAF p95 16.7ms／掉帧 0，最大绘制 3.3ms，digest=0、diagnostics=[]、全部交互与销毁断言通过。旧样本另存 `functional-pre-native.json`；这些仍是功能样本，不是容量指标。

最终补原生 XML 测试后，真实浏览器为 2 文件／10 项通过、0 skipped；与纯单元合计 20 项。原生 fixture 从受控 `examples/xlsx/01-values-text.xlsx` 加第一方 sheet XML 源重建 ZIP，无新增二进制 fixture：覆盖 legacy min/max 条、percent 总开关与显式 num 类型歧义、x14 signed／border／negative 条、custom Triangles／半 Stars／NoIcons；断言编辑与 Undo 的动态域和像素、非阻断诊断、原生 CF XML 段逐字节保留、导出后真实 Worker 重开值与规则。原生渐变重绘首次出现 1 LSB 色通道量化差，失败原始 JSON 保留为 `native-browser-final.json`；该渐变 Undo 断言允许每通道 1 LSB，实心条／轴／图标仍精确像素比较，最终原始 JSON 为 `native-browser-complete.json`。另补轴尺寸写回后总逻辑滚轴范围 +31px 及 Undo 恢复硬断言；configure 仅位置实际被截断时调度滚动帧，避免尺寸更新反馈循环。

## 基准与验证边界

`node scripts/phase3-2-workbook-ui-benchmark.mjs` 默认仅 stdout 和 `.cache/v3-phase3-2/metrics.json`；临时数据、构建产物和浏览器 profile 均处置。仅显式 `DOFFI_UPDATE_ACCEPTANCE=1` 更新下方测量段。主代理在四线合入后独占串行运行；默认脚本准备 500,000×20 实际值与 5,000 公式，真实 classic Worker 懒加载可见 Tile，Native Playwright wheel 采样 rAF p50/p95 和掉帧，另测编辑重算至重绘、百万行末端、IME、冻结／合并／筛选／排序、原子历史、协作及销毁。热路径 digest spy 直接插入真实实现并同时计主线程与 Worker，必须为 0。

硬门槛保持冷首帧 <2,000ms、编辑重算重绘 <50ms、逐帧绘制 <16ms、DOM <100、rAF p95 <25ms、热路径 SHA=0；帧间隔报告完整样本和 >25ms 数，不删除离群点。未执行精确 Chrome109／Firefox115.40 ESR 或 Excel/WPS 实机；synthetic composition 事件不能替代 OS 输入法实机。本线不宣称全库测试全绿，两项历史基线失败仍见[前轮验收](v3-parallel-acceptance.md)。

<!-- phase3-2-measurements -->

主代理于 `2026-12-04T14:14:14.667Z` 在正式集成源码上独占运行默认基准：500,000×20，共 10,000,000 个实际单元格，5,000 个公式。环境为 Apple M5、Node v24.16.0、Chromium 158.0.8127.108，固定 OFL 字体沿用上文记录；真实 classic Web Worker、DWV2 Transferable 与 Playwright wheel 输入。源 Tile 准备耗时 322.5ms，与浏览器冷首帧计时分别记录。结果 `passed=true`，原始报告为主工作区 `.cache/v3-phase3-2/metrics.json`，将由主代理归档至 `docs/evidence/v3-wave-b/`。

| 项目 | 实测 | 门槛／断言 | 结果 |
| --- | ---: | --- | --- |
| 冷开首帧 | 117.0ms | <2,000ms | 通过 |
| 单元格编辑＋公式重算＋重绘 | 10.2ms | <50ms | 通过 |
| 查看／编辑切换 | 0.3ms | <50ms，同一 Canvas | 通过 |
| 单帧绘制最大值 | 9.3ms | 每帧 <16ms | 通过 |
| rAF 间隔 p50／p95 | 16.7／16.7ms | p95 <25ms，接近 60fps | 通过 |
| >25ms 掉帧数 | 0／360 个间隔 | ≤3 | 通过 |
| 活跃 DOM 峰值 | 15 | <100，无单元格 DOM | 通过 |
| 热路径主线程＋Worker assetDigest | 0 | =0 | 通过 |
| 第 1,048,576 行逻辑跳转 | 精确可达 | 末端命中硬断言 | 通过 |

IME composition 缓冲与同一输入节点、冻结窗格、合并格、填充、轴尺寸、TSV 原子 Undo、筛选／排序、双模式协作接受及回退、工作表切换和 dispose 清零均通过硬断言；`diagnostics`、`errors`、`pageErrors` 均为空。异步过期请求丢弃 2 次，未计作 rAF 掉帧。条件色阶、原生数据条和图标的像素探针均通过，仍保留原始完整帧样本。

正式集成后的 Workbook 定向回归为 13 文件／96 项，0 失败、0 skipped；共享修复覆盖过滤行／自动行高 reset、批量 Undo 单次提交、同会话并发写入历史、x14 独立优先级忽略 id 关联、隐藏列未隐藏宽度保持，以及畸形双 paint-kind 在 CAS 写入前拒绝。实际 LAN HTTP 的 `!isSecureContext` 与 classic 静态 Worker 冒烟已通过。此处只确认 Workbook Sub-Phase 3.2 的已测结果；Word 压力基准竞态仍在处理，整体 Wave B 尚未签收，最终门禁及原始证据由主代理总报告记录。精确旧浏览器、OS 中文输入法及原生 Office 实机边界仍按上文保留。
