# Workbook v3 Sub-Phase 3.2

共同起点：`6daa42b`，独立分支 `feat/v3-workbook-32`。本线只新增 render/editor 的 `workbook-v3` 目录、四份独立测试及本阶段脚本／本文。共享入口、Playground、V1 文件和两项历史失败测试均未改动；没有 push。

## Canvas 与 Worker 几何

`DecodedWorkbookViewport` 以 DataView 直接读取 DWV2 转移背板（含非对齐 subarray），只有 label 表执行必要的 UTF-8/JSON 解码。旧 DWV2 格式保持原样。完整行高／列宽 Fenwick 数组留在 Worker，主线程仅读视口轴窗口与单元格矩形。

`CanvasWorkbookSurface` 只有底层网格与顶层交互两个标准 Canvas 2D。冻结四象限分别裁剪；隐藏和筛选后的零尺寸行列由轴窗口跳过；合并格使用原始锚点和完整逻辑几何。滚动、resize、选区和协作标记不创建单元格 DOM。逻辑滚轴用双精度数保存完整像素位置，轨道始终为视口大小；末行 1,048,575 与末列 16,383 可精确跳转，未构造超过 CSS 高度限制的撑高元素。滚轮、惯性、自绘轨道拖拽和 rAF 合帧共用同一位置；异步返回通过代次校验丢弃过期帧。

绘制复用第一方源 CSS、数字格式／1900 日期／locale、边框 stroke、图案与颜色算法。填充支持纯色、线性渐变和四梯形矩形等色线 path 渐变，图案相位随完整单元格保持；文字支持对齐、换行、旋转、竖排与邻接空格溢出；共边按 native 线型优先级合并，支持斜线。条件格式从 Worker 的 `readConditionalRules` 获取既有第一方规则结果；不可计算项通过 `onDiagnostic` 显式报告，不另建公式引擎或用视口样本冒充全范围统计。

数据条和图标集绘制接受共享样式中的 `visualRules` 扩展（或宿主显式注入的同形只读规则）。数据条保留数值最小／最大、正负颜色与 showValue；图标集保留已解析数值阈值、图标、颜色、反转与 showValue。原生 XLSX 两类规则的导入映射不在本线允许修改路径内；若集成未补齐，不能据此宣称原生 dataBar/iconSet 端到端已验收。

## 输入与协作

`WorkbookV3Editor` 将唯一 textarea 仅在编辑时挂载，提交／取消后移除。composition 缓冲期间 Enter 不提交，滚动与重绘只移动同一输入节点；公式引用提示在交互画布绘制。方向／扩选、Ctrl/Cmd 跳连续数据边界、Page/Home/End、TSV copy/cut/paste、Delete、Undo/Redo、填充柄、行列尺寸拖动、筛选／排序、工作表切换均通过会话命令。

批量粘贴、清空、序列／公式填充接 `setCells` 原子事务；尺寸接 `setAxisSize`；数据边界接 `findCellEdge`；四项共享契约由主代理在 Step 2 集成。UI 不保有第二份可变 Tile 数据或几何真源。剪贴板走同步 ClipboardEvent/DataTransfer，适用于 LAN HTTP，不依赖安全上下文 clipboard API；后台复制有 100,000 格显式预算，并取消过期选区读取。该预算限制复制／批量编辑，不限制选区本身。

交互画布显示远端 Presence 呼吸框、建议格与批注角标；审阅支持整支及精确 hunk，会话补偿 direct_commit 的 revertAgentRun。只读／编辑切换保留相同画布。dispose 清理输入节点、订阅、监听、rAF、ResizeObserver、纹理缓存，两个 Canvas 尺寸归零并移除全部挂载 DOM；仅 `disposeSession:true` 时处置宿主会话。

## 定向检查

- `packages/render/tests/workbook-v3-viewport.test.ts`：DWV2 零拷贝／类型／恶意帧与百万行短轨道映射，4 项通过。
- `packages/render/tests/workbook-v3-canvas-browser.test.ts`：真实 Chromium 中两画布、冻结／隐藏／合并／末行、标准 2D 图案／渐变／边框／条形／图标、高 DPR 与销毁，及 sparse richTextCells 逐 run 字体／色彩和正文变更后拒绝陈旧 rich 记录。
- `packages/editor/tests/workbook-v3-editor-browser.test.ts`：真实 composition 事件、同输入节点、公式／TSV、原子粘贴／填充补偿、尺寸／数据边界及双模式建议，包含实际 Playwright pointer/keyboard 的双击输入、行列尺寸拖拽和填充柄。
- `packages/editor/tests/workbook-v3-clipboard.test.ts`：多行／Tab／双引号保真与完整批次预算／畸形输入拒绝，2 项通过。

本线 render 类型编译、editor 临时声明映射类型编译、工具 tsc、boundaries、compat 均通过。临时声明只在忽略的 dist 中添加 v3 公共导出，受控共享 index 未改；最终公共接线与正式构建由主代理执行。基础真实 Chromium＋classic Worker 局部样本：100×20 实际源，冷首帧 73.5ms，首读 1 Tile，DOM 13，输入“中文”精确写回，无 pageerror。该样本不是 500,000 行压力验收。

随后使用主代理隔离 staged-core 镜像（仅临时 Vite alias，不覆盖实际 core）运行最终 2 文件／6 项真实 Chromium 回归，全部通过；另 2 文件／6 项纯单元全部通过、0 skipped。固定 OFL Doffi Sans SC（SHA-256 `c56c2b7c06b08610a65bbf52f63bcdffcb8033779c9c671af381613fd260c268`，SIL-OFL-1.1）后，100×20／20 公式的小负载脚本功能闭环通过：冷首帧 76.3ms、编辑重算重绘 3.1ms、模式切换 0.3ms、DOM 15、rAF p95 16.8ms／>25ms 0 帧、热路径主线程＋Worker digest=0；所有 IME／协作／尺寸／填充／筛选排序／末端／销毁布尔断言为真。此小负载样本只证明脚本和交互闭环，未填入 500k 容量指标。

初次小负载中 `scroller.scrollTo()` 尚在 rAF 合帧时 `surface.settled()` 提前返回旧轴窗口，导致新像素断言为空、overall=false。已修为先 flush 当前逻辑位置再等待重绘，并加入末行→原点立即 settled 回归。失败 JSON 保留于本 worktree `.cache/v3-phase3-2/functional-before.json`，最终小负载 JSON 为 `.cache/v3-phase3-2/metrics.json`，交主代理收集。固定字体探针另发现 General 数字被共享 CSS 初始左对齐覆盖，已按第一方 resolver 的 authored／inherit 来源区分，数字右对齐／布尔居中／文本左对齐回归通过；保留 `functional-font-before.json` 与 `functional-general-before.json`。测试公共桥接设为 pre 以确保编辑器与绘制器均读同一最新源，避免 Vite 默认包 dist 抢先解析。缓存仅本实例所有：格式化文字／度量 ≤8192 项且 ≤4Mi UTF-16 单位，图案 ≤128 项；字体加载完成清缓存，dispose 全部清理。

## 基准与验证边界

`node scripts/phase3-2-workbook-ui-benchmark.mjs` 默认仅 stdout 和 `.cache/v3-phase3-2/metrics.json`；临时数据、构建产物和浏览器 profile 均处置。仅显式 `DOFFI_UPDATE_ACCEPTANCE=1` 更新下方测量段。主代理在四线合入后独占串行运行；默认脚本准备 500,000×20 实际值与 5,000 公式，真实 classic Worker 懒加载可见 Tile，Native Playwright wheel 采样 rAF p50/p95 和掉帧，另测编辑重算至重绘、百万行末端、IME、冻结／合并／筛选／排序、原子历史、协作及销毁。热路径 digest spy 直接插入真实实现并同时计主线程与 Worker，必须为 0。

硬门槛保持冷首帧 <2,000ms、编辑重算重绘 <50ms、逐帧绘制 <16ms、DOM <100、rAF p95 <25ms、热路径 SHA=0；帧间隔报告完整样本和 >25ms 数，不删除离群点。未执行精确 Chrome109／Firefox115.40 ESR 或 Excel/WPS 实机；synthetic composition 事件不能替代 OS 输入法实机。本线不宣称全库测试全绿，两项历史基线失败仍见[前轮验收](v3-parallel-acceptance.md)。

<!-- phase3-2-measurements -->

最终独占容量测量待主代理串行执行并记录。
