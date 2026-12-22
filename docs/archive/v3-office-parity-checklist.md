# V3 对照 macOS Microsoft Office 的迁移核对表

## 2026-12-13　Mac Microsoft Office 16.114.1 复核

[本地集成验收与实机记录](v3-stage8-acceptance.md)覆盖下列样本。保留早期差异、修复提示、SDK 拒绝和各次原始日志。

| 核对项 | 本次结果 |
| --- | --- |
| Word W31 | SDK 只读、编辑、打印逐页对齐，两个合并表格样本与 grid-off、grid-on 的 Word 原生打印 PDF、SDK PDF 分别为 1、1、6、6 页。未提取新的 Word PDF 行距坐标。前次合并表行距差 0.4 和 0.1 pt 继续保留。 |
| Word W09、W15、W32 | Word 修改首段并保存后，两轮严格重开保留五类控件、水印和图表数据。 |
| Excel X01、X13、X14 | RTL 冻结、命中、输入等在浏览器验证。Excel 实机更改 A2 并保存，计算列、汇总、样式及条件格式严格重开保留。修复汇总行差异数字格式清单后，同一实机样本可由 Node 输出 PDF 和 PNG。 |
| Excel X16 | 由原 `10-modern-threads.xlsx` 生成带兼容占位的导出件。Excel 面板可见两条线程，能回复和保存。修复后的输出保留 B2 已解决、C3 未解决及新增回复，两轮 SDK 重开无重复。未编辑的原始输入保持不变。 |
| PowerPoint P09～P11、P16 | 分开母版主题后正常打开，补齐了演讲者备注。改封面并保存后 SDK 严格读回双母版、版式、背景、主题、表、图表和两页备注。 |

以上实机验证限定于表列样本。早期结果按当时版本保留。

2026-12-13，[阶段 6 演示文稿](v3-stage4-8-wave1.md)的全仓 2266 项、官方 200 页与扩展 500 页通过。Mac PowerPoint 复测发现多母版复用主题文件、备注和原生图表默认值问题。修复集成至 `eab38604`，105 项复核通过。新文件无修复提示，编辑保存后两轮严格重开保留双母版、图表、表格和两页备注。

2026-12-13，[阶段 5 工作簿](v3-stage4-8-wave1.md)已合入本地集成分支。修复后 `b4eca42c` 的 2247 项全仓、千万格 M5、120 轮并发及真实 XLSX 两路打开、编辑、保存和严格重开通过。Mac Excel 16.114.1 复核现代线程、智能表计算列与条件格式，保留首次修复提示、严格重开失败、四项集成回归和 B0 冷适配器计时。

2026-12-13，[Wave 0 协作基础](v3-stage4-8-wave0.md)和[阶段 4 页面及对象](v3-stage4-word.md)已在本地集成分支完成阶段验收。实现 `c0542b6e` 全仓 198 个文件、2175 项通过，M5 三个 Word 样本及 3000 页长会话通过。合并表格行距已接近此前 Microsoft Word 输出，两份网格样本均为 6 页。实机复测另列，保留早期失败和字体缺字记录。

2026-12-12，在 `feat/v3-react-workbench-v1-style` 上从 `fa4aa385` 继续复核。以冻结的 V1 `a0573aacf72074ed021a24d457335e855fabadb9`、[11 月 24～27 日桌面验收原始记录](native-office-macos-acceptance.md)、[三款应用操作对照](playground-office-behavior-audit.md#2026-11-24-macos-桌面界面对照)和[首轮迁移记录](v3-office-parity-migration.md)为准。只对照 Mac 版 Microsoft Word、Excel、PowerPoint。沿用现有 Kernel、渲染器、React 工作台和原生文件编解码入口。

2026-12-12 补记。主线 `798acae8` 之后的 [Mac 实机验收](v3-pre-stage4-mac-acceptance.md)覆盖 M5、原生编辑与重开、三款工作台及新增回归。下方各批历史数字按当时源码保留。

## 从 `b04b84d9` 开始的 Gemini 审查处理

2026-12-12，只处理本批审查清单。沿用当前 Kernel、分块存储、渲染器和工作台。下方 146 条历史追溯、Mac 验收范围和性能门槛保持不变。

| 核对项 | 实现与回归 |
| --- | --- |
| [x] Word 主题、修订和比较 | [Core 回归](../../tests/fidelity/core-contracts/word-review-fixes.test.ts)核对正常输入复用定义、主题叠加后保存重开并接收撤销、粘贴或修订后加拼音、表格后的新增段落。新保存的包仅为受主题覆盖的定义保留还原信息。旧包可读取，旧版已丢弃的原值无法追溯。 |
| [x] Word 目录和字数 | [页面与打印](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts)覆盖未保存的 XE 和 TA、跨页段落、冷分块和固定输入页。面板、域求值与页面复用同一套统计。扩展汉字逐字计数，连字符和撇号可连接单词，独立标点不计词。原来将 5 个分隔符和感叹号当词的用例改为 6 个词，仍核对 22 个非空白字符。 |
| [x] Word 交互和导出 | [工作台](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts)核对 Esc 焦点归属、引文标记空格与多作者、页边距拖动、旋转缩放预览和一次撤销。绘图更新优先定位所属分块，仅写命中的节点。删除检查嵌套文本故事、定义和撤销。处理字号与字符宽度边界，[原生输出](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts)区分新写入的零模糊半径和原生零角度，负角归入一周内。 |
| [x] Word 输入和滚动开销 | 定义更新按寄存器变化触发，页眉页脚按视图引用比较，打开时按所属分块加载。移除同节点重复样式读取、未选中绘图的布局读取和关闭网格时的监听。复用固定页的节点预算、行号前缀和测量时的隐藏标记。查找仅在让出执行时等待，统计按批读冷块。去除默认模板和引文的 JSON 往返，复用自动图文集解析，清理无效标记与锚点分支。 |
| [x] Excel 同步、撤销与重放 | [编辑和同步](../../tests/fidelity/core-contracts/workbook-daily-editing.test.ts)覆盖目录与补偿写入跨越 256 条边界、建议乱序、改名或冻结与样式撤销并发、不同表名和序号的撤销隔离。旧样式按时钟重放，检查 Agent 撤回、索引复用、重开与 [Node 压缩](../../tests/fidelity/core-contracts/compaction.test.ts)。保留外部输入所有权与活动引用校验，去掉内部重复元组复制。 |
| [x] PowerPoint 放映和文字编辑 | [放映回归](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts)核对普通文档及 ShadowRoot 内的焦点恢复，异常退出清理起始页。文字输入按编辑表面复用字体探测缓存。 |

经复核保留的行为包括 V1 通配符 `*` 的最短匹配、批注功能区新建时自动重开面板、放映控件原层级和离屏测量池的 `opacity: 0`。原控件可命中，测量依赖可见性判断。未新增摘要计算或将对象转为整段 HTML、JSON 来比较。

### 交叉审查和复核

两位实施者分别只读审查另一侧及主线程改动。Word 补齐跨页段落标记的实际页码和输入页直接刷新域的冷加载。原 4 个 Chromium 探针复核通过，实耗 8.48 秒。导入和新插入的 XE 都从第 1 页纠正到第 7 页，固定页 NUMWORDS 为 42，INDEX 返回 `Omega, 36`。Excel 补齐关闭建议晚于目录缩减到达、撤销键拼接冲突和错分支、错分块决定的隔离。复核 11/11，实耗 3.05 秒，其中 8 项建议校验单独复核 1.72 秒。浮动图形保留缩放按钮的真实浏览器复核 1.66 秒。

### 本轮 Ubuntu i3 实测

记录在 `.cache/gemini-fixes/`，保留每次退出码、原始输出及实际用时。`.cache/gemini-b04/` 中的修复前复现结果保持不变。

- `24-suites` 按单 worker 执行 72 个文件，406.73 秒。首轮 782/786 通过。浮动对象的缩放按钮在重画中被替换，两项新增固定页测试使用错误的释放接口，另有 520 行计时超限。修复按钮复用和测试中释放固定页的调用后，`25-review` 的 10 项定向回归通过，13.91 秒。`25b-branch` 的 3 项 Excel 校验通过，1.56 秒。
- 520 行大表测量为 432.8 ms，原门槛为 <400 ms。`27-post` 补采原断言之后的功能数据，测量为 765.3 ms，退出码仍为 1。7 项功能核对均通过，共 43 个测量单元、15 页、挂载 174 行、峰值 228 行、10 个重复表头、10 个占位，末行可见。保留原门槛和两次计时结果。
- `26-build` 构建 46.44 秒，`28-boundary` 依赖边界 2.19 秒，`29-compat` 兼容性 3.92 秒，`30-type` 类型检查 38.66 秒，`31-smoke` 三种格式局域网 HTTP 冒烟 9.66 秒，均通过。
- `32-final` 涉及 15 个文件，162.70 秒，235/236。MAC-WORD-14 同一分块的 INDEX 和 TOA 在部分绘制正在等待分块测量时，可能先返回仅含 INDEX 的页面。`37-toa` 用受控时序复现 9/20 次，5.99 秒。整篇测量结束时等待在途绘制再发布最终页面，原断言仍分别覆盖预览、编辑和打印。`38-toa` 相同时序 20/20 通过，5.92 秒，已独立复核。`39-projection` 相关 5 个文件 63/63 通过，52.92 秒。
- `33-anchors` 的 20 项锚点和建议回归通过，2.34 秒。`33-browser` 中，12 个分块测量完成后切换主题，只有切换时全局失效，接着 3 次输入各失效 1 块。`33-groups` 中，修改一幅已加载图形保持只加载 1 块，增加 1 条操作，组合删除后绘图记录清零。`33-x` 见补同步从 256+1 调整为 255+2，`33-real-agent` 见原值 4 经 100、200 后在当前会话及重开撤回均恢复 100。`33-word` 末尾的两个旧正则为脚本内置的历史对照，当前计数以三处实际入口的自动化用例为准。
- 最后一次目录修复后，`40-build` 构建 27.04 秒、`41-types` 类型检查 37.65 秒、`42-boundary` 依赖边界 2.06 秒、`43-compat` 兼容性 4.07 秒、`44-smoke` 局域网 HTTP 冒烟 9.36 秒、`45-ledger` 架构和 146 条映射校验 2.83 秒，均通过。
- `46-summary.json` 按文件取 `24`、`32`、`33-anchors`、`34`、`39`、`45` 的最新结果，合计 74 个文件 806/807 通过，无跳过。唯一失败为上述 i3 计时，汇总保留退出码 1。此为定向回归，未运行仓库全套测试或四项正式 M5 基准。当前源码的 macOS Microsoft Office 和 Apple M5 验收仍待实机执行。

## 从 `c66fc581` 开始的审查修复

本轮复核 [V1 原始位置与 V3 回归](#逐项追溯)共 146 条，保留原 126 条并追加 20 条。新增项目覆盖早于专题日期、仍影响 macOS Microsoft Office 对齐的排印和输入行为。以下是按问题归并的 10 项 P1、4 项 P2 及补充断言。编号只用于对照本轮审查。

### 数据及输出完整性

| 核对项 | 修复和验证 |
| --- | --- |
| [x] P1 · Excel 两页叠印 | [实际 PDF](../../tests/fidelity/macos-1to1/macos-office-output.test.ts)保留块级纸面。解析 `11-print-layout.xlsx` 的 PDF，两页 A4 横向均有重复标题和第几页／总页数，记录 2～45 按顺序各一次。 |
| [x] P1 · 样式目录多次缩短和索引复用 | [同批同步](../../tests/fidelity/core-contracts/workbook-daily-editing.test.ts)依序预检 3→2→1 和 3→2→1→2。仍被另一位作者引用时整批拒绝，保留其颜色。 |
| [x] P1 · 已清除的样式妨碍重开 | [分块重放](../../packages/core/src/workbook-v3/tile-replay.ts)比较同一格的写入时钟、作者和序号。仅允许已被覆盖的历史引用，实际生效的非法引用和损坏快照仍会报错。 |
| [x] P1 · 建议引用已删除样式 | 待审引用阻止撤销。已拒绝或已接受后再撤销的历史建议可保存重开。用 `02-styles-dates.xlsx` [核对原生导出重开](../../tests/fidelity/office-codec/xlsx-chunk-roundtrip.test.ts)后的样式和内容。 |
| [x] P1 · Core 和 Node 重放结果不同 | [Node 合并与压缩](../../tests/fidelity/core-contracts/compaction.test.ts)使用相同的按格判断，保留未确认的日志。覆盖撤销前压缩、直接撤销和批量写入。 |
| [x] P2 · 拒绝撤销和批量打包造成序号空洞 | 按实际发布的操作分配连续序号，重定向历史记录中的写入标识。检查冲突后再次编辑，以及 1,024 格格式和撤销后的确认向量。 |
| [x] P1 · 独立宿主 Excel 字体 | [单独挂载工作台](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts)，首帧前加载一次授权别名，检查绘制字体、替代诊断和撤销历史。移除 Playground 的重复预加载。 |
| [x] P2 · PowerPoint 输出页号 | [PDF 与 Node 报告](../../tests/fidelity/macos-1to1/macos-office-output.test.ts)分别核对 `firstSlideNum` 为 0、7 时的实际文本、页号、页标签和页码域。 |

### Word 与 PowerPoint 显示和交互

| 核对项 | 修复和验证 |
| --- | --- |
| [x] P1 · INDEX／TOA 漏项 | [分块测试](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts)在第二页首段之后放入 Beta。每块 64、4、2、1 段分别核对预览、编辑、打印。新包标明 XE／TA 所在块，老包没有标记时仍能读取。 |
| [x] P1 · 文本框剪贴丢失内部链接 | [复制、剪切、再次复制及原生重开](../../tests/fidelity/office-codec/word-textbox-copy.test.ts)检查 `w:anchor="dest"`、外链、PAGE、表格、手动换行及 90% 字宽。对暂不能重建的嵌套对象，剪切前报错。 |
| [x] P1 · 表外公式及过期缓存 | 保留 `= 2026 \* CHINESENUM3` 和缓存 0，TEMPLATE 也给出错误缓存。核对域节点上的“二千〇二十六”和 `CorpTemplate.dotx`，另测 NUMWORDS、NUMCHARS 和 FILENAME。 |
| [x] P2 · 正文选行和缩放复位 | [页边距选择](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts)通过 V3 逻辑选区操作。覆盖只读、编辑、两种缩放、软折行、拖选、多击与光标。[工作台](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts)核对多页适配后恢复 100%。 |
| [x] P1 · PowerPoint 排印 | [布局占位符和混排](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts)检查圆角、首尾外距、底对齐、36pt 和 54pt 标题的行高，以及适应窗口、文档尺寸、输入和打印的 Calibri、微软雅黑、宋体合成粗体。 |
| [x] P2 · ShadowRoot 内全屏放映 | 普通文档与 ShadowRoot 都从第二页进入真实全屏，从头播放后停止，检查控制条、退出全屏和返回第二页。 |

### 补充断言及边界

- [x] Word 追加扩展汉字及变体选择符、兼容模式 14／15 的第七字换行、AutoFit、双栏重复表头和 0／84pt 双浮动对象。390px 窄屏字体列表不越界，拒绝 10.3，10.5 回显五号，双向 Tab 后正文选区不变。
- [x] [PowerPoint 输入与字形](../../tests/fidelity/workbench-parity/presentation-sdk-workbench.test.ts)使用 Chromium 的真实输入法组合事件。目标内容被完整替换、原有锚点全部丢失时拒绝迟到输入，缩略图完成后冲突提示仍可见。核对字体切换、撤销和重做的截图，另测组内文字拖动的屏幕位移和源坐标。
- [x] 本地撤销只核对带写入标识的单元格。单格撤销时无编辑分块的样式读取从 8,192 次降至 0。远端缩减目录仍检查冷分块。Word 页眉页脚复用同一版本的视图和签名。未新增摘要计算，保留持久化与资源边界的原校验。
- [x] 生产实现使用 V3 Kernel、现有渲染模块和 React 工作台。冻结 V1 提供样例、几何规则和比较依据。C09 仍使用当前批注与建议分支，旧请求和提案工作台继续退役。PPT 审阅页的这一布局差异保留。
- [ ] 真实 Mac 上复验三款 Microsoft Office 和 Apple M5 性能。私有 11 页 PPT 必须用授权原件逐页核对 1280×721 输出、图片加载失败 0、纵向溢出不超过 2px。完整清单见下方实机验收项。

### 本轮本机验证

Ubuntu i3 虚拟机串行执行。`.cache/review-fix/` 保留开发期记录、每次验证的退出码、耗时、截图和原始结果。复现时遇到的类型错误、Tab 焦点丢失、文本框链接丢失、PPT 字体标记缺失、PDF 分页及坐标精度问题都保留了修复前的记录。工作表范围以外的格式请求仍报 `Invalid workbook range`。补画的空白网格只延续视觉，未扩大可编辑的数据范围。

- `33`～`37` 依赖边界、兼容性、类型与 LAN HTTP 通过。全仓 `pnpm exec vitest run --maxWorkers=1` 用时 852.16 秒，189 个文件，2,058／2,059 项通过，无跳过。唯一失败是 Word 520 行表格的 `511.60000002384186ms`，原门槛为低于 400ms，退出码 1。
- `38` 单独采集同一场景在计时断言之后的七项功能结果。43 个测量单元、15 页、挂载 174 行、峰值 228 行、10 个重复表头、10 个占位符，末行可见。七项均满足，耗时 `771.8999999761581ms` 仍超标，退出码 1。保留两次计时失败，未改门槛、负载或原断言。
- `39`～`43`、`46`、`48` 最后调整网格画笔、逐个检查 Word 域节点、收紧 PowerPoint 拖动位移断言后，构建、边界、兼容性、类型和 LAN HTTP 均通过。专项回归 9 个文件 82／82 通过，另加的 XLSX 建议撤销导出用例随原生往返套件 27／27 通过。
- `47`、`49` 按文件取上述各轮最后一次测试结果，189 个文件共 2,059／2,060 通过，唯一失败仍为 520 行计时。冻结 V1 的 34 个文件、178 个行号已核实。146／146 条记录匹配 305 个实际通过的测试标题，所在 38 个文件 460／460 项通过。标题数用于追溯，不能单独证明每个视觉状态一致。

#### 同机截图复核

`44`、`45` 用本机 Chromium 在 1440×1000 下重拍 14 组公开样例，无页面异常。复用前一批冻结 V1 的同状态截图，记录整页任一 RGBA 通道不同的像素占比。详见本机 `.cache/review-fix/compare.html` 及 `pixels.json`。以下五组展示主要变化。

| 状态 | 修复前 | 修复后 |
| --- | ---: | ---: |
| Word 连续视图 | 56.456% | 1.363% |
| Word 连续视图转只读 | 63.798% | 0.839% |
| Excel 开始 | 18.953% | 13.468% |
| Excel 放大一次 | 20.171% | 22.002% |
| PowerPoint 放映第二张 | 3.000% | 1.619% |

Excel 补画空白网格后初始视图差异减小，放大后差异增加 1.831 个百分点。列宽、网格位置和滚动条仍有偏差。PowerPoint 审阅区保留 V3 协作界面。本轮对比不能证明整套工作台已达到逐像素一致，也不能代替 macOS Microsoft Office 实机验收。

## 从 `1644dae2` 开始的断言复核

**此历史批次定位了 126 条记录。** [逐项追溯](#逐项追溯)按 V1 测试、实现或验收记录给出原始行号，同时列出 V3 的检查结果。55 条直接比较原场景中的结果，32 条把组合场景拆到不同层或多个用例，39 条补充 V3 的持久化、并发及宿主边界。三类数量按映射统计。参数化测试、共享断言和一个用例内循环的多个输入分别计数，不能把 126 当成独立测试总数。

### 补齐的断言与修复

- [x] Excel 在未改动的 `01-values-text.xlsx` 放大到 125% 后点击 B1。缩放、点击不增加修订，Ctrl+Enter 输入 `=2*9` 后仅增加一次，显示 18，缩回后名称框和选区仍为 B1。保留 `02-styles-dates.xlsx` 的 Enter 路径。
- [x] Excel 的十二种格式逐项检查两格内容和原生格式。每次撤销后用新会话加载所有分块，对比单元格、公式、字符串、样式、主题和全部资源字节，再导出 XLSX 并重开。比较排除协作时钟、目录版本戳，统一缺省空集合与隐含主题。V1 排除版本清单后比较文档源，原生 XML 的前缀或排列可随重写变化。
- [x] 该检查复现了撤销后导出报 `Unknown style ID`。样式目录缩短后，旧操作或已压入快照的写入仍可能引用删除的样式。现在按同一格的逻辑时钟、作者和序号核对最终写入，只有被覆盖的旧引用可通过。普通快照解码仍严格检查样式。单格、1,024 格批量写入、冷分块、重做、丢失或过期撤销及协作者独立复用样式均有回归。
- [x] Word 固定宽度居中形状曾按原始偏移参与组合，组合宽度只有 90pt，实际应为 237.65pt。现同时使用渲染后的对齐位置和原生尺寸。两种宽度分别核对 125% 下的组合、解组、撤销、重开及只读几何。
- [x] Word 公开命令单独走只读、编辑、再只读三次查找和统计，逐次对比正文、样式、版本向量及历史。另查跨格式命中、匹配数、大小写和选区。现代批注增加两轮严格重开，核对表情锚点、多段粗体回复、作者、UTC 日期、状态和持久 ID。
- [x] PowerPoint 放映按钮在宿主中曾出现浅色文字配浅色背景。恢复深色背景、上方退出和下方翻页。实测按钮前景背景、相对画布的位置、禁用状态、翻页和退出。
- [x] 清单检查覆盖测试回调内的断言或共享尺寸检查、独立的附加用例、V1 固定提交路径与 V3 目标文件。移除能匹配整份文件的 `MAC-` 入口。静态检查只能拦截入口缺失、跳过和空测试。每条实际比较的内容记录在最后一列。

### 视觉对照

在 Ubuntu Chromium 上分别构建冻结 V1 和当前分支。使用同一份公开输入、相同视口、设备像素比 1 和中文区域设置。样例为 `01-text-numbering.docx`、`02-styles-dates.xlsx` 和 `13-multi-slide.pptx`。可在本机打开 `.cache/priority-one/compare.html` 拖动滑块比较 49 组页面，原图、尺寸和逐组差异在同目录的 `shots/`、`metrics.json` 和 `pixels.json`。报告含 98 张内嵌截图，已用浏览器逐张解码并验证切换和滑块。V3 单侧的工作表“格式”标签没有对应截图，未纳入配对。

下表为两张整页截图中任一 RGBA 通道不同的像素占比，保留字体抗锯齿、光标、宿主命令及滚动条差异。仅用来定位差异，不作为通过阈值。这里没有 macOS Office 截图。

| 状态 | 1440×1000 | 768×960 | 观察 |
| --- | ---: | ---: | --- |
| 首页 | 0.262% | 0.488% | 标题区入口不同 |
| Word 开始 | 2.049% | 3.614% | 纸张和正文位置接近，样式库、状态栏和按钮细节不同 |
| Word 纸张只读 | 3.202% | 6.169% | 从纸张编辑直接切换，保留纸张外框 |
| Excel 开始 | 18.953% | 22.907% | V1 继续绘制空白网格，V3 在已用区外留白，列宽及滚动条也有差异 |
| PowerPoint 开始 | 3.195% | 7.255% | 缩略图、批注和命令状态不同 |

其他桌面场景仍有明显偏差。Word 连续视图为 56.456%，从连续视图切到只读为 63.798%，V1 保留居中纸宽与边距，V3 按视口宽度排版。Excel 放大后为 20.171%。PowerPoint 审阅页为 26.200%，涉及 V1 的审阅区域和画布纵向位置。放映第一页修复前后从 25.318% 降至 0.442%，第二页从 28.026% 降至 3.000%，图表标题、图例和轴标签仍需按原生来源核对。49 组均有不同像素。后续可先核对连续视图的纸宽和 Excel 空白区的可操作范围，再处理审阅区和图表。保留阶段 4～8 尚未启用的命令和下方实机验收项。

### 代码与性能复核

- Excel 正常分块只解码一次。仅发现旧样式引用时才建立按格比较的临时表。撤销缩短目录时检查已加载分块，远端缩短目录仍需核对冷分块。大范围撤销的扫描成本留给 M5 实测。
- Word 复制对象时按需建立文字故事索引，优先查所属分块。多选组合只遍历一次已挂载对象，拖动开始不重复查询同一个对象的画框。
- PowerPoint 放映保留状态与按钮引用，不在每次刷新时查询控件。可播放页列表仍按当前隐藏状态生成，长演示文稿的耗时需要独立验证。

### 本机回归记录

最终源码在 Ubuntu i3、Node 24.13.0、Chromium 156.0.8078.4 验证。日志均在本机 `.cache/priority-one/`，未将截图或构建产物加入版本库。

| 核对项 | 结果 | 记录 |
| --- | --- | --- |
| 构建、依赖边界、兼容性、完整类型 | 通过，保留 Vite 大块提示 | `29-build.log` |
| 同尺寸页面复拍、交互报告与 LAN HTTP | 49 组可交互对比，三种工作台均正常打开、保留画布、下载，浏览器无报错 | `30-final-visual.log`、`30-smoke.json` |
| 冻结来源和 V3 测试逐条核对 | 28 个冻结文件的 151 个行号已核对。126／126 条映射匹配 279 个不同的测试标题，所在的 36 个目标文件共 434／434 项通过 | `31-final-audit.json`、`31-audit.log` |
| 最终全仓串行执行 | 187 文件，2,025／2,026 通过，无跳过。退出码 1，唯一失败是 Word 520 行表格测量 437.6999999284744ms，要求低于 400ms。原有 Workbook 单次解码、零摘要和零编码检查通过 | `31-final.log`、`31-final.json`、`31-final.exit` |

最终全仓命令为 `pnpm exec vitest run --maxWorkers=1 --reporter=verbose --reporter=json --outputFile.json=.cache/priority-one/31-final.json`，real / user / sys 为 835.62 / 847.81 / 93.00 秒。下列中间结果保留用于追溯，未合并进最终统计。

首次全仓串行执行在第 25 个文件后收到 SIGTERM，`16-full.log` 保留了 520 行表格实际耗时 458.10000002384186ms，要求低于 400ms。按 Vitest 清单续跑其余 162 个文件并复查 Workbook 内核，`19-remaining.json` 记录 163 文件、1,542 项通过。按文件去重后，阶段性结果为 187 文件、2,024／2,025 通过。这次合计不含稍后增加的压缩快照测试。

快照校验加入后的全仓串行结果为 187 文件、2,024／2,026 通过，见 `26-final.json`。保留以下两项失败及处置记录。

- 普通冷加载绕开原解码入口，原有的单次解码检查收到零次调用。已恢复无日志或无目录版本的严格解码路径，只在两者都存在时检查快照中的补偿。原测试未改，`28-core.json` 的 53 项全部通过，含无新增摘要或编码、单格和批量操作、快照压缩与协作冲突。
- Word 的 520 行表格测量为 454.60000002384186ms，仍高于原门槛。另用相同场景采集所有结果，见 `27-observation.json`。该次耗时 774.3999999761581ms，退出码 1。七项功能条件分别为 43 个测量单元、15 页、末次挂载 174 行、峰值 228 行、10 个表头、10 个占位行、可见第 520 行。单独观察的结果不计入正式测试通过数。

保留原始失败。Excel 导出失败见 `02-excel.log`，原生 XML 重写差异见 `03-excel.log`，Word 固定宽度组合失败见 `09-alignment.log`，新增阅读测试误用等待接口见 `13-reading.log`，压缩快照失败见 `20-compacted.log`。V1 初次构建堆内存不足见 `01-frozen.log`，调大构建进程的堆后通过。首轮截图脚本未能用 Escape 关闭 V3 字体窗口，后续用“取消”退出并补拍，初次记录保存在 `shots-initial/`。

## `1644dae2` 验证记录

在 `60aa901a` 上补齐 6 项已复现的功能差异。原有 120 条映射和 435 项通过记录保留在下文。新增 6 条来源映射，覆盖 4 项 Word 操作和 2 项 PowerPoint 放映行为。

### 追加核对的六项功能

- [x] Word 的空白形状可创建首个文字段落。创建和首次输入可分别撤销，重新进入不会重复创建。已核对 DOCX 文字内容与 SDK 重开。
- [x] Word 形状格式选项卡提供“编辑文字”。导入文本框在原处进入编辑，关闭属性窗口和退出文字编辑不移动纸张。
- [x] Word 可跨段落和分块多选复制。各副本跟随各自原对象，横纵各偏移 12pt，使用独立文字内容。一次撤销恢复全部段落，任一目标段落失效时整批不写入。
- [x] Word 组合和解组按渲染器提供的原生点数处理相对尺寸与对齐位置。操作前的百分比和对齐方式可一次撤销恢复。已核对缩放、只读与编辑几何、原生导出重开和过期版本拒绝。
- [x] PowerPoint 放映忽略带修饰键的导航。Chromium 验证 Meta+右箭头、Alt+PageDown、Ctrl+Home 均未翻页或拦截默认操作。Mac 实际键盘留待实机确认。
- [x] PowerPoint 放映标题栏显示当前序号、可播放总数及页名。普通放映跳过隐藏页，显式从隐藏页开始时计入该页，退出移除标题栏并返回原编辑页。

该批次留出的 Excel 缩放和数字格式撤销断言均已在上方复核中补齐。

本轮在 Ubuntu i3 上核对 126 条映射的 V1 路径和 V3 测试入口。新增 6 条映射逐一匹配本轮实跑结果，两项放映行为共用同一条浏览器测试。另有两条 [Kernel 回归](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts)覆盖跨分块复制、目标失效零写入、重复进入文字编辑和过期几何拒绝。

| 检查 | 结果 | 本机记录（`.cache/mac-parity-fixes/`） |
| --- | --- | --- |
| 构建、边界、兼容性、完整类型 | 通过，保留 Vite 大块提示 | `10-build.log` |
| 相关测试串行执行 | 14 文件，281／281 通过，无跳过。含三格式公开样例往返、工作台、绘图、放映和清单检查 | `11-final.json`、`11-final.log` |
| LAN HTTP 冒烟 | 三种工作台均能打开、保留画布和下载，浏览器未报错 | `12-lan.log` |

本轮未重跑全仓或调整性能门槛。下方全仓结果和 520 行表格的 i3 计时失败属于前一批次。

## `60aa901a` 验证记录

### 原有核对内容

| 范围 | 检查方法与通过标准 |
| --- | --- |
| Word 纸张与分页 | 预览和编辑分别跳到分节样例的第二页与长文档第三页。长文档的 40 段在两个模式和打印中按序各出现一次，手动分页前后文字落在不同页。 |
| Word 阅读与输入 | 只读状态可查找上一处和下一处、定位标题、统计全篇，核对包含汉字、代理对、跨格式文字的 UTF-16 范围。切换连续、草稿、纸张视图不写入历史。跨页输入法提交、打印和原生文件均保留源文字。 |
| Word 窗口 | 段落窗口宽 580px，按当前字号核对 1.5 字符和 1.2 行，支持取消和一次撤销。字体窗口拒绝 601%，由 125% 改为 75%，双下划线颜色写入 DOCX 并重开核对。 |
| Word 对象 | 选择窗格按故事、层级和前后顺序列出，核对 Shift 多选、方向键、父子去重、12pt 复制偏移、删除、撤销、解组、图片裁剪与图表标题。对象菜单使用当前编辑会话的剪贴板。 |
| PowerPoint | 普通编辑可到隐藏页。用 13-multi-slide 从头和当前页放映，验证按键、前后按钮、焦点、退出回到原页和历史不变。单独检查显式从隐藏页启动。 |
| Excel | 125% 时点击 B1 输入 `=2*9` 得 18，缩回核对选格。12 种数字格式逐项写入、重开、撤销。验证桌面重存元数据、五组非法输入和合并区域首行／列删除。路径提示不得进入新存储或旧残留的输出。 |
| 共享工作台 | 1920×1080 下标题栏、选项卡、功能区分别为 40、32、74px，粘贴图标 32px。Word 字体组 375px、段落组 338px，窗口缩到 1100px 时折叠样式库。 |
| 原生编解码 | 公开的 9 个 DOCX、16 个 PPTX、16 个 XLSX 均走独立输入、原生导出和 SDK 重开。另核对 Word 分页符、Excel 线程与人员部件。 |

### 原有本机验证及限制

Ubuntu x86_64、Intel Core i3 虚拟机、Node 24.13.0、Chromium。下表中的日志名均相对于本机的 `.cache/macos-office-completion/`。保留此前 `.cache/macos-parity/` 和 `.cache/macos-office-audit-fa4aa385/` 的原始记录。测试通过情况以代码与实际执行结果交叉核对，不根据文件名推断功能完成。

| 检查 | 结果与证据 |
| --- | --- |
| 初次全仓 | `full-1.json` 记录 187 文件，2,001／2,007 通过。5 项 Word 功能失败涉及封面日期、缩放文字装饰、长段落和表格跨页输入法及打印文本。另有 520 行表格计时 502.39999997615814ms，原要求低于 400ms。 |
| 修复与复跑 | 离屏测量可见性修正后，中西文间距和禁则连接符会混入文本。改为 CSS 生成内容。固定首段时，新测出的图片和图表可追加到同一张纸上，保留原输入节点。`full-2.json` 中 5 项功能失败均已修复，187 文件共 2,008／2,009 通过，无跳过。唯一失败仍为 520 行表格，465.59999990463257ms，退出码 1。计时后的断言未执行。 |
| 独立宿主和 Excel 补测 | 全仓复跑后追加双实例隔离和 Excel 弹窗／公式栏操作。修复焦点留在正文时 Esc 无法关闭颜色菜单的问题。此后针对受影响工作台和清单回归再跑，6 个文件共 83 项通过，记录在 `final-ui.json`。 |
| 专题汇总 | 检查冻结版本的源路径，按 V3 文件、标题与实际执行状态核对 120 条映射。36 个文件的 270 项去重测试直接匹配。加上这些文件中的其他回归、PPT 页码和组合输入、Word 跨页输入及完整布局、清单与架构检查，共 41 个文件 435／435 项通过，无跳过。明细见 `check-topic-results.csv`，统计见 `combined.log` 和 `mapped-final.log`。复跑过的文件仅计最后一次完整文件结果。 |
| 构建及宿主 | `pnpm build`、`pnpm check:boundaries`、`pnpm check:compat`、`pnpm typecheck:built`、`node scripts/v3-wave-b-smoke.mjs` 全部通过，分别保留 `final-*.log` 与退出码。构建保留 Vite 大块提示。全仓包括独立 JS、React 19 与 Node 安装包消费。 |
| 本地复验包 | `macOS-Office-v3-checks.zip` 收录 41 个公开样例的 V3 输出及 7 个合成文件，另附说明与 SHA-256。均由当前 SDK 重开，未加入私有文档或本地字体。该包及原始日志只放在本机忽略目录。压缩包 SHA-256 为 `f8ab498d8c835ddcccd93d0dda6f2a379f2f3dbf99cae98532490747f304da98`。 |
| 补充 XML 检查 | 对上述 48 份导出件中识别出的 WML、PML、SML、DrawingML、图表和表格绘图共 245 个 XML 部件执行官方 Transitional XSD 校验，分别涉及 Word 60、PowerPoint 105、Excel 80 个部件。首次通用检查 24 个 Excel 部件因 `xml:space` 报错。按冻结 V1 的 `scripts/check-xlsx-output.py` 单独核验文本节点、空格属性、批注 UID 与兼容声明后，仅从验证副本中移除这些属性。其余格式按兼容声明处理可忽略项和回退内容。245 个验证副本均通过。保留 `schema-4.log` 和 `schema-5.log`，未修改源文件或 XSD。此检查不覆盖所有包关系、专有扩展或桌面应用行为。 |

上述版本的绘图组合仅支持固定尺寸。追加修复后，组合仍要求同段落、同一坐标系的浮动对象，相对尺寸或对齐位置需有当前页面的测量结果。跨段落复制独立于组合。对象剪贴板仅在当前会话内使用，复制文本框支持普通段落，含嵌套对象或原生链接的复杂内容会被拒绝。字数统计按正文逻辑段落计算。上述检查未运行 macOS Office 或四项 M5 基准，不构成所有状态逐像素一致的证明。

### 本轮命令记录

耗时单位为秒，顺序为 real / user / sys。阶段性的失败日志原样保留。首次全仓、修复后全仓和追加检查是独立运行。

| 日志 | 退出码 | 耗时 |
| --- | --- | --- |
| `full-1.log` | 1 | 806.30 / 824.48 / 90.52 |
| `full-2.log` | 1 | 813.26 / 823.74 / 90.55 |
| `final-build.log` | 0 | 19.20 / 31.14 / 2.04 |
| `final-boundaries.log` | 0 | 2.12 / 3.35 / 0.17 |
| `final-compat.log` | 0 | 4.01 / 5.58 / 0.26 |
| `final-types.log` | 0 | 37.23 / 56.21 / 2.20 |
| `final-ui.log` | 0 | 117.36 / 100.26 / 13.29 |
| `final-lan.log` | 0 | 9.36 / 7.93 / 1.60 |

### 复跑专题

在仓库根目录使用项目的 Node 与 pnpm 环境。以下命令从清单取得目标测试文件，并包括额外的 PPT 派生页码与极小组输入、Word 输入固定节点、完整布局和清单／架构检查。

```bash
pnpm build
node --input-type=module <<'JS'
import { spawnSync } from "node:child_process"
import { macosParityCases } from "./tests/office-parity-v3/manifest.ts"
const targets = new Set(macosParityCases.map(entry => entry.newPath))
const run = spawnSync("pnpm", [
  "exec", "vitest", "run", "--maxWorkers=1", ...targets,
  "tests/office-parity-v3",
  "packages/core/tests/workbook-daily-editing.test.ts",
  "packages/node/tests/compaction.test.ts",
  "packages/editor/tests/macos-presentation-review.test.ts",
  "packages/editor/tests/word-pin-fragments.test.ts",
  "packages/render/tests/word-complete-layout.test.ts"
], { stdio: "inherit" })
process.exitCode = run.status ?? 1
JS
```

## macOS 后续验收

2026-12-12 在同一台 M5 上按下列项目核对。[实机记录](v3-pre-stage4-mac-acceptance.md)列出版本、样例、文件摘要、原始失败、修复和局限。勾选表示已执行所列检查，差异仍按实测保留。未勾选项注明缺口。原件、输出及本地字体留在仓库外或忽略目录。

- [x] Word 打开导出的 `02-table-merges.docx`，插入文字并保存。SDK 严格重开保留文字、三行及两种合并。两端 PDF 均为一页 A4，行高仍有偏差。
- [ ] Word 的 `08-comments-revisions.docx` 无恢复提示，范围批注、两项修订、编辑重存和 SDK 再开已核对。另测回复样例。点批注、已解决标签的原生交互仍待完整复核。
- [ ] Word 对照分页符、分节、字体缩放、兼容模式 14／15 缩进、默认表样式、行高、浮动文字、网格和居中绕排。28 组 PDF 中 26 组页数相同，两组混排样例分页有差异，标题导航及字体回退仍需复核。
- [ ] Word 两轮功能样例已核对原生显示、改字、重存、域、保护、字符特性和 PDF。形状首次输入、跨段落复制、相对尺寸组合与解组、隐藏对象、批注、引文、主题、模板、艺术字、图文集、目录及系统输入法仍缺逐项原生操作证据。
- [x] PowerPoint 编辑保存 `01-rich-text.pptx` 和 `12-modern-comments.pptx`，SDK 重开并再导出。原生面板显示线程与回复。修复备注母版主题后，`10-notes.pptx` 与 `13-multi-slide.pptx` 无修复提示。后者已核对从头、当前页、隐藏页、标题栏、修饰键导航和退出。
- [ ] PowerPoint 已将授权 11 页原件的当前预览逐页对照 11 月同机 1280×721 原生 PNG，检查字体、文本框、页码、组合与细线。Mac 上检查 Apple Color Emoji 字体链。幻灯片原尺寸与打印纸分开记录，仍缺本轮同条件原生打印和字形栅格对照。
- [x] Excel 在 `04-formulas-names.xlsx` 写入 D50 为 123、E50 为 `=D50*2`，保存后 SDK 核对公式与缓存 246。两份独立 B2:D4 样例删除首行或首列，内容、引用错误和收缩范围均已复核。
- [ ] Excel 现代线程实机未通过。`10-modern-threads.xlsx` 源件、导出件的批注面板均为空。编辑导出件重存后线程部件消失，保留 11 月和本次结果。
- [x] Excel 的 `11-print-layout.xlsx` 显式选 A4 横向，预览两页。核对原生 125% 显示、公式栏与格式窗口，内置浏览器复核一万行样例 125% 命中 B1、六页签及字体菜单自动化截图。
- [ ] 三款工作台已在本机抽查外框、预览与编辑切换、键盘、字体和对话框。截图、原生观察及差异分别记录。浏览器输入法事件不能证明系统中文输入法和所有桌面状态通过。
- [x] M5 实测 520 行表格 233.1 ms，小于 400 ms，后续七项断言均通过。Workbook、Presentation 和 Node 原基准通过。
- [ ] Word 基准未全过。目录变体 708.8 ms 达标，原文件段落样式 64.8 ms 超过 50 ms 门槛，保留首次目录超时和中途浏览器退出。

### 050235e1 后的补充验收

2026-12-12 在 `feat/v3-pre-stage4-office-fixes` 复测。上方是前一批的原始结果。本轮[分段计时、运行记录及范围](v3-pre-stage4-mac-acceptance.md#050235e1-后的阶段-4-前修复与复测)保留了开发失败和复测过程。

- [x] Word 同一候选池先恢复正文、再冷测带固定行高表格的块。横向字宽跨页、预读、主题作用域、字体就绪、按块失效和局部样式清理均有回归，复用与全冷测的度量、片段一致。重排单元预算仍为 32 MiB。
- [x] 浏览器混排回归覆盖多行末行跨栏、混合字号跨页和重复表头的预留区。保留分栏单行守卫。此前 `grid-on`、`grid-off` 的原生 PDF 差异仍待实机复测。
- [x] PowerPoint 共用主题样例经两轮兼容导入、原生导出和校验重开，两个主题都保留原生格式及对象默认值，五类表面的主题引用指向对应项。本轮未新增 PowerPoint 实机打开证据。
- [x] 构建、边界、兼容、完整类型和 5 文件 109 项定向回归通过。Core CRDT fuzz 7/7，LAN HTTP Smoke 通过。
- [x] 全仓 `--maxWorkers=1` 通过 190 文件、2109/2109。首次全仓缺少 `pdftotext` 命令的 3 项失败已保留，补齐进程 `PATH` 后按原命令复测。520 行原测试另行运行，内部耗时小于 400 ms，后续七项断言均通过。
- [x] Apple M5 的 `phase2-4` 退出 0，`realOriginalMeasured: true`。1760 页合成源、外部原件、661 项目录内存变体的样式分别为 16.1、30.0、37.1 ms。合成源和变体的目录刷新为 442.0、711.7 ms，原件无目录域。完整流程峰值 DOM 分别为 6406、3394、7968，变体距上限仅 32 个节点。
- [x] 同机串行运行 `phase3-2`、`phase4-2`、`phase5-1` 均退出 0。Workbook 视口绘制最大 4.9 ms，Presentation 帧间隔 P95 为 16.7 ms，Node 三类大纲和三条输出流程均完成。四项基准的 15 个热路径摘要计数均为 0。原始报告、退出码、计时和失败记录见本机 `.cache/pre4-fixes/`。16 个脚本与基线一致。

## 逐项追溯

点击编号可查看原始场景和变体数，点击 V1 行号可查看冻结源码或原始验收记录，点击测试名可查看当前断言。表内“通过”仅表示 Ubuntu 上实际匹配的 V3 用例全部通过。一条 V1 组合用例可以由多个 V3 用例覆盖，多条来源也可以共用一个回归。标题匹配只检查测试有执行，具体行为以各测试断言及上面的实机清单为准。

| 映射编号 | 核对内容 | V3 测试 | 本地结果 | V1 位置 | 断言复核 |
| --- | --- | --- | --- | --- | --- |
| [MAC-WORD-01](../../tests/fidelity/macos-1to1/manifest.ts#L6) | 首轮 Word 页面、字效、拼音、公式和批注渲染 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L170](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L170) | 直接 · 纸色、行号、首字大小、拼音、括号、反射和公式结果 500，检查源文档与历史 |
| [MAC-WORD-02](../../tests/fidelity/macos-1to1/manifest.ts#L14) | 第二轮模板、艺术边框、艺术字和域渲染 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L319](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L319) | 直接 · 边角不相交、图片编号、渐变与阴影、两栏索引、引证引导线及域结果 |
| [MAC-WORD-03](../../tests/fidelity/macos-1to1/manifest.ts#L22) | 表格缩进、样式继承、首格边距与兼容模式 14／15 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L12](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-table-indent-cases.ts#L12) | 直接 · 样式与首格覆盖分别扣除 7pt、5pt，模式 15 保持原值，核对 RTL、输入撤销和重开 |
| [MAC-WORD-04](../../tests/fidelity/macos-1to1/manifest.ts#L30) | 内置表格样式、默认值和自定义值 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L11](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-table-default-cases.ts#L11) | 直接 · 核对缺省与自定义内边距，模式 14 负缩进、15 归零 |
| [MAC-WORD-05](../../tests/fidelity/macos-1to1/manifest.ts#L38) | 精确行高与最大底边距 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L153](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L153) | 分项 · 逐行比较精确高度与单元格上下边距，另测输入和连续修改后的撤销 |
| [MAC-WORD-06](../../tests/fidelity/macos-1to1/manifest.ts#L46) | 行级例外共用网格 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L11](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-row-exception-scope-cases.ts#L11) | 分项 · 逐行核对合并、缩进与对齐的网格坐标，删除首行后再测宽度和撤销 |
| [MAC-WORD-07](../../tests/fidelity/macos-1to1/manifest.ts#L54) | 浮动表格的单元格范围和物理原点 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L146](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-floating-compatibility-cases.ts#L146) | 直接 · 表内外锚定的 x、y、160×100pt 边界和文字避让，含前置行 |
| [MAC-WORD-08](../../tests/fidelity/macos-1to1/manifest.ts#L62) | 形状内文字的默认边距 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L132](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-floating-compatibility-cases.ts#L132) | 直接 · 默认侧边 7.2pt、顶边 3.6pt 与显式零值分开核对 |
| [MAC-WORD-09](../../tests/fidelity/macos-1to1/manifest.ts#L70) | 外部文件中的浮动文字、字体与编辑 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L109](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-floating-compatibility-cases.ts#L109) | 分项 · 隐藏对象、缩放、中文可编辑文字与 36pt 横坐标，输入路径另见 UI-08 |
| [MAC-WORD-10](../../tests/fidelity/macos-1to1/manifest.ts#L78) | 默认单倍行距和显式单倍行距 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L99](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L99) | 直接 · 按行比较缺省和显式单倍的高度、行框及有限值 |
| [MAC-WORD-11](../../tests/fidelity/macos-1to1/manifest.ts#L86) | 居中绕排配合段落对齐 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L10842](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L10842) | 直接 · 按段落对齐和网格变体验证左右均有文字且不压住对象 |
| [MAC-WORD-12](../../tests/fidelity/macos-1to1/manifest.ts#L94) | 浮动文字继承所在节的行网格 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L70](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L70) | 直接 · 15.6pt 网格倍数、20pt 固定值及关闭吸附时的独立基线 |
| [MAC-WORD-13](../../tests/fidelity/macos-1to1/manifest.ts#L102) | 双删除线、下划线、隐藏文字和高级字符属性 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L83](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L83) | 直接 · 分别检查删除线、下划线颜色、隐藏宽度、上移、字框与字形特性 |
| [MAC-WORD-14](../../tests/fidelity/macos-1to1/manifest.ts#L110) | 索引与引证目录的页面几何 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L319](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L319) | 扩展 · V1 只检查栏数与引导线，V3 在每块 64、4、2、1 段时分别核对只读、编辑和打印的 1、2 页标签 |
| [MAC-WORD-15](../../tests/fidelity/macos-1to1/manifest.ts#L118) | 数字及中文数词等域开关 | [macos-word-fields](../../tests/fidelity/macos-1to1/macos-word-fields.test.ts) | 通过 | [L14](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/tests/word-fields-wave2.test.ts#L14) | 直接 · 对照数值格式、负数、零、大小写与中文数字的字面结果 |
| [MAC-WORD-16](../../tests/fidelity/macos-1to1/manifest.ts#L126) | IF、COMPARE、SYMBOL 运算 | [macos-word-fields](../../tests/fidelity/macos-1to1/macos-word-fields.test.ts) | 通过 | [L31](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/tests/word-fields-wave2.test.ts#L31) | 直接 · 保留分词、分支比较、通配与十进制和十六进制字符结果 |
| [MAC-WORD-17](../../tests/fidelity/macos-1to1/manifest.ts#L134) | 多级 XE 与 INDEX 页码合并 | [macos-word-fields](../../tests/fidelity/macos-1to1/macos-word-fields.test.ts) | 通过 | [L49](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/tests/word-fields-wave2.test.ts#L49) | 直接 · 多级排序、页码 1–3 合并及交叉参照文字 |
| [MAC-WORD-18](../../tests/fidelity/macos-1to1/manifest.ts#L142) | TA 与 TOA 按类别组织 | [macos-word-fields](../../tests/fidelity/macos-1to1/macos-word-fields.test.ts) | 通过 | [L73](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/tests/word-fields-wave2.test.ts#L73) | 直接 · 长引文、分类标题与重复引用的 passim |
| [MAC-WORD-19](../../tests/fidelity/macos-1to1/manifest.ts#L150) | 中文字体与自动行高 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L120](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L120) | 直接 · 中文字号、两行自动高度、相邻行与 1.5 倍行距，含输入撤销 |
| [MAC-WORD-20](../../tests/fidelity/macos-1to1/manifest.ts#L158) | 表格物理边距与传统 DOCX 回写 | [macos-word-layout](../../tests/fidelity/macos-1to1/macos-word-layout.test.ts) | 通过 | [L41](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-table-indent-cases.ts#L41) | 直接 · 物理左边距只计算一次，24px 与清零后分别核对 |
| [MAC-UI-01](../../tests/fidelity/macos-1to1/manifest.ts#L166) | 网格线、大纲、阅读、拆分与适配缩放 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L224](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L224)、[L230](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L230) | 分项 · 视图切换、互斥缩放、焦点、拆分和大纲都不写历史，草稿布局另测 |
| [MAC-UI-02](../../tests/fidelity/macos-1to1/manifest.ts#L174) | 排序、文字和表格互转、属性及上下文 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L287](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L287)、[L390](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L390) | 分项 · 检查排序结果、互转行数、单元格属性和绘表模式，选择窗格另见 UI-07 |
| [MAC-UI-03](../../tests/fidelity/macos-1to1/manifest.ts#L182) | 边框、符号、修订和保护 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L224](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L224)、[L414](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L414) | 分项 · 检查星形边框、符号、修订开关及保护拒写，审阅另见 UI-09 |
| [MAC-UI-04](../../tests/fidelity/macos-1to1/manifest.ts#L190) | 引文源与模板对话框 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L390](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L390) | 分项 · 书目源与外接模板写入当前文档，默认模板只保存主题和页面 |
| [MAC-UI-05](../../tests/fidelity/macos-1to1/manifest.ts#L198) | 封面增删、撤销、文档部件、艺术字与样式集 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L432](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L432) | 分项 · 封面标题及撤销、部件与艺术字内容、样式集入口，持久化另测 |
| [MAC-UI-06](../../tests/fidelity/macos-1to1/manifest.ts#L206) | 页眉页脚上下文与双击 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L224](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L224) | 分项 · 进入与退出页眉页脚选项卡，双击后回到正文 |
| [MAC-UI-07](../../tests/fidelity/macos-1to1/manifest.ts#L214) | 选择窗格改名、显隐、重排 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L287](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L287) | 直接 · 两项分别核对改名、隐藏标识、显示和重排后的顺序 |
| [MAC-UI-08](../../tests/fidelity/macos-1to1/manifest.ts#L222) | 浮动文字拖动、缩放、取消和双击编辑 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L3948](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L3948)、[L3989](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L3989)、[L12](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-floating-compatibility-cases.ts#L12) | 分项 · 从实际对齐坐标拖动，检查缩放、取消、单步撤销、双击及过期编辑拒绝 |
| [MAC-UI-09](../../tests/fidelity/macos-1to1/manifest.ts#L230) | 粘贴方式、日期域、空白页与审阅 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L414](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L414) | 分项 · 核对粘贴菜单、日期域、空白页、批注计数与解决删除，粘贴内容另测 |
| [MAC-UI-10](../../tests/fidelity/macos-1to1/manifest.ts#L238) | 字体预览、停靠窗格、表格网格与功能区 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L390](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L390)、[L512](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L512) | 分项 · 主题与常用字体、悬停恢复、停靠位置、表格网格和上下文工具 |
| [MAC-UI-11](../../tests/fidelity/macos-1to1/manifest.ts#L246) | 字体、隐藏标记、字符边框和大小写 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L138](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L138) | 直接 · 切换隐藏标记、动态色、大小写、双删除线及字符边框的实际结果 |
| [MAC-PPT-NUM](../../tests/fidelity/macos-1to1/manifest.ts#L254) | PPT 起始页码及非法值 | [macos-pptx-parity](../../tests/fidelity/macos-1to1/macos-pptx-parity.test.ts) | 通过 | [L55](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/pptx-import.test.ts#L55)、[L66](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/pptx-import.test.ts#L66) | 直接 · 0、7、9999 可编辑并重开，负数、10000 和小数被拒绝 |
| [MAC-PPT-FONT](../../tests/fidelity/macos-1to1/manifest.ts#L262) | 东亚字体继承与非活动声明 | [macos-pptx-parity](../../tests/fidelity/macos-1to1/macos-pptx-parity.test.ts) | 通过 | [L72](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/pptx-import.test.ts#L72) | 直接 · 乱序东亚字体保留且不生效，检查继承值与写回顺序 |
| [MAC-PPT-CSS](../../tests/fidelity/macos-1to1/manifest.ts#L270) | 6,000 次重复格式的导入、编辑和重开 | [macos-pptx-parity](../../tests/fidelity/macos-1to1/macos-pptx-parity.test.ts) | 通过 | [L90](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/pptx-import.test.ts#L90) | 直接 · 6000 次重复内容、编辑与撤销、字节重开和缩小 CSS 预算拒绝 |
| [MAC-PPT-STRUT](../../tests/fidelity/macos-1to1/manifest.ts#L278) | 小字号行框和基线 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L43](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L43) | 直接 · 预览、编辑、撤销与打印核对 10pt 行框，避免被母版字号撑高 |
| [MAC-PPT-FIELD](../../tests/fidelity/macos-1to1/manifest.ts#L286) | 幻灯片域和打印页码 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L75](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L75) | 直接 · 首号 0 和 7 同时核对预览、编辑和打印页码 |
| [MAC-PPT-TINY](../../tests/fidelity/macos-1to1/manifest.ts#L294) | 极小组坐标、细线和绘图条件 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L89](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L89) | 直接 · 组内图像尺寸、文字边界和字号、细线可见性与源几何 |
| [MAC-PPT-BULLET](../../tests/fidelity/macos-1to1/manifest.ts#L302) | 自定义方块项目符号的色彩与大小 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L115](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L115) | 直接 · 方块字形、原色和字体声明在各表面一致，苹果字体实际栅格待验 |
| [MAC-FONT-LATE](../../tests/fidelity/macos-1to1/manifest.ts#L310) | 迟到字体、选区与输入法 | [macos-font-parity](../../tests/fidelity/macos-1to1/macos-font-parity.test.ts) | 通过 | [L2284](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L2284) | 直接 · 字体迟到不打断组合输入，保留 0–6 选区及中文提交、撤销 |
| [MAC-WORD-DRAFT](../../tests/fidelity/macos-1to1/manifest.ts#L318) | 草稿连续排版与物理打印分离 | [macos-word-draft](../../tests/fidelity/macos-1to1/macos-word-draft.test.ts) | 通过 | [L230](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L230) | 扩展 · 草稿随视口重排、零页边距和虚拟化，输入撤销与物理打印纸张独立 |
| [MAC-CORE-GUARD-01](../../tests/fidelity/macos-1to1/manifest.ts#L326) | 页面、节、书目、模板及保护事务 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47)、[L74](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L74) | 扩展 · 核对页面与节元数据、无效值拒绝、保护下的写入限制和撤销 |
| [MAC-CORE-GUARD-02](../../tests/fidelity/macos-1to1/manifest.ts#L334) | 拼音与 UTF-16 范围、保留原格式 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L157](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L157) | 扩展 · 扩展汉字与原有粗体不变，拼音、发光及撤销分别核对 |
| [MAC-CORE-GUARD-03](../../tests/fidelity/macos-1to1/manifest.ts#L342) | 页眉页脚故事的原子插入 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L224](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L224) | 扩展 · 核对节引用与页眉页脚实际段落，撤销后恢复引用并校验文档 |
| [MAC-CORE-GUARD-04](../../tests/fidelity/macos-1to1/manifest.ts#L350) | 插入、删除、格式修订与保护限制 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47)、[L224](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L224) | 扩展 · 跟踪插入、删除与格式更改，核对源修订和保护限制 |
| [MAC-CORE-GUARD-05](../../tests/fidelity/macos-1to1/manifest.ts#L358) | 中西文比较修订的单步历史 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L380](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L380) | 扩展 · 比较产生有作者的插入与删除，校验组合文档并一步撤销 |
| [MAC-CORE-GUARD-06](../../tests/fidelity/macos-1to1/manifest.ts#L366) | 表格排序、均分、拆分、转换和撤销 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L278](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L278)、[L235](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L235) | 扩展 · 排序后核对行序、均分宽度、拆分和文字互转后的实际内容 |
| [MAC-CORE-GUARD-07](../../tests/fidelity/macos-1to1/manifest.ts#L374) | 对象外观、名称、显隐和层序 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L156](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L156) | 扩展 · 检查对象类型、改名、层序、隐藏属性以及撤销时的原文 |
| [MAC-CORE-GUARD-08](../../tests/fidelity/macos-1to1/manifest.ts#L382) | 六种封面、文档部件与样式集 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L432](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L432) | 扩展 · 六种封面逐一检查三个块、字号、日期、分页符和撤销 |
| [MAC-CORE-GUARD-09](../../tests/fidelity/macos-1to1/manifest.ts#L390) | 两个分页符和仅允许批注的保护 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L414](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L414)、[L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47) | 扩展 · 空白页有两个分页符，批注保护允许评论并拒绝正文更改 |
| [MAC-CORE-GUARD-10](../../tests/fidelity/macos-1to1/manifest.ts#L398) | 多对象外观及原子删除 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L156](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L156) | 扩展 · 保留两个对象的不同颜色，整批删除后一次撤销恢复两者 |
| [MAC-CORE-GUARD-11](../../tests/fidelity/macos-1to1/manifest.ts#L406) | 排序和互转后保留对象及文本锚点 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L235](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L235) | 扩展 · 排序与表文互转后核对对象 ID、锚定段落和批注引文 |
| [MAC-CORE-GUARD-12](../../tests/fidelity/macos-1to1/manifest.ts#L414) | 全部标记与文档选项的原子性 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-core-word-parity.test.ts) | 通过 | [L200](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L200)、[L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47) | 扩展 · 全部标记与选项一起提交，末项失败不留部分修改 |
| [MAC-NATIVE-GUARD-01](../../tests/fidelity/macos-1to1/manifest.ts#L422) | 导出拼音、艺术边框、书目、模板与页面 | [macos-word-kernel-parity](../../tests/fidelity/macos-1to1/macos-word-kernel-parity.test.ts) | 通过 | [L157](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L157)、[L391](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L391)、[L74](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L74) | 扩展 · 核对正文、页眉、书目部件、模板设置并连续重开两次 |
| [MAC-NATIVE-GUARD-02](../../tests/fidelity/macos-1to1/manifest.ts#L430) | 修订、比较及保护的原生回写 | [macos-word-kernel-parity](../../tests/fidelity/macos-1to1/macos-word-kernel-parity.test.ts) | 通过 | [L380](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L380)、[L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47) | 扩展 · 分别检查审阅与比较作者、插删标记和保护设置回写 |
| [MAC-NATIVE-EXACT-01](../../tests/fidelity/macos-1to1/manifest.ts#L438) | 书目、五种引文样式与原生部件 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L74](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L74) | 直接 · 逐个验证五种引文输出、两条来源的标签与内容、书目 XML 和撤销 |
| [MAC-NATIVE-EXACT-02](../../tests/fidelity/macos-1to1/manifest.ts#L446) | XE、INDEX、TA、TOA 及嵌套域 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L200](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L200) | 直接 · 每条域指令在导出 XML 和两次严格重开后均存在，求值由 WORD-15～18 核对 |
| [MAC-NATIVE-EXACT-03](../../tests/fidelity/macos-1to1/manifest.ts#L454) | 图片项目符号写出与 VML 读入 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L282](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L282) | 直接 · 核对图片关系、编号级别和样式绑定，另验旧式 VML 输入 |
| [MAC-NATIVE-EXACT-04](../../tests/fidelity/macos-1to1/manifest.ts#L462) | 附加模板和最大 31 磅艺术边框 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L391](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-wave2-parity.test.ts#L391) | 分项 · 四边 31pt、模板关系、艺术字渐变及封面删除撤销，显示结果见 WORD-02 |
| [MAC-NATIVE-EXACT-05](../../tests/fidelity/macos-1to1/manifest.ts#L470) | 页面底色、垂直对齐、行号与断字 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47) | 直接 · 核对页面底色、行号间隔、居中、断字、主题和设置部件 |
| [MAC-NATIVE-EXACT-06](../../tests/fidelity/macos-1to1/manifest.ts#L478) | 拼音、首字下沉与原生文字效果 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L157](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L157) | 直接 · 核对拼音原文、下沉行数与间距、文字效果及东亚字符组合 |
| [MAC-NATIVE-EXACT-07](../../tests/fidelity/macos-1to1/manifest.ts#L486) | 表格斜线、拆表及纵合并限制 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L278](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L278) | 直接 · 两条斜线分别核色，检查拆表后独立结构并拒绝跨合并拆分 |
| [MAC-NATIVE-EXACT-08](../../tests/fidelity/macos-1to1/manifest.ts#L494) | 对象名称、显隐及层序的 OOXML | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L156](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L156) | 直接 · 名称、隐藏、层序 10→30 写入原生属性，撤销后回到原值 |
| [MAC-NATIVE-EXACT-09](../../tests/fidelity/macos-1to1/manifest.ts#L502) | 正文和表格行排序的 OOXML | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L235](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L235) | 直接 · 核对段落次序与表格行文本、撤销及重开 |
| [MAC-NATIVE-EXACT-10](../../tests/fidelity/macos-1to1/manifest.ts#L510) | 解决与重开批注线程 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L352](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L352) | 直接 · 解决再重开，核对原生状态位与保留的回复数 |
| [MAC-NATIVE-EXACT-11](../../tests/fidelity/macos-1to1/manifest.ts#L518) | 文档比较生成原生修订 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L380](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L380) | 直接 · 比较标题、作者、插入删除标记和重新导入的修订记录 |
| [MAC-NATIVE-EXACT-12](../../tests/fidelity/macos-1to1/manifest.ts#L526) | 双删除线、下划线及隐藏文字写出 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L27](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L27) | 直接 · 核对每个高级字符标记、重写后不重复、撤销不破坏原文字 |
| [MAC-NATIVE-EXACT-13](../../tests/fidelity/macos-1to1/manifest.ts#L534) | 非法字符位置的错误码 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L126](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-gap-closure.test.ts#L126) | 直接 · 非法位置拒绝，混合已知和未知效果时核对支持的连字 |
| [MAC-NATIVE-EXACT-14](../../tests/fidelity/macos-1to1/manifest.ts#L542) | 浮动文字原位编辑与重开 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L12](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-floating-compatibility-cases.ts#L12) | 分项 · 原生文字故事保留汉字、代理对和编辑结果，排除编辑器标记，鼠标动作另见 UI-08 |
| [MAC-FIND-EXACT](../../tests/fidelity/macos-1to1/manifest.ts#L550) | 通配符、特殊字符查找与替换 | [macos-word-find-parity](../../tests/fidelity/macos-1to1/macos-word-find-parity.test.ts) | 通过 | [L353](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L353) | 直接 · 制表符匹配、订单通配符、替换结果与撤销逐项核对 |
| [MAC-DATE-EXISTING](../../tests/fidelity/macos-1to1/manifest.ts#L558) | 中文与 ISO 日期格式 | [word-v3-fields-eval](../../tests/fidelity/layout-render/word-fields-eval.test.ts) | 通过 | [L418](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L418) | 直接 · 固定日期检查中文、ISO、时分秒及带大小写开关的结果 |
| [MAC-THEME-PAINT](../../tests/fidelity/macos-1to1/manifest.ts#L566) | 主题色和主题字体在文字与形状上的重绘 | [macos-word-theme-parity](../../tests/fidelity/macos-1to1/macos-word-theme-parity.test.ts) | 通过 | [L47](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L47) | 扩展 · 核对主题颜色变更、正文与标题字体角色、形状重绘和撤销 |
| [MAC-WRAP-CLOSURE](../../tests/fidelity/macos-1to1/manifest.ts#L574) | 居中对象两侧排版、复制、输入与打印 | [macos-word-wrap-parity](../../tests/fidelity/macos-1to1/macos-word-wrap-parity.test.ts) | 通过 | [L10541](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L10541)、[L10775](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L10775) | 分项 · 左右有内容且不重叠，比较源、稳定页数、复制、输入、撤销和打印 |
| [MAC-COMP-MIME](../../tests/fidelity/macos-1to1/manifest.ts#L582) | 现代批注部件类型、范围及富文本 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L58](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-comments.test.ts#L58) | 分项 · 四个扩展 MIME、表情锚点、两段富文本、作者、UTC 及持久 ID 跨解决和重开 |
| [MAC-COMP-POINT](../../tests/fidelity/macos-1to1/manifest.ts#L590) | 多条范围批注与点批注的消息 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L145](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-comments.test.ts#L145) | 直接 · 两线程五条消息各有唯一引用，核对两个范围起止与各自回复数 |
| [MAC-UI-12](../../tests/fidelity/macos-1to1/manifest.ts#L598) | 光标和空段落中的点批注编辑 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L145](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-comments.test.ts#L145)、[L197](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/docs/native-office-macos-acceptance.md#L197) | 扩展 · 光标和空段的零宽锚点、编辑、回复与撤销 |
| [MAC-PPT-GLYPH](../../tests/fidelity/macos-1to1/manifest.ts#L606) | 实际中日韩字形与全角空格诊断 | [macos-presentation-fonts](../../tests/fidelity/macos-1to1/macos-presentation-fonts.test.ts) | 通过 | [L659](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L659) | 直接 · 中日韩字形进入探测，包含全角空格的空白字符不报告缺字 |
| [MAC-PPT-DEFAULT-FONT](../../tests/fidelity/macos-1to1/manifest.ts#L614) | 排除 SDK 默认字体误报 | [macos-presentation-fonts](../../tests/fidelity/macos-1to1/macos-presentation-fonts.test.ts) | 通过 | [L57](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/docs/native-office-macos-acceptance.md#L57) | 扩展 · 缺省字体不算文档替换，显式缺失字体仍有诊断 |
| [MAC-POINT-KERNEL](../../tests/fidelity/macos-1to1/manifest.ts#L622) | 点批注的永久间隙与回收保护 | [kernel-item-point-anchors](../../tests/fidelity/core-contracts/kernel-item-point-anchors.test.ts) | 通过 | [L145](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-comments.test.ts#L145) | 扩展 · 核对点与范围两端的永久锚点在删除及压缩后仍能解析 |
| [MAC-POINT-NATIVE](../../tests/fidelity/macos-1to1/manifest.ts#L630) | 点批注原生重开保持位置 | [macos-word-native-assertions](../../tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts) | 通过 | [L145](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-comments.test.ts#L145) | 扩展 · 空段 0 与表情后 3 的偏移分别核对，编辑后重开仍为点 |
| [MAC-QUICKPARTS-KERNEL](../../tests/fidelity/macos-1to1/manifest.ts#L638) | 文档部件的合并单元格及嵌套内容 | [macos-word-building-blocks](../../tests/fidelity/macos-1to1/macos-core-word-building-blocks.test.ts) | 通过 | [L448](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L448) | 扩展 · 验证表格合并、段落边界和样式，末项非法时不产生部分插入 |
| [MAC-QUICKPARTS-NATIVE](../../tests/fidelity/macos-1to1/manifest.ts#L646) | 文档部件原生结构与重开 | [macos-word-building-blocks](../../tests/fidelity/macos-1to1/macos-office-word-building-blocks.test.ts) | 通过 | [L448](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L448) | 扩展 · 导出重开核对合并单元格、多段文字和样式关联 |
| [MAC-FLOAT-COLD-HINTS](../../tests/fidelity/macos-1to1/manifest.ts#L654) | 浮动表格跨块冷加载与缓存失效 | [macos-word-table-hints](../../tests/fidelity/macos-1to1/macos-word-table-hints.test.ts) | 通过 | [L146](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-floating-compatibility-cases.ts#L146) | 扩展 · 编辑后按需加载，区分无表、增表、撤销恢复和远程变更 |
| [MAC-UI-PROTECTION](../../tests/fidelity/macos-1to1/manifest.ts#L662) | 宿主只读和文档保护 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L224](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-1to1.spec.ts#L224) | 扩展 · 宿主只读和过期窗口都拒绝写入，源数据及撤销状态保持不变 |
| [MAC-UI-DEFAULT-TEMPLATE](../../tests/fidelity/macos-1to1/manifest.ts#L670) | 默认模板设置与新文档 | [word-v3-default-template](../../tests/fidelity/workbench-parity/word-default-template.test.ts) | 通过 | [L477](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L477) | 扩展 · 默认模板校验主题和页面参数，真实新建生效且不污染已有文件 |
| [MAC-SHARED-SIZES-EXISTING](../../tests/fidelity/macos-1to1/manifest.ts#L678) | 三款应用字号与高级字符属性 | [workbench-v3-foundation](../../tests/fidelity/workbench-parity/workbench-foundation.test.ts) | 通过 | [L612](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L612)、[L65](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/docs/native-office-macos-acceptance.md#L65) | 分项 · 分应用验证 Word 中文字号与数字、PPT 及 Excel 字号范围 |
| [MAC-SHARED-CHROME-EXISTING](../../tests/fidelity/macos-1to1/manifest.ts#L686) | 独立宿主、ShadowRoot、菜单和对话框 | [workbench-v3-foundation](../../tests/fidelity/workbench-parity/workbench-foundation.test.ts) | 通过 | [L731](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L731) | 分项 · 验证独立 ShadowRoot、菜单键盘与原生窗口，实例隔离见 ISOLATION |
| [MAC-WORKBOOK-FONTS-EXISTING](../../tests/fidelity/macos-1to1/manifest.ts#L694) | Excel 字体分组、预览还原与加载 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L612](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L612)、[L65](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/docs/native-office-macos-acceptance.md#L65) | 扩展 · 表格字体分组、加载、取消、提交与撤销 |
| [MAC-PPT-FONTS-EXISTING](../../tests/fidelity/macos-1to1/manifest.ts#L702) | PowerPoint 组合框与对话框字体加载 | [presentation-v3-sdk-workbench](../../tests/fidelity/workbench-parity/presentation-sdk-workbench.test.ts) | 通过 | [L635](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L635) | 扩展 · 演示文稿字体延迟到达时，输入框和窗口提交后核对实际字体 |
| [MAC-HIDDEN-REFLOW](../../tests/fidelity/macos-1to1/manifest.ts#L710) | 隐藏文字开关触发可见及离屏重排 | [macos-word-view-review](../../tests/fidelity/macos-1to1/macos-word-view-review.test.ts) | 通过 | [L138](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L138) | 扩展 · 显示隐藏文字后可见与离屏内容都重新分页，检查恢复与打印 |
| [MAC-MARKS-ZERO-DOM-EXISTING](../../tests/fidelity/macos-1to1/manifest.ts#L718) | 标记层与悬停不污染源文档 | [word-v3-sdk-workbench](../../tests/fidelity/workbench-parity/word-sdk-workbench.test.ts) | 通过 | [L138](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L138) | 扩展 · 悬停和标记开关不改源与历史，检查原编辑元素身份 |
| [MAC-HIDDEN-ACTIVE](../../tests/fidelity/macos-1to1/manifest.ts#L726) | 隐藏文字开关使在途测量失效 | [macos-word-view-review](../../tests/fidelity/macos-1to1/macos-word-view-review.test.ts) | 通过 | [L138](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-gap-closure.spec.ts#L138) | 扩展 · 运行中的旧布局不能覆盖最新隐藏状态 |
| [MAC-THEME-PERSISTENCE](../../tests/fidelity/macos-1to1/manifest.ts#L734) | 主题字体和封面持久化 | [macos-word-theme-persistence](../../tests/fidelity/macos-1to1/macos-word-theme-persistence.test.ts) | 通过 | [L432](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L432)、[L477](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L477) | 扩展 · 分开核对主题字体、缺省标题、表格持久化及封面标题作者撤销 |
| [MAC-COVER-PROPERTIES-NATIVE](../../tests/fidelity/macos-1to1/manifest.ts#L742) | 封面标题和作者的原子回写 | [macos-word-cover-properties](../../tests/fidelity/macos-1to1/macos-word-cover-properties.test.ts) | 通过 | [L432](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L432) | 扩展 · 封面属性与内容一起导出，核对原生标题和作者 |
| [MAC-AUTOTEXT-STORAGE](../../tests/fidelity/macos-1to1/manifest.ts#L750) | 自动图文集的持久化及校验 | [word-v3-auto-text](../../tests/fidelity/workbench-parity/word-auto-text.test.ts) | 通过 | [L48](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/word-template-controls.ts#L48) | 扩展 · 纯文本、转义、Unicode、损坏库拒绝和存储异常 |
| [MAC-AUTOTEXT-WORKBENCH](../../tests/fidelity/macos-1to1/manifest.ts#L758) | 自动图文集跨文档复用和重开 | [word-v3-auto-text-browser](../../tests/fidelity/workbench-parity/word-auto-text-browser.test.ts) | 通过 | [L367](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/word-template-controls.ts#L367)、[L469](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/word-template-controls.ts#L469) | 扩展 · 跨块全选 260 段、另一个文档中复用、过期选区和存储失败 |
| [MAC-DOCX-COMPARISON](../../tests/fidelity/macos-1to1/manifest.ts#L766) | 工作台选取真实修订 DOCX 比较 | [word-v3-compare-document](../../tests/fidelity/workbench-parity/word-compare-document.test.ts) | 通过 | [L337](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/apps/playground/src/WordParityOverlays.tsx#L337) | 分项 · 从宿主读取真实修订文件，比较、导出、撤销和重开 |
| [MAC-DOCX-COMPARISON-KERNEL](../../tests/fidelity/macos-1to1/manifest.ts#L774) | 拒绝过期的比较结果 | [macos-word-comparison](../../tests/fidelity/macos-1to1/macos-word-comparison.test.ts) | 通过 | [L380](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/docx-word-parity-1to1.test.ts#L380) | 扩展 · 版本过期时拒绝，当前标题和修订一次提交及撤销 |
| [MAC-DOCX-COMPARISON-READER](../../tests/fidelity/macos-1to1/manifest.ts#L782) | 修订文件预算及异常处理 | [macos-word-comparison-reader](../../tests/fidelity/macos-1to1/macos-word-comparison-reader.test.ts) | 通过 | [L337](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/apps/playground/src/WordParityOverlays.tsx#L337) | 扩展 · 按需读取正文、Unicode 和域缓存，超限与取消分别拒绝 |
| [MAC-PAGES](../../tests/fidelity/macos-1to1/manifest.ts#L790) | 长文档 40 段完整、手动分页、三种输出 | [macos-word-pages](../../tests/fidelity/macos-1to1/macos-word-pages.test.ts) | 通过 | [L645](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L645)、[L679](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L679) | 扩展 · 40 段顺序、至少三页、手动分页前后不串页，含打印 |
| [MAC-NAV](../../tests/fidelity/macos-1to1/manifest.ts#L798) | 分节和长文档的预览与编辑跳页 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L645](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L645)、[L679](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L679) | 分项 · 分节第二页与长文第三页实际落点，切换模式后纸张、选区与历史不变 |
| [MAC-READ](../../tests/fidelity/macos-1to1/manifest.ts#L806) | 只读查找、UTF-16、字数统计和连续视图 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L6742](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L6742) | 分项 · 跨格式查找 UTF-16 区间 3–13、14–19，核对匹配数、大小写和无批注弹窗 |
| [MAC-READ-WORKSPACE](../../tests/fidelity/macos-1to1/manifest.ts#L814) | 工作台查找、标题导航与统计 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L61](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L61) | 分项 · 预览保持只读，标签水平排列、标题导航、字数与字符数、编辑时收起统计 |
| [MAC-READ-PUBLIC](../../tests/fidelity/macos-1to1/manifest.ts#L822) | 公开命令不改变源文档与历史 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L87](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workbench.spec.ts#L87) | 直接 · 只读→编辑→只读各执行查找、点中结果和统计，逐次对比正文、样式、版本和撤销重做 |
| [MAC-PARAGRAPH](../../tests/fidelity/macos-1to1/manifest.ts#L830) | 580px 段落窗口、字符／行换算、取消及撤销 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L807](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L807) | 直接 · 580px 宽度、初始值、按字号换算 1.5 字符与 1.2 行、取消和撤销 |
| [MAC-FONT-EDIT](../../tests/fidelity/macos-1to1/manifest.ts#L838) | 下划线颜色、字符缩放、非法值和导出重开 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L6834](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L6834) | 直接 · 下划线颜色与 125% 初值，拒绝 601%，75% 写回 DOCX 并重开 |
| [MAC-GROUP](../../tests/fidelity/macos-1to1/manifest.ts#L846) | 组合父子多选、移动、复制、删除、撤销和解组 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L6790](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L6790) | 直接 · Shift 多选、组合父子去重、键盘移动、删除、复制和解组后的坐标与历史 |
| [MAC-OBJECT](../../tests/fidelity/macos-1to1/manifest.ts#L854) | 图片裁剪及图表编辑、上下文标签与菜单 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L1099](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/react-office/OfficeRibbon.tsx#L1099)、[L1115](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/react-office/OfficeRibbon.tsx#L1115) | 分项 · 图片裁剪和图表标题从上下文入口写入，核对原生重开 |
| [MAC-CLIPBOARD](../../tests/fidelity/macos-1to1/manifest.ts#L862) | 对象菜单剪切、粘贴和撤销 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L2851](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/rich-text.ts#L2851) | 分项 · 右键菜单可用性，剪切、粘贴保留文字并能撤销，独立复制见 COPY-PARAGRAPHS |
| [MAC-PPT-SHOW](../../tests/fidelity/macos-1to1/manifest.ts#L870) | 放映跳过隐藏页、显式启动、恢复焦点和原页 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L699](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L699) | 分项 · 从头与当前页的按键路径、隐藏页、焦点、历史和退出还原，按钮另见 CHROME-PPT |
| [MAC-CHROME-WORD](../../tests/fidelity/macos-1to1/manifest.ts#L878) | Word 外框、字体与段落组宽、样式折叠 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L731](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L731) | 分项 · 共用实测 40／32／74px、32px 图标，另验字体组 375px、段落组 338px 及窄屏折叠 |
| [MAC-CHROME-PPT](../../tests/fidelity/macos-1to1/manifest.ts#L886) | PowerPoint 外框、适应窗口及放映控件 | [presentation-v3-sdk-workbench](../../tests/fidelity/workbench-parity/presentation-sdk-workbench.test.ts) | 通过 | [L731](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L731)、[L699](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L699) | 分项 · 共用尺寸与适应窗口，检查放映按钮前景背景、控件位于画布之外及退出状态 |
| [MAC-CHROME-EXCEL](../../tests/fidelity/macos-1to1/manifest.ts#L894) | Excel 外框及图标 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L731](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L731) | 分项 · 共用尺寸与图标，核对 75%→100% 且没有新增撤销 |
| [MAC-XLSX-ZOOM](../../tests/fidelity/macos-1to1/manifest.ts#L902) | 125% 下 B1 点击、公式输入、撤销和缩放还原 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L49](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workbook-playground.spec.ts#L49) | 直接 · 原始 01 样例放大到 125% 后点 B1，Ctrl+Enter 得 18，缩回仍是 B1，另保留 Enter |
| [MAC-XLSX-NUMBER](../../tests/fidelity/macos-1to1/manifest.ts#L910) | 12 项数字格式逐项导出重开与撤销 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L10](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/tests/office-appearance-commands.test.ts#L10) | 直接 · 十二种格式分别核对值和原生格式，撤销后重开逐块比对持久源及资源，再导出重开 |
| [MAC-XLSX-RESAVE](../../tests/fidelity/macos-1to1/manifest.ts#L918) | Excel 重存元数据、公式缓存与本地路径清除 | [macos-excel-resave](../../tests/fidelity/macos-1to1/macos-excel-resave.test.ts) | 通过 | [L33](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/xlsx-excel-resave.test.ts#L33) | 直接 · 比较工作簿语义、缓存和公式，检查本地路径与生产者提示不回写 |
| [MAC-XLSX-INVALID](../../tests/fidelity/macos-1to1/manifest.ts#L926) | 五种非法或不支持的重存结构及错误码 | [macos-excel-resave](../../tests/fidelity/macos-1to1/macos-excel-resave.test.ts) | 通过 | [L42](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/xlsx-excel-resave.test.ts#L42) | 直接 · 五组不支持或无效的元数据分别核对错误码 |
| [MAC-XLSX-MERGE](../../tests/fidelity/macos-1to1/manifest.ts#L934) | 删除合并首行与首列、引用重写、导出重开和撤销 | [macos-excel-resave](../../tests/fidelity/macos-1to1/macos-excel-resave.test.ts) | 通过 | [L54](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/office/tests/xlsx-excel-resave.test.ts#L54) | 直接 · 首行与首列分别核对缩小区域、左上格、引用改写、撤销和原生重开 |
| [MAC-OFFICE-REOPEN](../../tests/fidelity/macos-1to1/manifest.ts#L942) | 9 DOCX、16 PPTX、16 XLSX 公开样例往返 | [macos-office-roundtrip](../../tests/fidelity/macos-1to1/macos-office-roundtrip.test.ts) | 通过 | [L7](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/docs/native-office-macos-acceptance.md#L7) | 扩展 · 公共 Node 入口三格式样例，核对类型、分页和线程部件，桌面开存另验 |
| [MAC-ISOLATION](../../tests/fidelity/macos-1to1/manifest.ts#L950) | 独立宿主的字体、视图、选项卡、色板定位和双实例隔离 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L731](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L731) | 分项 · 两个实例分别检查字体、预览与选项卡互不干扰，外部样式不变 |
| [MAC-XLSX-DIALOG](../../tests/fidelity/macos-1to1/manifest.ts#L958) | 格式弹窗层级、货币和公式栏确认／取消共用撤销历史 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L830](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L830) | 直接 · 格式窗口位置及各页签、货币、公式确认与取消、两次编辑及撤销 |
| [MAC-SHAPE-TEXT](../../tests/fidelity/macos-1to1/manifest.ts#L966) | 空白形状首次输入、DOCX 导出重开、撤销和重做 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L414](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/word-drawing-controls.ts#L414) | 分项 · 无文字故事的形状首次输入，创建和文字可分别撤销，重入不重复创建 |
| [MAC-SHAPE-RIBBON](../../tests/fidelity/macos-1to1/manifest.ts#L974) | 导入文本框，从形状格式进入编辑文字，纸张位置和历史不变，Esc 恢复开始选项卡 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L13](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L13) | 直接 · 选择后显示上下文页签，原位进入文字，属性窗口和退出都不移动纸张 |
| [MAC-COPY-PARAGRAPHS](../../tests/fidelity/macos-1to1/manifest.ts#L982) | 跨段落复制，每个副本留在各自的原段落，文字独立，整批一次撤销 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L1271](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/word-drawing-controls.ts#L1271) | 分项 · 两段独立对象各复制一次、各偏移 12pt、文字不共享，撤销与失效锚点另有内核检查 |
| [MAC-RELATIVE-GROUP](../../tests/fidelity/macos-1to1/manifest.ts#L990) | 按显示位置及尺寸组合和解组，验证 125% 缩放、107pt 高度、导出重开和撤销 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L582](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-drawing-size-cases.ts#L582) | 分项 · 固定宽度居中及百分比居中在 125% 下保持坐标，解组 107pt 后重开与撤销 |
| [MAC-PPT-SHOW-KEYS](../../tests/fidelity/macos-1to1/manifest.ts#L998) | 放映时带 Meta、Ctrl、Alt 的导航键不翻页，保留默认行为 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L84](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/apps/playground/src/SlideShow.tsx#L84) | 直接 · Meta、Ctrl、Alt 三组按键既不翻页也不阻止默认行为 |
| [MAC-PPT-SHOW-LABEL](../../tests/fidelity/macos-1to1/manifest.ts#L1006) | 放映标题栏显示当前序号、可播放总数和页名，包含显式选中的隐藏页 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L96](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/apps/playground/src/SlideShow.tsx#L96) | 直接 · 页名、1／2 到 2／2、显式隐藏页 3／3 和退出时清除标题 |
| [MAC-WORD-CHAR-GRID](../../tests/fidelity/macos-1to1/manifest.ts#L1014) | 扩展汉字和变体选择符占一格 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L527](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L527) | 直接 · 18pt 汉字使用 14pt 网格，比较两个中心距和三格总宽 |
| [MAC-WORD-FULLWIDTH](../../tests/fidelity/macos-1to1/manifest.ts#L1022) | 兼容模式 14／15 居中自动表格 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L2375](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L2375) | 直接 · 检查居中偏移、表宽以及第七、八个全角字的换行位置 |
| [MAC-WORD-CELL-AUTOFIT](../../tests/fidelity/macos-1to1/manifest.ts#L1030) | 自动列宽与固定列宽 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L2423](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L2423) | 直接 · 固定列为 32、142、110pt，自动列重新分配宽度，总宽仍为 284pt |
| [MAC-WORD-HEADER-COLUMNS](../../tests/fidelity/macos-1to1/manifest.ts#L1038) | 双栏重复表头 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L4133](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/pagination.spec.ts#L4133) | 直接 · 48 行正文，第一张纸双栏表头等高，横向相距 184px |
| [MAC-WORD-DUAL-WRAP](../../tests/fidelity/macos-1to1/manifest.ts#L1046) | 两个相邻浮动对象的绕排 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L266](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L266) [L279](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L279) | 直接 · 在 0／84pt 插入宽 72pt 的矩形和圆角矩形，检查两者占位并集 |
| [MAC-WORD-BODY-FIELDS](../../tests/fidelity/macos-1to1/manifest.ts#L1054) | 表外公式及过期缓存 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L193](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/word-parity-wave2.spec.ts#L193) | 扩展 · 原始 CHINESENUM3 指令、星号、字数、字符数和文件名，逐项对照当前正文 |
| [MAC-WORD-MARGIN](../../tests/fidelity/macos-1to1/manifest.ts#L1062) | 纸张左侧选行与反向光标 | [macos-word-parity](../../tests/fidelity/macos-1to1/macos-render-word-parity.test.ts) | 通过 | [L502](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L502) [L600](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L600) | 直接 · 编辑和只读，100%／125%，软折行单击、拖选、双击整段和三击全文 |
| [MAC-WORD-BOX-LINK](../../tests/fidelity/macos-1to1/manifest.ts#L1070) | 剪贴文本框中的书签链接 | [word-v3-textbox-copy](../../tests/fidelity/office-codec/word-textbox-copy.test.ts) | 通过 | [L229](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/core/src/session/word-drawing-edit.ts#L229) | 扩展 · 复制与剪切后再次复制，检查两次 DOCX 输出的书签目标、URL、域、表格和换行 |
| [MAC-WORD-NARROW-FONT](../../tests/fidelity/macos-1to1/manifest.ts#L1078) | 390px 字体输入与键盘导航 | [word-macos-parity-workbench](../../tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts) | 通过 | [L612](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L612) [L624](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L624) | 直接 · 拒绝 10.3，10.5 回显五号，Tab 与 Shift+Tab 保留正文选区 |
| [MAC-XLSX-HOST-FONT](../../tests/fidelity/macos-1to1/manifest.ts#L1086) | 宿主授权字体首次加载 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L35](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workbook-preview.spec.ts#L35) | 直接 · 直接挂载工作台，别名只加载一次，无替代、无撤销 |
| [MAC-XLSX-PDF](../../tests/fidelity/macos-1to1/manifest.ts#L1094) | SDK 输出的实际 PDF 页数与内容 | [macos-office-output](../../tests/fidelity/macos-1to1/macos-office-output.test.ts) | 通过 | [L22](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workbook-print.spec.ts#L22) [L28](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workbook-print.spec.ts#L28) [L32](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workbook-print.spec.ts#L32) | 直接 · 直接解析两页 A4 横向的标题、页脚与记录 2～45，仅检查 SDK 输出 |
| [MAC-XLSX-BLANK-GRID](../../tests/fidelity/macos-1to1/manifest.ts#L1102) | 空白网格的视觉延伸 | [workbook-v3-daily-workbench](../../tests/fidelity/workbench-parity/workbook-daily-workbench.test.ts) | 通过 | [L5](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/src/workbook/grid-projection.ts#L5) | 扩展 · 100% 和 125% 的 Canvas 像素，文档范围、可编辑边界和历史保持不变 |
| [MAC-PPT-REPORT](../../tests/fidelity/macos-1to1/manifest.ts#L1110) | PowerPoint 输出页码、标签与域值 | [macos-office-output](../../tests/fidelity/macos-1to1/macos-office-output.test.ts) | 通过 | [L75](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L75) | 直接 · 对照起始页 0、7 的 PDF 内文、报告页号、标签和 PAGE 域 |
| [MAC-PPT-LEADING](../../tests/fidelity/macos-1to1/manifest.ts#L1118) | 布局占位符、行距及自动适应 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L460](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L460) | 直接 · 圆角、底对齐、首尾外距、48／72px 字号及 86.4px 行距 |
| [MAC-PPT-MIXED-FONTS](../../tests/fidelity/macos-1to1/manifest.ts#L1126) | 中西文混排与合成粗体 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L596](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation.spec.ts#L596) | 直接 · 适应窗口、原尺寸、输入和打印，核对纯数字、混排数字和中西文字族 |
| [MAC-PPT-DRAG-SCREEN](../../tests/fidelity/macos-1to1/manifest.ts#L1134) | 组内文字的屏幕位移 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L319](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation-editor.spec.ts#L319) [L322](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation-editor.spec.ts#L322) | 直接 · 真实拖动后同时检查画面位移 40／20px 和源坐标位移 0.03／0.015 |
| [MAC-PPT-IME-STALE](../../tests/fidelity/macos-1to1/manifest.ts#L1142) | 输入法冲突和缩略图异步刷新 | [presentation-v3-sdk-workbench](../../tests/fidelity/workbench-parity/presentation-sdk-workbench.test.ts) | 通过 | [L167](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/presentation-editor.spec.ts#L167) | 分项 · 原文全部被替换，迟到输入不提交，缩略图重画后仍可见冲突提示 |
| [MAC-PPT-FONT-HISTORY](../../tests/fidelity/macos-1to1/manifest.ts#L1150) | 字体框改变字形与撤销重做 | [presentation-v3-sdk-workbench](../../tests/fidelity/workbench-parity/presentation-sdk-workbench.test.ts) | 通过 | [L635](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L635) | 直接 · 真实文字框截图比较，检查文本不变，撤销和重做分别还原截图 |
| [MAC-PPT-FULLSCREEN](../../tests/fidelity/macos-1to1/manifest.ts#L1158) | 宿主和 ShadowRoot 内放映 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L699](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/tests/browser/workspace.spec.ts#L699) | 扩展 · 在第二页从头放映，检查实际全屏、控制条、恢复第二页和退出全屏 |
| [MAC-PPT-CHART-LABELS](../../tests/fidelity/macos-1to1/manifest.ts#L1166) | 原生图表标题与文字 | [macos-presentation-parity](../../tests/fidelity/macos-1to1/macos-presentation-parity.test.ts) | 通过 | [L25](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/src/presentation/chart.ts#L25) [L34](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/render/src/presentation/chart.ts#L34) | 直接 · 原生标题、图例、分类与数值轴，预览和打印均使用 10pt 缺省标签 |
