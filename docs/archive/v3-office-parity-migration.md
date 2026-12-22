# macOS Office 1:1 专题 → v3

**`c66fc581` 后的修复**已在[复核清单](v3-office-parity-checklist.md)中逐项记录。清单从 126 条扩至 146 条。重点补齐按格重放、建议和撤销、实际 PDF 检查，Word 域和剪贴结构，以及 PowerPoint 排印、输入冲突和全屏。下面的原验收数据保留各自的源码范围。当前版本的 Mac 原生复验和 M5 性能验收仍待执行。

**后续复核已扩展到 11 月 24～27 日。** 在 `fa4aa385` 之后补齐了 Excel 桌面重存、合并删除、数字格式及缩放，Word 的分页、只读导航、段落和绘图操作，PowerPoint 隐藏页放映以及三种格式工作台与文件重开。当前结果及留给 Mac 的验证步骤见[逐项核对表](v3-office-parity-checklist.md)。下文保留首轮的范围与原始结果。

2026-12-12 用户授权。冻结来源：`a0573aacf72074ed021a24d457335e855fabadb9`；实施起点：`f118c561`，分支 `feat/v3-react-workbench-v1-style`。

## 范围与验收口径

只迁移 [macOS 原生 Office 记录](native-office-macos-acceptance.md)中 2026-11-25～27 集中进行的 1:1 视觉／编辑还原，以及由这些比较产生的通用规则和回归。主要来源提交为 `0c96afe3`、`a7d363b3`、`95d352f3`、`fc2ac164`、`33a260da`、`f5c41720`、`7d90cdc5`。不整体恢复旧浏览器目录，不迁移 LibreOffice 专项或无关的原生冒烟验收。

**测试必须使用当前 Kernel、渲染器和工作台。保留有效语义、几何、交互和原生往返断言；不恢复旧 Session、旧文档模型，不增加运行时兼容层，不以修改选择器或元素存在检查代替能力恢复。** 既有只读 OOXML 解析基础仍供当前原生 codec 内部使用，不作为第二份可编辑文档源。

Microsoft Office 实测坐标和行为是本专题的参考；当年的 V1 浏览器截图只说明浏览器行为。LibreOffice 图像不作为本专题预期。原始用户文档、Office 本地作者／路径元数据和专有字体不入库；公开回归使用独立合成 OOXML 与开源固定字体。缺少的本机原生 PDF／PNG 明确登记，不能用当前输出补成 Office 基线。

## 来源清单

| 专题 | 旧回归／来源 | 当前 v3 承接 |
| --- | --- | --- |
| Word 表格缩进、默认样式、行高、行例外 | `word-table-indent-cases.ts`、`word-table-default-cases.ts`、`word-row-exception-scope-cases.ts`，模式 14／15 及实际 Word PDF 坐标 | 下列专题自动回归通过；当前源原生复验待执行 |
| Word 格内外浮动、文本框、行网格、复杂绕排 | `word-floating-compatibility-cases.ts`、`word-drawing-wrap-cases.ts`及 `pagination.spec.ts` 专题子集 | 下列专题自动回归通过；当前源原生复验待执行 |
| Word 字符排版、字体窗口和选择窗格 | `word-gap-closure.spec.ts` 的 5 个专题用例及直接相关底层回归 | 下列专题自动回归通过；当前源原生复验待执行 |
| Word 第一轮 1:1 渲染／交互 | `word-parity-1to1.spec.ts` 的 2 个专题用例，含页面、拼音／首字下沉、字效、表格公式和审阅／阅读视图 | 下列专题自动回归通过；当前源原生复验待执行 |
| Word 第二轮 1:1 渲染／交互／功能区 | `word-parity-wave2.spec.ts` 的 3 个专题用例，含艺术边框／艺术字、引文／索引／域、模板部件和组合绕排 | 下列专题自动回归通过；当前源原生复验待执行 |
| 同机字体迟到及共享工作台 | `pagination.spec.ts` 的迟到字体组合输入、`workspace.spec.ts` 中原生字体／段落／单元格窗口及独立宿主专题子集 | 当前字体／工作台与本轮补充回归共同承接 |
| PPT 小字号行框 | `presentation.spec.ts` 的 10pt run／36pt 继承行框，预览／编辑／撤销／打印 | `macos-presentation-parity.test.ts` |
| PPT 页码域及原生起始页码 | `presentation.spec.ts` 的 firstSlideNum=0／7 和 `pptx-import.test.ts` 的边界矩阵 | `macos-presentation-parity.test.ts`、`macos-pptx-parity.test.ts` |
| PPT 极小组坐标与零高线条 | `presentation.spec.ts` 的图像／文字／细线、`presentation-editor.spec.ts` 的真实拖动／缩放和原生单位 | `macos-presentation-parity.test.ts` |
| PPT 生效字体顺序、重复原生格式 | `pptx-import.test.ts` 的失效 EastAsia 声明、6000 段原负载和原 CSS 预算 | `macos-pptx-parity.test.ts` |

机器可核对的逐项来源与当前入口见 [manifest.ts](../../tests/office-parity-v3/manifest.ts)，[coverage.test.ts](../../tests/office-parity-v3/coverage.test.ts)检查映射目标确实注册、且不使用 skip／todo／fails／only。来源字符串不参与运行时加载；一个旧组合用例可拆为多项当前测试，同一当前测试也可承接多个来源，映射行数不是执行用例数。

共享菜单／字号、独立宿主／ShadowRoot 和 Workbook／Presentation 字体窗口已有当前 v3 行为，清单明确映射到现有 `workbench-v3-foundation`、`workbook-v3-daily-workbench`、`presentation-v3-sdk-workbench`，随本轮全仓验证继续执行；不重复实现已存在的能力。

## 当前接入与有效断言

- **Kernel／DOCX**：[事务回归](../../packages/core/tests/macos-word-parity.test.ts)、[逐原断言的原生回归](../../packages/office/tests/macos-word-native-assertions.test.ts)及[原生集成回归](../../packages/office/tests/macos-word-kernel-parity.test.ts)接入当前 `WordKernelSession`。页面／节、主题／属性、故事、ruby／字效、引文与域、模板／封面／部件、表格转换／排序、绘图、修订比较与保护均保存为当前 Kernel 操作。保留精确 XML、五类书目格式、两次严格重开、非法值与不安全 URI 拒绝、身份／锚点以及单步 Undo；批量域与文档选项先整体校验再提交。旧 prepare 的过期拒绝由当前版本向量的条件写入承接，不恢复旧候选或 Session。Mac COMP-01 的四种精确 MIME、每条消息唯一引用及点批注由当前 `collapsed` 永久 ItemId gap 承接；同段光标／空段可创建，左右偏置、删除、压缩、导入后编辑、Undo 和原生点范围分别回归，普通 inclusive 范围不变。
- **Word 版式**：[布局矩阵](../../packages/render/tests/macos-word-layout.test.ts)、[字符与组合版式](../../packages/render/tests/macos-word-parity.test.ts)、[浮动对象闭环](../../packages/render/tests/macos-word-wrap-parity.test.ts)及[域](../../packages/render/tests/macos-word-fields.test.ts)保留模式 14／15、表格原点／默认内边距／物理 CSS margin、行例外、精确／最小行高、CJK 度量、格内外浮动、默认行距、文本框节网格及左右环绕的原坐标／CSS 断言。输入通过当前浏览器编辑器，核对精确源、表格属性、几何和撤销；删除首行重新计算行例外，行高键盘操作增加实际外部高度 1pt。浮动表格跨当前 tableRows chunk／测量单元传递有界的空几何障碍，不复制表格行或拼装整篇；输入、复制、位置修改、三次稳定、两次重开与物理打印分别检查。DOM 像素量化与源磅值分别检查，不改原生容差。
- **工作台／故事**：[专题交互](../../packages/editor/tests/word-macos-parity-workbench.test.ts)使用当前 React 工作台和命令，保留原字体窗口、大小写、隐藏文字、页框／符号、引文／模板、表格、选择窗格、阅读／缩放、批注及绘图真实指针断言。独立导入文本框在原物理页内接入当前输入、选区与页租约；显示层不成为第二文档源。保护对话框也遵守宿主只读状态，打开后切换模式不能绕过。默认模板通过显式宿主存储接口保存经校验的主题／页面设置；[真实 Playground 回归](../../packages/editor/tests/word-v3-default-template.test.ts)检查保存→新建→导入→恢复默认，不保存正文，也不为新文档制造 Undo。未迁移的无关命令继续禁用。
- **自动图文集／文件比较**：自动图文集沿用原版保存 `selection.text().trim()` 的纯文本语义，通过当前选择范围、经过转义的 pre-wrap 段落和 Kernel 文档部件元数据保存；显式本地库可在新文档插入、删除，非法数据及存储失败不能改变源／历史。不是把旧 DOM 片段当作文档源。[真实工作台回归](../../packages/editor/tests/word-v3-auto-text-browser.test.ts)覆盖 260 段跨 chunk 的实际 Ctrl+A、中文／实体／扩展 Unicode／换行、两次严格原生重开和 Undo。旧 DOCX 文件比较入口由[宿主读取器](../../apps/playground/src/word-v3-comparison.ts)与[当前工作台](../../packages/editor/tests/word-v3-compare-document.test.ts)重写：授权 File→当前分块导入→隔离 Kernel 的正文提取，编辑器不依赖 Office codec；当前 Kernel 将标题、文字修订和跟踪设置一次提交。文件大小／文本预算、取消、辅助故事隔离、非法文件与异步读取后的过期版本拒绝均有断言。保留专题的文字差分语义，不把该入口声明为对象结构比较或多作者合并。
- **查找／主题／视图**：[查找](../../packages/editor/tests/macos-word-find-parity.test.ts)保留通配符和特殊字符的精确匹配／替换及 Undo，同时保留默认字面查询、UTF-16、冷 chunk、上限与取消；新通配符扫描有明确工作预算。[主题](../../packages/render/tests/macos-word-theme-parity.test.ts)直接检查文字颜色、形状填色、字体角色与精确 Undo。[草稿](../../packages/render/tests/macos-word-draft.test.ts)、[视图竞态](../../packages/render/tests/macos-word-view-review.test.ts)和[迟到字体](../../packages/editor/tests/macos-font-parity.test.ts)检查真实可变宽连续布局、零页边距、物理打印、组合输入保持及迟到结果隔离。WORD-03 的 11 项字符排版断言同时覆盖 pages／draft 的只读与编辑及物理打印、原生输入／重开两轮；隐藏文字另覆盖已测离屏与尚未发布结果的活动测量单元。内部过期绘制可重排，公开测量取消和当前有效失败仍可观测。
- **PPT**：[原生回归](../../packages/office/tests/macos-pptx-parity.test.ts)、[浏览器／指针回归](../../packages/editor/tests/macos-presentation-parity.test.ts)及[输入／页码审查回归](../../packages/editor/tests/macos-presentation-review.test.ts)保留小字号行框、0／7／边界起始页码、失效 EastAsia 声明、6000 段原负载／原 CSS 预算、极小组坐标和零高线条。显示坐标调整不写回原几何，指针反变换、原生输入、撤销和打印共用当前源；页码显示保留精确缓存来源，邻文选区不会按显示长度偏移。[字体诊断](../../packages/editor/tests/macos-presentation-fonts.test.ts)通过当前 stage 的真实栅格 probe 检查有字／缺字及空白排除、默认字体与实例隔离，修复未投射 script role 而跳过实际 glyph audit 的缺口。

[架构回归](../../tests/office-parity-v3/architecture.test.ts)约束上述实现／测试不导入退役编辑运行时。现存只读 OOXML 解析与 HTML→chunk 初始化仅用作 codec／夹具转换，编辑和历史始终属于当前 Kernel。

## 开发期失败与修复证据

`.cache/macos-parity/` 保留原始输出，不覆盖首次失败。`commands.jsonl`记录主线命令、时间和原始退出码；`kernel-*`、`render-*`、`workbench-*`保留各条线的失败和复验。

已暴露的真实问题包括：6000 段初始化 position 二次增长突破原 RPC 预算；PPT 派生页码输入／选区映射及非活动页面重排失效；草稿 IME 重排丢失、连续行 keep-lines 空隙、并发页面设置被旧重排覆盖；页眉误入正文；主题文字／形状／字体投影和原生主题关系失效；书目 customXml 二次重开重复；原生编号属性／图片尺寸遗漏及数字 ID 的 CSS；封面 padding 导出、文字阴影语法、结构转换源身份与锚点；绘图和辅助故事的输入／选区／页租约；快速标记／主题编辑导致旧测量取消上报；跨单元浮动表格未作用于后续正文；长段落端点在首个不足长度的片段尾提前返回。每项以实际断言失败定位后修复，不以删除断言或恢复旧编辑器处理。

首轮统一验收 `43-final-suite` 为 173 文件／1915 项，1906 通过、9 失败。除本机时延外，暴露了普通段落冷读取多读前驱、目录末尾零高域被定位到下一节、格式标记切换多余重排，以及既有测试对新启用命令／57 项格式属性的旧预期和 pin mock 契约缺项。冷读取通过当前 descriptor 的保守 `mayHaveTables` 提示修复；本地／远端建表、恢复与未 flush 重开不能留下错误 negative，纯文本输入与历史保持零样式写入／零 asset digest。零高域限定在自身节的最后物理页；普通 ¶ 切换保持零正文 DOM 替换，仅含隐藏文字的已测量块重新排版。

后续组合检查另发现无标题文档在主题修改后引入显式 `undefined`，直到新表格持久化才报错，已在当前 metadata overlay 保留真正的缺省字段，不放宽二进制校验。封面标题／作者与可编辑封面段落同一 Kernel 事务保存，补足冻结版本的 metadata 行为；单步 Undo 与两次严格原生重开保留其他文档属性。部件解析保留合并单元格、多段落、三类命名样式及行内 CSS 覆盖；不支持的片段在提交前明确拒绝。原生两次重开与 Undo 发现并修正了 keepSource 粘贴中后续无命名样式的 run 继承前一 run 字符样式的问题，普通输入／合并格式／纯文本粘贴的继承保持原约定。

实际跨 chunk Ctrl+A 保存自动图文集又暴露了迟到的原生 selectionchange：逻辑范围的离屏末端没有 DOM，旧原生折叠光标未被清除，随后覆盖了当前逻辑范围。当前输入恢复在无法表示完整范围时清除旧原生选区，保留永久源端点，既不挂载也不 pin 逻辑末端。文件比较新测试的早期失败还纠正了测试口径：flush 后保守的 node／revision locator 可保留已撤销 ID，Undo 应比较完整语义源／属性／修订和单步历史，不能要求这些派生索引的 JSON 字节恢复；无效／过期文件的断言仍同时检查全部索引及版本没有变化。首次输出分别保留在 `render-87-auto-text-range.log`、`47-compare-document.log`、`48-compare-document.log`。

长自动图文集撤销缩页还暴露了两处旧 DOM／新布局交错：网格 MutationObserver 和 `refreshFieldsForPages` 访问尚未卸载的旧页号。前者与后者都仅在内部枚举时跳过失效页面，公共 `layout.page`／跳转／pin 的错误校验不改。`render-92-auto-text-page-error.log` 保留字段刷新到 `scrollTopForPage` 的准确首错栈；自动图文集的实际跨文档／两次严格重开／Undo、存储失败和异步只读门禁保留原强断言。

早期构建／类型失败、夹具字体 load 接口、测试定位／就绪修正和新测试静态类型错误也保留在对应日志；这些与产品缺陷分开理解。`render-45-table-continuation.log`保留原 520 行大表 633.6ms／<400ms 的本机失败；`43-final-suite.log`保留 Word 浏览器 synthetic wrapper 的 reviewMaxMs 36.39999997615814ms／<30ms，功能布尔值通过、错误为空、digest 为 0。不为 i3 时延单独重跑求绿。未运行四个官方 M5 基准脚本，不改阈值、负载、RPC／DOM 预算、根脚本或历史验收。

## 当前源码验收

本轮限定专题的实现／测试迁移完成，源码为基于 `f118c561` 的本批迁移提交。用户随后追加授权将本批改动提交并推送到 `feat/v3-react-workbench-v1-style`，实际交付提交以该分支 Git 历史为准。最终命令在三条实现线冻结后独占、顺序执行，原始日志位于 `.cache/macos-parity/`。本地为 Linux／Node v24.13.0／Intel Core i3 VM，非 macOS 原生 Office 环境。

| 最终命令／原始日志 | 原始退出码及结果 | real／user／sys（秒） |
| --- | --- | --- |
| `pnpm build`，`51-final-build.log` | 0；SDK 与 Playground 构建通过 | 20.55／32.71／2.26 |
| `pnpm check:boundaries`，`52-final-boundaries.log` | 0；依赖及源导入边界通过 | 2.16／3.40／0.18 |
| `pnpm check:compat`，`53-final-compat.log` | 0；ES2019／Firefox 115 ESR／Chrome 109／LAN HTTP 兼容检查通过 | 3.89／5.45／0.27 |
| `pnpm typecheck:built`，`54-final-types.log` | 0；Playground 与全部工具／测试类型通过 | 36.88／55.53／2.25 |
| `pnpm exec vitest run --maxWorkers=1 --reporter=default --reporter=json --outputFile=.cache/macos-parity/55-final-suite.json`，`55-final-suite.log` | 1；184 文件，1943／1944 通过，0 skip；唯一失败为原 520 行表格 513ms／<400ms 的本机时限 | 759.82／783.28／86.26 |
| `node scripts/v3-wave-b-smoke.mjs`，`56-final-lan-smoke.log`／`56-lan-smoke.json` | 0；三种格式打开／编辑／下载保持同画布，Word 打印 1 页，classic Worker 与非安全 LAN HTTP 通过，`errors: []` | 9.68／8.90／1.80 |

31 个本专题及防回退入口共 223 项全部通过；清单映射到的既有共享菜单／字体／字段等回归另随全仓执行。独立打包 JS／React 19／Node 消费、原生输出／重开、Node 渲染、Core CRDT fuzz 7／7 均通过。`55-summary.json`记录专题文件计数口径；不把映射行数当作执行数量。全仓唯一失败的 520 行用例在第一个时限断言处停止，该次运行没有继续执行它后面的断言；失败完整保留，不放宽 <400ms、不为 i3 单独复跑求绿。

最终全仓内的 Word synthetic-2000-pages 浏览器 wrapper 通过，reviewMaxMs 为 17.299999952316284ms，`digestCalls`与`coldSelectionAssetDigestCalls`均为 0，`errors: []`，释放后 DOM／pins 为 0。原始对象另存 `55-word-editor.json`；首轮 36.39999997615814ms／<30ms 对应 `43-word-editor.json`及原日志仍保留。这些不是四个官方 M5 基准，也不是当前源原生视觉认证。

当前源码原生 Microsoft Office 和 M5 验收待全部迁移完成后统一执行。历史已通过项目、历史失败及原始覆盖边界继续保留，不据自动回归通过宣称跨平台逐像素相等。
