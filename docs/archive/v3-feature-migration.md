# V1 → v3 用户功能迁移清单

## 2026-12-13　阶段 4～8 集成

从 `main@96f1593e` 在本地 `feat/v3-stage4-8-integration` 完成[协作基础](v3-stage4-8-wave0.md)、[阶段 4 Word 页面和对象](v3-stage4-word.md)、[阶段 5 Excel 和阶段 6 PowerPoint](v3-stage4-8-wave1.md)、[阶段 7 Word 引用与审阅](v3-stage7-word.md)及[阶段 8 集成验收](v3-stage8-acceptance.md)。以对应阶段的范围及回归为准，保留下文早期记录。未合入主线、推送或发布。

`b0defbb9` 包含实机 Office 重存发现的修复。全仓 224 文件、2293 项通过，零跳过。构建、边界、兼容、完整类型、CRDT fuzz 7 项、独立打包、局域网 HTTP Smoke 和四项官方 M5 基准通过。Word 已原位测量外部原件，661 项目录变体 DOM 峰值 7970。千万格滚动掉帧 0，实际 XLSX 双键排序 204.74 ms、筛选 122.47 ms，单 Worker 最大约 293.3 MB。额外冷适配器含按需生成瓦片，排序和筛选仍超过 300 ms。历史计时和全部失败保留。

Word 大纲编排限同块同级标题，缩略图按可见布局片段绘制。演示文稿跨文档剪切按复制处理。原生实机范围见[核对表](v3-office-parity-checklist.md)。

## 较早的阶段记录

2026-12-13，[阶段 6 演示文稿](v3-stage4-8-wave1.md)的全仓 2266 项、官方 200 页与扩展 500 页通过。Mac PowerPoint 复测发现多母版复用主题文件、备注和原生图表默认值问题。修复集成至 `eab38604`，105 项复核通过。新文件无修复提示，编辑保存后两轮严格重开保留双母版、图表、表格和两页备注。

2026-12-13，[阶段 5 工作簿](v3-stage4-8-wave1.md)已合入本地集成分支。修复后 `b4eca42c` 的 2247 项全仓、千万格 M5、120 轮并发及真实 XLSX 两路打开、编辑、保存和严格重开通过。Mac Excel 16.114.1 复核现代线程、智能表计算列与条件格式，保留首次修复提示、严格重开失败、四项集成回归和 B0 冷适配器计时。

2026-12-13，[Wave 0 协作基础](v3-stage4-8-wave0.md)和[阶段 4 页面及对象](v3-stage4-word.md)已在本地集成分支完成阶段验收。实现 `c0542b6e` 全仓 198 个文件、2175 项通过，M5 三个 Word 样本及 3000 页长会话通过。合并表格行距已接近此前 Microsoft Word 输出，两份网格样本均为 6 页。实机复测另列，保留早期失败和字体缺字记录。

2026-12-12 [阶段 4 前 Mac 实机验收](v3-pre-stage4-mac-acceptance.md)从主线 `798acae8` 继续。原生 Office 的复测、当前修复及 M5 结果见文末。本次未开始阶段 4。

2026-12-12 后续复核已将 macOS Microsoft Office 对照范围扩展至 11 月 24～27 日。最新实现、对应回归、Ubuntu 计时失败和待实机复验项见[Word、Excel、PowerPoint 逐项核对表](v3-office-parity-checklist.md)。下文的首轮结果仍按当时范围保留。

2026-12-12 追加授权：优先完成 [macOS Office 1:1 专题迁移](v3-office-parity-migration.md)，不再以原阶段顺序阻塞其相关能力；仅覆盖此前集中进行的 macOS Microsoft Office 还原及配套有效回归，不整体恢复全部 V1 或 LibreOffice 专项。必须重写到当前 Kernel、渲染器、工作台，保留有效断言；不恢复旧 Session／旧文档模型，不以选择器替换代替迁移。用户允许本任务并行使用子智能体；当前源码原生 macOS 复验留到专题全部迁移完成后。

核对日期：2026-12-11。冻结对照：清理前主线 `a0573aacf72074ed021a24d457335e855fabadb9`；阶段 0／1 起点 `f0fb57bd`（#46），历史分支 `feat/v3-migration-excel-preview`；阶段 2 基于 main `b13f8bd9`，实施分支 `feat/v3-migration-workbench`。阶段 3 基于 main `f1cd5b63`，本地分支 `feat/v3-migration-daily-editing`，当前最终收口源码 `6ecc529c`（上一轮 100% 收口 `1b7957e1`；review 修复 `a02c561d`；初始阶段 3 实现 `9883f7ff`）；实现与验证见文末阶段 3 记录。以当前 v3 为唯一实现主线，历史版本仅用于核对真实行为与迁移有效测试，不恢复旧 Session、单 HTML 持久化包或全量单元格 DOM。

本轮 React 工作台与 V1 操作样式恢复基于 main `9d90b0e1`，实施分支 `feat/v3-react-workbench-v1-style`；本轮实现、完整验收及开发期失败另见文末，既有阶段 2／3 与 M5 历史证据保持原样。

本清单登记已有用户功能的迁移工作，不替换 R1／R2／R3 编号、放宽既有性能门槛或重写历史验收。旧 [Office 覆盖表](office-feature-coverage.md)及[功能缺口](office-feature-gaps.md)记录的是 V1 阶段；其中的“已完成”和指向已删除代码的引用不能作为 v3 完成证明。

## 状态与关闭条件

- **已有**：当前代码存在对应实现和入口；仅限列出的范围，原有验收见 [v3 工作台记录](v3-workbench-acceptance.md)。不等于本轮重新完成原生 Office 或 OS IME 验收。
- **部分**：已有子集，须按“剩余工作”补齐；不能用一个通用 API 代替完整用户流程。
- **缺入口**：底层已有相关能力，但当前工作台没有对应控件或完整流程。
- **缺实现**：当前编辑/渲染链路未迁移。导入保留或导出重开不算预览、编辑完成。
- **待复验**：当前源保留了实现基础，但缺少足以证明 V1 行为等价的当前源测试。
- **本轮恢复**：实现与本轮定向测试一起记录在文末；不代表对象编辑或后续阶段已经完成。

每一项按 **来源保留 → 预览 → 事务/命令 → 工作台入口 → Undo/Redo → 原生导出重开 → 组合/性能证据**核对，分别登记，全部满足该项声明范围后才关闭。读取与预览不能产生文档修改或历史；字体、几何与图片加载失败要明确报告。所有缓存属于当前会话/视图，迟到结果不得进入新工作表。

阶段：0 清单；1 Excel 对象预览；2 SDK 公共工作台；3 三格式日常编辑；4 Word 页面/对象；5 Excel 完整流程；6 PPT 高级编辑；7 Word 引用/审阅/高级阅读；8 三格式整体验收。阶段 0／1 的历史记录保留；阶段 2 的公共工作台已交付；本轮交付阶段 3 的日常编辑范围，阶段 4～8 及本表明确保留的后续范围继续开放。

2026-12-11 追加授权：阶段 4～8 的功能区界面和样式提前恢复，按冻结 V1 基线进行 1:1 对照；底层未迁移的功能显示为灰色、不可点击。此授权只提前界面，不关闭 W/X/P 功能项、开启对应编辑逻辑或替代各阶段功能／性能验收。当前执行与验收计划见文末“审查修复与 V1 界面恢复计划”。

性能验收环境决定（2026-12-09）：用户明确当前 i3 运行在虚拟机中，性能不足，后续性能门槛由 MacBook Air M5 验证。保留既有阈值、负载、断言和本机测量记录；当前源的 M5 性能验收待执行。继续迁移及必要的功能、正确性验证，不再把当前 i3 虚拟机的时延超限作为继续实施的阻塞项。

## 公共界面与接入

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| C01 普通 JS / React 编辑器挂载 | 已有 | 保持宿主 Session 所有权、卸载释放、实例隔离；持续独立包消费检查 | 8 |
| C02 SDK 可复用完整工作台 | 阶段 2 完成 | 完整工作台已迁为原生 React，统一从 @doffi/editor/react 提供；主入口保持零 React 核心编辑器。Plain JS 工作台已退役，V1 紧凑样式已恢复；本批源码 `ed0fac32` 的 M5 原门槛验收已通过，见文末 | 2 |
| C03 Office 选项卡和上下文选项卡 | 阶段 2 完成 | 真实可执行选项卡、只读折叠／回退与选区驱动上下文工具已交付；按 2026-12-11 追加授权提前恢复阶段 4～8 界面，未迁移命令灰色禁用，底层能力继续开放 | 2 |
| C04 命令状态、混合格式和异步可用性 | 阶段 3 已交付；后续开放 | 三格式本阶段完整命令、混合态与选区／只读／IME／在途门控，含 Word 高级格式、Excel 单元格与 PPT 整框／多对象文字回显；阶段 4～7 新命令随各阶段接入 | 2、3、4～7 |
| C05 菜单、属性对话框和焦点恢复 | 阶段 3 已交付；后续开放 | 本阶段原生属性窗口与停靠窗格、动态禁用／隐藏页签校验切页、键盘焦点恢复和单步撤销已交付；页面／绘图／高级表格／数据规则／母版窗口保留后续阶段 | 2、3、4～7 |
| C06 字体/字号与主题色菜单 | 阶段 3 完成 | 分组／最近／中文／系统字体、输入筛选与按需本机枚举，宿主字体增量更新、缺字体提示；中文号字与各格式精确范围／步长；动态 10×6 主题色、标准色、15 色突出显示、自定义／自动／无色及可逆悬停，零源修改／零 Undo；本批 M5 原门槛验收通过，范围及数据见文末 | 3 |
| C07 右键菜单与快捷键 | 部分；阶段 2 已交付 | Word 正文／表格／行内图片右键、隔离的 1～2 字符 Alt Key Tips、已有真实命令快捷键已迁回；阶段 7 高级阅读／引用范围仍开放，不宣称完整 PPT／Excel 右键 | 2、7 |
| C08 文件/打印入口与宿主回调 | 部分；阶段 2 已交付 | 三格式宿主文件回调、Word 系统打印／预览、输出前草稿提交及 64 MiB 消息预算已交付；阶段 8 输出组合、跨环境和 M5 性能闭环仍开放 | 2、8 |
| C09 批注、建议覆层和宿主协作 | 部分 | 保持 v3 永久锚点与建议分支；核对勾选、上下文、资源、接受/拒绝及单次 Agent 撤回的产品入口 | 5～8 |
| C10 只读/编辑切换及资源释放 | 已有 | 保留同画布、只读保护、取消、Worker/监听器/URL 释放及来源不变测试 | 8 |

当前 SDK 依据：[零 React 核心编辑器入口](../../packages/editor/src/index.ts)、[React 工作台入口](../../packages/editor/src/react-workbench/index.ts)、[Word 工作台](../../packages/editor/src/react-workbench/word/WordWorkbench.tsx)、[Excel 工作台](../../packages/editor/src/react-workbench/workbook/WorkbookWorkbench.tsx)、[PPT 工作台](../../packages/editor/src/react-workbench/presentation/PresentationWorkbench.tsx)。Playground 三格式页面仅作薄宿主接入示例。V1 依据为冻结版本的 [`react-office`](https://github.com/RobotSe7en/doffi/tree/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/react-office) 和 [`workbench.ts`](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/workbench.ts)。

## Word

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| W01 正文输入、UTF-16、跨段落选择/拆并 | 已有 | 保持虚拟正文、冷片选区、中文组合输入、Undo/Redo；OS IME 实机证据单列 | 8 |
| W02 粗斜体、下划线、删除线、字色与高亮 | 阶段 3 完成 | 光标 typingFormat、选区混合态、增减字号、五种大小写、光标／选区／全段清格式及字符边框／底纹，含事务、Undo/Redo、画布与 DOCX 重开 | 3 |
| W03 高级字体与中文排版 | 阶段 3 已交付；后续开放 | 上下标／单双删除线互斥、隐藏文字、18 种下划线与颜色、缩放／间距／升降／字距／网格、OpenType 五项、四字体角色及复杂文字字号／字重／倾斜、三语言、五态着重号、大小写互斥、paragraphMark 和纯视图 ¶ 已交付；拼音／带圈字／首字下沉／chineseLayout 留阶段 7，文本效果归 W23 | 3、7 |
| W04 完整段落窗口与制表位 | 阶段 3 完成 | 段落三页签、分散对齐／正文与 0～8 大纲级别／缩进间距／行距／分页四项／中文版式六项；七种快捷边框与边框底纹双页签；制表位窗口及真实 Tab embed，普通段落缩进 ±24pt，批量单步历史与 DOCX 重开 | 3 |
| W05 样式库、样式编辑和格式刷 | 阶段 3 完成 | 快速样式库及可逆段落预览、根据格式创建样式、管理窗格；段落／字符／表格样式新建修改、删除并跨冷热 chunk 全文替换、关系／排序／默认与 13 条件区域、恢复继承；格式刷 once／sticky／Esc，含 run 与 paragraph；源 CSS／画布刷新及 DOCX 重开 | 3 |
| W06 编号与多级列表 | 阶段 3 已交付；后续开放 | 六种预设、1～9 级、已有列表应用／续编／重启、自定义九级属性与关联样式、四种内置及上传 PNG 图片项目符号（校验→CAS→按需水合）、跨 chunk numberingEffects；大纲视图联动与 W31 全矩阵留阶段 7 | 3、7 |
| W07 页面设置、分节和分栏 | 缺入口/部分实现 | 页边距、纸张、方向、连续/奇偶页节、栏设置、垂直对齐及行号；预览/编辑/输出同几何 | 4 |
| W08 页眉、页脚和页码 | 缺入口 | 双击故事切换、上下文工具、首页/奇偶页、链接前节、页码创建与格式；原生重开 | 4 |
| W09 页面背景、水印与边框 | 缺入口 | 页面颜色、水印、普通和艺术边框；不改变正文内容 | 4 |
| W10 表格基础结构与拖动尺寸 | 已有 | 保持行列插删、合并拆分、宽高、选区和原生重开回归 | 8 |
| W11 表格属性、样式与高级操作 | 缺入口/部分实现 | 属性选项卡、边框底纹/斜线、方向/对齐、自动调整/分布、拆表、绘制/擦除、文本↔表格、排序和表内公式 | 4 |
| W12 图片插入 | 已有 | 保持授权字节、资源隔离和重开；多来源/粘贴图片等价待补 | 4 |
| W13 图片/绘图布局、裁剪与排列 | 缺入口/缺实现 | 对象选择、环绕、位置/尺寸、旋转翻转、裁剪、层次、组合及选择窗格 | 4 |
| W14 形状、文本框和连接线 | 缺入口/缺实现 | 插入与文字/外观、端点绑定、几何及批注锚点；原生可编辑输出 | 4 |
| W15 八类已声明图表与数学公式 | 缺入口/缺实现 | 当前保留/渲染基础不算内部编辑；恢复图表数据/属性、公式结构和对应对话框 | 4、7 |
| W16 查找替换和定位 | 部分 | 基础查找替换已有；恢复通配符、特殊字符、定位、全部替换原子历史 | 7 |
| W17 富格式/选择性粘贴 | 阶段 3 已交付；后续开放 | 五种选择性粘贴、阶段 3 字符／段落属性、来源样式与编号、表格及行内图片；跨文档授权图片字节经校验与 CAS，mergeFormat 按 V1 剥离字族／字号／字色／底纹并保留强调与链接；批注／浮动对象／脚注尾注／域等复杂语义留阶段 7 | 3、7 |
| W18 脚注尾注 | 缺入口 | 创建/编辑/导航、编号设置和分隔线，源引用与故事同步 | 7 |
| W19 书签、交叉引用和题注 | 缺入口 | 创建/管理与更新引用，图表目录和页码同步 | 7 |
| W20 目录及其他目录域刷新 | 部分 | 已有目录扫描/刷新；恢复目录创建、选项和页码/链接用户流程 | 7 |
| W21 引文、书目、索引与引文目录 | 缺入口/部分实现 | 管理源、五类书目样式、XE/INDEX、TA/TOA 的创建与编辑，保留当前域求值 | 7 |
| W22 高级域、属性与符号 | 缺入口 | 域插入/选项、日期时间、文档属性和高级符号；保留缓存与可求值状态的区别 | 7 |
| W23 封面、文档部件、模板与艺术字 | 缺入口/缺实现 | 迁回 V1 已完成子集，不扩展外部模板或任意三维材质范围 | 7 |
| W24 批注与回复/解决/重开 | 已有/待复验 | 核对完整线程、跨片锚点、删除与失效处理；恢复上下文菜单和导航 | 7、8 |
| W25 接受/拒绝已有原生修订 | 已有 | 保持批量一次历史；核对正文、格式、表格结构等已声明修订类型 | 8 |
| W26 修订录入与显示模式 | 缺入口/缺实现 | 开启修订及文字/格式/结构录入；简单/所有/无/原始显示，前后处导航 | 7 |
| W27 文档比较与限制编辑 | 缺入口/缺实现 | 生成原生修订的比较、只读/仅修订/仅批注/仅填表保护与命令一致性 | 7 |
| W28 页面/结果导航与统计 | 部分 | 当前标题大纲、页码状态已有；补页面缩略图/结果导航、定位、字数统计 | 7 |
| W29 阅读与编排视图 | 缺入口/缺实现 | 草稿、专注、大纲升降级/折叠/移动、沉浸阅读、网格线和拆分窗口 | 7 |
| W30 页面适配与缩放 | 部分 | 当前缩放范围与控件较少；恢复单页/多页/页宽适配及 V1 已验收的缩放范围 | 7 |
| W31 完整排版的预览/编辑等价 | 待复验 | 已复核 28 组 Word PDF，合并表行高和两份混排分页仍有偏差。继续按固定字体复核预览、编辑与打印 | 4、7、8 |
| W32 内容控件 | 缺入口/缺实现 | 恢复已声明控件的创建、属性设置和填写，保留控件边界、选择和原生重开；不扩展任意表单运行时 | 7 |
| W33 文字/对象/区域选择 | 部分 | 核对左侧行选择、对象和矩形区域选择、V1 已有的多选子集及相应批注行为；完整非连续文字编辑原本未验收 | 4、7 |

当前依据：[v3 命令](../../packages/editor/src/word-v3/commands.ts)、[输入](../../packages/editor/src/word-v3/input.ts)、[功能区](../../packages/editor/src/react-workbench/word/WordWorkbench.tsx)、[修订](../../packages/editor/src/word-v3/review.ts)。V1 依据：冻结版本的 [`word-command-types.ts`](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/rich-text/word-command-types.ts) 与对应 router、controls、`tests/browser/word-parity-*.spec.ts`；历史原生证据见 [Word 实机记录](native-office-macos-acceptance.md)。

## Excel

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| X01 Canvas 网格、冻结、隐藏与行列几何 | 已有 | 保持两张网格 Canvas、零单元格 DOM、Worker 几何和大表门槛；RTL 网格等价另核对 | 8 |
| X02 三类基础图表预览 | 本轮恢复 | 柱/线/饼、当前引用/公式、字面向量、轴/标题/标签、过滤与诊断；见本轮测试范围 | 1 |
| X03 图片预览 | 本轮恢复 | 授权 CAS、裁剪、旋转/翻转、源层次、冻结分片与资源回收 | 1 |
| X04 形状与文本框预览 | 本轮恢复 | 已声明预设、主题外观和富文本；共享绘制器及有界可见对象层 | 1 |
| X05 原生可见经典备注框 | 本轮恢复 | 复用共享备注框绘制；完整线程面板和隐藏备注悬停交互仍属 X16 | 1、5 |
| X06 输入、公式栏、名称框和 IME | 已有 | 保持输入提交序列及焦点；不把支持单元格输入等同于局部富文本编辑 | 8 |
| X07 套用已有样式 | 阶段 3 完成 | 保留 1024 格同步格式上限和明确提示；原生命名单元格样式 definitions／names／bindings 的查看、应用、新建、修改、删除及六个 apply 标志精准传播，含 styles.xml 导出重开 | 3 |
| X08 完整单元格格式工具 | 阶段 3 完成 | Ribbon 字体／对齐／数字与六页签格式窗口：12 数字分类、五种下划线、13 边框线型及斜线、17 图案与纯色／无／线性及路径渐变、旋转／竖排，保护页只读；Canvas 换行、删除线、双线、缩字、fill／justify／distributed 和样式即时刷新；手术式 styles.xml 重开；局部富文本仍属 X06 | 3 |
| X09 工作表/行列/合并/冻结 | 阶段 3 已交付；后续开放 | 工作表移动／独立 nativePart 复制与名称冲突、三态可见性且至少留一张可见表；行列独立隐藏／恢复原尺寸、插入 before／after／none 格式继承、合并 reject／clear；智能表／名称／规则／批注／绘图复杂结构全组合留阶段 5 | 3、5 |
| X10 排序与筛选 | 部分 | 当前单键及等值筛选已有；恢复多键、条件/显示值、表内筛选及外围公式/合并语义 | 5 |
| X11 查找替换 | 部分 | 当前仅检索已加载片；补全表/全工作簿、值/公式、整格匹配、替换和取消 | 5 |
| X12 复制、剪切和选择性粘贴 | 部分 | 保持公式/样式基本复制；迁回 HTML、内部规则/表/名称/批注/对象、跳空和剪切引用联动 | 5 |
| X13 名称、智能表和表样式 | 缺入口/部分实现 | 创建/调整表与名称、计算列/汇总、结构引用、扩展和样式选项 | 5 |
| X14 条件格式与数据验证编辑 | 缺入口/缺实现 | 保持已有读取/绘制，补规则管理与七类验证；停止/警告/未知结果及一次历史 | 5 |
| X15 图表/图片/形状内部编辑 | 缺入口/缺实现 | 本轮只恢复预览；数据/标题/外观、裁剪/拖动、层次与锚定响应仍待迁移 | 5 |
| X16 经典备注与现代线程交互 | 缺入口/缺实现 | 当前合成样例在 Excel 批注面板为空，重存丢失线程。保留查看/创建/回复/解决/重开/删除、范围锚点、needs_reanchor 及重定位 | 5 |
| X17 原生输出、PDF/PNG和打印设置 | 部分 | 已核对 A4 横向两页预览。补页面设置入口、同纸型原生输出对照和现代线程兼容性 | 5、8 |
| X18 公式当前结果与依赖计算 | 已有/待复验 | 沿用第一方公式引擎与已选函数范围；图表不能使用导入缓存替代当前结果 | 1、8 |
| X19 网格缩放与对象坐标 | 部分 | 125% 下 B1 命中、名称框、公式栏、输入及撤销已复核。浮动对象与冻结裁剪组合仍待复验 | 5 |
| X20 人机建议与批注提交流程 | 部分 | 保持 Kernel 分支能力；核对区域/表/全局上下文、产品入口及对象权限 | 5、8 |
| X21 单元格/绘图超链接 | 缺入口/部分实现 | 保留原生链接不等于能够查看/创建/修改/移除；恢复授权导航和相应选区交互 | 5 |
| X22 填充与清除 | 阶段 3 已交付；后续开放 | 四方向填充与填充柄、等差数列、合并逻辑种子和禁止截断、公式引用重写、source／preserve／formatsOnly 三模式及 all／contents／formats 清除与重算、单步历史；清批注及规则／表深层组合留阶段 5；快速填充模式识别原本未实现 | 3、5 |

当前依据：[Canvas](../../packages/render/src/workbook-v3/canvas-surface.ts)、[编辑器](../../packages/editor/src/workbook-v3/editor.ts)、[功能区](../../packages/editor/src/react-workbench/workbook/WorkbookWorkbench.tsx)。V1 依据：[编辑验收矩阵](workbook-editing-acceptance.md)、冻结版本的 [`workbook`](https://github.com/RobotSe7en/doffi/tree/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/workbook) 及相应浏览器/原生组合测试。历史阶段验收不能直接关闭这些迁移项。

## PowerPoint

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| P01 单页预览与虚拟缩略图 | 已有 | 保持源层次/主题继承、冷页切换、资源 LRU。已修复首张缩略图被遮挡，复核授权 11 页样例 | 8 |
| P02 幻灯片新增/复制/删除/排序 | 已有 | 保持备注、资源、身份克隆及一次历史 | 8 |
| P03 文本/形状/图片/表格/三类图表插入 | 已有 | 仅已声明类型；核对原生导出可编辑及 Undo/Redo | 8 |
| P04 几何、排列、对齐与分布 | 已有 | 保持多选、拖动/缩放/旋转、翻转和单次提交。已复核带备注占位符的页内拖动和撤销，吸附仍留原范围 | 8 |
| P05 文字字体、段落与属性窗口 | 阶段 3 已交付；后续开放 | 字体 Ribbon／双页签、五种下划线与删除线组合、字体角色和直设颜色、字号及间距、清格式；多段拆并与 li、段落／列表／行距间距、autoFit／wrap／anchor、编辑态实时布局、单／多对象整框混合态与批量格式、可逆预览、PPTX 重开；文字方向／分栏／高级列表及主题母版深层继承留阶段 6 | 3、6 |
| P06 对象外观和图片裁剪 | 部分 | 当前基础填充/描边已有；补完整已声明外观、裁剪、相对缩放与主题关联 | 6 |
| P07 组合与连接线 | 缺入口/部分实现 | 组合/取消组合 API 已有；补界面、端点绑定、组内选择和几何联动 | 6 |
| P08 表格结构与外观 | 部分 | 当前结构已有；补表格/单元格外观、精确尺寸、对齐方向及样式入口 | 6 |
| P09 图表数据与属性 | 部分 | 当前分类/系列常量编辑已有；补轴、标题、图例、外观、类型等已声明属性 | 6 |
| P10 主题、母版、布局、备注母版 | 缺入口/部分实现 | 恢复定义编辑面、引用切换、创建/克隆/删除、占位符和影响页提示 | 6 |
| P11 备注 | 已有/部分 | 文字编辑已有，备注母版共用主题引起的原生修复提示已消除。仍需核对定位和母版编辑 | 6 |
| P12 批注与回复 | 部分 | 已核对 PowerPoint 线程与回复显示、编辑重存和精确锚点重开。补完整编辑/删除/回复及导航 | 6 |
| P13 对象/文字剪贴板 | 部分 | 保持当前原子克隆；核对富文本来源格式和系统剪贴板；跨文稿/整页迁移原本未完成 | 6 |
| P14 基础放映与输出 | 已有 | 保持从头/当前页、键盘翻页、退出焦点、原生/PDF/PNG；不计完整动画/演示者视图 | 8 |
| P15 协作建议与定义作用域 | 部分 | 保持分支覆层；补页面/全局宿主入口、定义权限、间接影响和差异审查 | 6、8 |
| P16 文稿尺寸与幻灯片背景 | 缺入口/部分实现 | 恢复当前文稿尺寸、页面背景及主题继承的设置和预览/输出一致性 | 6 |

当前依据：[编辑器](../../packages/editor/src/presentation-v3/editor.ts)、[功能区](../../packages/editor/src/react-workbench/presentation/PresentationWorkbench.tsx)、[属性面板](../../packages/editor/src/react-workbench/presentation/PresentationPanels.tsx)。V1 依据：冻结版本的 [`presentation-editor.ts`](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/presentation-editor.ts) 及 `presentation/*-controls.ts`；旧宿主协议示例要随对应阶段改写，不能继续调用已退役 API。

## 不作为 V1 恢复项

| 范围 | 保持的决定 |
| --- | --- |
| Word 标尺 | 用户已决定移除，不默认恢复 |
| 自动断字词典、宏/VBA、邮件合并、智能校对 | 保持既有排除/边界，不借迁移扩大范围 |
| PPT 完整动画/切换、演示者视图、任意复杂图表 | V1 原本未完成，后续产品需求另列 |
| PPT 全文查找替换、跨文稿/整页剪贴板、完整 PPT/Excel 右键菜单 | V1 原本未形成完整能力，与已删除的 Word 右键菜单区别登记 |
| Excel 透视分析、Power Query、任意函数/数组计算 | 不把旧界面占位按钮计为已实现功能 |
| 身份/鉴权、模型运行、网络房间和正式云存储 | 继续由宿主提供，SDK 不接入 Enterprise 私有数据 |
| 精确旧浏览器、OS IME、原生 Office/WPS 实机 | 按实际环境分别记录；自动化或历史通过不代替本轮实机证据 |

## 阶段 0／1 实现与验证（历史记录）

阶段 0 已建立上述登记与历史状态提示。阶段 1 使用当前 v3 Kernel 的授权资源和有界几何/图表读取，复用第一方绘图、图片、图表和备注框布局；不反序列化完整工作簿、不重新导入 Office、不建立可编辑的第二文档源。图表读取在 Worker 内解析当前引用、按预算装载依赖并计算，未解析/不可求值的内容保留诊断而不读取历史图表缓存。

预览沿用两张网格 Canvas 和零单元格 DOM，通过独立 ShadowRoot 放置对象和测量来源。可见对象分批投影；图片按当前视图缓存已验证的授权资源，滚动不重复做资源摘要，销毁时释放 URL。四个冻结分片共用当前行列几何；绘图超出已存储单元格时，滚动范围仍包含对象。字体替代、缺字和不能计算的图表数据通过回调及工作台提示报告。

现有 [Core 回归](../../packages/core/tests/workbook-v3-preview.test.ts) 12 项及[真实浏览器回归](../../packages/render/tests/workbook-v3-drawings-browser.test.ts) 9 项（含评审补充的 7 项 Core 回归），覆盖：

- 原生示例的柱／线／饼图、图片解码、形状、文本框与可见经典备注；预览和滚动不产生源修改或 Undo 历史。
- 当前公式结果取代导入缓存；跨冷片的 `SUM`／`AVERAGE` 保留加载后的分块描述；字面向量保持唯一来源；预算先于读取；只装载引用片和上游依赖片，下游公式不能占用图表读取预算；失效引用和不可求值结果保留诊断。
- 当前行列隐藏／取消隐藏覆盖原生状态及默认隐藏状态，保留相邻维度和合法元数据；Undo／Redo、分块包重开后仍一致。真实 Worker 中隐藏行／列时柱图由 6 根变为 4／3 根，撤销后恢复 6 根。
- 行插入、表名修改／互换、删除、Undo 与分块包重开。缺少新增来源表名字段的旧包，在首次目录编辑前记录表名；来源信息保存在 v3 共享数据中，不进入严格原生打印元数据。
- 旋转／裁剪、隐藏列、四个冻结分片及原生 XLSX 导出重开后的对象几何；超出已存储行列的对象仍使用当前尺寸。
- 延迟图片响应不能进入已切换的工作表；300 个大部分位于屏外的对象保持有界连接节点和资源读取；同一视图的安全 URL 复用并释放。
- 辅助 HTML 的事件属性、普通及转义外部 CSS URL 在挂入页面前被拒绝；未授权的原生部件和超预算资源不能通过预览接口读取。

验证环境为 Linux x64 虚拟机（用户于 2026-12-09 确认）、Intel Core i3-10100、Node 24.13.0、Chromium 156.0.8078.4。自动浏览器用例与大表基准使用仓库固定的 OFL `Doffi Sans SC`，来源与摘要见[字体清单](../../apps/playground/src/assets/word-fonts/sources.json)；本机没有 `fonts/local/`。Playground 在 1600×1100 下实际打开 `07-three-charts.xlsx` 和 `08-images-shapes.xlsx`，核对三张图表、图片和两个文字对象、查看／编辑几何一致、两张 Canvas、零单元格 DOM及无页面异常；缺少 Inter 时显示 `Inter → system-ui` 提示。截图和机器报告仅保存在忽略的 `.cache/`，不作为原生 Office 等价证明。

| 检查 | 本轮结果 |
| --- | --- |
| 初次提交 `64586b3a` 的 `pnpm check`：边界、构建、静态兼容规则、类型与全仓测试 | 全部通过：132 个文件／1,402 项测试，含当时新增的 14 项预览回归 |
| 评审修复后的包构建、边界、静态兼容、完整类型及相关测试 | 全部通过：Core v3、XLSX 往返／结构、编辑工作台及真实浏览器预览共 12 个文件／125 项；本次未重跑全仓和容量验收 |
| 清单编号、本地链接及 `git diff --check` | 81 个唯一编号、22 个本地链接有效，无空白错误 |
| `node scripts/phase3-2-workbook-ui-benchmark.mjs` | **i3 虚拟机上严格绘制门槛未通过**，没有更新历史验收或调整阈值；后续由 MacBook Air M5 验证，见下表及环境决定 |

大表使用默认 500,000×20＝10,000,000 个实际单元格和 5,000 个公式，真实 Chromium、classic Worker、原生 wheel 输入。初次实现代码实测冷启动 325.3ms、单格编辑 15.0ms、模式切换 0.6ms、峰值 DOM 15、滚动帧间隔 p95 16.7ms、掉帧 0、热路径资源摘要调用 0，行为／输入／资源释放断言均满足；单次绘制最大 18.2ms，未满足每次小于 16ms 的既有门槛。

| 顺序复测 | 单次绘制最大值 | 严格基准结果 |
| --- | --- | --- |
| 本轮首次实现 | 18.6ms | 未通过 |
| 保留无对象同步绘制路径后，第 1 次 | 18.4ms | 未通过 |
| 清理前起点 `f0fb57bd`，第 1 次 | 13.1ms | 通过 |
| 本轮最终实现，第 2 次 | 18.2ms | 未通过 |
| 同一起点 `f0fb57bd`，第 2 次 | 23.5ms | 未通过 |

基准逐次运行，没有与全仓检查并行；基线也出现超限。上述结果保留为 i3 虚拟机的历史测量。按 2026-12-09 用户决定，后续性能门槛在 MacBook Air M5 上验证，当前不再为追逐 i3 虚拟机跑分阻塞功能迁移。阈值、负载和断言保持不变；当前源的 M5 性能验收仍待执行，不能用历史 M5 通过、平均值或本轮功能测试替代。

对象编辑、完整批注面板／结构重锚、网格缩放、RTL 网格等价和后续阶段继续开放。缺少来源表名且在本轮前已经改名的旧分块包需另行核对，本轮旧包回归只证明未改名旧包的后续编辑。未重做其他浏览器引擎、旧浏览器、OS IME、原生 Office／WPS 实机或完整 V1 1:1 验收。

## 审查问题修复（2026-12-09）

用户要求本次只收口 Neon 对阶段 0／1 的审查问题，包含较小的分配和重复检查问题；阶段 2 继续待实施。以上初次实现及性能失败记录保留。

- 图片显示直接消费当前会话授权的 CAS 字节，保留路径、响应身份、字节数、MIME 容器及解码像素预算，移除主线程重复 SHA-256 和显式字节拷贝。资源描述索引和 URL 在当前视图复用；按 CAS 合并别名，最多四路读取，候选固定资源直到替换或释放。
- 辅助 HTML 仅在内容或主题类变化时重新解析，主题 CSS 仅在变化时重写。对象的测量边界和有界文字／图表模板独立缓存；首次测量包含旋转、描边、阴影与文字溢出，后续滚动先用这些边界筛选，屏外对象不再反复克隆和排版。字体、源内容、对象尺寸和图表数据变化分别使对应缓存失效。
- 同一修订和可见图表批次复用绑定及测量后的图形，继续执行批次总预算。公式位置及依赖块使用现有空间索引；模型适配器一次读取单元格及格式。取消由主线程传到 Worker，覆盖在读和排队请求，并可结束对未返回存储的等待；独立的授权媒体读取可并发，不占用网格与变更的串行队列。
- 图表使用当前筛选条件与行列可见性。整列公式按实际相交的已索引依赖块加载，独立块预算默认 `maxDependencyTiles: 1024`；原有实际读取、公式步骤和文本预算继续执行。`SUBTOTAL` 经筛选、清除和 Undo 后与网格一致；`AGGREGATE` 仍属于当前求值器明确不可求值的范围，预览不得用导入缓存冒充结果。
- `ready` 和切表等待当前绘制完成，程序重置滚动不再自行取消首屏。无对象且无可见备注的工作表跳过对象路径；滚动条仅在配置变化时更新，滚动时复用轨道尺寸。经典备注与其他只读对象一致穿透点击；工作台在切表开始时清空旧表的预览及字体提示。
- 双点锚点按独立的移动／缩放标志响应行列插删；非等宽／等高轴上的必要偏移属于同一结构事务，随历史和分块包保存。经典备注的显示框、未选用的 `commentPr` 框及单元格位置一起映射，完全删除的单元格锚点标为 `needs_reanchor`。原生输出只补写相应标记与偏移，保留其他对象 XML；已验证三种 DrawingML 模式、四种 VML 标志及两次原生重开。
- 越出已存储范围时才建立额外稀疏轴，批量可见性覆盖改为排序后合并；移除图表响应逐项冻结和简单坐标／版本键的 JSON 序列化。

本次新增及扩展的回归位于 [Core 预览](../../packages/core/tests/workbook-v3-preview.test.ts)、[原生绘图往返](../../packages/office/tests/xlsx-v3-drawings-regression.test.ts)、[真实浏览器预览](../../packages/render/tests/workbook-v3-drawings-browser.test.ts)和 [Playground 工作流](../../tests/playground-v3-workbench.test.ts)。最终源码的工作簿相关检查为 **48 文件／522 项通过**，涵盖冷图／新图零显示哈希、四路图片读取、暖滚动零屏外源克隆、单格编辑零辅助 HTML 重解析、纯滚动零图表读取／文字重测、空表零对象帧、首屏图片就绪、备注点击穿透、筛选与整列依赖、Worker 取消和原生锚点重开。详细日志为 `.cache/neon-review/workbook-related-tests.log`。

另有编辑器／Playground **2 文件／12 项通过**，合计 **50 文件／534 项**；覆盖通过真实工作表选项卡切表时清除旧图表诊断、返回后重新报告，以及原有输入、剪贴板和下载工作流。库构建、架构边界、静态兼容、应用／工具类型及 Playground 构建通过。工作台日志为 `.cache/neon-review/workbench-tests.log`。

同一 i3 虚拟机的独占诊断复用了 300 个屏外文本框样本：修复前连续三次滚动为 `661.3 / 596.3 / 547.4ms`，单格编辑为 `606.6ms`；修复后为 `11.9 / 4.0 / 3.5ms` 和 `9.5ms`。首屏 `ready` 时图片由 0 变为 1，显示哈希由 1 变为 0，空表三次滚动的对象事件由 3 变为 0。首次完整对象测量仍记录为 `536.8ms`，没有混入暖滚动样本。结果保存在 `.cache/neon-review/browser-probe-results.log`；这是本机诊断对照，不是固定资源容量或 M5 性能验收。

上述修复提交 `92570476` 的 M5 外部复验结果见下文；后续沿用原阈值与负载。当前 Chromium 功能回归不代替其他引擎、OS IME 或原生 Office／WPS 实机验收。

### Neon 复审的三处边界修复（2026-12-09）

用户转贴的 Neon 报告记录 `92570476` 在 Apple M5 上通过构建／静态检查、41 项相关测试及默认 1,000 万格 UI 基准：冷开 `110.8ms`、单格编辑 `3.2ms`、模式切换 `0.2ms`、单次绘制最大 `4.7ms`、帧间隔 p95 `16.8ms`、掉帧 `0`、峰值 DOM `15`、显示摘要调用 `0`。这些是 Neon 对该提交的外部实测，未在当前 i3 虚拟机上重跑；本节后续修复的 M5 复验仍待执行。

三处问题均由本地回归先复现，再作最小修复：删除唯一可见经典备注的锚定行时清空旧对象视图及滚动扩展，Undo／Redo 恢复相应状态；固定对象的结构事务前后统一使用不含瞬态筛选行的源行列轴，避免无关插删行写入 `-30pt` 偏移；原生输出仅在有轴编辑和相关部件时投影预览，仅对 drawing／VML／comments 关系目标补写锚点，并复用 XML 解析入口、限制 UTF-8 字节数、节点及深度、拒绝 DTD。保留原有坐标／公式重写和原生对象 XML。

最终源码在当前 Linux i3 虚拟机通过包构建、架构边界、静态兼容、应用／工具类型检查，以及 Core 预览／结构、XLSX 绘图往返／结构和 Chromium 对象预览 **5 文件／72 项测试**。覆盖四组移动／缩放标志、筛选后无关行插入／删除、Undo／Redo 和分块包重开、备注视图与滚动范围清理／恢复、无轴编辑时零预览投影、仅对相关部件补写锚点，以及 UTF-8 字节／节点／深度／DTD 边界。39 个本地文档链接与 `git diff --check` 通过；日志为 `.cache/neon-review/followup-final-{build,tests}.log` 和 `followup-types.log`。该次修复尚未重跑全仓、容量或 M5 性能验收，当时阶段 2 未开始；后续阶段 2 记录见下节。

### Apple M5 竞态修复与最终源验收（2026-12-09）

在 Apple M5（macOS arm64、Node `v24.16.0`、Chromium `158.0.8127.108`）复验 `a3f2420e` 时，[真实浏览器预览](../../packages/render/tests/workbook-v3-drawings-browser.test.ts) 的冷开／滚动图片用例稳定触发 `expected 6 to be 5`：原因是在高速 M5 设备上，[Canvas 表面](../../packages/render/src/workbook-v3/canvas-surface.ts)构造挂出 `ResizeObserver` 后，首帧初始回调在首屏图片 `readRange` 延迟期间到达且尺寸未变，仍无条件调用 `invalidate()` 取消了在途读取并迫使重试。

最小修复为在 `CanvasWorkbookSurface` 构造时同步执行一次 `this.resize()`，并在 `ResizeObserver` 与 `window.resize` 回调中仅当 `width`、`height` 或 `dpr` 实际变化时才触发 `invalidate()`。最终源码在 Apple M5 上顺序实测结果如下：

- **构建与静态检查**：`pnpm run build`、`pnpm run check:boundaries`、`pnpm run check:compat`、`pnpm run typecheck:built` 与 `git diff --check` 全部通过。
- **连续稳定性与相关测试**：`packages/render/tests/workbook-v3-drawings-browser.test.ts` 连续 **5/5 次**全部通过（每次 11/11）；Core 预览／结构、XLSX 绘图／结构、浏览器对象预览及 Playground 工作台共 **6 文件／76 项测试**全部通过。
- **默认 1,000 万格 UI 基准**（`node scripts/phase3-2-workbook-ui-benchmark.mjs`）：**`passed: true`** — 冷启动 `106.0ms`（`<2000ms`）、单格编辑 `3.8ms`（`<50ms`）、模式切换 `0.4ms`（`<50ms`）、单次绘制最大 `4.5ms`（`<16ms`）、滚动帧间隔 p50/p95 `16.7 / 16.8ms`（`<25ms`）、掉帧 `0`、丢弃请求 `0`、峰值 DOM `15`、热路径 `assetDigest` `0`。当前 Chromium 功能与 M5 基准不代替全仓回归、其他浏览器引擎、OS IME 或原生 Office／WPS 实机验收。

## 阶段 2：SDK 公共工作台实现与验证

### 交付范围与架构

实施基线为 main `b13f8bd9`，首次交付可执行源码为 `466a041c`，分支保持 `feat/v3-migration-workbench`。Wave 0 冻结公共契约并通过门禁后，三个独立 worktree 分别完成 Word、Workbook、Presentation；本地合回后已删除这三个临时 worktree。未向 main 提交、合并、push 或发布 npm 包。

`@doffi/editor` 提供三格式 `mount*V3Workbench`、统一命令状态与串行队列、原生对话框、菜单、Office 选项卡、隔离样式与 Word 打印助手。功能区、公式栏、缩略图、备注、检查器及协作审阅条均在原编辑画布外；底层会话仍是唯一文档源。普通入口零 React、Office、Node 依赖；所有样式随 TS／JS 输出，按 Document／ShadowRoot 和 styleId 单次注入。实例 ID 使用模块计数器，Alt Key Tips、菜单、ARIA 与焦点相互隔离。

`@doffi/editor/react` 新增三个 `*Workbench` 薄包装，原有三个 `*Editor` 保持不变。回调通过 ref 更新，响应属性增量更新，SSR 不访问 DOM；卸载保留外部会话。Playground 三格式页面改用同一 SDK，仅负责文件／示例／新建、授权 Office 转换、字体与返回操作，旧的专用 TSX／CSS 已删除。

Word 恢复文件、开始、插入、引用、审阅、视图及表格布局上下文工具，含混合格式、三种粘贴、8×8 快速表格、正文／表格／行内图片右键、1～2 字符 Key Tips、快捷键、查找替换、大纲与页码跳转。打印直接在目标文档渲染真实 Shadow DOM，预算失败及关闭路径释放 iframe／预览资源。整段超链接同时修复了段落标记不能被链接包裹的源投影规则，并增加原生 DOCX 导出重开与 Undo／Redo 回归。

Workbook 外置公式栏、工作表标签、诊断、查找和协作审阅条，保留两张 Canvas、零单元格 DOM。命令、公式／浮动输入提交和在途粘贴共用串行队列；IME 与浮动整格编辑门控、切表诊断清理／恢复、取消草稿与审阅分支选择均有回归。PPT 外置虚拟缩略图、备注、属性与图表数据、批注／建议工具；表格、图表、对象上下文按选区显隐，支持混合格式与属性、F5／Shift+F5、四方向翻页、退出恢复页码与焦点。全屏请求保留同步用户激活，退出不恢复内部工具栏。

输出保留宿主原生／PDF／PNG 回调，打印先同步打开窗口再提交草稿；转换前同时验证预计资产编码与完整 JSON 的 UTF-8 字节数，64 MiB 超限不发送、关闭预开窗口。预览 URL 在异常或窗口实际关闭时释放。卸载立即解除在途剪贴板读取的会话订阅，迟到结果以 `RevisionConflict` 拒绝。标题栏首个文件按钮在 busy 时禁用、空闲时恢复可用；Playground 的表格几何在同一次浏览器求值中解析并读取当前 DOM，避免后台分页替换后旧句柄失效。

C02、C03 在阶段 2 声明范围内完成；C04、C05、C07、C08 仅登记阶段 2 已交付子集，阶段 3／7／8 剩余项继续开放。C09 保持当前 v3 批注、修订、建议分支入口，没有恢复 V1 单体 `workbench.ts` 请求／提案 UI。无真实命令的 Word 绘图／设计／布局／邮件、PPT 切换／动画／录制、Excel 自动化等选项卡未加入。

### 回归测试与环境

| 测试 | 本阶段覆盖 |
| --- | --- |
| [共享底座](../../packages/editor/tests/workbench-v3-foundation.test.ts)（3 项） | 五维门控、状态去重、generation、同步观察者重入串行队列、LAN HTTP、ShadowRoot 样式／滚动、菜单／对话框键盘、首个按钮 busy／idle 与上下文扩展 |
| [Word SDK](../../packages/editor/tests/word-v3-sdk-workbench.test.ts)（11 项） | 双实例、只读／同画布、混合格式／冷片、Key Tips、正文／表格／图片菜单、剪贴板／迟到读取、表格／链接事务、快捷键、系统／预览打印预算、窄屏与释放 |
| [Workbook SDK](../../packages/editor/tests/workbook-v3-sdk-workbench.test.ts)（6 项） | 两 Canvas／零单元格 DOM、延迟 Worker／粘贴／公式队列、浮动／IME 门控、诊断、尺寸／重命名对话框、查找、宿主输出与审阅状态 |
| [PPT SDK](../../packages/editor/tests/presentation-v3-sdk-workbench.test.ts)（7 项） | 三类上下文、文本／属性混合态、表格／图表事务、外部备注 IME、全屏／焦点、图片克隆 Undo、双实例／窄屏、剪贴板／打印、宿主文件插槽名称隔离与 onOpenFile 交接 |
| [React](../../packages/editor/tests/react-v3.test.ts)（4 项，保留原 Editor 回归） | 三组件 Node SSR、真实 Plain JS 同行为、增量 props／回调、不重挂载、外部会话、迟到 ready 与异常回调清理 |
| [独立包](../../tests/package-consumption.test.ts)（4 项，扩展原测试） | 五包许可证与退役路径、独立 Plain JS ES2019 零 React、React 19 与严格公共声明、Node 消费 |
| [Playground](../../tests/playground-v3-workbench.test.ts)（5 项） | 三格式编辑／原生重开、LAN HTTP、同画布、诊断切表、Word Key Tips／右键／链接 Enter 与 Esc；原断言保留 |
| [输出预算](../../tests/playground-v3-output.test.ts)（3 项） | 超限零资产读取／零发送、UTF-8 JSON 字节、弹窗及 URL 异常／关闭清理 |
| [原生 Word 合约](../../packages/office/tests/docx-v3-editor-contract.test.ts) | 整段链接与段落标记投影、原生导出重开和历史恢复 |

环境为 Ubuntu 25.10 x86_64、Linux `6.17.0-22-generic`、KVM 虚拟机、Intel Core i3-10100 @ 3.60GHz（8 逻辑 CPU）、Node `v24.13.0`。实际 Chromium 版本及四项基准原始指标见下表。使用仓库 [OFL 字体清单](../../apps/playground/src/assets/word-fonts/sources.json) 的 Doffi Serif SC／Sans SC／Fangsong SC／Kai SC；`fonts/local/` 不存在，没有下载或打包私有字体。共享浏览器 Harness 以 ES2019 构建并提供 LAN HTTP、classic Worker 和仓库字体。

所有验证严格顺序独占执行。计时器记录真实墙钟秒数与原始退出码；完整机器记录在 `/tmp/doffi-stage2-results.json`，每条日志为 `/tmp/doffi-stage2-<记录名>.log`。基准原始报告位于 `.cache/v3-stage2/reports/`；原脚本输出路径通过本地符号链接指向该目录，没有修改脚本。`scripts/` 保持 16 项；外部 `/home/danny/stress-600p.docx` 未复制或纳入 Git，压测仅以 `DOFFI_STRESS_DOCX` 指定并读取。所有运行均未设置 `DOFFI_UPDATE_ACCEPTANCE=1`，没有调整阈值、负载或断言。

### 最终源码命令耗时与退出码

| 记录名／顺序 | 实际命令 | 墙钟秒 | 退出码 | 结果 |
| --- | --- | --- | --- | --- |
| delivery-stress-file | `ls -lh /home/danny/stress-600p.docx` | 0.005 | 0 | 通过 |
| delivery-clean-build | `pnpm exec tsc --build --clean && pnpm run build` | 68.549 | 0 | 通过 |
| delivery-boundaries | `pnpm run check:boundaries` | 1.997 | 0 | 通过 |
| delivery-compat | `pnpm run check:compat` | 3.697 | 0 | 通过 |
| delivery-types | `pnpm run typecheck:built` | 32.639 | 0 | 通过 |
| delivery-playground-build | `pnpm --filter @doffi/playground build` | 9.742 | 0 | 通过 |
| delivery-scripts-count | `ls -1 scripts \| wc -l` | 0.005 | 0 | 16 |
| delivery-all-tests | `pnpm exec vitest run --maxWorkers=1` | 420.072 | 0 | Test Files  138 passed (138); Tests  1468 passed (1468) |
| delivery-e2e-1 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 21.556 | 0 | Test Files  1 passed (1); Tests  5 passed (5) |
| delivery-e2e-2 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 21.505 | 0 | Test Files  1 passed (1); Tests  5 passed (5) |
| delivery-e2e-3 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 22.881 | 0 | Test Files  1 passed (1); Tests  5 passed (5) |
| delivery-node-render | `(cd packages/node && npx vitest run tests/render-service.test.ts)` | 4.88 | 0 | Test Files  1 passed (1); Tests  1 passed (1) |
| delivery-smoke | `node scripts/v3-wave-b-smoke.mjs` | 7.535 | 0 | passed: true, Chromium 156.0.8078.4 |
| delivery-word-benchmark | `DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | 266.856 | 1 | 见下列原始指标与分类 |
| delivery-workbook-benchmark | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 13.123 | 1 | 见下列原始指标与分类 |
| delivery-presentation-benchmark | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 8.01 | 0 | 见下列原始指标与分类 |
| delivery-node-benchmark | `node scripts/phase5-1-node-benchmark.mjs` | 10.593 | 1 | 见下列原始指标与分类 |
| delivery-diff-check | `git diff --check` | 0.006 | 0 | 通过 |

### 四项基准实测

浏览器为 Chromium `156.0.8078.4`。以下毫秒数直接读取原始 JSON，未改变阈值或失败退出码。

#### Word：三组样本

| 样本 | 完整文档时延 ms | 编辑时延 ms | 页／目录／修订／DOM／摘要 | 编辑结构／卸载／错误 | passed |
| --- | --- | --- | --- | --- | --- |
| synthetic-complex-1760-pages | {"coldMs": 400.59999990463257, "tocMs": 1604.0999999046326, "styleMs": 63.299999952316284, "mergeMs": 75.89999997615814, "revisionsMs": 49.199999928474426} | {"modeMaxMs": 5.300000071525574, "typingMaxMs": 28.399999976158142, "reviewMaxMs": 44.60000002384186, "widthDragMs": 172.20000004768372} | {"tocEntries": 662, "revisionCount": 220, "revisionRecordsAfter": 0, "physicalPages": 1803, "peakDom": 6397, "digestCalls": 0, "errors": []} | {"peakDom": 2139, "selectAllColdPreserved": true, "coldBodyChunksBefore": 127, "coldBodyChunksAfterAll": 126, "modePreserved": true, "selectionCanvasConstant": true, "modeChildListMutations": 0, "coldSelectionAssetDigestCalls": 0, "digestCalls": 0, "disposedPins": 0, "disposedDom": 0, "disposedListeners": true, "selectionReadChunks": ["s0.c133"], "errors": []} | false |
| stress-600p.docx | {"coldMs": 454.7000000476837, "tocMs": null, "styleMs": 83.79999995231628, "mergeMs": 94.39999997615814, "revisionsMs": 424.40000009536743} | {"modeMaxMs": 4.399999976158142, "typingMaxMs": 87.30000007152557, "reviewMaxMs": 72.89999997615814, "widthDragMs": 164.29999995231628} | {"tocEntries": 0, "revisionCount": 220, "revisionRecordsAfter": 0, "physicalPages": 811, "peakDom": 2388, "digestCalls": 0, "errors": []} | {"peakDom": 3963, "selectAllColdPreserved": true, "coldBodyChunksBefore": 302, "coldBodyChunksAfterAll": 301, "modePreserved": true, "selectionCanvasConstant": true, "modeChildListMutations": 0, "coldSelectionAssetDigestCalls": 0, "digestCalls": 0, "disposedPins": 0, "disposedDom": 0, "disposedListeners": true, "selectionReadChunks": ["s0.c303"], "errors": []} | false |
| stress-600p.docx:in-memory-native-TOC-variant | {"coldMs": 390, "tocMs": 1462, "styleMs": 125, "mergeMs": 107.79999995231628, "revisionsMs": 500.8000000715256} | {"modeMaxMs": 4.799999952316284, "typingMaxMs": 27.199999928474426, "reviewMaxMs": 51.799999952316284, "widthDragMs": 552.3999999761581} | {"tocEntries": 661, "revisionCount": 220, "revisionRecordsAfter": 0, "physicalPages": 839, "peakDom": 7254, "digestCalls": 0, "errors": []} | {"peakDom": 4121, "selectAllColdPreserved": true, "coldBodyChunksBefore": 332, "coldBodyChunksAfterAll": 331, "modePreserved": true, "selectionCanvasConstant": true, "modeChildListMutations": 0, "coldSelectionAssetDigestCalls": 0, "digestCalls": 0, "disposedPins": 0, "disposedDom": 0, "disposedListeners": true, "selectionReadChunks": ["s0.c336"], "errors": []} | false |

阈值保持：冷开 <1500ms、TOC <1000ms、样式／合并 <50ms、修订 <300ms、模式／输入 <50ms、审阅 <30ms、DOM <8000、热路径摘要 0。原件不假定包含 TOC；TOC 变体仅在内存中插入，外部文件保持原样。三组 `selectAllColdPreserved` 均为 true；全选的读片列表仅含既有断言允许的末片，中间冷片未预热。完整逐次输入／模式／审阅样本和全部布尔断言位于 `.cache/v3-stage2/reports/v3-phase2-4/metrics.json`。

#### Workbook：默认 1,000 万格

| 原始字段 | 实测值 |
| --- | --- |
| rows | 500000 |
| columns | 20 |
| actualCells | 10000000 |
| formulas | 5000 |
| preparationMs | 830.0720699999999 |
| coldMs | 326.89999997615814 |
| editMs | 18.199999928474426 |
| modeMs | 0.6000000238418579 |
| viewportPaintMs | [9.899999976158142,4.399999976158142,5.799999952316284,4,4.199999928474426,12.200000047683716,8.700000047683716,5.100000023841858,5.5,3.600000023841858,4.399999976158142,5.200000047683716,9.699999928474426,9.300000071525574,4.300000071525574,5.199999928474426,4.699999928474426,4.900000095367432,5.300000071525574,3.100000023841858,3.5,3.1999999284744263,3.4000000953674316,3.6999999284744263,6.199999928474426,8.599999904632568,2.899999976158142,8,16.199999928474426,5.700000047683716,5.200000047683716,5.799999952316284,8.699999928474426,6.200000047683716,7.100000023841858,8.100000023841858,10.700000047683716,3.899999976158142,3.799999952316284,5,6.300000071525574,7.200000047683716,6.899999976158142,6.400000095367432,5.600000023841858,5.800000071525574,10.899999976158142,8.5,9,4.299999952316284,4.700000047683716,3.600000023841858,4.600000023841858,11.200000047683716,2.799999952316284,3.200000047683716,4.5,3.4000000953674316,4.600000023841858,8.800000071525574,9.899999976158142,4.600000023841858,4.299999952316284,9.100000023841858,7.899999976158142,4.600000023841858,4.899999976158142,12,8.700000047683716,3.600000023841858,4.899999976158142,3,5.200000047683716,3.200000047683716,3.899999976158142,2.899999976158142,3.0999999046325684,3.399999976158142,3,2.700000047683716,4.700000047683716,3.200000047683716,3,3.4000000953674316,2.899999976158142,3.100000023841858,4,2.799999952316284,3.8000000715255737,2.600000023841858,2.9000000953674316,3,3.399999976158142,2.9000000953674316,2.5,3.200000047683716,2.899999976158142,2.6999999284744263,2.9000000953674316,3.799999952316284,3.200000047683716,5.5,6.800000071525574,3.100000023841858,3.1999999284744263,10.799999952316284,6,5.700000047683716,6.5,6.899999976158142,4.200000047683716,3,3,16.5,10,5.100000023841858,3.299999952316284,3.1999999284744263,7.300000071525574,6.5] |
| frameIntervals | {"p50":16.699999999999818,"p95":16.799999999999272,"dropped":0,"count":360} |
| peakDom | 15 |
| digest | 0 |
| sameCanvas | true |
| sameIME | true |
| heldIME | true |
| imeValue | 中文输入 |
| formula | 100 |
| bottomReachable | true |
| pasteUndo | true |
| filled | 7 |
| resized | 95 |
| filtered | true |
| sorted | true |
| branchBefore | 1 |
| accepted | true |
| reverted | true |
| mergedHit | true |
| frozen | true |
| disposed | true |
| droppedRequests | 0 |
| errors | [] |
| pageErrors | [] |
| diagnostics | [] |
| passed | false |

阈值保持：冷开 <2000ms、编辑／模式 <50ms、每次 viewportPaint <16ms、帧间隔 p95 <25ms、掉帧 <=3、DOM <100、热路径摘要 0。完整报告为 `.cache/v3-stage2/reports/v3-phase3-2/metrics.json`。

#### Presentation：200 页

| 原始字段 | 实测值 |
| --- | --- |
| workload | {"slides":200,"highDefinitionPointers":200,"width":4096,"height":2304,"imageByteLength":42599,"imageSha256":"2f22570f712d90f98079065b4005f43683c0443b99cc87ed273e491c210b933e","charts":200,"audioPointers":10,"videoPointers":10,"nativeAudioBytes":16044,"nativeVideoBytes":732,"masterInheritance":true} |
| coldOpenMs | 211.89999997615814 |
| coldSlide150Ms | 11 |
| slideSwitchesMs | [10.299999952316284,10.100000023841858,7.399999976158142,10.700000047683716,6.100000023841858,10.799999952316284,7.899999976158142,12.5] |
| modeSwitchMs | 1.899999976158142 |
| frameP50Ms | 16.699999999999818 |
| frameP95Ms | 16.799999999999727 |
| droppedFrames | 1 |
| peakBytes | 42211674 |
| peakThumbs | 64 |
| peakThumbDom | 12 |
| mountedSlides | 1 |
| sameStage | true |
| imeUncommitted | true |
| imeCommitted | true |
| playback | [{"kind":"audio","streaming":true,"time":0.014888,"duration":1},{"kind":"video","streaming":true,"time":0.250091,"duration":0.250091}] |
| nonImageBinaryReads | 0 |
| hotAssetDigestCalls | 0 |
| digestThroughDispose | 0 |
| disposed | {"dom":0,"thumbs":0,"thumbnailBytes":0,"mediaBytes":0} |
| pageErrors | [] |
| error | null |
| passed | true |
| source | {"files":["packages/editor/src/presentation-v3/clipboard.ts","packages/editor/src/presentation-v3/editor.ts","packages/editor/src/presentation-v3/index.ts","packages/editor/src/presentation-v3/state.ts","packages/editor/src/presentation-v3/text-input.ts","packages/render/src/presentation-v3/chart-thumbnail.ts","packages/render/src/presentation-v3/index.ts","packages/render/src/presentation-v3/media-scheduler.ts","packages/render/src/presentation-v3/print-v3.ts","packages/render/src/presentation-v3/scene.ts","packages/render/src/presentation-v3/slide-painter.ts","packages/render/src/presentation-v3/slide-stage.ts","packages/render/src/presentation-v3/text-layout.ts","packages/render/src/presentation-v3/thumbnail-strip.ts"],"sha256":"89e7a3a25be67fd565cf2df55cc2a0f31e296f776c08ca997f4bdc3857b5a403"} |

阈值保持：冷开 <1000ms、冷跳／每次切页 <30ms、模式 <50ms、帧间隔 p95 <25ms、掉帧比例 <0.1、峰值 <150,000,000B、缩略图缓存 <=64／挂载 <15、仅一页 live slide、热路径摘要 0。完整报告为 `.cache/v3-stage2/reports/phase4-2-presentation-ui/metrics.json`。

#### Node：大纲与三格式流水线

| 原始字段 | 实测值 |
| --- | --- |
| date | 2026-12-09 13:47:59 |
| node | v24.13.0 |
| cpu | Intel(R) Core(TM) i3-10100 CPU @ 3.60GHz |
| outlines | [{"kind":"document","load":{"chunks":100},"ms":6.287996999999905,"readChunk":0,"assetDigest":0,"chunks":100},{"kind":"presentation","load":{"slides":200},"ms":14.543831000000864,"readChunk":0,"assetDigest":0,"chunks":200}] |
| pipelines | [] |
| passed | false |

大纲阈值保持每格式 <10ms、readChunk／assetDigest 为 0；完整报告为 `.cache/v3-stage2/reports/phase5-1-node/node.json`。若该脚本在大纲时延断言提前退出，后续 `pipelines: []` 表示流水线未执行，不能据此宣称其通过。

### 结果判定与 M5 待复测

最终源码的全量 138 文件／1468 项、连续三次 Playground（每次 5 项）、Node 渲染服务以及 LAN HTTP Smoke 均通过。Smoke 三格式 `sameCanvas === true`、Workbook 两 Canvas／零单元格 DOM、Word 打印页数标记和 classic Worker 均通过，`errors === []`。四项基准的原始退出码分别为 **1／1／0／1**，判定如下。

| 基准／样本 | 失败性质或通过范围 |
| --- | --- |
| Word synthetic-complex-1760-pages | 仅时延：tocMs=1604.0999999046326ms（要求 <1000ms）；styleMs=63.299999952316284ms（要求 <50ms）；mergeMs=75.89999997615814ms（要求 <50ms）；reviewMaxMs=44.60000002384186ms（要求 <30ms）。其余功能、DOM、摘要、冷片与卸载指标符合原断言 |
| Word stress-600p.docx | 仅时延：styleMs=83.79999995231628ms（要求 <50ms）；mergeMs=94.39999997615814ms（要求 <50ms）；revisionsMs=424.40000009536743ms（要求 <300ms）；typingMaxMs=87.30000007152557ms（要求 <50ms）；reviewMaxMs=72.89999997615814ms（要求 <30ms）。其余功能、DOM、摘要、冷片与卸载指标符合原断言 |
| Word stress-600p.docx:in-memory-native-TOC-variant | 仅时延：tocMs=1462ms（要求 <1000ms）；styleMs=125ms（要求 <50ms）；mergeMs=107.79999995231628ms（要求 <50ms）；revisionsMs=500.8000000715256ms（要求 <300ms）；reviewMaxMs=51.799999952316284ms（要求 <30ms）。其余功能、DOM、摘要、冷片与卸载指标符合原断言 |
| Workbook 1,000 万格 | 仅时延：120 次绘制中 `16.199999928474426 / 16.5ms` 超出 `<16ms`；其余功能与结构实测值符合原断言 |
| PPT 200 页 | 全项通过，包含时延、媒体流、缓存／挂载预算、摘要及卸载归零 |
| Node | Word 大纲 `6.287996999999905ms`；PPT 大纲 `14.543831000000864ms` 超过 `<10ms`，两者原始读片／摘要计数均为 0。脚本在 PPT 时延断言退出，**Workbook 大纲、Workbook 末格语义读取及三格式流水线未执行**；`pipelines: []` 不作为通过证据 |

Ubuntu i3 已执行的功能与结构验证通过，Apple M5 性能门禁待复测。Node 本轮未执行的范围也须在 M5 上补齐；不能据当前结果宣称四项完整性能／容量闭环通过。

另保留早一源码轮次 `accepted-all-tests` 的既有 Core CPU fuzz 超限：`258.47241799999983ms`（阈值 `<250ms`，全轮 1467 通过／1 时延失败，退出 1）；按约定单独复测一次为 `262.917316ms`（6 通过／1 时延失败，退出 1），未改断言。后续因修正 PPT 文件输入名称而执行的最终源码全量轮为 1468 通过；这不删除前述原始失败，也不代替 M5 性能验收。

### 开发期修复摘要

早期非零退出轮次涉及只读／编辑同页重挂载、备注空写、动态表格操作、整段链接的段落标记、浮动输入恢复、迟到 ready、文件插槽名称、脱离文档的几何句柄与剪贴板退订；后续源码已修复并通过相关回归。临时 worktree 的依赖装配、类型及夹具修正不再逐条展开。有计时的原始命令、耗时和退出码仍保留在下表，未将旧失败改记为通过；未经过计时器的最早 `dialog.reportValidity` 编译探查仅保留 `.cache/v3-stage2/wave0-build.log`，不补造时间。i3 性能失败及其阈值、负载另表原样保留。

### 保留的边界与下一阶段

Apple M5 性能门禁待复测。上述 Chromium 自动化未替代精确 Chrome 109／Firefox 115 ESR、其他操作系统 IME、原生 Microsoft Office／WPS 实机或视觉全矩阵验收；ES2019 与 CSS 静态门禁不等于这些实机已经验证。

当前 v3 形状 Schema 实际提供 16 种预设，本阶段选择器完整暴露这 16 种，未为计划中的“17 种”增加无实现占位。Workbook 样式入口应用已有格式 token，并可用现有 token 名称／宿主标签展示；高级原生命名样式的创建、修改、关联与精确应用继续列在阶段 3，不把首个或近似子格式当作完整原生命名样式流程。Word 高级字体／段落窗口、特殊粘贴与引用／阅读，以及 PPT／Excel 完整右键不在本阶段闭包内。

LAN HTTP 的系统剪贴板读取仍受浏览器授权约束：Word 尽力使用系统 API，允许时读取，否则使用有界会话缓冲；没有可用内容时给出 Ctrl／⌘+V 指引，不伪报成功。文件／导出未配置宿主回调的命令明确禁用并报告原因。SDK 不恢复身份、正式存储或模型运行，当前批注／修订／建议入口不代表 C09 后续请求／提案 UI 已完成。

### 其余有计时的前置／开发期与文档命令

下表保留最终轮以外的全部计时记录（包含失败、诊断、先红后绿、被新源码替代的轮次和文档检查），记录名对应原始日志；已停止的旧轮次不补造未执行项。最终轮已在上表单列。

| 记录名 | 实际命令 | 墙钟秒 | 退出码 |
| --- | --- | --- | --- |
| wave0-build | `pnpm run build` | 16.032 | 2 |
| wave0-build-fixed | `pnpm run build` | 12.821 | 0 |
| wave0-boundaries | `pnpm run check:boundaries` | 1.902 | 0 |
| wave0-compat | `pnpm run check:compat` | 3.532 | 0 |
| wave0-types | `pnpm run typecheck:built` | 31.384 | 0 |
| wave0-tests | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-workbench.test.ts packages/editor/tests/workbook-v3-workbench.test.ts packages/editor/tests/presentation-v3-workbench.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 21.469 | 1 |
| wave0-tests-fixed | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-workbench.test.ts packages/editor/tests/workbook-v3-workbench.test.ts packages/editor/tests/presentation-v3-workbench.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 20.655 | 0 |
| wave0-freeze-build | `pnpm run build` | 16.673 | 0 |
| wave0-freeze-types | `pnpm run typecheck:built` | 31.517 | 0 |
| wave0-final-build | `pnpm run build` | 17.158 | 0 |
| wave0-final-tests | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-workbench.test.ts packages/editor/tests/workbook-v3-workbench.test.ts packages/editor/tests/presentation-v3-workbench.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 21.426 | 0 |
| wave0-input-regressions | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-clipboard.test.ts packages/editor/tests/word-v3-complete-interaction.test.ts packages/editor/tests/presentation-v3-interaction-closure-browser.test.ts` | 17.446 | 0 |
| dialog-followup | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 2.938 | 0 |
| word-source-build | `pnpm exec tsc --build packages/editor/tsconfig.json` | 29.138 | 2 |
| workbook-source-build | `pnpm exec tsc --build packages/editor/tsconfig.json` | 29.726 | 0 |
| presentation-source-build | `pnpm exec tsc --build packages/editor/tsconfig.json` | 25.483 | 2 |
| wave2-merged-build | `pnpm run build` | 17.524 | 0 |
| wave2-sdk-regressions | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 15.753 | 1 |
| wave2-merged-types | `pnpm run typecheck:built` | 31.578 | 2 |
| wave2-sdk-regressions-fixed | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 14.987 | 0 |
| wave2-host-build | `pnpm run build` | 16.138 | 0 |
| wave2-react-output | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts tests/playground-v3-output.test.ts` | 6.004 | 1 |
| wave2-react-output-fixed | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts tests/playground-v3-output.test.ts` | 6.138 | 1 |
| wave2-react-output-final | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts tests/playground-v3-output.test.ts` | 5.894 | 1 |
| wave2-integration | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts tests/playground-v3-output.test.ts tests/playground-v3-workbench.test.ts` | 83.204 | 1 |
| wave2-edge-regressions | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts packages/editor/tests/workbench-v3-foundation.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts tests/playground-v3-workbench.test.ts` | 63.548 | 1 |
| wave2-correctness-build | `pnpm run build` | 22.0 | 0 |
| wave2-source-regressions | `pnpm exec vitest run --maxWorkers=1 packages/office/tests/docx-v3-editor-contract.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/workbench-v3-foundation.test.ts tests/playground-v3-output.test.ts` | 14.937 | 1 |
| wave2-final-integration-build | `pnpm run build` | 15.827 | 0 |
| wave2-final-integration | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts packages/editor/tests/workbench-v3-foundation.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/office/tests/docx-v3-editor-contract.test.ts tests/playground-v3-output.test.ts tests/playground-v3-workbench.test.ts` | 42.138 | 1 |
| wave2-host-types | `pnpm run typecheck:built` | 31.278 | 2 |
| wave2-ready-build | `pnpm run build` | 15.862 | 0 |
| wave2-ready-regressions | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/react-v3.test.ts packages/editor/tests/workbench-v3-foundation.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/office/tests/docx-v3-editor-contract.test.ts tests/playground-v3-output.test.ts tests/playground-v3-workbench.test.ts` | 42.76 | 0 |
| wave2-package-consumption | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 28.227 | 0 |
| wave2-types-final | `pnpm run typecheck:built` | 31.587 | 0 |
| wave2-boundaries | `pnpm run check:boundaries` | 1.846 | 0 |
| wave2-compat | `pnpm run check:compat` | 3.608 | 0 |
| final-stress-file | `ls -lh /home/danny/stress-600p.docx` | 0.005 | 0 |
| final-clean-build | `pnpm exec tsc --build --clean && pnpm run build` | 65.965 | 0 |
| final-boundaries | `pnpm run check:boundaries` | 1.913 | 0 |
| final-compat | `pnpm run check:compat` | 3.68 | 0 |
| final-types | `pnpm run typecheck:built` | 31.449 | 0 |
| final-playground-build | `pnpm --filter @doffi/playground build` | 9.722 | 0 |
| final-scripts-count | `ls -1 scripts \| wc -l` | 0.006 | 0 |
| final-all-tests | `pnpm exec vitest run --maxWorkers=1` | 395.082 | 0 |
| clipboard-disposal-repro | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts -t "releases pending clipboard guards"` | 2.679 | 1 |
| clipboard-disposal-fixed | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts` | 4.282 | 0 |
| verified-stress-file | `ls -lh /home/danny/stress-600p.docx` | 0.005 | 0 |
| verified-clean-build | `pnpm exec tsc --build --clean && pnpm run build` | 65.544 | 0 |
| verified-boundaries | `pnpm run check:boundaries` | 1.897 | 0 |
| verified-compat | `pnpm run check:compat` | 3.611 | 0 |
| verified-types | `pnpm run typecheck:built` | 32.041 | 0 |
| verified-playground-build | `pnpm --filter @doffi/playground build` | 9.421 | 0 |
| verified-scripts-count | `ls -1 scripts \| wc -l` | 0.005 | 0 |
| verified-all-tests | `pnpm exec vitest run --maxWorkers=1` | 404.668 | 0 |
| verified-e2e-1 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 20.014 | 0 |
| verified-e2e-2 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 20.007 | 1 |
| geometry-race-diagnostic | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts -t "edits Word text, lists and tables"` | 9.065 | 0 |
| geometry-detached-probe | `node /tmp/doffi-stage2-stale-geometry.mjs` | 1.057 | 0 |
| geometry-readiness-fixed | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts tests/playground-v3-workbench.test.ts` | 22.65 | 0 |
| accepted-stress-file | `ls -lh /home/danny/stress-600p.docx` | 0.005 | 0 |
| accepted-clean-build | `pnpm exec tsc --build --clean && pnpm run build` | 69.31 | 0 |
| accepted-boundaries | `pnpm run check:boundaries` | 1.984 | 0 |
| accepted-compat | `pnpm run check:compat` | 3.667 | 0 |
| accepted-types | `pnpm run typecheck:built` | 32.742 | 0 |
| accepted-playground-build | `pnpm --filter @doffi/playground build` | 9.748 | 0 |
| accepted-scripts-count | `ls -1 scripts \| wc -l` | 0.005 | 0 |
| accepted-all-tests | `pnpm exec vitest run --maxWorkers=1` | 413.421 | 1 |
| accepted-core-fuzz-recheck | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/kernel-crdt-fuzz.test.ts` | 3.34 | 1 |
| accepted-e2e-1 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 20.455 | 0 |
| accepted-e2e-2 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 20.242 | 0 |
| accepted-e2e-3 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 20.319 | 0 |
| accepted-node-render | `(cd packages/node && npx vitest run tests/render-service.test.ts)` | 5.164 | 0 |
| accepted-smoke | `node scripts/v3-wave-b-smoke.mjs` | 6.365 | 1 |
| ppt-host-input-fixed | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 4.0 | 0 |
| ppt-host-input-build | `pnpm run build` | 18.087 | 0 |
| ppt-host-input-smoke | `node scripts/v3-wave-b-smoke.mjs` | 7.123 | 0 |
| documentation-checks | `python3 /tmp/doffi-stage2-doc-check.py && git diff --check` | 0.036 | 0 |

文档收口：README、AGENTS、工作台说明与本清单的 118 个本地链接均存在，`git diff --check` 通过。


## 终审 v2 定点修复（2026-12-09，基于 `694fde17`）

本次修复源码提交为 `a3bd158dfc8bc26e03b7c377deab6ddd76db47a5`，只在 `feat/v3-migration-workbench` 本地提交。没有合并 main、push、发包或开始阶段 3；`scripts/` 未变，仍为 16 个；未复制仓库外压力 DOCX、设置 `DOFFI_UPDATE_ACCEPTANCE=1`、新增摘要计算或整串序列化防御。上述开发期临时 worktree 失败说明已精简，历史命令耗时、退出码与 i3 性能失败证据保留。

修复范围：

- Workbook／PPT 使用目标模式与 generation 去重，先处理同目标请求再检查 IME／在途命令；失败回滚目标模式，PPT 在备注提交后重新校验。受控 update 不触发模式通知、不提前提交配置。React 只更新变化字段，挂载 commit 不重复 update，busy 缺省恢复 false，className 由外层 div 独占；Playground 文件控件和 hostActions 保持同一 DOM／引用，回调从当前 ref 读取。
- 命令直读不写快照或广播，refresh 按字段比较。Ribbon 控件扫描限于 header／panel／status 与显式受管节点，不覆盖文档画布或菜单；复用 specs 标签并接入无文本、aria-hidden 的 Office SVG。三格式 390px 均检查页面无横向溢出。Key Tips 不改变 tab 可访问名，Document 级登记包含 ShadowRoot 实例；对话框处理隐藏页签校验、ShadowRoot 触发焦点及卸载不回焦。
- Word 按正文 DFS 顺序计算选区，跨正文选区跳过非正文 story，续段头的 CSS／列表状态每次扫描只解析一次，run 只合并格式。打印前置验证显式预算、按页面 setup 输出 pt 尺寸并释放提前结束路径；外部 HTML 恢复删除线和非透明高亮。恢复表格内边距右键定位、原生对象禁用菜单、表格网格 beforeOpen、图表目录文案、缩放边界和单页跳转禁用；大纲／目录／表格坐标与 refresh 去掉重复热路径。系统打印入口始终执行 system，配置宿主 onPrint 时快捷键仍交给宿主。
- Workbook 优先读取当前系统剪贴板，规定情况再用会话缓冲；消息预算采用两段 UTF-8 快路径。选区 key 包含活动端点，反向选区刷新公式栏并清除 chosenStyle；样式引用缓存、工作表字段比较和 readiness／刷新守卫保留异步 busy 通知。
- PPT 打开／插图同步触发文件选择，全屏启动中提前退出会恢复页码、工具区和焦点；合并终点输入独立于合并命令可用性。批注状态、建议和对象类型恢复中文，摘要变化更新选择器。复用传入状态和最近缩略图状态，舞台 onResize 只在 scale 变化时通知，工作台不另建 ResizeObserver。三格式相关快捷键保持 Alt／Shift 修饰键边界。

额外复现并修复：Word 原生 dialog 关闭会在 close 事件前恢复旧 DOM 选区；提交操作不再自行回焦后，该旧选区曾覆盖新表格首段落。现在由关闭后的 restoreFocus 在宿主选择 epoch 未变时恢复本次提交的源选区，再统一回焦。链接／表格 Enter、校验、取消与 Undo 原回归均通过。

### 顺序验证

环境为 Linux `6.17.0-22-generic`、Intel Core i3-10100 KVM 虚拟机、Node `v24.13.0`、pnpm `10.28.2`、Chromium `156.0.8078.4`。下列命令按 1 → 2 → 3 → 4 顺序独占执行；未降低阈值、负载或断言。原始 stdout／stderr 和 `/usr/bin/time` 耗时／退出码保存在 `.cache/v3-terminal-v2/`。

1. `pnpm run build && pnpm run check:boundaries && pnpm run check:compat && pnpm run typecheck:built`
2. `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/react-v3.test.ts packages/editor/tests/word-v3-workbench.test.ts packages/editor/tests/word-v3-clipboard.test.ts packages/editor/tests/workbook-v3-workbench.test.ts packages/editor/tests/presentation-v3-workbench.test.ts packages/office/tests/docx-v3-editor-contract.test.ts tests/playground-v3-output.test.ts tests/playground-v3-workbench.test.ts tests/package-consumption.test.ts`
3. `node scripts/v3-wave-b-smoke.mjs`
4. `ls -1 scripts | wc -l`、`git diff --check`；另核对分支、禁止摘要新增、脚本差异、压力文件路径与 acceptance 环境变量。

| 记录名／命令 | 墙钟秒 | 退出码 | 结果 |
| --- | ---: | ---: | --- |
| `01-static-fixed`：命令 1 | 56.03 | 0 | 构建、依赖边界、ES2019 静态兼容和应用／工具类型检查通过 |
| `02-regressions`：命令 2 | 99.99 | 0 | **13 文件／91 项通过**，含独立打包消费与 Office 导出重开 |
| `03-smoke`：命令 3 | 6.78 | 0 | `passed: true`，LAN HTTP／非 secure context，三格式 opened／sameCanvas 均 true，2 个 classic Worker，Word 打印 1 页，`errors: []` |
| `04-scripts`：脚本数量 | 0.00 | 0 | **16** |
| `04-diff`：差异空白检查 | 0.01 | 0 | 通过 |
| `04-constraints`：内联分支／约束检查 | 0.05 | 0 | 分支、脚本、摘要新增及环境检查通过 |
| `04-doc-audit`：内联 Markdown 本地链接与差异检查 | 0.03 | 0 | 本清单 39 个本地链接存在，`git diff --check` 通过 |

### 本次前置检查与失败记录

下列五文件定向命令指：`pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/workbook-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/react-v3.test.ts`。原始记录由 `/tmp/doffi-v2-*` 复制保留至同一 `.cache/v3-terminal-v2/`，没有将失败改记为通过。

| 记录名／实际命令 | 墙钟秒 | 退出码 | 原因或结果 |
| --- | ---: | ---: | --- |
| `doffi-v2-typecheck`：`pnpm exec tsc --build tsconfig.json` | 11.31 | 2 | 对象 text 为布局配置而非字符串，摘要改从源节点读取 |
| `doffi-v2-early`：五文件定向命令 | 22.13 | 1 | 28／31 通过；className、单页 goto 与零预算错误码的旧断言需按任务要求更新 |
| `doffi-v2-focused`：五文件定向命令 | 24.51 | 1 | 35／38 通过；发现 Word dialog 旧选区回焦竞态，并修正 PPT 建议测试的 API 使用及实际备注写入后的画布身份断言时点 |
| `doffi-v2-dialog-diagnostic`：`pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts -t 'uses native link and table dialogs'` | 2.53 | 1 | 定点复现关闭后选区回到 p0，表格上下文隐藏 |
| `doffi-v2-focused-fixed`：五文件定向命令 | 24.31 | 0 | **5 文件／38 项通过** |
| `01-static`：命令 1 | 57.67 | 2 | 构建／边界／兼容已通过；工具类型检查发现新增测试的未使用变量，删除后重启顺序验证 |

当前源码 **Apple M5 性能验收仍待复跑**。本次功能与正确性通过不代替性能门禁，也不重写历史 i3 超限值、历史 M5 证据或未验证的精确旧浏览器／系统 IME／原生 Office 范围。

文档记录写入后的最终差异复核另存 `.cache/v3-terminal-v2/04-final-diff.{log,time}`，保留其实际耗时和退出码。

## Apple M5 性能验收收口（2026-12-09，当前源码 `c717aea3`）

在已推送的阶段 2 源码 `c717aea3`（在 `a3bd158d`／`d68f7d13` 之上最小修复 Word 原生对话框选区回滚与 PPT 全屏 `Escape` 竞态；该源码此前已在同机完成 `pnpm run build`、`check:boundaries`、`check:compat`、`typecheck:built`、13 个回归文件／91 项测试以及 `node scripts/v3-wave-b-smoke.mjs` 验证）上，严格按顺序独占执行四项官方 v3 性能基准及 Core CRDT 耗时检查。没有放宽任何阈值、负载或断言，未设置 `DOFFI_UPDATE_ACCEPTANCE=1`，未新增脚本（`scripts/` 仍为 16 个），未合并 `main`、发包或开始阶段 3。

环境为 macOS Darwin `27.2.0` arm64（`Apple M5`）、Node `v24.16.0`、pnpm `10.28.2`、Chromium `158.0.8127.108`。仓库本地 `fonts/local/` 存在（被 Git 忽略、不进提交和包产物），浏览器基准同时使用 [OFL 字体清单](../../apps/playground/src/assets/word-fonts/sources.json)（如 `phase3-2` 记录 `Doffi Sans SC`）。外部 `stress-600p.docx` 在本机不存在（`DOFFI_STRESS_DOCX` 未设置，也未复制到仓库中）。

### 顺序验证（Apple M5）

| 顺序 | 实际命令 | `/usr/bin/time -p` real 秒 | 退出码 | 结果 |
| ---: | --- | ---: | ---: | --- |
| 1 | `pnpm run build` | 4.43 | 0 | 构建与 Playground 打包通过 |
| 2 | `node scripts/phase2-4-word-acceptance.mjs` | 11.43 | 0 | `passed: true`（`synthetic-complex-1760-pages`，`realOriginalMeasured: false`） |
| 3 | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 8.23 | 0 | `passed: true`（1,000 万格，5,000 公式） |
| 4 | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 4.55 | 0 | `passed: true`（200 页，4K 图片与音视频指针） |
| 5 | `node scripts/phase5-1-node-benchmark.mjs` | 7.46 | 0 | `passed: true`（三格式大纲与三格式 Node 流水线全过） |
| 6 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/kernel-crdt-fuzz.test.ts` | 1.17 | 0 | 7／7 通过（5,000 次中间编辑 + 200 Peritext marks `57.64ms`／用例 `59ms`，阈值 `<250ms`） |

### 四项基准 M5 实测指标

#### Word（`synthetic-complex-1760-pages`，`.cache/v3-phase2-4/metrics.json`）

- 完整文档 `complete`：`coldMs: 170.89999985694885`（<1500）、`tocMs: 456.2999999523163`（<1000）、`styleMs: 14.599999904632568`（<50）、`mergeMs: 13.399999856948853`（<50）、`revisionsMs: 14.900000095367432`（<300）、`tocEntries: 662`、`revisionCount: 220`、`revisionRecordsAfter: 0`、`physicalPages: 1804`、`peakDom: 6397`（<8000）、`digestCalls: 0`、`styleRestored: true`、`mergeTextRestored: true`、`anchorsStable: true`、`threadVisible: true`、`resolved: true`、`errors: []`、`passed: true`。
- 编辑器 `editor`：`modeMaxMs: 0.8999998569488525`（<50）、`typingMaxMs: 8`（<50）、`reviewMaxMs: 8.799999952316284`（<30）、`widthDragMs: 149.29999995231628`、`peakDom: 2139`、`selectAllColdPreserved: true`、`coldBodyChunksBefore: 127`、`coldBodyChunksAfterAll: 126`、`selectionReadChunks: ["s0.c133"]`、`selectionCanvasConstant: true`、`modeChildListMutations: 0`、`coldSelectionAssetDigestCalls: 0`、`digestCalls: 0`、`disposedPins: 0`、`disposedDom: 0`、`disposedListeners: true`、`pages: 1804`、`errors: []`、`passed: true`。

#### Workbook（默认 1,000 万格，`.cache/v3-phase3-2/metrics.json`）

- 规模与结构：`rows: 500000`、`columns: 20`、`actualCells: 10000000`、`formulas: 5000`、`preparationMs: 297.690541`、`reads: 1`、`sameCanvas: true`、`sameIME: true`、`heldIME: true`、`imeValue: "中文输入"`、`formula: 100`、`bottomReachable: true`、`pasteUndo: true`、`filled: 7`、`resized: 95`、`filtered: true`、`sorted: true`、`branchBefore: 1`、`accepted: true`、`reverted: true`、`mergedHit: true`、`frozen: true`、`disposed: true`、`droppedRequests: 0`。
- 时延与预算：`coldMs: 104.20000004768372`（<2000）、`editMs: 3.799999952316284`（<50）、`modeMs: 0.5`（<50）、120 次 `viewportPaintMs` 为 `min=1.2000000476837158`／`p95=4.5`／`max=4.799999952316284`（<16）、`frameIntervals: {"p50": 16.699999999999818, "p95": 16.799999999999727, "dropped": 0, "count": 360}`（p95 <25、dropped <=3）、`peakDom: 15`（<100）、`digest: 0`、`diagnostics: []`、`errors: []`、`pageErrors: []`、`passed: true`。

#### Presentation（200 页，`.cache/phase4-2-presentation-ui/metrics.json`）

- 时延与帧率：`coldOpenMs: 81.79999995231628`（<1000）、`coldSlide150Ms: 3.200000047683716`（<30）、8 次 `slideSwitchesMs` 为 `min=1.1999998092651367`／`max=2.6000001430511475`（<30）、`modeSwitchMs: 0.7000000476837158`、`frameP50Ms: 16.699999999999818`、`frameP95Ms: 16.700000000000273`（<25）、`droppedFrames: 0`（比例 <0.1）。
- 内存、缓存与清理：`peakBytes: 42211674`（<150,000,000）、`peakThumbs: 64`（<=64）、`peakThumbDom: 12`、`mountedSlides: 1`、`sameStage: true`、`imeUncommitted: true`、`imeCommitted: true`、`nonImageBinaryReads: 0`、`hotAssetDigestCalls: 0`、`digestThroughDispose: 0`、`disposed: {"dom": 0, "thumbs": 0, "thumbnailBytes": 0, "mediaBytes": 0}`、`pageErrors: []`、`error: null`、`source.sha256: "09ac900da68d4247008ea279eb683931641ae9215640dcc878822a4fc54553a1"`、`passed: true`。

#### Node（三格式大纲与流水线，`.cache/phase5-1-node/node.json`）

- 大纲：`document`（100 chunks）`1.8489169999999149ms`、`presentation`（200 slides）`1.9456249999998363ms`、`workbook`（`500000 x 20`、`10000000` cells、1954 chunks）`4.033750000000509ms`；三格式均 `<10ms`，且 `readChunk: 0`、`assetDigest: 0`。
- 流水线：`docx` `775.3121249999995ms`（`ops: 1, exportBytes: 5888, pdfBytes: 80415, pages: 1`）、`xlsx` `708.5692920000001ms`（`ops: 1, exportBytes: 4538, pdfBytes: 44303, pages: 1`）、`pptx` `917.3353749999997ms`（`ops: 1, exportBytes: 6196, pdfBytes: 56866, pages: 1`）；生命周期均为 `["browser-open", "context-open", "context-close", "browser-close"]`，`passed: true`。

### 覆盖边界说明

- 以上四项基准及 Core fuzz 在 Apple M5 当前源码 `c717aea3` 上全部通过；Ubuntu Core i3 历史失败证据与 `92570476` 历史记录均原样保留。
- `phase2-4` 在本机覆盖 `synthetic-complex-1760-pages`（`realOriginalMeasured: false`）；Ubuntu 机器上的外部 `/home/danny/stress-600p.docx` 未在本机出现且未写入仓库，若需在 M5 补测外部文件，可在提供外部路径后通过 `DOFFI_STRESS_DOCX=<path> node scripts/phase2-4-word-acceptance.mjs` 执行。
- 精确 Chrome 109 / Firefox 115、系统级 OS IME 与原生 Microsoft Office / WPS 运行时仍属未验证范围。


## 阶段 3：三格式日常编辑实现与验证

2026-12-09 开始实施；基于 main `f1cd5b63`，本地分支 `feat/v3-migration-daily-editing`。V1 `a0573aacf72074ed021a24d457335e855fabadb9` 仅用于核对行为。这是 Wave 0 开始时的记录；阶段 3 的完成范围及当前源码验收见下文收口记录。

环境为 Ubuntu KVM 虚拟机、Intel Core i3-10100 @ 3.60 GHz（8 个逻辑 CPU）、Node 24.13.0、pnpm 10.28.2。外部原始压测文件 `/home/danny/stress-600p.docx` 存在，未复制进仓库；仅由规定环境变量传入官方 Word 基准。原始日志及环境记录位于 `.cache/v3-stage3/`。所有构建、类型检查、测试与基准采用全局独占锁串行执行，每条命令均由 `/usr/bin/time -p` 测量并保留 `RAW_EXIT_CODE`；没有设置 `DOFFI_UPDATE_ACCEPTANCE=1`，不调整负载或阈值。

**当前源码 Apple M5 性能验收：待复测**。

### Wave 0 公共底座

新增 26 个原始类型高级 mark，保持 `formatVersion: 2` 与字符串 key 编码；保留已有 `wordReset` 哨兵。DrawingML 新增独立下划线／删除线语义，同时保留 CSS-only 导出行为。Plain JS 公共层新增分组字体组合框、可输入字号和中文号字、动态主题色矩阵／突出显示色／自定义颜色、原生属性字段列表、同侧互斥停靠窗格、分裂按钮、命令门控启动器和可切页校验对话框；均支持释放，不依赖 React、Office、Node 或安全上下文 UUID。

开发期首次构建因 exact optional 类型错误退出 2，第二次因 isolated declarations 的数组声明退出 1，均修复并保留原日志。首轮定向测试只有 Kernel 2,000 ms／250 ms 时延失败，实际为 2,014.74 ms／301.58 ms。为确保慢机也执行后续全部正确性断言，将 250 ms 的原断言移到同一测试的正确性断言之后，计时区间、阈值、负载和全部断言保持不变。随后原定向命令 14/14 通过，原始失败仍保留，不能用该次通过消除 i3 性能波动记录。

| 顺序日志 | 命令 | real 秒 | 原始退出码 |
| --- | --- | ---: | ---: |
| `wave0-01-build.log` | `pnpm run build` | 45.73 | 2 |
| `wave0-02-build.log` | `pnpm run build` | 4.63 | 1 |
| `wave0-03-build.log` | `pnpm run build` | 17.03 | 0 |
| `wave0-04-boundaries.log` | `pnpm run check:boundaries` | 2.16 | 0 |
| `wave0-05-compat.log` | `pnpm run check:compat` | 3.84 | 0 |
| `wave0-06-typecheck.log` | `pnpm run typecheck:built` | 33.91 | 0 |
| `wave0-07-tests.log` | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/kernel-crdt-fuzz.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 9.65 | 1 |
| `wave0-08-tests.log` | `同上（正确性先于时延断言）` | 7.39 | 0 |
| `wave0-09-tests-metrics.log` | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` | 9.52 | 1 |

第 09 次仅两条原时延断言失败：10,024 次五副本操作 2,492.29 ms（生成 312.25、合并 911.29），5,000 次中间编辑／200 marks 550.09 ms；其全部收敛、树无环、文本对照、marks 投影／缓存身份正确性断言均已执行通过。顺序编辑 10,100 次为 67.74 ms（0.006707 ms/op，200 runs）；50 KiB 确认擦除后快照由 51,763 字节降至 830 字节，离线来源和 Agent 反向操作正确性通过。该轮新增高级 mark 的 v2 快照／同步帧往返、全部菜单及 DrawingML 回归通过；按用户批准的 i3 例外继续 Wave 1，未调整任何门槛。

Wave 0 最终补充验证（与上表同一顺序独占规则）：

| 日志 | 命令 | real 秒 | 原始退出码 |
| --- | --- | ---: | ---: |
| `wave0-10-typecheck.log` | `pnpm run typecheck:built（新增回归字面量类型错误，已修复）` | 36.28 | 2 |
| `wave0-11-build.log` | `pnpm run build` | 17.28 | 0 |
| `wave0-12-typecheck.log` | `pnpm run typecheck:built` | 34.71 | 0 |
| `wave0-13-functional.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts packages/office/tests/pptx-v3-fidelity.test.ts` | 4.98 | 0 |
| `wave0-14-diff.log` | `git diff --check` | 0.00 | 0 |

最终构建、类型检查和 7 条公共功能／DrawingML 测试均退出 0。三格式专项实施从该 Wave 0 提交派生，公共文件在 Wave 1 冻结。

### 本地实现与功能验收收口（源码 `9883f7ff`）

阶段 3 的本地功能范围已完成。Word `2fbfdf8b`、Workbook `e1d7dfe0`、Presentation `93f7d9f9` 按此顺序合回 `feat/v3-migration-daily-editing`；宿主透传与集成修复提交为 `9883f7ff`。三个 `/tmp/doffi-stage3-*` 临时 worktree 已删除，其他既有 worktree 未动。未向 main 提交或合并，main 仍为 `f1cd5b63`；未 push、发布包或开始阶段 4。

共享层由主代理统一修改和提交，专项 Worker 只应用明确 SHA 的共享修复，不各自编辑公共实现。保留 `formatVersion: 2`、字符串 mark key 编码和旧哨兵兼容；新增 26 个 mark 只使用原始类型。Plain JS 工作台仍无 React／Office／Node 依赖。新增控件、`fonts`／`missingFonts` 与命令入口见[工作台说明](workbench.md)。React 和三格式 Playground 透传字体；增量更新保留会话和画布。

Word 的实时画布与导出投影共用 mark→CSS 规则；样式、编号、制表位使用不可变导入基线加记录 overlay，修改、删除、重复设置及 Undo/Redo 均幂等。已覆盖高级字体、段落标记、正文大纲级别、三页签段落、边框底纹、真实 Tab、三类样式与跨冷热片删除替换、13 条件表格区域、九级列表、CAS 图片项目符号、格式刷、可逆预览、编辑标记和五项选择性粘贴。显式异步复制才读取授权图片字节，跨文档粘贴仍先校验格式再写 CAS；`mergeFormat` 保留强调语义。

Excel 保留 1024 格同步格式限制、两张网格 Canvas 和零单元格 DOM。已覆盖原生命名样式六个 apply 分组、样式同批 preflight、远端同步与历史、六页签格式及 Canvas 线条／缩字／换行／对齐、数字小数位、独立 worksheet 克隆、可见性、独立隐藏尺寸、插入格式来源、合并覆盖策略、四向填充及清除重算。styles.xml 补写保留旧索引、默认 fills、dxf／表样式／扩展与 XSD 顺序。不同 peer 同时分配相同数值 styleId 且内容冲突时整批报 `RevisionConflict`，不静默覆盖；复杂结构组合仍按阶段 5 保留。

PPT 已覆盖字体与段落／文本布局窗口、原生颜色和西文字体角色同步、五种下划线与删除线组合、多段拆并、真实 `ul/ol/li`、编辑态实时布局、文本框自适应／换行／垂直对齐，以及未进入文本编辑态的单／多对象混合格式和批量应用。生成列表标记使用私有视图所有权且不可编辑，不进入源文本偏移或导出。字符格式、祖先样式清除和文本框缩放复位均走单步事务。

本轮全部功能与非时延回归通过：整仓 **149 文件／1581 项**，独立 Plain JS／React 19／Node 包消费 **4 项**、输出 **3 项**、工作台 **8 项连续三次**、Node 渲染服务及 Smoke 均退出 0。Smoke 在 LAN HTTP 实测三格式同画布、两个 classic Worker、Word 打印一页且 `errors: []`。LAN 回归禁用 `crypto.randomUUID` 和 `navigator.clipboard`；实际系统 ClipboardItem 传输另用同一测试服务的可信 `127.0.0.1` 上下文，LAN 的内部剪贴板与窗口入口保持覆盖。

**当前源码 Apple M5 性能验收：待复测**。本机为 Ubuntu `6.17.0-22-generic`、Intel Core i3-10100 KVM（8 个逻辑 CPU）、Node `24.13.0`、pnpm `10.28.2`、Chromium `156.0.8078.4`。外部 `/home/danny/stress-600p.docx` 只通过规定环境变量交给 Word 官方基准，未复制进仓库。脚本仍为 16 项；没有设置 `DOFFI_UPDATE_ACCEPTANCE=1`，没有修改基准脚本、阈值、负载或断言。

### 开发期先红后绿与覆盖边界

- 公共字体菜单修复稳定状态更新误关菜单、键盘滚动牵动 Ribbon、迟到滚动通知和长字体输入框内部滚动；修复 ShadowRoot 失焦、动态页签重新启用与首次页签可见性。字体权限拒绝、迟到返回及 dispose 均有回归。所有这些修复由主代理统一提交。
- Word 修复导入祖先字体／装饰影响实际绘制的问题；六个旧绘制断言改查真实 `.sdk-word-text-run` 叶子，期望均保留。四字体角色的初始负例误把与 Normal 相同的东亚字体当作丢失，最终用四个不同角色并验证默认继承。图片系统剪贴板初测在 LAN 缺少 ClipboardItem，最终区分可信系统接口测试和 LAN 回退测试；未改浏览器安全条件。
- Workbook 开发期发现并修复样式注册 preflight、命名样式默认行格式 Undo 的浅拷贝、远端补偿与 peer 样式冲突、原生继承 apply 标志、缺少 styles.xml 的最小原生包及克隆部件。大批复制／填充使用既有预算内的 tile 标量批次，原有格式 1024 格和 setCells 上限没有放宽。最终专项 **56 文件／588 项**通过。
- PPT 开发期修复直接颜色被继承覆盖、西文字体角色、点／虚线下划线与删除线、祖先格式清除、`li` 标记与源偏移、编辑态文本框布局及晚到字体加载。真实键盘 Ctrl/Meta+A 明确选择源文本，跳过生成标记。最终专项 **18 文件／146 项**通过。
- 集成首轮整仓 `final-07` 为 1578／1581，通过后仍保留三个失败原日志：Word Ctrl+A 只更新模型、旧原生光标随后覆盖全选；PPTX 旧负例不再产生不等 Latin 角色；React 测试 HTTP 未声明 UTF-8 导致中文字号键误解码。分别补同步原生选区、独立 HANSI 赋值和测试服务 UTF-8，拒绝断言及全部生命周期断言保持不变。定向 **55／55** 后，当前源码整仓 **1581／1581**、工作台连续三次 **8／8**通过。PPT 首次只读挂载也补了未创建字体控件的存在检查。
- 集成诊断 `integration-08` 曾仍使用修改前构建产物，原失败保留；随后先重建再复验。最终约束收集器 `final-39` 遇到历史 root APT 缓存 `.cache/r2-apt/lists/partial` 的读权限错误；`final-40` 明确验证该旧目录对当前用户不可写并仅排除该目录，扫描其他路径，未改该缓存或产品断言。
- 保留 `word-18` 的 i3 520 行挂载 **415.8000000715256ms**（原 `<400ms`）失败及 Wave 0 的 CRDT 时延失败。当前源码 `final-38` 的 CRDT **7／7**通过：五副本 10,024 操作为 **1846.43ms**（生成 268.26／合并 602.01），10,100 次顺序／中间编辑 **39.32ms**、平均 **0.003893ms/op**；5,000 次中间编辑与 200 marks 为 **242.58ms**；确认擦除 51,200 字节后快照 **51,763 → 830 字节**。不以本次通过抹去早期波动。

W03 的拼音／带圈字／首字下沉／chineseLayout 和 W23 文本效果、W06 大纲联动与 W31 排版全矩阵、W17 批注／浮动对象／脚注尾注／域剪贴板保留阶段 7；X06 局部富文本与 X09／X22 的规则、表、名称、批注及绘图复杂组合保留原阶段；P05 文字方向、分栏、高级列表及主题／母版深层继承保留阶段 6。不把本次原生 ZIP/XML 重开等同于 Microsoft Office／WPS、系统 OS IME、精确 Chrome 109／Firefox 115 或 Apple M5 的实机验收。

### 四项官方基准的 i3 失败分类

四条官方命令各运行一次，原始退出码依次为 **1／1／0／1**。完整新报告复制至 `.cache/v3-stage3/final-{word,workbook,presentation,node}-metrics.json`；旧缓存报告另存 `prior-*.json`，没有拿旧指标冒充本次结果。分类依据及约束结果另存 `final-constraints-and-classification.json`。

- **Word**：`realOriginalMeasured: true`，原始样本及既定 TOC 内存变体都实际测量。三个来源的还原、锚点、修订、剪贴板、IME、表格拖动、Agent、DOM、零摘要与释放等已执行正确性项均通过，`errors: []`。未过的是 TOC、样式、合并、修订、输入或审阅时延；原始样本没有假设存在 TOC，故其 `tocMs: null`／`tocApplicable: false` 如实保留。
- **Excel**：10,000,000 格／5,000 公式，全部功能、像素、Canvas／IME 身份、公式、结构、Agent、释放和零摘要项通过；帧间隔 p95 为 16.8ms、掉帧 0。仅 120 次 viewport paint 中 **3 次**未达原 `<16ms`，最大 **19.899999976158142ms**；不把 p95 通过当作 every-frame 通过。
- **PPT**：官方 200 页基准本机通过，原始报告 `passed: true`。这不代替新字符／窗口组合的 M5 验收。
- **Node**：已测文档大纲 **5.61266599999999ms**、PPT 大纲 **10.922919000000547ms**；两者 `readChunk: 0`、`assetDigest: 0`。PPT 超过原 `<10ms` 后，原脚本提前终止，**Workbook 大纲和三个原生／PDF 流水线基准未执行，`pipelines: []`**。未改脚本去绕过断言，也未为时延反复重跑；独立 Node 包消费和渲染服务功能回归已通过，未测性能留待 M5。

### 当前源码的顺序独占验收

以下命令在源码 `9883f7ff` 上按编号顺序独占运行。real 为 `/usr/bin/time -p` 的墙钟秒，等待全局锁的时间不计入命令；stdout／stderr、原始退出码与报告位于 `.cache/v3-stage3/`。失败项保持原退出码，未把基准失败写成通过。

| 日志 | 实际命令 | real 秒 | 原始退出码 | 结果 |
| --- | --- | ---: | ---: | --- |
| `final-20-current-clean-build.log` | `bash -c 'pnpm exec tsc --build --clean && pnpm run build'` | 69.65 | 0 | 清理后全量构建通过 |
| `final-21-current-boundaries.log` | `pnpm run check:boundaries` | 2.02 | 0 | 依赖边界通过 |
| `final-22-current-compat.log` | `pnpm run check:compat` | 3.75 | 0 | ES2019／CSS／LAN 规则通过 |
| `final-23-current-typecheck.log` | `pnpm run typecheck:built` | 33.35 | 0 | 类型检查通过 |
| `final-24-current-playground-build.log` | `pnpm --filter @doffi/playground build` | 9.55 | 0 | Playground 构建通过 |
| `final-25-current-script-count.log` | `bash -c 'stage3_script_count=$(ls -1 scripts \| wc -l); printf "scripts=%s\n" "$stage3_script_count"; test "$stage3_script_count" -eq 16'` | 0.00 | 0 | scripts = 16 |
| `final-26-current-all-tests.log` | `pnpm exec vitest run --maxWorkers=1` | 478.39 | 0 | 149 文件／1581 项通过 |
| `final-27-package-consumption.log` | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 29.73 | 0 | 独立 JS／React 19／Node 消费 4 项通过 |
| `final-28-playground-output.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-output.test.ts` | 1.76 | 0 | 输出回归 3 项通过 |
| `final-29-workbench-repeat1.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 32.55 | 0 | 工作台第 1 次 8／8 |
| `final-30-workbench-repeat2.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 32.92 | 0 | 工作台第 2 次 8／8 |
| `final-31-workbench-repeat3.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 32.71 | 0 | 工作台第 3 次 8／8 |
| `final-32-node-render-service.log` | `bash -c '(cd packages/node && npx vitest run tests/render-service.test.ts)'` | 5.13 | 0 | Node 渲染服务通过 |
| `final-33-smoke.log` | `node scripts/v3-wave-b-smoke.mjs` | 7.12 | 0 | Smoke passed，errors: [] |
| `final-34-word-benchmark.log` | `env DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | 279.44 | 1 | 时延未过；原始样本实际测量 |
| `final-35-workbook-benchmark.log` | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 12.40 | 1 | 3／120 次 paint 时延未过 |
| `final-36-presentation-benchmark.log` | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 7.21 | 0 | 200 页基准通过 |
| `final-37-node-benchmark.log` | `node scripts/phase5-1-node-benchmark.mjs` | 9.90 | 1 | PPT 大纲时延未过；后续未测 |
| `final-38-kernel-crdt-metrics.log` | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` | 3.20 | 0 | CRDT 7／7 及原始指标通过 |
| `final-39-constraints-and-classification.log` | `python3 -` | 18.69 | 1 | 旧 APT 缓存读权限导致收集器失败 |
| `final-40-constraints-and-classification.log` | `python3 -` | 0.13 | 0 | 约束与失败分类检查通过 |
| `final-41-markdown-links.log` | `python3 - (inline local Markdown link audit; full source in log)` | 0.05 | 0 | 新增／修改 3 个 Markdown、67 个本地链接均存在 |
| `final-42-final-diff.log` | `git diff --check` | 0.00 | 0 | 最终差异空白检查 |

### 全部开发期命令、真实耗时和退出码

开发期记录按日志名分组列示，字典序不代表三个 Worker 的全局开始顺序；每条验证实际都使用同一独占锁。公共层、各专项和集成的所有先红后绿记录均保留。内联 `python3 -` 检查的 stdin 程序保存在对应原始日志；完整命令映射另见 `validation-ledger.json`。

<details>
<summary>展开全部 255 条验证记录及命令字典</summary>

| 命令编号 | 实际命令 |
| --- | --- |
| K001 | `bash -c 'pnpm exec tsc --build --clean && pnpm run build'` |
| K002 | `pnpm run check:boundaries` |
| K003 | `pnpm run check:compat` |
| K004 | `pnpm run typecheck:built` |
| K005 | `pnpm --filter @doffi/playground build` |
| K006 | `bash -c 'stage3_script_count=$(ls -1 scripts \| wc -l); printf "scripts=%s\n" "$stage3_script_count"; test "$stage3_script_count" -eq 16'` |
| K007 | `pnpm exec vitest run --maxWorkers=1` |
| K008 | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` |
| K009 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-output.test.ts` |
| K010 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` |
| K011 | `bash -c '(cd packages/node && npx vitest run tests/render-service.test.ts)'` |
| K012 | `node scripts/v3-wave-b-smoke.mjs` |
| K013 | `env DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` |
| K014 | `node scripts/phase3-2-workbook-ui-benchmark.mjs` |
| K015 | `node scripts/phase4-2-presentation-ui-benchmark.mjs` |
| K016 | `node scripts/phase5-1-node-benchmark.mjs` |
| K017 | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` |
| K018 | `python3 -` |
| K019 | `python3 - (inline local Markdown link audit; full source in log)` |
| K020 | `git diff --check` |
| K021 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts -t "daily formatting\|Excel appearance\|multiple PPT"` |
| K022 | `pnpm run build` |
| K023 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts -t "daily formatting\|multiple PPT"` |
| K024 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts -t "daily formatting"` |
| K025 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts packages/editor/tests/react-v3.test.ts packages/office/tests/pptx-chunk-roundtrip.test.ts` |
| K026 | `node --check .cache/v3-stage3/react-wrapper-bundle.js` |
| K027 | `node -e 'const fs = require("node:fs"), vm = require("node:vm"); new vm.Script(fs.readFileSync(".cache/v3-stage3/react-wrapper-bundle.js", "utf8"), {filename:"react-wrapper-bundle.js"});'` |
| K028 | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/editor/tests/react-v3.test.ts -t "exports three v3 React wrappers"` |
| K029 | `pnpm --filter @doffi/core build` |
| K030 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/presentation-v3-daily-editing.test.ts packages/core/tests/presentation-v3-atomic-edits.test.ts packages/core/tests/presentation-v3-session.test.ts` |
| K031 | `pnpm exec vitest run --maxWorkers=1 packages/office/tests/pptx-v3-daily-editing.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts` |
| K032 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` |
| K033 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/presentation-v3-daily-editing.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/office/tests/pptx-v3-daily-editing.test.ts` |
| K034 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/core/tests/presentation-v3-daily-editing.test.ts` |
| K035 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/core/tests/presentation-v3-daily-editing.test.ts packages/office/tests/pptx-v3-daily-editing.test.ts` |
| K036 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/presentation-v3-daily-editing.test.ts packages/core/tests/presentation-v3-atomic-edits.test.ts packages/core/tests/presentation-v3-session.test.ts packages/render/tests/presentation-v3-chart-thumbnail.test.ts packages/render/tests/presentation-v3-print.test.ts packages/render/tests/presentation-v3-background-fit-browser.test.ts packages/render/tests/presentation-v3-media.test.ts packages/render/tests/presentation-v3-scene.test.ts packages/render/tests/presentation-v3-text-layout.test.ts packages/editor/tests/presentation-v3-interaction-closure-browser.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-browser.test.ts packages/editor/tests/presentation-v3-workbench.test.ts packages/office/tests/pptx-v3-daily-editing.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/office/tests/pptx-v3-fidelity-regression.test.ts packages/office/tests/drawingml-list-level.test.ts` |
| K037 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/presentation-v3-daily-editing.test.ts` |
| K038 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/render/tests/presentation-v3-background-fit-browser.test.ts` |
| K039 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/render/tests/presentation-v3-background-fit-browser.test.ts packages/render/tests/drawingml-lists.test.ts` |
| K040 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts -t "real numbered li"` |
| K041 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/presentation-v3-daily-editing.test.ts packages/core/tests/presentation-v3-atomic-edits.test.ts packages/core/tests/presentation-v3-session.test.ts packages/render/tests/presentation-v3-chart-thumbnail.test.ts packages/render/tests/presentation-v3-print.test.ts packages/render/tests/presentation-v3-background-fit-browser.test.ts packages/render/tests/presentation-v3-media.test.ts packages/render/tests/presentation-v3-scene.test.ts packages/render/tests/presentation-v3-text-layout.test.ts packages/render/tests/drawingml-lists.test.ts packages/editor/tests/presentation-v3-interaction-closure-browser.test.ts packages/editor/tests/presentation-v3-sdk-workbench.test.ts packages/editor/tests/presentation-v3-browser.test.ts packages/editor/tests/presentation-v3-workbench.test.ts packages/office/tests/pptx-v3-daily-editing.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/office/tests/pptx-v3-fidelity-regression.test.ts packages/office/tests/drawingml-list-level.test.ts` |
| K042 | `bash -c 'count=$(ls -1 scripts \| wc -l); printf "scripts=%s\n" "$count"; test "$count" -eq 16'` |
| K043 | `pnpm install --offline --frozen-lockfile --ignore-scripts` |
| K044 | `pnpm exec vitest run --maxWorkers=1 packages/office/tests/pptx-v3-fidelity.test.ts` |
| K045 | `pnpm exec vitest run --maxWorkers=1 packages/office/tests/drawingml-list-level.test.ts packages/office/tests/pptx-v3-fidelity.test.ts` |
| K046 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-font-strut.test.ts` |
| K047 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts packages/editor/tests/word-v3-font-strut.test.ts` |
| K048 | `pnpm exec vitest run --maxWorkers=1 packages/render/tests/drawingml-lists.test.ts packages/office/tests/drawingml-list-level.test.ts` |
| K049 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` |
| K050 | `pnpm exec vitest run --maxWorkers=1 packages/render/tests/drawingml-lists.test.ts` |
| K051 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/kernel-crdt-fuzz.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` |
| K052 | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts packages/office/tests/pptx-v3-fidelity.test.ts packages/editor/tests/workbench-v3-foundation.test.ts` |
| K053 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts packages/office/tests/pptx-v3-fidelity.test.ts` |
| K054 | `pnpm exec tsc --build packages/core/tsconfig.json` |
| K055 | `pnpm exec tsc --build packages/core/tsconfig.json packages/render/tsconfig.json` |
| K056 | `pnpm exec tsc --build packages/editor/tsconfig.json` |
| K057 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/core/tests/word-v3-field-indices.test.ts` |
| K058 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/core/tests/word-v3-field-indices.test.ts packages/office/tests/docx-v3-daily-editing.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts` |
| K059 | `pnpm exec tsc --build tsconfig.json` |
| K060 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/core/tests/word-v3-field-indices.test.ts packages/office/tests/docx-v3-daily-editing.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/word-v3-clipboard.test.ts` |
| K061 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/word-v3-clipboard.test.ts` |
| K062 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3 packages/render/tests/word-v3 packages/editor/tests/word-v3 packages/office/tests/docx-v3` |
| K063 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-session.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/word-v3-clipboard.test.ts --testNamePattern 'compound.Agent\|built-in.numbering\|missing.selected\|ancestor.font.strut\|format.painter\|internal.v2'` |
| K064 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/office/tests/docx-v3-daily-editing.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts packages/editor/tests/word-v3-font-strut.test.ts` |
| K065 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts --testNamePattern 'ancestor.decorations\|missing.selected\|fonts.added'` |
| K066 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/office/tests/docx-v3-daily-editing.test.ts packages/editor/tests/word-v3-clipboard.test.ts` |
| K067 | `pnpm exec vitest run --maxWorkers=1 packages/office/tests/docx-v3-daily-editing.test.ts` |
| K068 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/word-v3-sdk-workbench.test.ts` |
| K069 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/office/tests/docx-v3-daily-editing.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts --testNamePattern 'rejects.malformed\|exports/reopens\|negative.paragraph\|missing.selected\|quick.style'` |
| K070 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word-v3-daily-editing.test.ts packages/office/tests/docx-v3-daily-editing.test.ts packages/editor/tests/word-v3-sdk-workbench.test.ts` |
| K071 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/word packages/render/tests/word packages/editor/tests/word packages/office/tests/docx` |
| K072 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts` |
| K073 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts packages/core/tests/workbook-v3-structure.test.ts` |
| K074 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts packages/office/tests/xlsx-v3-daily-editing.test.ts packages/office/tests/xlsx-v3-structure.test.ts` |
| K075 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts packages/office/tests/xlsx-v3-daily-editing.test.ts packages/render/tests/workbook-v3-daily-canvas-browser.test.ts packages/editor/tests/workbook-v3-daily-workbench.test.ts` |
| K076 | `pnpm exec vitest run --maxWorkers=1 packages/render/tests/workbook-v3-daily-canvas-browser.test.ts packages/editor/tests/workbook-v3-daily-workbench.test.ts` |
| K077 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts packages/office/tests/xlsx-v3-daily-editing.test.ts packages/render/tests/workbook-v3-daily-canvas-browser.test.ts` |
| K078 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook*.test.ts packages/office/tests/xlsx*.test.ts packages/render/tests/workbook*.test.ts packages/editor/tests/workbook*.test.ts` |
| K079 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts packages/core/tests/workbook-v3-worker.test.ts packages/office/tests/xlsx-v3-drawings-regression.test.ts packages/render/tests/workbook-v3-canvas-browser.test.ts packages/editor/tests/workbook-v3-daily-workbench.test.ts` |
| K080 | `pnpm exec vitest run --maxWorkers=1 packages/office/tests/xlsx-v3-daily-editing.test.ts` |
| K081 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbook-v3-daily-workbench.test.ts` |
| K082 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts -t compensates` |
| K083 | `pnpm exec vitest run --maxWorkers=1 packages/core/tests/workbook-v3-daily-editing.test.ts -t "compensates\|syncs a serialized"` |
| K084 | `git diff HEAD --check` |

| 日志 | 命令编号 | real 秒 | 原始退出码 |
| --- | --- | ---: | ---: |
| `final-01-clean-build.log` | K001 | 69.19 | 0 |
| `final-02-boundaries.log` | K002 | 2.07 | 0 |
| `final-03-compat.log` | K003 | 3.70 | 0 |
| `final-04-typecheck.log` | K004 | 33.44 | 0 |
| `final-05-playground-build.log` | K005 | 9.59 | 0 |
| `final-06-script-count.log` | K006 | 0.00 | 0 |
| `final-07-all-tests.log` | K007 | 514.34 | 1 |
| `final-20-current-clean-build.log` | K001 | 69.65 | 0 |
| `final-21-current-boundaries.log` | K002 | 2.02 | 0 |
| `final-22-current-compat.log` | K003 | 3.75 | 0 |
| `final-23-current-typecheck.log` | K004 | 33.35 | 0 |
| `final-24-current-playground-build.log` | K005 | 9.55 | 0 |
| `final-25-current-script-count.log` | K006 | 0.00 | 0 |
| `final-26-current-all-tests.log` | K007 | 478.39 | 0 |
| `final-27-package-consumption.log` | K008 | 29.73 | 0 |
| `final-28-playground-output.log` | K009 | 1.76 | 0 |
| `final-29-workbench-repeat1.log` | K010 | 32.55 | 0 |
| `final-30-workbench-repeat2.log` | K010 | 32.92 | 0 |
| `final-31-workbench-repeat3.log` | K010 | 32.71 | 0 |
| `final-32-node-render-service.log` | K011 | 5.13 | 0 |
| `final-33-smoke.log` | K012 | 7.12 | 0 |
| `final-34-word-benchmark.log` | K013 | 279.44 | 1 |
| `final-35-workbook-benchmark.log` | K014 | 12.40 | 1 |
| `final-36-presentation-benchmark.log` | K015 | 7.21 | 0 |
| `final-37-node-benchmark.log` | K016 | 9.90 | 1 |
| `final-38-kernel-crdt-metrics.log` | K017 | 3.20 | 0 |
| `final-39-constraints-and-classification.log` | K018 | 18.69 | 1 |
| `final-40-constraints-and-classification.log` | K018 | 0.13 | 0 |
| `final-41-markdown-links.log` | K019 | 0.05 | 0 |
| `final-42-final-diff.log` | K020 | 0.00 | 0 |
| `integration-01-clean-build.log` | K001 | 84.83 | 0 |
| `integration-02-boundaries.log` | K002 | 2.24 | 0 |
| `integration-03-compat.log` | K003 | 4.07 | 0 |
| `integration-04-typecheck.log` | K004 | 45.59 | 0 |
| `integration-05-playground-build.log` | K005 | 10.10 | 0 |
| `integration-06-script-count.log` | K006 | 0.00 | 0 |
| `integration-07-daily-hosts-development.log` | K021 | 82.27 | 1 |
| `integration-08-daily-hosts-development.log` | K021 | 74.61 | 1 |
| `integration-09-development-build.log` | K022 | 19.41 | 0 |
| `integration-10-word-ppt-host-development.log` | K023 | 40.99 | 1 |
| `integration-11-word-host-development.log` | K024 | 8.41 | 0 |
| `integration-12-development-build.log` | K022 | 17.05 | 0 |
| `integration-13-failed-regressions.log` | K025 | 44.00 | 1 |
| `integration-14-react-bundle-syntax.log` | K026 | 0.07 | 0 |
| `integration-15-react-classic-syntax.log` | K027 | 0.07 | 0 |
| `integration-16-react-exception-location.log` | K028 | 2.46 | 1 |
| `integration-17-failed-regressions-green.log` | K025 | 43.49 | 0 |
| `integration-18-source-diff.log` | K020 | 0.00 | 0 |
| `integration-19-stress-scan-diagnostic.log` | K018 | 0.09 | 0 |
| `presentation-001-core-build.log` | K029 | 7.49 | 1 |
| `presentation-002-build.log` | K022 | 50.84 | 2 |
| `presentation-003-core-tests.log` | K030 | 4.76 | 0 |
| `presentation-004-build.log` | K022 | 12.32 | 2 |
| `presentation-005-build.log` | K022 | 24.05 | 0 |
| `presentation-006-ui-office-tests.log` | K031 | 8.58 | 1 |
| `presentation-007-ui-tests.log` | K032 | 5.79 | 1 |
| `presentation-008-daily-tests.log` | K033 | 8.07 | 1 |
| `presentation-009-build.log` | K022 | 19.51 | 2 |
| `presentation-010-daily-tests.log` | K033 | 8.27 | 1 |
| `presentation-011-build.log` | K022 | 43.01 | 0 |
| `presentation-012-daily-tests.log` | K033 | 8.40 | 0 |
| `presentation-013-sdk-core-tests.log` | K034 | 1.99 | 1 |
| `presentation-014-sdk-core-tests.log` | K034 | 9.08 | 1 |
| `presentation-015-build.log` | K022 | 23.11 | 0 |
| `presentation-016-daily-tests.log` | K035 | 10.51 | 1 |
| `presentation-017-sdk-core-tests.log` | K034 | 9.19 | 0 |
| `presentation-018-build.log` | K022 | 28.74 | 0 |
| `presentation-019-boundaries.log` | K002 | 1.97 | 0 |
| `presentation-020-compat.log` | K003 | 3.83 | 0 |
| `presentation-021-types.log` | K004 | 33.51 | 2 |
| `presentation-022-build.log` | K022 | 19.65 | 0 |
| `presentation-023-boundaries.log` | K002 | 2.02 | 0 |
| `presentation-024-compat.log` | K003 | 3.81 | 0 |
| `presentation-025-types.log` | K004 | 33.78 | 0 |
| `presentation-026-all-format-tests.log` | K036 | 44.06 | 1 |
| `presentation-027-build.log` | K022 | 17.54 | 0 |
| `presentation-028-boundaries.log` | K002 | 2.08 | 0 |
| `presentation-029-compat.log` | K003 | 3.78 | 0 |
| `presentation-030-types.log` | K004 | 33.85 | 0 |
| `presentation-031-all-format-tests.log` | K036 | 41.67 | 0 |
| `presentation-032-build.log` | K022 | 23.18 | 0 |
| `presentation-033-boundaries.log` | K002 | 2.03 | 0 |
| `presentation-034-compat.log` | K003 | 3.71 | 0 |
| `presentation-035-types.log` | K004 | 34.04 | 0 |
| `presentation-036-build.log` | K022 | 23.17 | 0 |
| `presentation-037-boundaries.log` | K002 | 2.05 | 0 |
| `presentation-038-compat.log` | K003 | 3.84 | 0 |
| `presentation-039-types.log` | K004 | 33.30 | 0 |
| `presentation-040-core-safety-sync.log` | K037 | 2.06 | 0 |
| `presentation-041-build.log` | K022 | 42.90 | 0 |
| `presentation-042-boundaries.log` | K002 | 2.01 | 0 |
| `presentation-043-compat.log` | K003 | 3.84 | 0 |
| `presentation-044-types.log` | K004 | 33.26 | 0 |
| `presentation-045-build.log` | K022 | 17.03 | 0 |
| `presentation-046-boundaries.log` | K002 | 2.10 | 0 |
| `presentation-047-compat.log` | K003 | 3.91 | 0 |
| `presentation-048-types.log` | K004 | 33.81 | 0 |
| `presentation-049-all-format-tests.log` | K036 | 42.65 | 0 |
| `presentation-050-diff-check.log` | K020 | 0.00 | 0 |
| `presentation-051-live-layout-lists.log` | K038 | 10.97 | 1 |
| `presentation-052-build.log` | K022 | 16.94 | 2 |
| `presentation-053-build.log` | K022 | 24.46 | 0 |
| `presentation-054-live-layout-fonts-lists.log` | K039 | 12.98 | 1 |
| `presentation-055-live-layout-fonts-lists.log` | K039 | 16.12 | 1 |
| `presentation-056-numbered-selection.log` | K040 | 3.41 | 1 |
| `presentation-057-numbered-selection.log` | K040 | 15.03 | 1 |
| `presentation-058-numbered-selection.log` | K040 | 4.44 | 1 |
| `presentation-059-numbered-selection.log` | K040 | 3.44 | 0 |
| `presentation-060-final-build.log` | K022 | 26.83 | 0 |
| `presentation-061-final-boundaries.log` | K002 | 2.12 | 0 |
| `presentation-062-final-compat.log` | K003 | 4.14 | 0 |
| `presentation-063-final-typecheck.log` | K004 | 45.24 | 0 |
| `presentation-064-final-format-tests.log` | K041 | 46.85 | 0 |
| `presentation-065-final-diff-check.log` | K020 | 0.00 | 0 |
| `presentation-066-final-script-count.log` | K042 | 0.00 | 0 |
| `setup-presentation-install.log` | K043 | 0.91 | 0 |
| `setup-word-install.log` | K043 | 0.82 | 0 |
| `setup-workbook-install.log` | K043 | 0.85 | 0 |
| `shared-01-native-strike.log` | K044 | 2.22 | 0 |
| `shared-02-native-list.log` | K045 | 2.76 | 0 |
| `shared-03-word-font-strut.log` | K046 | 2.55 | 0 |
| `shared-04-stable-controls.log` | K047 | 5.08 | 1 |
| `shared-05-shadow-focus.log` | K047 | 5.18 | 0 |
| `shared-06-popup-scroll.log` | K047 | 5.53 | 0 |
| `shared-07-queued-scroll.log` | K047 | 6.15 | 0 |
| `shared-08-drawingml-list-markers.log` | K048 | 2.94 | 0 |
| `shared-09-dynamic-tabs.log` | K049 | 3.66 | 0 |
| `shared-10-local-fonts.log` | K049 | 4.47 | 0 |
| `shared-11-input-scroll.log` | K049 | 3.59 | 0 |
| `shared-12-list-marker-editability.log` | K050 | 1.98 | 0 |
| `shared-13-initial-dialog-tab.log` | K049 | 6.30 | 0 |
| `wave0-01-build.log` | K022 | 45.73 | 2 |
| `wave0-02-build.log` | K022 | 4.63 | 1 |
| `wave0-03-build.log` | K022 | 17.03 | 0 |
| `wave0-04-boundaries.log` | K002 | 2.16 | 0 |
| `wave0-05-compat.log` | K003 | 3.84 | 0 |
| `wave0-06-typecheck.log` | K004 | 33.91 | 0 |
| `wave0-07-tests.log` | K051 | 9.65 | 1 |
| `wave0-08-tests.log` | K051 | 7.39 | 0 |
| `wave0-09-tests-metrics.log` | K052 | 9.52 | 1 |
| `wave0-10-typecheck.log` | K004 | 36.28 | 2 |
| `wave0-11-build.log` | K022 | 17.28 | 0 |
| `wave0-12-typecheck.log` | K004 | 34.71 | 0 |
| `wave0-13-functional.log` | K053 | 4.98 | 0 |
| `wave0-14-diff.log` | K020 | 0.00 | 0 |
| `wave0-15-diff.log` | K020 | 0.01 | 0 |
| `word-01-build.log` | K022 | 21.45 | 1 |
| `word-02-core-build.log` | K054 | 3.35 | 1 |
| `word-03-core-render-build.log` | K055 | 21.97 | 2 |
| `word-04-editor-build.log` | K056 | 29.20 | 2 |
| `word-05-editor-build.log` | K056 | 22.35 | 2 |
| `word-06-editor-build.log` | K056 | 11.44 | 0 |
| `word-07-core-tests.log` | K057 | 3.76 | 1 |
| `word-08-core-tests.log` | K057 | 2.87 | 1 |
| `word-09-build.log` | K022 | 49.13 | 0 |
| `word-10-daily-tests.log` | K058 | 8.48 | 1 |
| `word-11-build.log` | K022 | 43.29 | 0 |
| `word-12-ts-build.log` | K059 | 7.59 | 0 |
| `word-13-daily-tests.log` | K060 | 20.23 | 1 |
| `word-14-fixes-tests.log` | K061 | 15.26 | 1 |
| `word-15-ts-build.log` | K059 | 29.59 | 2 |
| `word-16-ts-build.log` | K059 | 29.12 | 0 |
| `word-17-build.log` | K022 | 24.78 | 0 |
| `word-18-all-word-tests.log` | K062 | 129.52 | 1 |
| `word-19-ts-build.log` | K059 | 17.30 | 0 |
| `word-20-focused-tests.log` | K063 | 6.89 | 1 |
| `word-21-ts-build.log` | K059 | 30.10 | 0 |
| `word-22-focused-tests.log` | K064 | 15.52 | 1 |
| `word-23-diagnostics-tests.log` | K065 | 4.01 | 1 |
| `word-24-ts-build.log` | K059 | 30.49 | 0 |
| `word-25-native-tests.log` | K066 | 10.03 | 1 |
| `word-26-native-test.log` | K067 | 2.29 | 1 |
| `word-27-native-roles.log` | K067 | 2.40 | 1 |
| `word-28-sdk-tests.log` | K068 | 39.53 | 1 |
| `word-29-ts-build.log` | K059 | 11.08 | 0 |
| `word-30-focused-tests.log` | K069 | 36.10 | 1 |
| `word-31-focused-tests.log` | K070 | 12.43 | 0 |
| `word-32-command-tests.log` | K068 | 15.37 | 1 |
| `word-33-sdk-tests.log` | K068 | 15.24 | 1 |
| `word-34-build.log` | K022 | 24.64 | 0 |
| `word-35-ts-build.log` | K059 | 30.51 | 2 |
| `word-36-ts-build.log` | K059 | 11.97 | 0 |
| `word-37-clipboard-native-tests.log` | K066 | 11.46 | 0 |
| `word-38-sdk-tests.log` | K068 | 10.00 | 1 |
| `word-39-scroll-diagnostics.log` | K068 | 10.36 | 1 |
| `word-40-build.log` | K022 | 18.10 | 0 |
| `word-41-build.log` | K022 | 23.77 | 0 |
| `word-42-build.log` | K022 | 20.46 | 0 |
| `word-43-sdk-tests.log` | K068 | 9.55 | 1 |
| `word-44-all-word-tests.log` | K071 | 178.96 | 1 |
| `word-45-final-build.log` | K022 | 17.84 | 0 |
| `word-46-final-boundaries.log` | K002 | 2.37 | 0 |
| `word-47-final-compat.log` | K003 | 3.87 | 0 |
| `word-48-final-typecheck.log` | K004 | 41.73 | 0 |
| `word-49-all-word-tests.log` | K071 | 146.51 | 0 |
| `word-50-diff-check.log` | K020 | 0.01 | 0 |
| `word-51-script-count.log` | K042 | 0.00 | 0 |
| `workbook-01-core-build.log` | K029 | 7.19 | 1 |
| `workbook-02-build.log` | K022 | 69.06 | 0 |
| `workbook-03-build.log` | K022 | 29.59 | 2 |
| `workbook-04-core-daily.log` | K072 | 1.91 | 1 |
| `workbook-05-build.log` | K022 | 31.02 | 2 |
| `workbook-06-core-daily-structure.log` | K073 | 2.23 | 1 |
| `workbook-07-build.log` | K022 | 43.09 | 0 |
| `workbook-08-daily-native.log` | K074 | 8.81 | 1 |
| `workbook-09-build.log` | K022 | 42.27 | 0 |
| `workbook-10-build.log` | K022 | 17.17 | 0 |
| `workbook-11-daily-all.log` | K075 | 43.72 | 1 |
| `workbook-12-build.log` | K022 | 43.85 | 0 |
| `workbook-13-daily-browser.log` | K076 | 11.40 | 1 |
| `workbook-14-daily-capacity-native-canvas.log` | K077 | 23.98 | 0 |
| `workbook-15-build.log` | K022 | 41.94 | 0 |
| `workbook-16-all-format-tests.log` | K078 | 144.77 | 1 |
| `workbook-17-build.log` | K022 | 43.85 | 0 |
| `workbook-18-fixes-regression.log` | K079 | 45.91 | 0 |
| `workbook-19-native-followers-red.log` | K080 | 2.87 | 1 |
| `workbook-20-native-followers-green.log` | K080 | 2.86 | 0 |
| `workbook-21-four-direction-ui.log` | K081 | 11.69 | 0 |
| `workbook-22-build.log` | K022 | 29.64 | 0 |
| `workbook-23-core-daily.log` | K072 | 17.49 | 0 |
| `workbook-24-final-build.log` | K022 | 44.48 | 0 |
| `workbook-25-boundaries.log` | K002 | 2.11 | 0 |
| `workbook-26-compat.log` | K003 | 3.72 | 0 |
| `workbook-27-typecheck.log` | K004 | 33.70 | 2 |
| `workbook-28-final-build.log` | K022 | 17.18 | 0 |
| `workbook-29-final-boundaries.log` | K002 | 1.99 | 0 |
| `workbook-30-final-compat.log` | K003 | 3.85 | 0 |
| `workbook-31-final-typecheck.log` | K004 | 38.47 | 2 |
| `workbook-32-optional-native-styles-red.log` | K080 | 2.99 | 1 |
| `workbook-33-optional-native-styles-green.log` | K080 | 2.95 | 1 |
| `workbook-34-optional-native-styles-green.log` | K080 | 3.04 | 0 |
| `workbook-35-final-build.log` | K022 | 20.15 | 0 |
| `workbook-36-final-boundaries.log` | K002 | 2.14 | 0 |
| `workbook-37-final-compat.log` | K003 | 4.08 | 0 |
| `workbook-38-final-typecheck.log` | K004 | 34.73 | 0 |
| `workbook-39-all-format-tests.log` | K078 | 151.05 | 0 |
| `workbook-40-diff-check.log` | K020 | 0.01 | 0 |
| `workbook-41-named-default-history-red.log` | K082 | 1.23 | 1 |
| `workbook-42-named-default-history-red.log` | K082 | 1.29 | 1 |
| `workbook-43-named-default-remote-history.log` | K083 | 1.47 | 1 |
| `workbook-44-named-default-remote-history-green.log` | K083 | 1.45 | 0 |
| `workbook-45-final-build.log` | K022 | 26.95 | 0 |
| `workbook-46-final-boundaries.log` | K002 | 2.01 | 0 |
| `workbook-47-final-compat.log` | K003 | 3.81 | 0 |
| `workbook-48-final-typecheck.log` | K004 | 34.25 | 0 |
| `workbook-49-all-format-tests.log` | K078 | 159.84 | 0 |
| `workbook-50-diff-check.log` | K020 | 0.01 | 0 |
| `workbook-51-final-build.log` | K022 | 24.23 | 0 |
| `workbook-52-final-boundaries.log` | K002 | 2.11 | 0 |
| `workbook-53-final-compat.log` | K003 | 3.84 | 0 |
| `workbook-54-final-typecheck.log` | K004 | 34.22 | 0 |
| `workbook-55-all-format-tests.log` | K078 | 203.54 | 0 |
| `workbook-56-diff-check.log` | K020 | 0.00 | 0 |
| `workbook-57-script-count.log` | K042 | 0.00 | 0 |
| `workbook-58-staged-diff-check.log` | K084 | 0.01 | 0 |

</details>

### 本次四项基准原始 JSON

以下直接嵌入本次新生成并复制的原始 JSON，保留全部采样、false／null 和未执行数组；不使用历史报告补齐空缺。

<details>
<summary>Word：原始文件与既定内存 TOC 变体（final-word-metrics.json）</summary>

```json
{
  "measuredAt": "2026-12-09T11:18:07.967Z",
  "runtime": "v24.13.0",
  "cpu": "Intel(R) Core(TM) i3-10100 CPU @ 3.60GHz",
  "browserVersion": "156.0.8078.4",
  "realOriginalMeasured": true,
  "stagedCore": false,
  "compatibility": "Chromium only; no OS IME, exact Chrome109/Firefox115 or native Office runtime claim",
  "results": [
    {
      "source": "synthetic-complex-1760-pages",
      "variant": "native complex begin/end TOC with nested PAGEREF caches",
      "complete": {
        "source": "synthetic-complex-1760-pages",
        "coldMs": 378.8000000715256,
        "tocMs": 1595,
        "tocApplicable": true,
        "styleMs": 59.60000002384186,
        "mergeMs": 49,
        "styleRestored": true,
        "mergeTextRestored": true,
        "revisionsMs": 46.799999952316284,
        "tocEntries": 662,
        "revisionCount": 220,
        "revisionRecordsAfter": 0,
        "physicalPages": 1803,
        "anchorsStable": true,
        "threadVisible": true,
        "resolved": true,
        "peakDom": 6398,
        "digestCalls": 0,
        "errors": [],
        "limits": {
          "coldMs": 1500,
          "tocMs": 1000,
          "styleMs": 50,
          "mergeMs": 50,
          "revisionsMs": 300,
          "peakDom": 8000
        },
        "passed": false
      },
      "editor": {
        "source": "synthetic-complex-1760-pages",
        "selectAllColdPreserved": true,
        "coldBodyChunksBefore": 127,
        "coldBodyChunksAfterAll": 126,
        "coldCopyExact": true,
        "coldSelectionAssetDigestCalls": 0,
        "selectionReadChunks": [
          "s0.c133"
        ],
        "splitCommitted": true,
        "mergeCommitted": true,
        "nativeUndo": true,
        "nativeRedo": true,
        "presenceVisible": true,
        "modeMaxMs": 5.700000047683716,
        "typingMaxMs": 26.59999990463257,
        "modePreserved": true,
        "typingCommitted": true,
        "activePreserved": true,
        "compositionPreserved": true,
        "compositionSelectionViewport": true,
        "compositionCommitted": true,
        "imeEmbedsRetained": true,
        "allExact": true,
        "clipboardExact": true,
        "mountedBeforeAll": 12,
        "mountedAfterAll": 12,
        "selectionCanvasConstant": true,
        "selectionBitmapBounded": true,
        "shiftCrossChunk": true,
        "shiftClipboardExact": true,
        "shiftTextExact": true,
        "targetPage": 500,
        "measuredPages": 1803,
        "shiftTextLength": 12833,
        "tableWidthPersisted": true,
        "rowHeightPersisted": true,
        "dragReopened": true,
        "widthDragMs": 144.39999997615814,
        "overlayVisible": true,
        "acceptedDom": true,
        "agentTableVisible": true,
        "agentPreservedFocus": true,
        "modeChildListMutations": 0,
        "reviewMaxMs": 41.699999928474426,
        "reviewSamplesMs": [
          41.699999928474426,
          19.799999952316284,
          16.799999952316284,
          29
        ],
        "modeSamplesMs": [
          0.09999990463256836,
          3.4000000953674316,
          3.1999999284744263,
          4.200000047683716,
          5.199999928474426,
          3.4000000953674316,
          5.299999952316284,
          5.700000047683716,
          5.5,
          5.599999904632568,
          5.200000047683716,
          4.700000047683716,
          3,
          3,
          2.899999976158142,
          3,
          3,
          3,
          3.299999952316284,
          3
        ],
        "typingSamplesMs": [
          25.299999952316284,
          21.90000009536743,
          24.799999952316284,
          22,
          22.299999952316284,
          21.90000009536743,
          26.59999990463257,
          24.100000023841858,
          21.600000023841858,
          21.100000023841858
        ],
        "accepted": true,
        "rejected": true,
        "concurrentHuman": true,
        "reverted": true,
        "digestCalls": 0,
        "peakDom": 2140,
        "pinBeforeDispose": 4,
        "disposedPins": 0,
        "disposedDom": 0,
        "disposedListeners": true,
        "pages": 1804,
        "errors": [],
        "imeMethod": "Chromium composition events + native editable DOM buffer, not OS IME",
        "passed": false
      },
      "passed": false
    },
    {
      "source": "stress-600p.docx",
      "variant": "unmodified original; no native TOC is assumed",
      "complete": {
        "source": "stress-600p.docx",
        "coldMs": 447.89999997615814,
        "tocMs": null,
        "tocApplicable": false,
        "styleMs": 192.5,
        "mergeMs": 100.89999997615814,
        "styleRestored": true,
        "mergeTextRestored": true,
        "revisionsMs": 1526.8999999761581,
        "tocEntries": 0,
        "revisionCount": 220,
        "revisionRecordsAfter": 0,
        "physicalPages": 811,
        "anchorsStable": true,
        "threadVisible": true,
        "resolved": true,
        "peakDom": 1901,
        "digestCalls": 0,
        "errors": [],
        "limits": {
          "coldMs": 1500,
          "tocMs": 1000,
          "styleMs": 50,
          "mergeMs": 50,
          "revisionsMs": 300,
          "peakDom": 8000
        },
        "passed": false
      },
      "editor": {
        "source": "stress-600p.docx",
        "selectAllColdPreserved": true,
        "coldBodyChunksBefore": 302,
        "coldBodyChunksAfterAll": 301,
        "coldCopyExact": true,
        "coldSelectionAssetDigestCalls": 0,
        "selectionReadChunks": [
          "s0.c303"
        ],
        "splitCommitted": true,
        "mergeCommitted": true,
        "nativeUndo": true,
        "nativeRedo": true,
        "presenceVisible": true,
        "modeMaxMs": 4.300000071525574,
        "typingMaxMs": 114.5,
        "modePreserved": true,
        "typingCommitted": true,
        "activePreserved": true,
        "compositionPreserved": true,
        "compositionSelectionViewport": true,
        "compositionCommitted": true,
        "imeEmbedsRetained": true,
        "allExact": true,
        "clipboardExact": true,
        "mountedBeforeAll": 12,
        "mountedAfterAll": 12,
        "selectionCanvasConstant": true,
        "selectionBitmapBounded": true,
        "shiftCrossChunk": true,
        "shiftClipboardExact": true,
        "shiftTextExact": true,
        "targetPage": 500,
        "measuredPages": 811,
        "shiftTextLength": 550571,
        "tableWidthPersisted": true,
        "rowHeightPersisted": true,
        "dragReopened": true,
        "widthDragMs": 198.5,
        "overlayVisible": true,
        "acceptedDom": true,
        "agentTableVisible": true,
        "agentPreservedFocus": true,
        "modeChildListMutations": 0,
        "reviewMaxMs": 67.29999995231628,
        "reviewSamplesMs": [
          67.29999995231628,
          43.300000071525574,
          46.39999997615814,
          55.60000002384186
        ],
        "modeSamplesMs": [
          0.09999990463256836,
          3.100000023841858,
          2.600000023841858,
          2.600000023841858,
          2.600000023841858,
          2.799999952316284,
          2.5,
          2.5,
          2.600000023841858,
          3.399999976158142,
          2.899999976158142,
          3.100000023841858,
          2.700000047683716,
          2.6999999284744263,
          2.600000023841858,
          2.799999952316284,
          2.8000000715255737,
          3.299999952316284,
          4.300000071525574,
          3.1999999284744263
        ],
        "typingSamplesMs": [
          48.5,
          58.90000009536743,
          42.699999928474426,
          40.89999997615814,
          43.10000002384186,
          46.200000047683716,
          114.5,
          46.39999997615814,
          49.200000047683716,
          41.5
        ],
        "accepted": true,
        "rejected": true,
        "concurrentHuman": true,
        "reverted": true,
        "digestCalls": 0,
        "peakDom": 3918,
        "pinBeforeDispose": 4,
        "disposedPins": 0,
        "disposedDom": 0,
        "disposedListeners": true,
        "pages": 811,
        "errors": [],
        "imeMethod": "Chromium composition events + native editable DOM buffer, not OS IME",
        "passed": false
      },
      "passed": false
    },
    {
      "source": "stress-600p.docx:in-memory-native-TOC-variant",
      "variant": "explicit authorized in-memory native TOC insertion and plain preface; original file remains untouched",
      "originalHeadingCount": 661,
      "complete": {
        "source": "stress-600p.docx:in-memory-native-TOC-variant",
        "coldMs": 393.10000002384186,
        "tocMs": 2185.1999999284744,
        "tocApplicable": true,
        "styleMs": 139,
        "mergeMs": 104.39999997615814,
        "styleRestored": true,
        "mergeTextRestored": true,
        "revisionsMs": 1337.5,
        "tocEntries": 661,
        "revisionCount": 220,
        "revisionRecordsAfter": 0,
        "physicalPages": 840,
        "anchorsStable": true,
        "threadVisible": true,
        "resolved": true,
        "peakDom": 7255,
        "digestCalls": 0,
        "errors": [],
        "limits": {
          "coldMs": 1500,
          "tocMs": 1000,
          "styleMs": 50,
          "mergeMs": 50,
          "revisionsMs": 300,
          "peakDom": 8000
        },
        "passed": false
      },
      "editor": {
        "source": "stress-600p.docx:in-memory-native-TOC-variant",
        "selectAllColdPreserved": true,
        "coldBodyChunksBefore": 332,
        "coldBodyChunksAfterAll": 331,
        "coldCopyExact": true,
        "coldSelectionAssetDigestCalls": 0,
        "selectionReadChunks": [
          "s0.c336"
        ],
        "splitCommitted": true,
        "mergeCommitted": true,
        "nativeUndo": true,
        "nativeRedo": true,
        "presenceVisible": true,
        "modeMaxMs": 3.600000023841858,
        "typingMaxMs": 45.300000071525574,
        "modePreserved": true,
        "typingCommitted": true,
        "activePreserved": true,
        "compositionPreserved": true,
        "compositionSelectionViewport": true,
        "compositionCommitted": true,
        "imeEmbedsRetained": true,
        "allExact": true,
        "clipboardExact": true,
        "mountedBeforeAll": 12,
        "mountedAfterAll": 12,
        "selectionCanvasConstant": true,
        "selectionBitmapBounded": true,
        "shiftCrossChunk": true,
        "shiftClipboardExact": true,
        "shiftTextExact": true,
        "targetPage": 500,
        "measuredPages": 852,
        "shiftTextLength": 523863,
        "tableWidthPersisted": true,
        "rowHeightPersisted": true,
        "dragReopened": true,
        "widthDragMs": 208.59999990463257,
        "overlayVisible": true,
        "acceptedDom": true,
        "agentTableVisible": true,
        "agentPreservedFocus": true,
        "modeChildListMutations": 0,
        "reviewMaxMs": 61,
        "reviewSamplesMs": [
          61,
          41.89999997615814,
          41.299999952316284,
          53.299999952316284
        ],
        "modeSamplesMs": [
          0.10000002384185791,
          3.200000047683716,
          2.6999999284744263,
          2.600000023841858,
          2.5,
          2.700000047683716,
          2.6999999284744263,
          3.600000023841858,
          2.700000047683716,
          2.799999952316284,
          2.5,
          2.799999952316284,
          2.700000047683716,
          2.700000047683716,
          2.5,
          2.6999999284744263,
          2.8000000715255737,
          2.5999999046325684,
          2.600000023841858,
          2.600000023841858
        ],
        "typingSamplesMs": [
          45.300000071525574,
          42.299999952316284,
          42.60000002384186,
          41.699999928474426,
          41,
          40.10000002384186,
          44,
          40.700000047683716,
          42.09999990463257,
          39.90000009536743
        ],
        "accepted": true,
        "rejected": true,
        "concurrentHuman": true,
        "reverted": true,
        "digestCalls": 0,
        "peakDom": 4103,
        "pinBeforeDispose": 4,
        "disposedPins": 0,
        "disposedDom": 0,
        "disposedListeners": true,
        "pages": 852,
        "errors": [],
        "imeMethod": "Chromium composition events + native editable DOM buffer, not OS IME",
        "passed": false
      },
      "passed": false
    }
  ],
  "passed": false
}
```

</details>

<details>
<summary>Workbook：1000 万格／5000 公式（final-workbook-metrics.json）</summary>

```json
{
  "date": "2026-12-09T11:18:20.406Z",
  "node": "v24.13.0",
  "cpu": "Intel(R) Core(TM) i3-10100 CPU @ 3.60GHz",
  "browser": "156.0.8078.4",
  "execution": "actual Chromium + native Playwright wheel input; classic static Web Worker + transferable DWV2; synthetic DOM composition events",
  "rows": 500000,
  "columns": 20,
  "actualCells": 10000000,
  "formulas": 5000,
  "preparationMs": 734.908628,
  "fontEvidence": {
    "family": "Doffi Sans SC",
    "version": "Version 2.004;hotconv 1.0.118;makeotfexe 2.5.65603",
    "sha256": "c56c2b7c06b08610a65bbf52f63bcdffcb8033779c9c671af381613fd260c268",
    "license": "SIL-OFL-1.1",
    "source": "https://deb.debian.org/debian/pool/main/f/fonts-noto-cjk/fonts-noto-cjk_20240730+repack1-1_all.deb",
    "file": "apps/playground/src/assets/word-fonts/sans-regular.woff2"
  },
  "coldMs": 337.2000000476837,
  "reads": 1,
  "scalePixel": [
    255,
    230,
    230,
    255
  ],
  "barPixel": [
    54,
    164,
    106,
    255
  ],
  "iconPixel": [
    212,
    75,
    75,
    255
  ],
  "modeMs": 0.3999999761581421,
  "sameCanvas": true,
  "sameIME": true,
  "heldIME": true,
  "imeValue": "中文输入",
  "editMs": 15.800000071525574,
  "formula": 100,
  "bottomReachable": true,
  "maxCSSHeight": 100,
  "peakDom": 15,
  "scrollPosition": {
    "top": 5760,
    "left": 480
  },
  "frameIntervals": {
    "p50": 16.699999999999818,
    "p95": 16.799999999999727,
    "dropped": 0,
    "count": 364
  },
  "viewportPaintMs": [
    10.5,
    4.600000023841858,
    5.399999976158142,
    4.299999952316284,
    4.100000023841858,
    12.299999952316284,
    8.5,
    6.899999976158142,
    4.299999952316284,
    3.5,
    4.800000071525574,
    3.1999999284744263,
    3.5,
    3.299999952316284,
    3.100000023841858,
    6,
    13.900000095367432,
    7.100000023841858,
    4.899999976158142,
    4.5,
    9.899999976158142,
    6.5,
    6.699999928474426,
    6.799999952316284,
    6.5,
    11.599999904632568,
    7.200000047683716,
    6,
    17.300000071525574,
    3.1999999284744263,
    4.400000095367432,
    13.5,
    8.599999904632568,
    4.900000095367432,
    8.300000071525574,
    12.700000047683716,
    2.8000000715255737,
    3.3000000715255737,
    4.200000047683716,
    12,
    7.200000047683716,
    3.5999999046325684,
    4.399999976158142,
    13.900000095367432,
    4.900000095367432,
    17.700000047683716,
    4,
    3,
    4,
    6.399999976158142,
    3.600000023841858,
    5.300000071525574,
    14.200000047683716,
    5.700000047683716,
    7.700000047683716,
    10.299999952316284,
    11.899999976158142,
    2.899999976158142,
    3.399999976158142,
    4.299999952316284,
    10.199999928474426,
    9,
    7.5,
    8.100000023841858,
    8.800000071525574,
    4.700000047683716,
    9.199999928474426,
    9.5,
    8.100000023841858,
    9.600000023841858,
    3.3000000715255737,
    4.100000023841858,
    19.899999976158142,
    7.600000023841858,
    10.300000071525574,
    11.299999952316284,
    7,
    2.8000000715255737,
    5,
    8.699999928474426,
    12.399999976158142,
    6.700000047683716,
    5.399999976158142,
    7.5,
    7,
    3.299999952316284,
    3.600000023841858,
    9.799999952316284,
    11.800000071525574,
    8.600000023841858,
    7.899999976158142,
    5.200000047683716,
    8.300000071525574,
    5.599999904632568,
    10.700000047683716,
    11.700000047683716,
    7.700000047683716,
    2.799999952316284,
    10.299999952316284,
    8.799999952316284,
    7.399999976158142,
    11.700000047683716,
    10.799999952316284,
    6.600000023841858,
    6.300000071525574,
    7,
    12.899999976158142,
    8.400000095367432,
    5.600000023841858,
    9.600000023841858,
    10.799999952316284,
    2.899999976158142,
    4,
    4.100000023841858,
    3.299999952316284,
    3.299999952316284,
    3.5,
    4.399999976158142,
    4,
    2.899999976158142
  ],
  "droppedRequests": 0,
  "pasteUndo": true,
  "filled": 7,
  "resized": 95,
  "filtered": true,
  "sorted": true,
  "branchBefore": 1,
  "accepted": true,
  "reverted": true,
  "mergedHit": true,
  "frozen": true,
  "disposed": true,
  "digest": 0,
  "diagnostics": [],
  "errors": [],
  "pageErrors": [],
  "thresholds": {
    "coldMs": 2000,
    "editMs": 50,
    "modeMs": 50,
    "viewportPaintMs": 16,
    "dom": 100,
    "hotAssetDigestCalls": 0,
    "frameP95Ms": 25,
    "maxDroppedFrames": 3
  },
  "passed": false
}
```

</details>

<details>
<summary>Presentation：200 页（final-presentation-metrics.json）</summary>

```json
{
  "coldOpenMs": 215.60000002384186,
  "coldSlide150Ms": 10.300000071525574,
  "slideSwitchesMs": [
    10.100000023841858,
    8.800000071525574,
    9.199999928474426,
    10.800000071525574,
    7.100000023841858,
    10.399999976158142,
    8.399999976158142,
    9.5
  ],
  "modeSwitchMs": 2.100000023841858,
  "sameStage": true,
  "firstThumbs": 9,
  "firstDom": 170,
  "coldReads": [
    "slide.0",
    "slide.1",
    "slide.2",
    "slide.3",
    "slide.4",
    "slide.5",
    "slide.6",
    "slide.7",
    "slide.8"
  ],
  "coldMediaReads": [
    [
      "2f22570f712d90f98079065b4005f43683c0443b99cc87ed273e491c210b933e",
      0,
      42599
    ],
    [
      "0df94c63943ba7a8211985fae6855d153c7b364c2264b8bdb366227b2e57de65",
      0,
      68
    ]
  ],
  "coldPlayable": [
    {
      "sha": "b7d1ac9356fbac0369dd08100edd8999d5fa666bc39c58da7042f233203362e8",
      "mime": "audio/wav"
    },
    {
      "sha": "080460c438f4ebc98b7f265b5cd5f556c95cda0df66e0bc0d7a1f3ec3b86fb04",
      "mime": "video/webm"
    }
  ],
  "playback": [
    {
      "kind": "audio",
      "streaming": true,
      "time": 0.001776,
      "duration": 1
    },
    {
      "kind": "video",
      "streaming": true,
      "time": 0.0535,
      "duration": 0.250044
    }
  ],
  "nonImageBinaryReads": 0,
  "peakBytes": 42211674,
  "peakThumbs": 64,
  "peakThumbDom": 12,
  "mountedSlides": 1,
  "imeUncommitted": true,
  "imeCommitted": true,
  "hotAssetDigestCalls": 0,
  "digestThroughDispose": 0,
  "disposed": {
    "dom": 0,
    "thumbs": 0,
    "thumbnailBytes": 0,
    "mediaBytes": 0
  },
  "frameIntervals": [
    16.59999999999991,
    16.699999999999818,
    33.40000000000009,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.699999999999818,
    16.600000000000364,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.699999999999818,
    16.600000000000364,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.699999999999818,
    16.600000000000364,
    16.59999999999991,
    16.699999999999818,
    16.700000000000273,
    16.699999999999818,
    16.699999999999818,
    16.600000000000364,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.59999999999991,
    16.699999999999818,
    16.700000000000273,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.699999999999818,
    16.5,
    16.700000000000273,
    16.699999999999818,
    16.700000000000273,
    16.59999999999991,
    16.699999999999818,
    16.700000000000273,
    16.699999999999818,
    16.59999999999991,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.700000000000273,
    16.59999999999991,
    16.699999999999818,
    16.700000000000273,
    16.699999999999818,
    16.59999999999991,
    16.700000000000273,
    16.699999999999818,
    16.600000000000364,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.599999999999454,
    16.800000000000182,
    16.600000000000364,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.699999999999818,
    16.699999999999818,
    16.600000000000364,
    16.599999999999454,
    16.699999999999818,
    16.700000000000728,
    16.599999999999454,
    16.699999999999818,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.600000000000364,
    16.800000000000182,
    16.599999999999454,
    16.700000000000728,
    16.599999999999454,
    16.699999999999818,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.599999999999454,
    16.699999999999818,
    16.700000000000728,
    16.699999999999818,
    16.599999999999454,
    16.700000000000728,
    16.599999999999454
  ],
  "rafTimes": [
    2994.3,
    3010.9,
    3027.6,
    3061,
    3077.6,
    3094.3,
    3111,
    3127.7,
    3144.3,
    3161,
    3177.6,
    3194.3,
    3211,
    3227.7,
    3244.3,
    3261,
    3277.6,
    3294.3,
    3311,
    3327.6,
    3344.3,
    3361,
    3377.7,
    3394.3,
    3410.9,
    3427.6,
    3444.3,
    3461,
    3477.7,
    3494.3,
    3511,
    3527.6,
    3544.3,
    3560.9,
    3577.6,
    3594.3,
    3611,
    3627.6,
    3644.3,
    3661,
    3677.6,
    3694.3,
    3711,
    3727.6,
    3744.3,
    3761,
    3777.7,
    3794.2,
    3810.9,
    3827.6,
    3844.3,
    3860.9,
    3877.6,
    3894.3,
    3911,
    3927.6,
    3944.2,
    3960.9,
    3977.6,
    3994.3,
    4010.9,
    4027.6,
    4044.3,
    4061,
    4077.6,
    4094.3,
    4111,
    4127.6,
    4144.3,
    4160.9,
    4177.6,
    4194.3,
    4210.9,
    4227.6,
    4244.2,
    4261,
    4277.6,
    4294.3,
    4310.9,
    4327.6,
    4344.3,
    4360.9,
    4377.6,
    4394.3,
    4410.9,
    4427.6,
    4444.3,
    4461,
    4477.6,
    4494.2,
    4510.9,
    4527.6,
    4544.2,
    4560.9,
    4577.6,
    4594.3,
    4610.9,
    4627.6,
    4644.3,
    4660.9,
    4677.6,
    4694.3,
    4710.9,
    4727.5,
    4744.3,
    4760.9,
    4777.6,
    4794.2,
    4810.9,
    4827.6,
    4844.3,
    4860.9,
    4877.6,
    4894.2,
    4910.9,
    4927.6,
    4944.3,
    4960.9,
    4977.6,
    4994.2
  ],
  "scrollWork": [
    0.2999999523162842,
    0.10000002384185791,
    0.30000007152557373,
    0.30000007152557373,
    0.3999999761581421,
    0.20000004768371582,
    0.2999999523162842,
    0.19999992847442627,
    0.19999992847442627,
    0.20000004768371582,
    0.30000007152557373,
    0.20000004768371582,
    0.30000007152557373,
    0.20000004768371582,
    0.19999992847442627,
    0.2999999523162842,
    0.20000004768371582,
    0.2999999523162842,
    0.20000004768371582,
    0.30000007152557373,
    0.20000004768371582,
    0.19999992847442627,
    0.30000007152557373,
    0.2999999523162842,
    0.19999992847442627,
    0.40000009536743164,
    0.2999999523162842,
    0.3999999761581421,
    0.3999999761581421,
    0.20000004768371582,
    0.19999992847442627,
    0.19999992847442627,
    0.19999992847442627,
    0.3999999761581421,
    0.3999999761581421,
    0.3999999761581421,
    0.40000009536743164,
    0.3999999761581421,
    0.20000004768371582,
    0.40000009536743164,
    0.19999992847442627,
    0.2999999523162842,
    0.2999999523162842,
    0.2999999523162842,
    0.3999999761581421,
    0.3999999761581421,
    0.20000004768371582,
    0.2999999523162842,
    0.3999999761581421,
    0.30000007152557373,
    0.2999999523162842,
    0.2999999523162842,
    0.2999999523162842,
    0.2999999523162842,
    0.40000009536743164,
    0.3999999761581421,
    0.2999999523162842,
    0.2999999523162842,
    0.30000007152557373,
    0.2999999523162842,
    0.40000009536743164,
    0.3999999761581421,
    0.2999999523162842,
    0.30000007152557373,
    0.2999999523162842,
    0.3999999761581421,
    0.2999999523162842,
    0.2999999523162842,
    0.19999992847442627,
    0.2999999523162842,
    0.2999999523162842,
    0.30000007152557373,
    0.2999999523162842,
    0.20000004768371582,
    0.30000007152557373,
    0.20000004768371582,
    0.2999999523162842,
    0.2999999523162842,
    0.20000004768371582,
    0.10000002384185791,
    0.30000007152557373,
    0.3999999761581421,
    0.20000004768371582,
    0.19999992847442627,
    0.2999999523162842,
    0.2999999523162842,
    0.30000007152557373,
    0.2999999523162842,
    0.20000004768371582,
    0.2999999523162842,
    0.3999999761581421,
    0.3999999761581421,
    0.2999999523162842,
    0.2999999523162842,
    0.19999992847442627,
    0.2999999523162842,
    0.19999992847442627,
    0.2999999523162842,
    0.2999999523162842,
    0.19999992847442627,
    0.19999992847442627,
    0.20000004768371582,
    0.20000004768371582,
    0.30000007152557373,
    0.19999992847442627,
    0.30000007152557373,
    0.30000007152557373,
    0.30000007152557373,
    0.30000007152557373,
    0.10000002384185791,
    0.2999999523162842,
    0.20000004768371582,
    0.30000007152557373,
    0.20000004768371582,
    0.30000007152557373,
    0.2999999523162842,
    0.20000004768371582,
    0.19999992847442627,
    0.20000004768371582,
    0.20000004768371582
  ],
  "frameP50Ms": 16.699999999999818,
  "frameP95Ms": 16.700000000000728,
  "droppedFrames": 1,
  "error": null,
  "pageErrors": [],
  "environment": {
    "measuredAt": "2026-12-09T11:18:27.686Z",
    "node": "v24.13.0",
    "browser": "156.0.8078.4",
    "platform": "linux",
    "arch": "x64",
    "cpu": "Intel(R) Core(TM) i3-10100 CPU @ 3.60GHz",
    "ime": "Actual Chromium DOM composition events; OS input method hardware is unverified",
    "exactLegacyBrowsers": "unverified"
  },
  "workload": {
    "slides": 200,
    "highDefinitionPointers": 200,
    "width": 4096,
    "height": 2304,
    "imageByteLength": 42599,
    "imageSha256": "2f22570f712d90f98079065b4005f43683c0443b99cc87ed273e491c210b933e",
    "charts": 200,
    "audioPointers": 10,
    "videoPointers": 10,
    "nativeAudioBytes": 16044,
    "nativeVideoBytes": 732,
    "masterInheritance": true
  },
  "thresholds": {
    "coldOpenMs": 1000,
    "coldSlide150Ms": 30,
    "allSlideSwitchesMs": 30,
    "frameP95Ms": 25,
    "droppedFrameFraction": 0.1,
    "maxBytes": 150000000,
    "maxThumbs": 64,
    "hotAssetDigestCalls": 0
  },
  "passed": true,
  "source": {
    "files": [
      "packages/editor/src/presentation-v3/clipboard.ts",
      "packages/editor/src/presentation-v3/editor.ts",
      "packages/editor/src/presentation-v3/index.ts",
      "packages/editor/src/presentation-v3/state.ts",
      "packages/editor/src/presentation-v3/text-input.ts",
      "packages/render/src/presentation-v3/chart-thumbnail.ts",
      "packages/render/src/presentation-v3/index.ts",
      "packages/render/src/presentation-v3/media-scheduler.ts",
      "packages/render/src/presentation-v3/print-v3.ts",
      "packages/render/src/presentation-v3/scene.ts",
      "packages/render/src/presentation-v3/slide-painter.ts",
      "packages/render/src/presentation-v3/slide-stage.ts",
      "packages/render/src/presentation-v3/text-layout.ts",
      "packages/render/src/presentation-v3/thumbnail-strip.ts"
    ],
    "sha256": "946986ffc0412313dbb06e00b37e7cb1f77cf74e3ded61c76a3c3c8e6cd90d8d"
  }
}
```

</details>

<details>
<summary>Node：大纲时延失败后提前退出（final-node-metrics.json）</summary>

```json
{
  "passed": false,
  "date": "2026-12-09 19:18:30",
  "node": "v24.13.0",
  "cpu": "Intel(R) Core(TM) i3-10100 CPU @ 3.60GHz",
  "outlines": [
    {
      "kind": "document",
      "load": {
        "chunks": 100
      },
      "ms": 5.61266599999999,
      "readChunk": 0,
      "assetDigest": 0,
      "chunks": 100
    },
    {
      "kind": "presentation",
      "load": {
        "slides": 200
      },
      "ms": 10.922919000000547,
      "readChunk": 0,
      "assetDigest": 0,
      "chunks": 200
    }
  ],
  "pipelines": []
}
```

</details>

当前代码的所有功能与已执行非时延检查通过；基准未执行部分及 M5 性能仍保持上述待复测状态。**当前源码 Apple M5 性能验收：待复测**。

### 阶段 3 审查问题全面修复（2026-12-10，源码 `a02c561d`）

本轮从 `feat/v3-migration-daily-editing` 的 `2db20898` 开始。共享 Wave 0 提交 `3f6e7715` 后，Word `80458a65`、Workbook `0e35bc2f`、Presentation `abee5fc8` 在三个互不重叠的临时 worktree 实现，按该顺序合回本分支。`46442c1c` 补齐共享控件求值次数与外部原生关闭回归，`a02c561d` 修正新增几何用例的测量就绪条件。三份临时 worktree 已删除，原有其他 worktree 保留。main 仍为 `f1cd5b63`；未 push、publish、合并 main 或启动阶段 4。

**当前源码 Apple M5 性能验收：待复测**。用户在本轮再次确认本机 i3 性能不足，要求如实保留失败，由用户安排 Gemini 在 MacBook M5 复测；不扩大本轮范围，不针对本机时延继续调优。历史 `9883f7ff` 及更早提交的实测全部保留，不能替代 `a02c561d` 的 M5 验收。

修复和自动化覆盖：

- 共享控件：同步且仅一次恢复 dialog 焦点／选区；ComboBox 应用后回设旧值、同值刷新保留筛选和错误、displayValue、字体分组单次求值；ColorMenu 分裂／普通按钮状态；托管字体不区分大小写及作用域字体探针导出。覆盖在 [foundation 回归](../../packages/editor/tests/workbench-v3-foundation.test.ts)。滚动用例等待实际滚动／帧条件。
- Word：按 run 规范化下划线；独立持久 styles／numbering CSS 块和仅派生缓存，缓存命中合并当前分片、书签和非叠层资源；字体／段落／边框表单增量提交、字符底纹及高亮优先；段尾标记、单／多段粘贴、样式删除标题重置、大小写批量；样式／列表／图库和预览；真实 Range 格式标记几何。覆盖 [core 日常编辑](../../packages/core/tests/word-v3-daily-editing.test.ts)、[SDK 工作台](../../packages/editor/tests/word-v3-sdk-workbench.test.ts) 和 [DOCX 格式重开](../../packages/editor/tests/word-v3-native-format-regression.test.ts)。专项 34 文件／282 项通过，最后 SDK 38／38、原生格式 5／5通过。
- Workbook：复制表和列的链式原生身份、清空单元格不复活、删除全部表时移除 tableParts；字体／ShadowRoot、内置格式和字体预览；前缀 fills、quotePrefix、原生 protection 及未改 cellStyleXf；引擎／公式桥／Fenwick 外观增量复用与轴双向重放、严格增量校验、轻量拥有权复制和仅存在 tile 的插入格式复制。覆盖 [core 日常编辑](../../packages/core/tests/workbook-v3-daily-editing.test.ts)、[XLSX 日常编辑](../../packages/office/tests/xlsx-v3-daily-editing.test.ts) 和 [工作台](../../packages/editor/tests/workbook-v3-daily-workbench.test.ts)。专项 19 文件／188 项、最终 48／48 通过。
- Presentation：段首／段尾／跨段 Enter、独立无装饰文本壳和新字符 mark 的 Undo/Redo；顺序无关投影及 PPTX 装饰线清除；空／非空表格、对话框空值；段内光标、autoFit、受完整条件守卫的 reconcile、真正 onCommit 与 onSlide 字体审计。编辑态空段占位由私有 WeakSet 标识，不进入源文本或偏移。覆盖 [core 日常编辑](../../packages/core/tests/presentation-v3-daily-editing.test.ts)、[PPTX 日常编辑](../../packages/office/tests/pptx-v3-daily-editing.test.ts) 和 [浏览器回归](../../packages/editor/tests/presentation-v3-review-regressions.test.ts)。专项 18 文件／200 项、最终浏览器 6／6 通过；普通键入实际 `stage.auditFonts` 调用为 0。

保留的实施边界：Workbook 复制表后的原生空壳行属性行号暂不随后续增删行列平移；非默认保护格式仍按既有导入契约拒绝，回归验证当前支持的原生保护字节保留。公式桥其它派生缓存经核对由完整比较条件保护，仅 numberFormats 新增增量同步。PPT 非 ASCII 输入保守 reconcile；新增 decorated insertion 回归曾暴露 mark 逆操作的 Redo 越界，已在 session 内修正，Kernel 未修改，既有同步／合并／重放回归通过。Word 原有用例没有要求冷开时主动剥离持久 CSS，本轮没有改写该类断言意图。

开发期失败及当前功能结果：整仓首轮 `final-06-all-tests.log` 在 `46442c1c` 为 151 文件／1629 项中的 1627 通过、2 失败（real 516.09s、exit 1）：原有 520 行挂载 429ms，阈值仍为 `<400ms`；新增格式标记用例采样时第二分片尚未挂载。后者通过显式 measureAll、DOM 条件等待和双 requestAnimationFrame 修正测试初始化，两个 ¶、折行和各缩放的全部坐标断言不变，产品渲染未为此修改。最终 `a02c561d` 整仓 **151 文件／1629 项全部通过**（real 599.16s、exit 0）；不以本轮通过删除首轮原始时延失败。其它开发期类型错误、无效新夹具和先红后绿记录均保留在本轮日志及完整命令账本中。

独立 Plain JS／React 19／Node 包消费 4 项、Playground 输出重开 3 项、工作台每次 8 项连续三次、foundation 每次 6 项连续三次、Node 渲染服务与 LAN HTTP Smoke：全部通过（退出码均为 0；Smoke errors: []）。工作台用例包含 Quote + circle + 字体／段落／制表位窗口 + Tab + “ Tail” 的完整流程。

本轮最终验收命令按下表顺序独占执行，全部使用 `/usr/bin/time -p`。stdout／stderr、原始退出码和每条命令 JSON 在 `.cache/v3-stage3-review/`；`validation-ledger.json` 保存开发与最终命令完整参数、工作目录、真实起止时间、real 和退出码。下表选当前测试提交的最后一轮，先前同名记录保留为独立文件，未覆盖。

| 原始日志 | 实际命令 | real 秒 | 原始退出码 |
| --- | --- | ---: | ---: |
| `final-01-diff-attempt2.log` | `git diff --check main...HEAD` | 0.03 | 0 |
| `final-02-build-attempt2.log` | `pnpm run build` | 13.03 | 0 |
| `final-03-boundaries-attempt2.log` | `pnpm run check:boundaries` | 2.14 | 0 |
| `final-04-compat-attempt2.log` | `pnpm run check:compat` | 3.93 | 0 |
| `final-05-typecheck-attempt2.log` | `pnpm run typecheck:built` | 42.38 | 0 |
| `final-06-all-tests-attempt2.log` | `pnpm exec vitest run --maxWorkers=1` | 599.16 | 0 |
| `final-07-package-consumption.log` | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 41.85 | 0 |
| `final-08-playground-output.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-output.test.ts` | 1.95 | 0 |
| `final-09-workbench-repeat1.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 36.70 | 0 |
| `final-10-workbench-repeat2.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 36.30 | 0 |
| `final-11-workbench-repeat3.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 33.85 | 0 |
| `final-12-foundation-repeat1.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 4.80 | 0 |
| `final-13-foundation-repeat2.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 4.34 | 0 |
| `final-14-foundation-repeat3.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 4.46 | 0 |
| `final-15-node-render-service.log` | `(cwd: packages/node) pnpm exec vitest run tests/render-service.test.ts` | 5.77 | 0 |
| `final-16-lan-smoke.log` | `node scripts/v3-wave-b-smoke.mjs` | 7.24 | 0 |
| `final-17-word-benchmark.log` | `env DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | 284.71 | 1 |
| `final-18-workbook-benchmark.log` | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 12.88 | 1 |
| `final-19-presentation-benchmark.log` | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 7.45 | 0 |
| `final-20-node-benchmark.log` | `node scripts/phase5-1-node-benchmark.mjs` | 14.78 | 1 |
| `final-21-core-crdt-fuzz.log` | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` | 3.37 | 0 |

四项官方基准各运行一次，原始退出码为 **1 / 1 / 0 / 1**。`prior-*-metrics.json` 保存被官方缓存覆盖前的报告，`final-*-metrics.json` 仅归档本次实际生成的报告，fresh-report 状态单独记录。未以旧缓存冒充本次结果。

- **Word**：`realOriginalMeasured: true`；原始外部 DOCX、既定合成样本和内存 TOC 变体均实际测量。三个来源的源还原、修订／锚点、剪贴板、IME、表格、Agent、DOM 及释放等非时延结果均符合脚本条件，`errors: []`。失败项为原阈值下的 TOC／样式／合并／修订／输入／审阅时延：合成 TOC 1603ms（<1000）、样式 58.5ms（<50）、合并 52.8ms（<50）；原始样本样式 257.7000000476837ms、合并 108.90000009536743ms、修订 1627.0999999046326ms（<300）、typingMax 96.29999995231628ms（<50）；内存 TOC 变体 TOC 2291.2999999523163ms、样式 190ms、合并 131.60000002384186ms、修订 1683ms。三来源 reviewMax 为 39.5 / 57.5 / 56.300000071525574ms（原 <30ms）。原始样本无原生 TOC，`tocMs: null`／`tocApplicable: false` 原样保留。没有追加性能调优或重复基准。
- **Workbook**：500,000 行／10,000,000 格／5,000 公式；全部功能、像素、Canvas／IME 身份、结构、Agent、释放及零摘要条件通过，帧间隔 p95 16.700000000000728ms、掉帧 0。仅 120 次 viewport paint 中 2 次为 21ms 和 17.899999976158142ms，未达原 every-frame `<16ms`；不以 p95 通过替代逐帧门禁。
- **Presentation**：官方 200 页基准 `passed: true`；冷开 232.5ms、冷跳第 150 页 10.299999952316284ms、帧间隔 p95 16.800000000000182ms，掉帧 2，全部原门禁通过。该 i3 结果不代替 M5 验收。
- **Node**：三个大纲均实际测量：Word 8.281288000000131ms、PPT 5.567737000001216ms、Workbook 11.311069999999745ms；三者 `readChunk: 0`／`assetDigest: 0`。Workbook 超过原 `<10ms` 后脚本按原断言提前退出，**三个原生／PDF 流水线基准未执行，`pipelines: []`**。独立 Node 包消费与渲染服务的功能结果另已通过，未执行的性能部分交由 M5 复测。

Core CRDT fuzz：7／7 通过，退出 0。五副本 10,024 操作为 1950.41ms（生成 285.47ms／合并 653.18ms）；10,100 次顺序／中间编辑 39.95ms，平均 0.003956ms/op；5,000 次中间编辑／200 marks 为 233.05ms；确认擦除 51,200 字节后快照 51,763 → 830 字节。原阈值和所有收敛／历史／快照断言保持不变。

约束核对：scripts 文件数仍为 **16**，本轮没有修改 scripts、基准阈值、负载或断言，没有设置 `DOFFI_UPDATE_ACCEPTANCE=1`；外部 `/home/danny/stress-600p.docx` 只交给官方 Word 基准，未复制进仓库；`fonts/local/` 和该 DOCX 均未进入提交。当前报告的全部已测热路径摘要计数保持 **0**，详见 `final-constraints.json`。原生重开及浏览器自动化不等于 Microsoft Office／WPS、OS IME、精确旧版浏览器或 M5 实机验收；原有后续阶段保留项继续开放。

**当前源码 Apple M5 性能验收：待复测**。


### 阶段 3 100% V1 复原收口（2026-12-10，源码 `1b7957e1`）

本轮从用户指定的 `feat/v3-migration-daily-editing` / `26fa6f73` 继续。共享 Wave 0 为 `d7964776`，Word 为 `45dcb2c2`，Workbook 为 `8c88736a`，Presentation 为 `4c638aad`；三份临时 worktree 从 Wave 0 提交创建，文件集合两两交集为空，并按 Word → Workbook → Presentation 顺序合回。三份临时 worktree 和本轮临时分支已删除，原有其它 worktree 保留。`80145988` 更新共享 E2E 和跨文档组合回归；`1b7957e1` 补齐冷分片段落混合态及测试类型标注，是本轮最终实施／测试源码。main 未修改，没有 push、publish、合并 main 或启动阶段 4。

**当前源码 Apple M5 性能验收：待复测**。本轮“100%”限于用户列出的阶段 3 日常格式和交互收口计划；既有阶段 4～8、原生 Office／WPS、OS IME 和精确旧浏览器实机边界继续保留。此前 `a02c561d` 及历史 M5 结果不替代本轮源码的 M5 验收。

实施及自动回归范围：

- 共享控件（B4、G1、M9）：ComboBox 聚焦错误不随普通 update 丢失；高亮仅保留 15 色和无颜色；透明色条为 `#d0d0d0`。共享 CSS 一次补齐混合色条、样式列表／样本砖块、段落／边框／填充预览和 Excel 8×4 调色板。Wave 0 构建与 foundation 6 项通过后才创建 worktree。
- Word（B1～B3、M1～M6、G2～G16）：分开段落和 run CSS；多段及冷分片段落混合态不加载中间冷块；从 baseline 和持久 styles 同步剥离覆写／删除样式的全部旧类，保留 WeakMap 和单 styles 块；样式四标志、语言、条带、cell／row 及五组件条件区域可编辑、剪贴板传递并原生重开。补齐九级符号／层次编号、各级独立图片与清除、JPEG/WebP、冷块后续列表保留级别和单步撤销、重启／跨文档编号 CSS；叶级底纹和可逆预览覆盖保留页与高亮优先。补齐 Ribbon、折叠光标单词大小写、键盘格式快照、原生图片文件粘贴、上下文窗口、段落／边框／制表位预览及样式管理流程。
- Workbook（G17～G21、M7）：32 色快捷填充及预览、双下划线／删除线预览、数字分类说明、旋转冲突反馈和中文缺色错误；保留规定的 textbox 和始终可见数字代码。命名样式嵌套窗口同步外层值与基准，清理旧颜色别名，保留其它组与原生绑定；切换工作表／操作清理复制名称冲突。Ribbon 混合态及默认色条、样式 active、10 磅大字号步进、可配置当前填充格式和合并逻辑种子均有回归。单格可打开填充菜单配置格式模式，实际填充命令继续各自门控。
- Presentation（G22～G23、M8）：上标／下标及五种下划线的命令和裂开菜单、正确 active／mixed、大字号步进、字体窗口入口、RGB 回显、互斥 indeterminate 清理、双页签预览和 40pt 预览上限；PPTX 重开继续显示上标 active。

两处必要的同波依赖补修仍保持互斥：Word 的 `asset-references.ts` 原先只收集 PNG，新增 JPEG/WebP 定义若不补收集会在无快照 flush 的原生导出中缺失引用；PPT 的 `presentation-v3/state.ts` 原先只识别 super/sub，需要把原生重开的正／负百分比基线读为上／下标。未修改共享 `styles.ts` 的 Wave 1 内容。文件集合原始记录为 `.cache/v3-stage3-100pct/file-isolation.json`。

7 项防踩坑均有当前源测试：无格式快照的 Ctrl/⌘+Shift+V 不 preventDefault；样式名读取 `<small>` 并验证 `AaBbCcDd` 样本；已有样式类型禁用、新建后刷新基于样式且保留 select；共享 E2E 使用 `○ 空心圆点`；选择性粘贴保留 size=5 及 html/formatted/plain/unicode/image；Excel 指定字段继续为 textbox；图片项目符号仍为 9pt×9pt，制表位按钮为“设置”，格式刷退出还原“格式刷”。

最终源码构建、边界、兼容、完整类型检查和全仓 **151 文件／1664 项全部通过**（增加 35 项用例，无新增测试文件；原始退出码 0，real 505.67s）。独立 Plain JS／React 19／Node 消费 4 项、三格式原生输出重开 3 项、工作台 8 项连续三轮、foundation 6 项连续三轮、Node 渲染服务、LAN HTTP Smoke（errors: []）和 Core CRDT fuzz 7 项均通过。全仓及后续功能／基准命令执行时工作区干净，账本记录的源码均为 `1b7957e1`。

所有本机命令串行执行；验证命令逐条由 `/usr/bin/time -p` 计时。原始 stdout/stderr、`.time`、每条命令 JSON、完整 `validation-ledger.jsonl` / `validation-ledger.json` 和 Vitest `final-vitest.json` 保存于 `.cache/v3-stage3-100pct/`。下表保留最终源码那轮命令的原始值，先前同名结果以 attempt 后缀独立保留。

| 原始日志 | 实际命令 | real / user / sys（秒） | 原始退出码 |
| --- | --- | ---: | ---: |
| `final-01-diff-attempt2.log` | `git diff --check main...HEAD` | 0.03 / 0.02 / 0.00 | 0 |
| `final-02-build-attempt3.log` | `pnpm run build` | 16.86 / 27.54 / 1.96 | 0 |
| `final-03-boundaries-attempt2.log` | `pnpm run check:boundaries` | 2.05 / 3.14 / 0.16 | 0 |
| `final-04-compat-attempt2.log` | `pnpm run check:compat` | 3.76 / 5.17 / 0.25 | 0 |
| `final-05-typecheck-attempt2.log` | `pnpm run typecheck:built` | 33.99 / 52.18 / 2.13 | 0 |
| `final-06-all-tests.log` | `pnpm exec vitest run --maxWorkers=1 --reporter=verbose --reporter=json --outputFile=.cache/v3-stage3-100pct/final-vitest.json` | 505.67 / 562.92 / 62.66 | 0 |
| `final-07-package-consumption.log` | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 30.95 / 41.12 / 3.01 | 0 |
| `final-08-playground-output.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-output.test.ts` | 1.81 / 1.84 / 0.39 | 0 |
| `final-09-workbench-repeat1.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 32.98 / 23.56 / 5.75 | 0 |
| `final-10-workbench-repeat2.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 32.96 / 23.39 / 5.80 | 0 |
| `final-11-workbench-repeat3.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 33.36 / 24.28 / 5.70 | 0 |
| `final-12-foundation-repeat1.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 4.69 / 5.03 / 0.85 | 0 |
| `final-13-foundation-repeat2.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 4.66 / 4.93 / 0.82 | 0 |
| `final-14-foundation-repeat3.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 4.70 / 4.86 / 0.77 | 0 |
| `final-15-node-render-service.log` | `(cwd: packages/node) pnpm exec vitest run tests/render-service.test.ts` | 5.27 / 3.94 / 0.77 | 0 |
| `final-16-lan-smoke.log` | `node scripts/v3-wave-b-smoke.mjs` | 7.03 / 6.96 / 1.39 | 0 |
| `final-17-core-crdt-fuzz.log` | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` | 3.15 / 3.97 / 0.27 | 0 |
| `final-18-word-benchmark.log` | `env DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | 280.73 / 58.02 / 5.19 | 1 |
| `final-19-workbook-benchmark.log` | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 12.40 / 11.37 / 2.91 | 1 |
| `final-20-presentation-benchmark.log` | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 7.23 / 4.86 / 0.55 | 0 |
| `final-21-node-benchmark.log` | `node scripts/phase5-1-node-benchmark.mjs` | 13.79 / 17.59 / 0.81 | 1 |

四项官方基准各实际运行一次，原始退出码 **1 / 1 / 0 / 1**；没有修改脚本、阈值、负载或断言，没有为本机 i3 时延继续调优。报告写入时间均晚于各自命令开始时间，fresh-report 全为 true；覆盖前报告保存在 `prior-*-metrics.json`，本轮原始报告为 `final-*-metrics.json`，没有用旧缓存冒充本次结果。

| 本轮原始 JSON | SHA-256 | fresh-report |
| --- | --- | --- |
| `final-word-metrics.json` | `d7c473b89a5ead99adc64f5762317882bd9eb14397180153d75cac1e379a8b07` | true |
| `final-workbook-metrics.json` | `d0aca0449984d24e079b27032af1f21a4aac167b4be8790b0c9e1fca48aeff1a` | true |
| `final-presentation-metrics.json` | `71e3fcbf228fffcb892c0fd7dd403004e6976fce47c43fdb3b9bcb2b74926f7b` | true |
| `final-node-metrics.json` | `c3990ee774b3fb6f5cc97ab3d4935fc5acb9cc32778e93e3f43d778022cef02a` | true |

- **Word**：`realOriginalMeasured: true`，实际测量合成 1760 页来源、未修改外部原稿和内存 TOC 变体。三个来源的源还原、锚点／修订、剪贴板、IME、表格、Agent、DOM 和释放等非时延条件通过，errors 均为空。原始外部样本没有原生 TOC，原样保留 `tocMs: null` / `tocApplicable: false`。失败时延：合成 TOC 1608.6000000238419ms（原 <1000）、样式 56.700000047683716ms、合并 51.199999928474426ms（原 <50）；原稿样式 197.79999995231628ms、合并 102ms、修订 1598.6999999284744ms（原 <300）、输入最大 92.39999997615814ms（原 <50）；TOC 变体 TOC 1755.3999999761581ms、样式 147.20000004768372ms、合并 108.70000004768372ms、修订 1651.7000000476837ms。三来源审阅最大 32.300000071525574 / 58.799999952316284 / 52.89999997615814ms，未达原 <30ms。
- **Workbook**：500,000 行／10,000,000 格／5,000 公式，功能、像素、Canvas／IME 身份、结构、Agent、释放与零摘要条件通过；帧间隔 p95 为 16.700000000000728ms，掉帧 0。120 次 paint 中 3 次为 16.899999976158142 / 18.5 / 16.199999928474426ms，未满足原 every-frame <16ms，不能用 p95 通过替代逐帧门禁。
- **Presentation**：200 页官方基准 passed=true；冷开 213.80000007152557ms、冷跳第 150 页 9.899999976158142ms、帧间隔 p95 16.799999999999272ms、掉帧 2，原门禁全部通过。
- **Node**：实际测量三个大纲：Word 6.360910999999987ms、PPT 5.422692000000097ms、Workbook 10.430534999999509ms，均 readChunk=0、assetDigest=0。Workbook 超过原 <10ms 后按原断言提前退出；**三个原生／PDF 流水线性能测量未执行，pipelines: []**。独立 Node 包消费和渲染服务已通过功能验证，不能替代这部分待复测的性能证据。

Core CRDT fuzz 原始输出：五副本 10,024 操作 1849.99ms（生成 262.06ms／合并 601.13ms）；10,100 次顺序／中间编辑 42.79ms，平均 0.004237ms/op；5,000 次中间编辑／200 marks 为 227.06ms；擦除 51,200 字节后快照 51,763 → 830 字节。保留全部原阈值、收敛、历史与快照断言。

开发期原始失败保留：520 行挂载曾实测 **413.39999997615814ms / 原 <400ms**（`word-extra-tests-repeat.log`），没有调优或放宽。其它失败包括新增循环／只读类型、简写 padding 与展开属性的断言、缺失 JPEG/WebP 收集器、未生成叶级 wrapper 的新夹具、datalist textbox 角色和样式菜单角色、嵌套颜色别名／默认透明色条／单格填充菜单门控、Worker 代理未采用测试中的方法替换、PPTX 百分比基线，以及样式删除后再读取样本的测试时序。产品问题和测试夹具／类型问题分别修复，当前全仓通过；未删除任何先红后绿或 i3 原始测量。

<details>
<summary>开发期失败命令原始退出码与计时（完整命令及 stdout/stderr 见同名 JSON／log）</summary>

| 保留日志 | real / user / sys（秒） | 原始退出码 |
| --- | ---: | ---: |
| `word-build.log` | 21.08 / 34.34 / 1.04 | 1 |
| `word-build-attempt2.log` | 49.25 / 71.22 / 1.83 | 2 |
| `word-core-tests.log` | 28.91 / 25.88 / 3.13 | 1 |
| `word-core-tests2.log` | 18.15 / 15.03 / 1.58 | 1 |
| `word-extra-tests-repeat.log` | 18.43 / 15.04 / 1.66 | 1 |
| `word-targeted-final.log` | 41.04 / 30.67 / 3.68 | 1 |
| `word-leaf-test.log` | 2.50 / 3.00 / 0.44 | 1 |
| `workbook-build.log` | 49.16 / 71.34 / 1.97 | 2 |
| `workbook-tests.log` | 73.27 / 14.21 / 1.97 | 1 |
| `workbook-tests-expanded.log` | 83.34 / 22.73 / 3.20 | 1 |
| `workbook-targeted-debug.log` | 9.57 / 8.87 / 1.23 | 1 |
| `workbook-tests-final.log` | 25.51 / 23.57 / 3.16 | 1 |
| `workbook-conflict-diagnostic-attempt2.log` | 3.58 / 3.19 / 0.45 | 1 |
| `workbook-conflict-debug2-attempt2.log` | 2.64 / 2.94 / 0.43 | 1 |
| `ppt-tests-expanded.log` | 13.65 / 7.60 / 1.33 | 1 |
| `wave2-combination-check.log` | 24.22 / 18.07 / 2.45 | 1 |
| `final-05-typecheck.log` | 33.46 / 51.43 / 2.10 | 2 |

</details>

约束核对：scripts 仍为 **16**，相对 `26fa6f73` 无 scripts 差异；未设置 `DOFFI_UPDATE_ACCEPTANCE=1`；外部 `/home/danny/stress-600p.docx` 仅交给官方基准，未复制／提交外部原稿或 fonts/local。`definition-overlay.ts` WeakMap、`state.ts` 的 this.resolver、Word galleryCatalog 和 Workbook lastProbe 守卫保持。全部已测热路径摘要计数为 **0**；每个原始 JSON 的计数路径与 fresh 状态见 `final-constraints.json`。完整本机通过不代表未执行的 Node 流水线性能或新的原生 Office／WPS、OS IME、精确旧浏览器实机证据。

**当前源码 Apple M5 性能验收：待复测**。


### 阶段 3 最终收口补丁（2026-12-11，基于 `54aee43b`）
本轮按用户计划直接在 `feat/v3-migration-daily-editing` 实施，未使用子代理或临时 worktree。共享弹窗 `9452d6b1` → Word `ba4ea405` → Workbook `b61669ec` → Presentation `2debd166` 顺序提交；`37aea442` 加强两份不同 PNG 的原生资产回归，`6ecc529c` 修正新增测试的严格类型，是最终实现／测试源码。后续提交仅记录验收文档。没有 push、publish、提交／合并 main 或启动阶段 4。
用户列出的 7 项 P1、5 项 P2 和 3 处微性能清理均已实现，并增加 **17 项自动回归**（没有新增测试文件）。本轮功能收口不等同于全部性能门禁通过；下列 i3 原始失败继续保留，等待 M5 复测。
- **共享弹窗及闭包**：关闭和成功提交先同步 dispose／移除，再恢复焦点；直接 dispose 不恢复焦点，原生 close 监听仍收到队列事件。字体窗回调只释放自己的 controller／panel；PPT 旧 close 不清新窗预览；Presentation beforeEach 恢复默认 1280×900。foundation 新回归覆盖成功提交／close 后立刻打开新窗及排队 close 事件，Word／PPT 浏览器回归覆盖旧回调隔离。
- **Word 列表及资产**：窗格按当前 listLevel 打开，已有／续编命令透传后续组选项。选中 parts 应用请求级别，following 保留各自有效级别（缺省为 0），排除乱序重叠目标；一次事务和 Undo 完整恢复。定义编辑／重启保存仍被引用的既有 CAS 资产；不 flush 即导出 DOCX，再 importDocx 重开，验证旧级别和新级别的不同 PNG 均保留。清除图片的级别不带入死引用。
- **Word 样式及剪贴板**：null 简写清除同时删除 border／padding／margin 的展开键；表格窗格删除重复控件，兼容展开属性，按五角色管理条件区域，仅实际编辑才保存草稿，保留显式 null 和 clear、手填 CSS 与继承。字符样式不发送段落／大纲／后续样式，保护三个基础样式。编号标识符、属性和 level 经校验并编码 CSS，剥离未经目标文档授权的图片路径；生成及重绑仅使用 specifiedClass，避免默认值压过 Heading1。样式复制按组件传递、按角色检测冲突，布尔标志归一化并覆盖条带大小。端到端验证同文档无误报冲突、跨文档五组件及条件格式不污染。
- **Word 窗口及状态**：段落底纹 aria-valuetext、级联边框及颜色／预设回显、行距预设与编辑回退、混合 select 和空值提交防护、字符位置混合态均补齐。共享渲染器回归同时检查编辑及 readonly 预览下的标题字号／字色和行内取消边框。段落属性比较移到 run 外，每段双遍键比较、无 Set 分配；空段参与混合态，非空尾段 offset 0 不被放宽纳入；run 混合已饱和仍继续检查段落混合态。CSS 正则扫描增加 overwritten.size 守卫，following 列表按 chunk 建 parentById，移除内层 find。
- **Workbook／Presentation**：命名样式内外层同步无填充／纯色／渐变／图案，外层色重置 tint／native alpha；三个 split 控件补图标，PPT 混合字符间距无错误 active。第 11 项原测试及断言未改，通过缓存中的临时 Vitest transform 另跑 900×700；默认 1280×900 及三轮完整文件均通过。
环境：Ubuntu VM / Intel Core i3-10100，Node `v24.13.0`，pnpm `10.28.2`，Chromium `156.0.8078.4`；fonts/local 不存在，继续使用仓库既有 OFL 字体。 本轮验收命令严格串行，均由 `/usr/bin/time -p` 保存 stdout／stderr、real／user／sys 和原始退出码；未控制宿主其它后台任务，不据此把失败归因或改记为通过。
完整账本与原始日志位于 `.cache/v3-stage3-100pct-polish/`：`results.json`、`development-results.json`、`environment.json`、`final-constraints.json` 及 `SHA256SUMS`。全仓测试 **151 文件 / 1681 项通过**；独立 Plain JS／React 19／Node 消费 4 项、原生输出重开 3 项、工作台 8 项连续三轮、foundation 7 项连续三轮、Presentation 22 项连续三轮、Node 渲染服务和 LAN HTTP Smoke 均通过。Smoke 三格式 sameCanvas=true、2 个 classic Worker、wordPrintPages=1、errors=[]。
| 日志 | 实际命令 | real / user / sys（秒） | 原始退出码 |
| --- | --- | ---: | ---: |
| `diff-check.log` | `git diff --check main...HEAD` | 0.03 / 0.02 / 0.00 | 0 |
| `scripts-count.log` | `test "$(ls -1 scripts \| wc -l)" -eq 16 && test -z "$(git diff 54aee43b -- scripts)" && ls -1 scripts \| wc -l` | 0.01 / 0.00 / 0.00 | 0 |
| `build.log` | `pnpm run build` | 12.71 / 19.79 / 1.58 | 0 |
| `boundaries.log` | `pnpm run check:boundaries` | 2.10 / 3.19 / 0.16 | 0 |
| `compat.log` | `pnpm run check:compat` | 3.95 / 5.41 / 0.26 | 0 |
| `types.log` | `pnpm run typecheck:built` | 34.62 / 52.78 / 2.22 | 0 |
| `vitest.log` | `pnpm exec vitest run --maxWorkers=1` | 535.05 / 585.55 / 64.89 | 0 |
| `package-consumption.log` | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 32.51 / 42.42 / 3.07 | 0 |
| `playground-output.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-output.test.ts` | 1.80 / 2.02 / 0.32 | 0 |
| `workbench-1.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 36.38 / 24.92 / 6.17 | 0 |
| `workbench-2.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 35.56 / 25.91 / 6.11 | 0 |
| `workbench-3.log` | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 33.85 / 23.74 / 5.79 | 0 |
| `foundation-1.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 5.95 / 5.46 / 1.01 | 0 |
| `foundation-2.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 6.02 / 5.79 / 1.07 | 0 |
| `foundation-3.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 5.68 / 6.00 / 0.93 | 0 |
| `presentation-1.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 10.50 / 5.33 / 0.93 | 0 |
| `presentation-2.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 11.75 / 5.27 / 0.93 | 0 |
| `presentation-3.log` | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 10.73 / 5.34 / 0.92 | 0 |
| `node-render.log` | `(cd packages/node && pnpm exec vitest run tests/render-service.test.ts)` | 5.59 / 3.93 / 0.87 | 0 |
| `smoke.log` | `node scripts/v3-wave-b-smoke.mjs` | 7.35 / 7.14 / 1.42 | 0 |
| `crdt-fuzz.log` | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` | 3.27 / 4.13 / 0.32 | 1 |
| `benchmark-word.log` | `env DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | 320.88 / 62.42 / 6.17 | 1 |
| `benchmark-workbook.log` | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 12.63 / 11.23 / 2.86 | 1 |
| `benchmark-presentation.log` | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 7.41 / 4.95 / 0.54 | 0 |
| `benchmark-node.log` | `node scripts/phase5-1-node-benchmark.mjs` | 14.89 / 18.65 / 0.85 | 1 |

四项官方基准各实际运行一次，退出码 **1 / 1 / 0 / 1**。旧报告覆盖前备份为 `previous-benchmark-*.json`，本轮报告为 `fresh-benchmark-*.json`；每个 fresh-report 的生成时间均晚于命令开始时间。脚本、阈值、负载及原有断言未改，未重跑求绿或在 i3 上调时延。
| 本轮 JSON | SHA-256 | fresh-report |
| --- | --- | --- |
| `fresh-benchmark-word.json` | `0b50f4c576104c097aa6d13ba1484095b4a82605429c280793f0c0859745bc95` | true |
| `fresh-benchmark-workbook.json` | `5166514d3c3e4455f5cec5c47a57ea987bce4d6744d498a44eaaddda8654bb1b` | true |
| `fresh-benchmark-presentation.json` | `43ee1a54e15b362bc8ba71427cc3db283ec2587fe08f8a80496047f25d4461a3` | true |
| `fresh-benchmark-node.json` | `5407b0f205b8a4e78551fdb8802ebf5e325026ed3b476eb9c9abb68777c0f330` | true |

**Word**：realOriginalMeasured=true，实际测量合成来源、未修改外部原稿与内存 TOC 变体；非时延条件全部通过，三组 errors=[]，源恢复／Undo、锚点修订、冷片／剪贴板／IME／表格／Agent／DOM／释放条件均保留。外部原稿无原生 TOC，tocApplicable=false、tocMs=null，不冒充已测原生 TOC。下表为本次原始毫秒值；冷首屏、DOM、模式切换均在原门槛内，其余时延按原断言判定。
| 指标 / 原门槛 | 合成 1760 页来源 | 外部原稿 | 内存 TOC 变体 |
| --- | ---: | ---: | ---: |
| TOC <1000 | 1674.1999999284744 | 不适用 | 1681.5 |
| 样式 <50 | 64.70000004768372 | 211.89999997615814 | 150.5 |
| 合并 <50 | 56.60000002384186 | 101.5 | 145.60000002384186 |
| 修订 <300 | 44.10000002384186 | 1654.1999999284744 | 1707.6000000238419 |
| 输入 max <50 | 30.5 | 95 | 40.39999997615814 |
| 审阅 max <30 | 41.60000002384186 | 227.5 | 57.200000047683716 |

**Workbook**：500,000 行／10,000,000 实际单元格／5,000 公式，非时延条件通过，errors=[]、pageErrors=[]；frame p95=16.700000000000728ms，掉帧 0。120 次逐帧 paint 中 1 次超限，原值为 `[17.59999990463257]`ms，原要求 every-frame <16ms；不能以 p95 通过替代逐帧门禁。
**Presentation**：200 页官方基准 passed=true；冷开 246.80000007152557ms，冷跳第 150 页 9.800000071525574ms，frame p95=16.800000000000182ms，掉帧 1；所有原门禁通过。
**Node**：三种大纲均完成测量，下表原门槛均为 <10ms，readChunk／assetDigest 均为 0。Workbook 时延断言失败后按原脚本停止，**pipelines=[]，DOCX／XLSX／PPTX 三条流水线性能测量未执行**；已通过的独立包消费和渲染功能测试不替代这部分性能证据。
| 大纲 | 原始毫秒值 | readChunk | assetDigest |
| --- | ---: | ---: | ---: |
| document | 7.4079320000000735 | 0 | 0 |
| presentation | 6.572806000000128 | 0 | 0 |
| workbook | 11.193718000000445 | 0 | 0 |

**Core CRDT fuzz 单独实跑保留失败**：该文件在全仓测试中通过；后续指定的 `--silent=false` 独立运行是 6/7 通过、退出 1。五副本 10,024 操作 1876.54ms（生成 300.62ms／合并 569.01ms），10,100 次顺序／中间编辑 41.35ms；5,000 次中间编辑／200 marks 为 **272.7491530000002ms / 原 <250ms**，正确性断言先通过，随后仅时间断言失败。擦除 51,200 字节后快照 51,763 → 830 字节。保留全部原始输出、退出码 1 和阈值；没有重跑求绿或调优。后续四项基准在此计时失败记录后继续串行执行。
开发期失败及修正均保留在同名日志和 `development-results.json`：首轮新夹具缺少列表定义、误用快照资产接口；随后改用持久 Kernel 夹具建隐式 0 级；新渲染测试没有叶级 wrapper、空段夹具的尾 chunk 未加载；无填充外层实际回显 transparent；最终新增测试的数组索引／exactOptionalPropertyTypes 两处类型问题。类型检查退出 2 的完整首轮账本在 `attempt1/`，更正后重新从构建开始最终源验收。此前记录的 413.39999997615814ms / 原 <400ms 挂载失败、全部既有 i3／M5 历史结果及其覆盖边界均未删除或改记。
约束核对：scripts 仍为 **16**，逐文件 SHA-256 与 `54aee43b` 完全相同；未设置 DOFFI_UPDATE_ACCEPTANCE=1。外部原稿 SHA-256 `74c6f8467971c7c6ab192ca89b089ad8eab1344fe8a519d377820334628de6df`，前后未改变，未复制入库；fonts/local 没有跟踪文件。全部 17 个已测热路径摘要计数均为 **0**，完整 JSON 路径及 fresh 状态见 `final-constraints.json`。没有新增原生 Office／WPS、真实 OS IME 或精确旧浏览器实机证据；本轮 Chromium 自动化不代替这些既有边界。
**当前源码 Apple M5 性能验收：待复测**。保留当前分支；等待 MacBook Air M5 对本次源码复测全绿后，再决定是否合并 main。

### 阶段 3 最终收口 Apple M5 验收（2026-12-11，当前源码 `6ecc529c`）

在阶段 3 最终收口源码 `6ecc529c`（文档提交 `1ac45ff8`）上，于 Apple M5 实机严格串行完成构建、静态检查、阶段 3 专项回归、连续三轮工作台／foundation／Presentation 稳定性验证、独立包消费、Node 渲染服务、LAN HTTP Smoke、Core CRDT fuzz 与四项官方 v3 性能基准验收。未修改 `scripts/`（仍为 `16` 个），未放宽阈值、负载或断言，未设置 `DOFFI_UPDATE_ACCEPTANCE=1`。

环境为 `macOS Darwin 27.2.0 arm64`（`Apple M5`）、Node `v24.16.0`、pnpm `10.28.2`、Chromium `158.0.8127.108`；本机无外部 `/home/danny/stress-600p.docx`（`DOFFI_STRESS_DOCX` 未设置，未复制到仓库中），`fonts/local/` 未纳入提交。

#### 顺序验证（Apple M5）

| 顺序 | 实际命令 | `/usr/bin/time -p` real 秒 | 退出码 | 结果 |
| ---: | --- | ---: | ---: | --- |
| 1 | `pnpm run build` | 12.92 | 0 | 构建与 Playground 打包通过 |
| 2 | `pnpm run check:boundaries` | 0.78 | 0 | 依赖与导入边界通过 |
| 3 | `pnpm run check:compat` | 1.34 | 0 | ES2019／浏览器／LAN HTTP 兼容规则通过 |
| 4 | `pnpm run typecheck:built` | 9.49 | 0 | Playground 与工具链类型检查通过 |
| 5 | 阶段 3 专项 10 文件（`word-v3-daily-editing`、`kernel-crdt-fuzz`、`word-v3-clipboard`、`word-v3-sdk-workbench`、`workbook-v3-daily-workbench`、`presentation-v3-sdk-workbench`、`presentation-v3-review-regressions`、`docx-v3-daily-editing`、`word-v3-browser`、`playground-v3-output`） | 41.78 | 0 | 10／10 文件、207／207 用例通过 |
| 6 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts`（×3） | 3.92 / 3.85 / 3.89 | 0 / 0 / 0 | 连续 3 轮 22／22 通过（如实保留前一批次重复第 2 轮中未改动的阶段 2 第 5 项全屏 `F5` 偶发一次无头 Chromium 30s 超时，`real 33.88s`、退出 `1`；原第 11 项弹窗失败在全部轮次均已消除） |
| 7 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts`（×3） | 15.96 / 15.69 / 15.98 | 0 / 0 / 0 | 连续 3 轮 8／8 通过 |
| 8 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts`（×3） | 3.76 / 3.64 / 3.59 | 0 / 0 / 0 | 连续 3 轮 7／7 通过 |
| 9 | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 15.20 | 0 | 4／4 通过（Plain JS / React 19 / Node） |
| 10 | `(cd packages/node && pnpm exec vitest run tests/render-service.test.ts)` | 3.67 | 0 | 1／1 通过 |
| 11 | `node scripts/v3-wave-b-smoke.mjs` | 3.56 | 0 | `passed: true`、`errors: []`、`sameCanvas: true`、2 个 classic Worker、`wordPrintPages: 1` |
| 12 | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` | 1.14 | 0 | 7／7 通过（5 副本 10,024 ops `553.50ms`、10,100 顺序／中间编辑 `12.27ms`、5,000 中间编辑＋200 marks `56.83ms`／用例 `59ms`（`<250ms`）、擦除 51,200 字节后快照 `51,763 → 830` 字节） |
| 13 | `node scripts/phase2-4-word-acceptance.mjs` | 11.63 | 0 | `passed: true`（`synthetic-complex-1760-pages`，`realOriginalMeasured: false`） |
| 14 | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 8.29 | 0 | `passed: true`（500,000 行 / 10,000,000 格 / 5,000 公式） |
| 15 | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 4.60 | 0 | `passed: true`（200 页，4K 图片与音视频指针） |
| 16 | `node scripts/phase5-1-node-benchmark.mjs` | 7.59 | 0 | `passed: true`（三大纲与三格式流水线全过） |

#### 四项基准 M5 实测指标

- **Word**（`synthetic-complex-1760-pages`，`.cache/v3-phase2-4/metrics.json`，`measuredAt: "2026-12-11T02:41:17.956Z"`，`realOriginalMeasured: false`）：
  - 完整文档 `complete`：`coldMs: 165.5`（<1500）、`tocMs: 508.2000000476837`（<1000）、`styleMs: 15.100000143051147`（<50）、`mergeMs: 13.400000095367432`（<50）、`revisionsMs: 14.900000095367432`（<300）、`tocEntries: 662`、`revisionCount: 220`、`revisionRecordsAfter: 0`、`physicalPages: 1804`、`peakDom: 6398`（<8000）、`digestCalls: 0`、`errors: []`、`passed: true`。
  - 编辑器 `editor`：`modeMaxMs: 0.9000000953674316`（<50）、`typingMaxMs: 21.90000009536743`（<50）、`reviewMaxMs: 11.700000047683716`（<30，samples `[11.700000047683716, 4, 4, 6.900000095367432]`）、`widthDragMs: 138.5`、`peakDom: 2140`、`selectAllColdPreserved: true`、`coldBodyChunksBefore: 127`、`coldBodyChunksAfterAll: 126`、`selectionReadChunks: ["s0.c133"]`、`selectionCanvasConstant: true`、`modeChildListMutations: 0`、`coldSelectionAssetDigestCalls: 0`、`digestCalls: 0`、`disposedPins: 0`、`disposedDom: 0`、`disposedListeners: true`、`pages: 1804`、`errors: []`、`passed: true`。
- **Workbook**（默认 1,000 万格，`.cache/v3-phase3-2/metrics.json`，`date: "2026-12-11T02:41:26.077Z"`）：
  - `rows: 500000`、`columns: 20`、`actualCells: 10000000`、`formulas: 5000`、`preparationMs: 301.30370800000003`、`coldMs: 104.5`（<2000）、`editMs: 3.5999999046325684`（<50）、`modeMs: 0.40000009536743164`（<50）、120 次 `viewportPaintMs` 为 `min=1.1999998092651367`／`p95=4.299999952316284`／`max=4.599999904632568`（<16）、`frameIntervals: {"p50": 16.699999999999818, "p95": 16.700000000000728, "dropped": 0, "count": 360}`、`peakDom: 15`（<100）、`digest: 0`、`droppedRequests: 0`、`diagnostics: []`、`errors: []`、`pageErrors: []`、`passed: true`。
- **Presentation**（200 页，`.cache/phase4-2-presentation-ui/metrics.json`）：
  - `coldOpenMs: 87`（<1000）、`coldSlide150Ms: 3`（<30）、8 次 `slideSwitchesMs` 为 `min=1.2000000476837158`／`max=2.5999999046325684`（<30）、`modeSwitchMs: 0.5`、`frameP50Ms: 16.699999999999818`、`frameP95Ms: 16.799999999999955`（<25）、`droppedFrames: 0`、`peakBytes: 42211674`（<150,000,000）、`peakThumbs: 64`、`peakThumbDom: 12`、`mountedSlides: 1`、`sameStage: true`、`nonImageBinaryReads: 0`、`hotAssetDigestCalls: 0`、`digestThroughDispose: 0`、`disposed: {"dom": 0, "thumbs": 0, "thumbnailBytes": 0, "mediaBytes": 0}`、`pageErrors: []`、`error: null`、`source.sha256: "3030643661c55a9147ec3683b8f2b83d43d6c87ce93b68ee56a3411efdf74f14"`、`passed: true`。
- **Node**（三格式大纲与流水线，`.cache/phase5-1-node/node.json`，`date: "2026-12-11 10:41:31"`）：
  - 大纲：`document`（100 chunks）`2.15300000000002ms`、`presentation`（200 slides）`1.9473330000000715ms`、`workbook`（`500000 x 20`、`10000000` cells、1954 chunks）`3.9964579999996204ms`，三者均 `<10ms` 且 `readChunk: 0`、`assetDigest: 0`。
  - 流水线：`docx` `780.5009579999996ms`（`ops: 1, exportBytes: 5888, pdfBytes: 80415, pages: 1`）、`xlsx` `728.3137079999997ms`（`ops: 1, exportBytes: 4538, pdfBytes: 44303, pages: 1`）、`pptx` `976.3158749999993ms`（`ops: 1, exportBytes: 6198, pdfBytes: 56866, pages: 1`），生命周期均为 `["browser-open", "context-open", "context-close", "browser-close"]`，`passed: true`。

#### 覆盖边界说明

- 上表 Ubuntu Core i3 历史失败证据与 `realOriginalMeasured: true` 记录原样保留；本机 `phase2-4` 仅测量 `synthetic-complex-1760-pages`（`realOriginalMeasured: false`，外部 `stress-600p.docx` 不在本机且未复制进仓库）。
- 精确 Chrome 109 / Firefox 115 ESR、真实系统 OS IME、原生 Microsoft Office / WPS 运行时以及阶段 4～8 预留项仍保持既有边界。

## 原生 React 工作台与 V1 macOS Office 操作样式恢复（2026-12-11）

本轮基于 main `9d90b0e1d1d5535070b58eb18039de71d4dc286f`，本地分支 `feat/v3-react-workbench-v1-style`。阶段 2／3 的工作台功能迁为原生 React；阶段 4 未开启，未推送、发布或合并 main。历史 i3 失败与 M5 验收记录保留，不能代替本次源码的性能验收。

### 交付与合并顺序

- Wave 0：`53a9de01f1ebe27aeb74deb585a96dae4877d3a8` 冻结 React 契约、命令队列、共享控件、V1 样式与浏览器 harness；构建、边界、兼容和 built 类型门禁通过。后续共享修订按精确 SHA 同步，轨道没有直接修改共享文件。
- Word：实现 `069d6d12`，会话替换修订 `ebbb47b6`；共享修订后的轨道功能验证源 `c5a8d7dd`，57/57 通过。
- Workbook：实现 `b044d42a`，共享修订后的轨道验证源 `16add1fe`，25/25 通过，包含在途字体加载结束后不再写入已释放工作台的回归。
- Presentation：实现验证源 `c263b5da`，32/32 通过，包含版本化 React 投影确认和已释放会话替换回归。
- QAT 紧凑图标修订 `440a13cc` 单独提交并同步到三轨；随后严格按 Word `a2cecde3` → Workbook `a1d84441` → Presentation `fd6e0e17` 合并，三个本轮临时 worktree 与轨道分支已清理。既有其他 worktree 未更改。

`@doffi/editor` 主入口只导出三格式零 React 核心编辑器。完整工作台、共享 React 控件、纯逻辑辅助函数和类型统一由 `@doffi/editor/react` 提供。删除原 `workbench-v3/` 36 个文件、`react-v3/` 2 个文件与 Playground 的旧 DOM 宿主控件；删除前先执行 tsc clean 并清除两个旧 dist 目录，独立 tarball 验收检查无残留。React peer 及其 optional 配置保持不变，SDK 没有引入 react-dom，锁文件和 scripts 未修改。

功能保留阶段 2／3 的命令与混合态、可逆预览、属性窗口／嵌套窗口、停靠窗格、Word Key Tips 与右键菜单、Workbook 串行输入／公式／建议审阅、Presentation 虚拟缩略图／备注／检查器／放映及输出前草稿提交。React props 增量更新保留画布，外部会话由宿主拥有，SSR 和真实 development React 19 StrictMode 双挂载均有自动化覆盖。Word 的重复浮动批注按钮通过最小 `WordV3ChromeOptions` 扩展隐藏，独立编辑器默认行为保留。

样式对照冻结 V1 `a0573aac`：三格式 1440px 实测标题栏／选项卡／功能区／状态栏为 **40／32／74／25px**；Ribbon 没有 fieldset，快速访问保留精确 ARIA 名称并隐藏文字；嵌套字体工具同样采用紧凑图标。Word 样式卡片宽度和样本文字边界有自动化断言，390px 页面滚动宽度为 **390px**，`data-compact="true"`。截图和实测数据保存在 `.cache/v3-react-workbench/screenshots/`，首轮视觉检查保留在 `initial-visual/`。

### 开发期失败与修正

完整原始 stdout/stderr、退出码和 real/user/sys 在 `.cache/v3-react-workbench/development-results.json`、三轨 `results.json`、对应日志与 SHA256SUMS 中。没有把开发期失败改记为首轮全绿：

- Wave 0 首次构建因未使用类型导入退出 2；共享修订曾有一次 JSX 编辑语法错误，修正后构建通过。动态页签“全部禁用后重新启用”、外部组合框值投影、列表滚动与关闭重开焦点均补齐回归。
- Vitest 的 NODE_ENV=test 使 Vite 8 默认生成 jsxDEV，而 harness 使用 production React；通过显式 production JSX 转换修复。X/P 首轮因此失败的所有用例、原始日志和退出码保留。
- 三轨开发期的 React 提交时序、表单事件、选择恢复、在途队列、备注与格式窗口投影问题均保留原失败；没有调整底层性能、阈值、负载或断言。
- Wave 2 首次 built 类型检查因测试元组索引退出 2，修正为精确元组。新增字体／Quote 检查补上了合法格式选区，Workbook 命令清单按其实际 `format-cells` 入口核对。
- 集成发现共享分组把属性启动器排在菜单后，首个 font-dialog／paragraph-dialog 控件会误开菜单；恢复启动器原有 DOM 顺序，补入 Word SDK 回归。一次窄测仍消费未重建的 Playground dist，其失败也保留；重建后公共三文件 19/19 通过。
- 最终视觉复查补齐嵌套字体菜单文字隐藏；格式刷十字光标需在正文自身 ShadowRoot 内注入 Word 样式，修复前 computed cursor 为 auto，修复后及 Esc 恢复均有窄回归，原失败保留在 `track-word-integration/`。
- 服务重启中断了 `development-wave2-build-1` 的退出码捕获；日志保留 real 68.22／user 96.73／sys 3.25，原退出码记为未知，没有从输出推断为 0。后续独立构建／类型检查通过，最终源码仍按下表重新做干净构建。

### 最终源码严格串行验收

<!-- react-workbench-acceptance:start -->

最终实现／测试源码为 **`6d9ddfadfd30cb81cff57ab228e70f2bbc5544c4`**（主体集成 `28d8b7d3`，随后仅修正 Word 样式文件末尾空行）。首次整分支 diff 检查在 `28d8b7d3` 因该空行退出 **2**，原日志保留在 `final-attempt1-01-diff-check.log`；没有覆盖或改记。以下为修正后的最终源码顺序账本。

环境：`Linux-6.17.0-22-generic-x86_64-with-glibc2.42`，`Intel(R) Core(TM) i3-10100 CPU @ 3.60GHz`，Node `v24.13.0`，pnpm `10.28.2`，Chromium `156.0.8078.4`。所有列出的测试／基准命令严格串行，以 `/usr/bin/time -p` 捕获完整 stdout/stderr、real/user/sys 和原始退出码。

| 顺序 | 实际命令 | real / user / sys 秒 | 原始退出码 | 结果与边界 |
| --- | --- | ---: | ---: | --- |
| 01-diff-check | `git diff --check main...HEAD` | 0.02 / 0.02 / 0.00 | 0 | 通过 |
| 02-scripts | `test "$(ls -1 scripts \| wc -l)" -eq 16 && test -z "$(git diff main -- scripts)"` | 0.00 / 0.00 / 0.00 | 0 | 16 个，main 零差异 |
| 03-build | `pnpm exec tsc --build --clean && pnpm run build` | 72.89 / 105.85 / 4.34 | 0 | 干净构建及 Playground 打包通过 |
| 04-boundaries | `pnpm run check:boundaries` | 2.15 / 3.36 / 0.18 | 0 | 通过 |
| 05-compat | `pnpm run check:compat` | 4.05 / 5.66 / 0.25 | 0 | ES2019／Chrome109／Firefox115 ESR／LAN 静态门禁通过 |
| 06-typecheck | `pnpm run typecheck:built` | 36.85 / 56.81 / 2.27 | 0 | 通过 |
| 07-full-suite | `pnpm exec vitest run --maxWorkers=1` | 552.57 / 590.23 / 66.10 | 1 | 150/151 文件、1688/1689 用例通过；唯一失败 412.10000002384186ms / <400ms，见下文 |
| 08-package-consumption | `pnpm exec vitest run --maxWorkers=1 tests/package-consumption.test.ts` | 33.07 / 43.81 / 3.16 | 0 | 4/4；零 React 主入口、React19、Node、声明与退役文件检查 |
| 09-playground-output | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-output.test.ts` | 1.87 / 2.00 / 0.36 | 0 | 3/3；原生输出与重开 |
| 10-workbench-1 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 43.62 / 25.70 / 6.20 | 0 | 8/8；连续三轮中的第 1 轮 |
| 10-workbench-2 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 42.56 / 24.71 / 6.00 | 0 | 8/8；连续三轮中的第 2 轮 |
| 10-workbench-3 | `pnpm exec vitest run --maxWorkers=1 tests/playground-v3-workbench.test.ts` | 41.75 / 25.03 / 5.92 | 0 | 8/8；连续三轮中的第 3 轮 |
| 11-foundation-1 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 6.10 / 6.74 / 1.03 | 0 | 7/7；连续三轮中的第 1 轮 |
| 11-foundation-2 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 7.67 / 6.99 / 1.07 | 0 | 7/7；连续三轮中的第 2 轮 |
| 11-foundation-3 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/workbench-v3-foundation.test.ts` | 6.19 / 6.58 / 1.07 | 0 | 7/7；连续三轮中的第 3 轮 |
| 12-presentation-1 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 12.61 / 5.57 / 0.96 | 0 | 24/24；连续三轮中的第 1 轮 |
| 12-presentation-2 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 12.69 / 5.39 / 0.93 | 0 | 24/24；连续三轮中的第 2 轮 |
| 12-presentation-3 | `pnpm exec vitest run --maxWorkers=1 packages/editor/tests/presentation-v3-sdk-workbench.test.ts` | 12.54 / 5.47 / 0.91 | 0 | 24/24；连续三轮中的第 3 轮 |
| 13-node-render | `(cd packages/node && pnpm exec vitest run tests/render-service.test.ts)` | 6.50 / 4.25 / 0.79 | 0 | 1/1 |
| 14-lan-smoke | `node scripts/v3-wave-b-smoke.mjs` | 8.46 / 7.19 / 1.37 | 0 | passed=true；三格式 sameCanvas；2 classic Worker；打印1页；errors=[] |
| 15-core-crdt | `pnpm exec vitest run --maxWorkers=1 --silent=false packages/core/tests/kernel-crdt-fuzz.test.ts` | 3.38 / 4.20 / 0.29 | 0 | 单次7/7；日志 243.38ms / <250ms |
| 16-benchmark-word | `env DOFFI_STRESS_DOCX=/home/danny/stress-600p.docx node scripts/phase2-4-word-acceptance.mjs` | 299.67 / 60.56 / 5.69 | 1 | 单次；realOriginalMeasured=true；保留 i3 耗时失败 |
| 17-benchmark-workbook | `node scripts/phase3-2-workbook-ui-benchmark.mjs` | 12.87 / 11.95 / 3.19 | 0 | 单次通过；peakDom15；paint最大13ms |
| 18-benchmark-presentation | `node scripts/phase4-2-presentation-ui-benchmark.mjs` | 7.64 / 5.06 / 0.56 | 未知 | 单次报告 passed=true；原退出码未知（捕获会话143），未重跑 |
| 19-benchmark-node | `node scripts/phase5-1-node-benchmark.mjs` | 13.93 / 17.34 / 0.80 | 1 | 单次；Workbook大纲10.900523ms / <10ms；pipelines=[] |

**全仓验收没有全绿。** `packages/render/tests/word-v3-browser.test.ts:127` 的未改动 520 行表格用例在首个耗时断言测得 **412.10000002384186ms / 原 <400ms**，全仓原退出码为 **1**；该用例后续断言因首个时间断言失败没有执行，不能声称它们已通过。没有修改阈值、负载或断言，没有调优底层或重跑求绿；依照既定 i3 性能口径，保留失败后继续其余验收。全部其余已执行用例通过。

独立 CRDT 按要求只运行一次，7/7 通过：五副本 10,024 操作日志 1947.59ms，10,100 次顺序／中间编辑 48.83ms，5,000 次中间编辑加 200 marks 为 243.38ms，擦除 51,200 字节后快照 51,763 → 830 字节。

**Presentation 原始退出码未捕获，不能记为 0。** 执行会话在完整 JSON 和 `/usr/bin/time -p` 输出生成后以 **143** 中断，Python 捕获账本没有收到该子命令的原始退出码；原日志、fresh JSON、7.64／5.06／0.56 秒和捕获中断记录均保留。JSON `passed: true`、`error: null`、`pageErrors: []` 是报告内容，不替代未知退出码。没有重新执行该基准。后续尚未运行的 Node 基准单独继续一次，源码未改变。

### 四项基准及 fresh 报告

运行 Word 基准前一次性备份四项旧报告为 `previous-benchmark-*.json`，保留各自 SHA-256 和原 mtime；四项本次报告 mtime 均晚于其命令启动时间，逐字节复制为 `fresh-benchmark-*.json`。`official-single-runs.json` 记录独立 CRDT 和四项基准各一次；没有以重复运行取得绿色结果。

| fresh 报告 | SHA-256 | JSON passed |
| --- | --- | --- |
| `fresh-benchmark-word.json` | `7740e80a7f33f3d41ccdefa4b7657130b6e4b058f0ed602524627c260c619b24` | `false` |
| `fresh-benchmark-workbook.json` | `210e958c9e7479e5bdf1acf56cf88d49a250a71d5c9a14b9caa99920467f43ce` | `true` |
| `fresh-benchmark-presentation.json` | `aac6d54c7f5ed588b770564fb6f8851989f38abeb2d4f6586217618b8d7d8005` | `true` |
| `fresh-benchmark-node.json` | `66f725389efc506ef790e9a7a82eba5e3a833741a92dc9201989b18bd1346a9c` | `false` |

- **Word**：`realOriginalMeasured: true`，`stagedCore: false`。测量 synthetic-complex-1760-pages、外部原稿以及脚本既有的内存 TOC 变体；原稿未修改、未复制入库。三个样本的已报告非时延功能布尔量均满足，`errors: []`、原修订记录清至 0、完整阅读 DOM 峰值分别为 6398／1901／7255（原 <8000）。保留所有时延超限：合成样本 TOC 2294.7999999523163ms、样式102.19999992847443ms、合并71.20000004768372ms；原稿样式212.5ms、合并103ms、修订1588.3999999761581ms、输入最大104.70000004768372ms、审阅最大65.60000002384186ms；内存变体 TOC2387.0999999046326ms、样式224.19999992847443ms、合并157.19999992847443ms、修订1745.7000000476837ms。完整原始样本与原阈值均在 fresh JSON。
- **Workbook**：单次 `passed: true`，500,000 行／10,000,000 实际格／5,000 公式；cold 308.7000000476837ms、edit 15.800000071525574ms、mode 0.5ms，120 次 paint 最大 13ms（原 <16ms），frame p95 16.700000000000728ms，peakDom 15（原 <100），零单元格 DOM 约束通过，`errors: []`、`pageErrors: []`、摘要0。
- **Presentation**：报告 `passed: true`，原始退出码未知，保留捕获143边界。200页，cold 174.69999992847443ms、冷跳第150页 13.5ms、切页最大 14.899999976158142ms、frame p95 16.700000000000728ms；峰值 42211674B，最多64缓存缩略图／12挂载缩略图／1个舞台；释放后 DOM、缩略图和媒体字节均为0，`pageErrors: []`。
- **Node**：三大纲已测，document 8.19938500000012ms、presentation 5.587195000000065ms、workbook **10.900523000000248ms / 原 <10ms**；三者 `readChunk: 0`、`assetDigest: 0`。最后一项时间断言提前停止，所以 **`pipelines: []`，三格式性能流水线均未测**，不能用独立 Node 功能测试代替该性能覆盖。

本轮 **15 个实际采样的热路径摘要计数均为 0**；另有2个阈值常量0单独登记，不计入实际采样。完整 JSON 路径见 `final-constraints.json`。没有放宽任何 scripts 中的阈值、负载、断言或删减工作量。

### 约束与证据归档

scripts 仍为 **16 个**，逐文件 SHA-256 与 main `9d90b0e1d1d5535070b58eb18039de71d4dc286f` 相同；`git diff main -- scripts`、锁文件与 editor package.json 差异均为空，React peer `>=18.2.0 <20` 且 optional=true，没有 react-dom runtime／peer 依赖。源码和新 tarball 中两个退役目录均不存在，旧 DOM 宿主文件已删除。`fonts/local/` 没有跟踪文件，未自动下载字体。

外部 `/home/danny/stress-600p.docx` 首尾 SHA-256 均为 **`74c6f8467971c7c6ab192ca89b089ad8eab1344fe8a519d377820334628de6df`**，大小 84899B，Git 未跟踪该原稿；没有设置 `DOFFI_UPDATE_ACCEPTANCE=1`。

本地证据目录为 `.cache/v3-react-workbench/`：完整 `results.json`、`environment.json`、`final-constraints.json`、`SHA256SUMS`；原始失败账本 `final-attempt1-results.json`、`development-results.json`、三轨账本及 `track-word-integration/`；捕获中断单列 `capture-interruption.json`，全仓时间失败单列 `full-suite-timing-exception.json`。日志不截断，旧报告、首次失败和原退出码均保留。

本轮未增加原生 Office／WPS、真实 OS IME、精确 Chrome109／Firefox115 ESR 实机或当前源码 Apple M5 性能证据。没有开启阶段4、推送、发布或合并 main。当前分支保留供用户审阅与 M5 复测。

<!-- react-workbench-acceptance:end -->

**当前源码 Apple M5 性能验收：待复测**。

## 审查修复与 V1 界面恢复（2026-12-11）

用户在当前 `feat/v3-react-workbench-v1-style` 分支授权修复全部十项审查问题、提交并推送；追加要求启动两个服务，用内置浏览器与冻结 V1 `a0573aacf72074ed021a24d457335e855fabadb9` 按相同字体、文档和窗口尺寸对照，实现界面与样式 1:1 还原。随后明确允许阶段 4～8 的功能区界面提前交付，未实现的底层功能必须灰色不可点击。不得据此宣称阶段 4～8 功能完成，不恢复旧 Session、旧文档源或全量单元格 DOM。

| 顺序 | 工作 | 状态及完成条件 |
| --- | --- | --- |
| 1 | 审查修复 | 已完成：按钮宽度、菜单／窗口样式隔离、可辨识图标、Word props 同步、窄屏样式组、格式图标、样式去重、代码格式、组合框缓存和窗口挂载生命周期；补交互／几何回归 |
| 2 | 共享 V1 样式 | 已完成：标题栏、快速访问、模式／文件操作、菜单、字体／属性窗口、功能区、状态栏；比对并修正位置、字号、间距和图标 |
| 3 | Word 阶段 4／7／8 界面 | 已完成界面：绘图、设计、布局、邮件及插入／引用／审阅／视图的 V1 分组和控件，补表格设计和布局外观。未迁移命令置灰；已有日常编辑继续走当前命令边界 |
| 4 | Workbook 阶段 5／8 界面 | 已完成界面：插入、绘图、页面布局、公式、数据、审阅、视图、自动化的 V1 分组与画廊；名称、表、规则、对象、批注、打印设置等未迁移入口置灰；保留当前 Canvas 和真实操作 |
| 5 | Presentation 阶段 6／8 界面 | 已完成常规界面和紧凑上下文布局：设计、切换、动画、幻灯片放映、录制、审阅、视图及插入／绘图。主题／母版／高级外观等未迁移入口置灰；已有放映和编辑保持可用 |
| 6 | 两服务内置浏览器对照 | 已执行并修正：当前源码 `127.0.0.1:5178`，冻结 V1 `127.0.0.1:5179`；三格式开始页、Word 插入／设计／布局及字体窗口、Excel 数据页、菜单与 960／390px 窄屏；其余声明入口有遍历回归 |
| 7 | 验证与分支交付 | 验证通过：构建、边界、兼容、built 类型、交互回归、独立包消费、Playground 原生输出重开；原始失败保留，按用户要求提交推送本分支，具体提交及远端以 Git 记录为准。未合并 main 或发布 |

本轮新增灰色入口只表示界面已恢复。不存在真实命令的控件不得调用通用或名称相近的编辑 API，不增加 Undo、修改源或启动宿主操作；可切换的选项卡只展示其功能区。命令是否启用由当前格式的明确映射和真实可用状态决定，不能用 V1 的旧命令 ID 猜测转发。

当前源码 M5 性能验收继续标为待执行；本轮不通过修改阈值／负载／断言或重复基准刷绿关闭既有失败。历史日志和原始退出码保持原样；开发期新增失败与修正另行追加。

### 实施与验证记录

采用冻结 V1 的第一方彩色 SVG 和功能区声明数据；恢复 Word 9 个、Workbook 9 个、PPT 10 个常规页签。文件操作和宿主额外入口收纳到文件菜单，保留显式 setTab("file")。只有明确等价的当前命令参与执行；未知旧 ID 不会按名称近似转发。

Word 开始前五组宽度为 91／375／338／278／71px，布局三组为 346／250／259px；Workbook 开始组为 81／307／274／177／216／76／233／61px；PPT 开始前四组为 81／137／285.625／226px，绘图为 268px。尺寸来自同视口 V1 的实际 DOM 测量，有自动几何回归。字体窗口恢复宽色框、两列效果和灰色默认按钮；390px 字体字段重新排布。PPT 默认收起备注及检查器、缩略栏恢复 134px，并保留可展开的真实编辑入口。

字体名称、混合状态和命令可用性仍取自当前会话，不以假值替换。本轮界面比对不新增文档渲染、原生 Office／WPS 或所有交互状态的整页像素一致性认证；阶段 4～8 底层功能门禁继续开放。

原始命令、退出码、时间、截图与日志保存在本地 .cache/react-workbench-review-fixes/，没有覆盖既有证据：

| 检查 | 结果 |
| --- | --- |
| 完整构建 | 41-build：SDK 和 Playground 通过 |
| 边界／兼容／built 类型 | 36-boundaries、37-compat、38-typecheck 通过；兼容规则检查不等于精确旧浏览器实机认证 |
| 完整相关交互及集成 | 39-integration：10 文件、152/152 通过；含 React SSR／生命周期、受控模式／IME／队列、菜单／窗口／画廊、编辑／撤销、Playground 实际操作、三格式原生导出重开及独立包消费 |
| 窄屏宿主菜单补充 | 40-responsive-followup：11/11；新增 390px 宿主菜单入口回归，共 153 个不同用例通过 |
| 格式化核对 | format-audit.json：20 个既有 React 源文件仅格式化，22 个有明确界面／交互改动；另有 5 个内部 UI 源文件。无新增依赖或脚本 |
| 截图 | word-font-1440.jpg、word-font-390.jpg、窗口裁图 word-font-dialog.jpg；覆盖字体字段、色框和窄屏边界 |

开发期失败均保留：修正 Chromium 的 flow-start 序列化断言、字体目录重复求值、React 投影就绪屏障、自定义样式 ID 回退、菜单迁移后的定位及颜色内层元素断言、Key Tips、旧标题栏首按钮假设和灰色默认按钮定位。22-integration 原为 145/150，26-final-integration 为 149/150，32-integration 为 150/151；最终 39-integration 为 152/152。33-fullscreen-diagnostic 保留连续放映失败，其焦点在工作台根节点而不是备注框；34-fullscreen-focus 使用真实点击并确认焦点后通过，最终完整集成也通过。未删除输出／撤销／冲突断言或放宽性能门槛。

当前源码 M5 性能没有重跑，仍待执行；既有 i3／M5 历史证据、16 个脚本及阈值、负载、断言不变。分支按用户要求交付；未合并 main、发布 npm 或启动全量远端 CI。


### 整页视觉修复第一批（2026-12-11）

用户追加要求继续用内置浏览器与冻结 V1 做整页视觉对照；本批修复过程中再次明确“做完这部分先提交推送”。本批交付当前已对照部分，后续整页 1:1 验收继续开放，不以本批提交宣称所有文件、尺寸及交互状态已像素一致。

| 对照面 | 本批修复 | 验收范围 |
| --- | --- | --- |
| 首页 | 恢复 V1 的顶部、三格式预览插画、样例卡片、上传区和页脚；三条 v3 试用入口直接打开当前工作台；协作旧样例置灰 | 768px 内置浏览器整页；未实现的 ZIP 打开不伪装为已支持 |
| Word | 纸张滚动容器内保留 24px 留白，恢复背景、状态栏及默认编辑入口；共享 renderer 补齐段落默认 reset，去掉碎片坐标已包含的重复水平 margin | 同一 `01-text-numbering.docx`：首段距纸张左／上各 96px、一级／二级列表横坐标距纸张 144／168px、段间 8px；预览、编辑、打印共享回归，粗斜体保留 |
| Workbook | 公式栏恢复名称框／取消／确认／fx／公式顺序和 28px 高度；工作表命令移到右键菜单；状态栏恢复紧凑外观；Normal 字体的实际数字宽度与默认行高进入 Canvas 坐标投影 | 宿主字体度量只影响临时投影，不写样式、单元格、原生尺寸或 Undo；保留显式尺寸、隐藏行列和筛选；Worker 调用与源不变断言 |
| Presentation | 恢复纸张缩放、43px 底部留白、响应式缩略栏、状态栏及文件菜单中的模式切换；只读备注、文档批注和回复使用当前分块来源与共享文字投影 | 仍只挂载一个幻灯片；文档批注只补读具有批注计数的页；默认底层舞台 fit 路径不变，Office 文档平面是工作台选项；源和编辑事务不变 |

两个服务保持 `127.0.0.1:5178`（当前）与 `127.0.0.1:5179`（冻结 V1 `a0573aacf72074ed021a24d457335e855fabadb9`）。三份样例的 SHA-256 均确认与冻结 V1 相同。内置浏览器在相同 768×960 视口对照首页及三格式，逐轮检查正文、列表、网格、纸张、缩略栏、备注／批注与状态栏。最后一次连接超时没有作为最终截图成功记录；已完成对照及后续自动回归分别保留。

本地 `.cache/v1-full-page/` 按命令保存原始退出码、real/user/sys 时间与完整日志；不覆盖上一轮证据。开发失败包括缺失图标导入、类型字段修正、首次打印测试参数、字体替代诊断被覆盖、首页临时右键入口不稳定（已移除，使用可见的 Workbook v3 入口）、颜色条选区反馈回归（已恢复）及模式入口迁移后的测试路径。所有失败原样保留，最终检查结果以本目录账本为准。

当前源码性能门禁没有重跑；16 个脚本、阈值、负载、断言与既有 i3／M5 历史证据不变。阶段 4～8 尚未迁移的功能仍灰色禁用；没有合并 main、发布包或启动全量远端 CI。


本批最终检查：

| 检查 | 结果及证据 |
| --- | --- |
| 构建 | `14-build` 完整 SDK／Playground 通过；最终修正后的 `19-build` SDK 通过；`23-final-build` 最终 SDK／Playground 构建通过 |
| 边界／兼容／类型 | `17-boundaries`、`18-compat`、`21-typecheck` 均通过；精确旧浏览器实机及 M5 性能不在本批新增认证中 |
| 相关交互、输出与独立包 | `16-final-integration` 的 13 文件原始结果为 160/162；仅新增的 PPT 批注平面默认 CSS 和 Worker 非有限数错误消息用例需要修正，后续 `20-layout-recheck` 两者均通过；此前全部 160 个通过用例保留其结果 |
| 直接渲染及最终复查 | `20-layout-recheck` 为 81/82，覆盖 Word 完整排版、Office 排版、chunk DOM、打印限制、Workbook Canvas、PPT 日常及审查回归；唯一旧冻结窗格断言写死 20px 行高，已改为独立内核坐标给出的实际字体行高并保持隐藏、滚动和命中断言，`22-grid-recheck` 10/10 通过 |
| 新增固定字体用例 | 同一合成 DOCX 的预览／编辑／打印坐标、8px 段距、144／168px 列表位置及粗斜体；PPT 的 50% 640×360 纸张、12px 备注间距、单舞台、原生经典／现代批注及回复、真实滑块缩放均通过 |
| Worker 坐标 | 实际 Worker 验证临时字体度量不改变源样式或 Undo，非法数值在 RPC／方法边界拒绝，恢复原度量通过 |
| 约束 | `git diff --check` 通过；scripts 与锁文件差异为空；无新增依赖、专有字体、发布或 main 提交 |

截图 `.cache/v1-full-page/word-layout.jpg` 是自动回归的固定字体工作台画面；内置浏览器对照记录与自动回归证据区分保存。最终分支提交／远端以 Git 记录为准。后续继续整页 1:1 对照，包括更多文件、宽度及交互状态；本批没有关闭该门禁。

## Neon 审查确认项修复与 M5 复验（2026-12-11，基于 `a33e14a8`）

本轮授权覆盖确认缺陷、渲染性能隐患、自动回归、迁移清单和按原门槛的 Apple M5 验收；完成后提交推送当前 `feat/v3-react-workbench-v1-style`。不使用子代理，不合并 main、发布或推进阶段 4～8 的底层能力。整页／全状态 1:1 视觉门禁和历史失败继续保留。

| 修复面 | 最终行为及回归 |
| --- | --- |
| 文件打开／首页 | 三格式文件 input 常驻宿主，标题栏及会关闭的文件菜单都能真正载入文件；首页导航进入 header 布局，1440／1140／768／390px GitHub 可点击；错误只渲染一次并带 alert |
| Workbook 投影 | 原地调整 Fenwick 默认值和受影响尺寸，不克隆字符串池、样式表或整库，不逐行扫描 50 万行；保留实时显式尺寸、零宽列、隐藏／筛选／测量高度，覆盖 Undo／Redo、flush／重开及窄字体下合法 1785px 输入 |
| Workbook 绘制 | Canvas 字体选择复用 DOM 的既有字体规则和视图级 FontProbeCache，绘制与列宽度量不插 DOM、不强制布局；Normal 字体未变的格式更新和相同字体事件不重发度量 RPC；默认行高与独立 DOM 参考一致 |
| PPT 文档平面 | 先挂载再投影字体角色／颜色；每批最多新增 4 个批注页，通过“更多批注”继续；缓存已有投影，只重建变动页；共用 theme resolver，不为批注构造完整幻灯片场景或逐故事解析 CSS；每次切页只审计一次活跃页字体，普通输入不重复审计，外部格式更新与退出输入仍审计 |
| PPT 边界／响应式 | 超节点预算清空整张文档平面；文档高度由 ResizeObserver 提供；缩略图的位图、虚拟步距和 CSS 随 1100px 断点一起更新；装饰回调用索引表查找 |
| Ribbon／共享控件 | 仅挂载当前 Tab，命令通过同一工作台 Context 分发，控件不独立订阅同一目标；Combo getter 持续更新且不在 render 中 setState；Dialog 每次生命周期只 cleanup 一次；移除 3 个确认未使用的 CSS 类，保留实际使用的 v3-host-open |
| 菜单／Word | 工作表命令及格式菜单内按钮执行后关闭菜单；Word 默认选区限定正文；原生背景文本框补读当前测量单元依赖的 story，合成 DOCX 覆盖预览／编辑／打印；自动回归不再写固定仓库截图 |
| 追加发现 | 原生 XLSX 合并区域可超出非空单元格范围，导入范围现包含被覆盖的空白单元格；03-structure.xlsx 覆盖真正文件打开、编辑、原生导出及两次重开，保留其原生隐藏列 |

原始命令、退出码、real／user／sys 和开发期失败保存在 `.cache/neon-a33-review/`；不覆盖历史账本。最终验收结果在下文追加。

### 最终源码与验收记录

SDK、Playground 及回归测试源码为 **`ed0fac32`**。本轮新增 11 项回归，最终 **153 文件／1715 用例全部通过**，含独立 JS／React／Node 包消费、原生输出重开、Node 渲染服务、事务与 Undo／Redo、实际浏览器输入和资源释放。文档及 LAN Smoke 选择器的后续提交不改变该 SDK／Playground 源码。批注换序现释放离开当前批次的缓存；回归先记录 16 项未释放的失败，再验证固定为当前 8 项。

实测环境为 **Apple M5、Darwin 27.2.0 arm64、Node v24.16.0、pnpm 10.28.2、Chromium 158.0.8127.108**。命令均串行执行；`environment.json`、`commands.json`、`reports/`、`benchmark-results-final.json`、`final-constraints.json` 和源码快照位于 `.cache/neon-a33-review/`。

| 验收 | 日志 | real / user / sys 秒 | 退出码／结果 |
| --- | --- | --- | --- |
| 完整 SDK／Playground 构建 | `39-cache-build` | 6.84 / 11.57 / 1.02 | 0 |
| Playground／工具类型 | `40-cache-types` | 9.63 / 17.08 / 0.73 | 0 |
| 合成 DOCX／PPT 文档平面、换序与预算 | `41-cache-regressions` | 3.37 / 4.84 / 1.61 | 0，3／3 |
| 全仓功能验收 | `42-cache-suite` | 267.50 / 369.49 / 92.90 | 0，153 文件／1715 用例 |
| 架构边界 | `43-cache-boundaries` | 0.77 / 1.21 / 0.06 | 0 |
| 兼容规则 | `44-cache-compat` | 1.36 / 1.98 / 0.08 | 0 |
| Core CRDT fuzz | `33-core-fuzz`，最终全仓亦覆盖 | 1.13 / 1.48 / 0.08 | 0，7／7；该 Core 源码此后未变 |
| 官方 Word 基准 | `45-word-final` | 11.74 / 14.83 / 1.37 | 0，`passed: true` |
| 官方 Workbook 基准 | `46-workbook-final` | 8.20 / 6.56 / 1.97 | 0，`passed: true` |
| 官方 Presentation 基准 | `47-presentation-final` | 4.50 / 3.63 / 0.90 | 0，`passed: true` |
| 官方 Node 基准 | `48-node-final` | 7.23 / 9.06 / 1.77 | 0，`passed: true` |
| LAN HTTP Smoke | `52-lan-final` | 4.27 / 5.44 / 1.54 | 0，三格式真实读写、同画布、2 个 classic Workbook Worker、Word 打印 1 页、`errors: []` |

四项最终基准均保存了新生成的 JSON（`reports/45-word-final.json` 至 `48-node-final.json`），关键指标如下；精确浮点值及全部断言仍保留在原报告中。

| 基准 | 最终实测与原门槛 |
| --- | --- |
| Word | `synthetic-complex-1760-pages`，实际 1804 页，662 个 TOC 项、220 条修订；冷开 164.5ms（<1500）、TOC 510.4ms（<1000）、样式 14.6ms／合并 13.2ms（均 <50）、修订 14.8ms（<300）；模式最大 0.9ms、输入最大 8ms（均 <50）、审阅最大 9.2ms（<30）；完整文档 DOM 峰值 6398（<8000） |
| Workbook | 500,000 行／10,000,000 实际格／5,000 公式；冷开 110.9ms（<2000）、编辑 3.1ms／模式 0.2ms（均 <50）；120 次绘制 p95 3.7ms、最大 4.2ms（每次 <16）；帧间隔 p95 16.8ms、掉帧 0、DOM 峰值 15 |
| Presentation | 200 页及原 4K／音视频／图表负载；冷开 90.4ms（<1000）、冷跳第 150 页 3.5ms（<30）、切页最大 2.7ms（<30）、帧间隔 p95 16.8ms（<25）；42,211,674 字节峰值、64 缩略图缓存、12 缩略图 DOM、单页挂载，释放计数全为 0 |
| Node | document／presentation／workbook 大纲分别 1.893／1.958／4.423ms（均 <10），`readChunk` 与 `assetDigest` 全为 0；DOCX／XLSX／PPTX 三条原生编辑导出＋PDF 流水线均完整执行，分别 688.2／647.5／817.2ms，生命周期完整关闭 |

Core fuzz 的 5 副本／10,024 ops 为 543.44ms（<2000）；10,100 顺序／中间编辑为 11.92ms；5,000 中间编辑＋200 marks 为 58.80ms（<250）。四项报告的 **9 个实际已测热路径摘要计数均为 0**；未新增业务摘要调用。16 个脚本的数量保持不变，四项官方性能基准脚本、阈值、负载和断言与 `a33e14a8` 字节一致；LAN Smoke 仅更新到当前可见入口、菜单角色、就绪条件和“视图→备注”，保留原有文件、画布、DOM、Worker 和打印断言。未设置 `DOFFI_UPDATE_ACCEPTANCE=1`。

### 开发失败、复验原因与覆盖边界

首次构建／类型错误、测试夹具缺少行维度、Worker Proxy 计数方式、合并范围漏掉空白列、背景文本框 story 缺失、字体审计基线与外部格式更新修正均保留在 `01`～`23` 日志。全仓首次 `21-full-suite` 为 1712／1715：两处测试写死 20px 行高，已改为精确恢复实际初始值和精确拖动增量，并用独立 DOM 参考验证字体行高；另一处 fit 舞台字体角色投影已恢复原始家族。没有放宽性能断言。

`28-final-suite` 保留 1714／1715 及既有无头 Chromium F5 超时；测试补齐退出放映的就绪屏障、真实文字点击和焦点断言后，`29-fullscreen-focus` 为 25／25，`32-source-suite` 与最终 `42-cache-suite` 都为 1715／1715。`33`～`37` 首轮 M5 全绿也保留；之后 `38-review-cache-bound` 证明换序后缓存 16 项未释放，修正后仅保留当前 8 项，因此 `39`～`48` 对新源码重新验收，不用旧结果代替新源码。

原 LAN Smoke 的 `49`～`51` 选择器／菜单角色／备注页签失败完整保留；`52` 在真实私网 HTTP、`isSecureContext: false` 下通过。Smoke 的维护没有修改四项性能基准。

上一轮未定位外部原始 `stress-600p.docx`，因此该次报告为 **`realOriginalMeasured: false`**；不应据此认定文件在本机不存在。后续已在 `~/.gemini` 找到原稿并补测，见下一节。没有复制外部原稿或提交／分发 `fonts/local/`。历史原始文件、i3 失败和较早 M5 记录继续保留。此验收不替代整页／全状态 1:1 视觉门禁、真实 OS IME、精确旧浏览器、原生 Office／WPS 或阶段 4～8 后续能力；未合并 main、发布包或启动全量远端 CI。

## Neon 轻量冗余与当前页批注窗口修复（2026-12-11，基于 `03f08b95`）

本轮按用户授权收口复审的第 1～3 项：Ribbon 命令共享、Workbook 字体／列宽度量、PPT 当前页批注首屏。CSS 重复选择器不改；不使用子代理，不增加运行时哈希校验，不改变原性能阈值、负载或断言，不合并 main、发布或推进阶段 4～8 后端。整页／全状态 1:1 视觉门禁继续开放。

| 修复面 | 行为及自动回归 |
| --- | --- |
| Ribbon | 命中共享 Context 的工具不再初始化独立命令快照；Provider 按 target／commands 稳定引用。覆盖 12 个工具挂载和切 Tab 仅一次快照读取、单一订阅及释放；文件菜单／Alt 状态不通知稳定的 Context 消费者，真正命令与 target 更新仍传播。该优化减少 Context 通知，不宣称阻止所有正常父子渲染 |
| Workbook 字体 | 字体家族解析缓存与字号解耦，字体失效仍清缓存；原生列宽字体与默认单元格字体先选其一，再测一次 0～9。覆盖三个字号保留实际绘制字号且仅解析一次、清缓存后重解析，以及两条字体分支均只测 10 个数字并与独立 Canvas 参考吻合，行高度量一致 |
| Workbook 轴 | 数字最大宽度不变时跳过原生列维度枚举与列轴重投影，仍更新行高度量；覆盖只变行高、重复相同度量、随后改变数字宽度，并验证原生／显式／隐藏列宽。此短路同时适用于 SDK 直接调用和 Canvas 仅行高度量变化 |
| PPT 批注 | 当前批注页超出前四页时，占用现有首批窗口的最后一席；其余按文稿顺序，保持四页上限，不另加第五页。覆盖直接跳后部批注页、“更多批注”扩至八页、已缓存节点复用、当前页已在窗口内时去重、无批注当前页不占名额及离窗缓存释放；保留换序、字体投影和总节点预算回归 |

原始命令、退出码、real／user／sys、基准 JSON 与开发失败保存在 `.cache/neon-followup/`。修复前的 `02-red-browser` 确认 5 处断言失败：命令读取为 17／29 次、Context 消费者因局部状态额外通知、同一家族跨字号解析 4 次、仅行高度量仍枚举列维度、当前页批注被排除。`01` 的本机监听权限／新夹具维度失败及 `03` 的探针初始化、模拟视图引用修正也保留，不作为性能失败。修正测试夹具后，`04-fixture-regressions` 为 4 文件／25 用例通过。

### 本轮最终验收

本节所在提交的最终 SDK／Playground 和测试源码完成验收：新增 5 项测试，并扩展已有 Ribbon／批注回归；全仓 **153 文件／1720 用例全部通过**，包含独立 JS／React／Node 包消费、原生输出重开、Node 渲染、事务／Undo／Redo 和浏览器资源释放。`09` 的 1718 项通过仅证明追加 Word 修复之前的源码，不代替最终 `28` 的 1720 项。验收后仅补录文档，无 SDK／测试源码改动。

实测环境为 Apple M5、Darwin 27.2.0 arm64、Node v24.16.0、pnpm 10.28.2、Chromium 158.0.8127.108。四项官方基准依次独占执行；新报告保存在 `.cache/neon-followup/reports/29-word-m5-final.json` 至 `32-node-m5-final.json`，命令和原始退出码见 `commands.json`，完整精确值见 `final-results.json`。

| 最终验收 | 日志 | real / user / sys 秒 | 退出码／结果 |
| --- | --- | --- | --- |
| SDK／Playground 构建 | `26-cache-build` | 6.60 / 11.40 / 0.87 | 0 |
| Playground／工具类型 | `27-cache-types` | 9.97 / 17.31 / 0.73 | 0 |
| 全仓功能 | `28-final-suite` | 269.07 / 375.98 / 94.99 | 0，153／1720 |
| Word 官方基准 | `29-word-m5-final` | 75.92 / 87.66 / 6.81 | 0，三种来源全部通过，`realOriginalMeasured: true` |
| Workbook 官方基准 | `30-workbook-m5-final` | 8.36 / 6.76 / 1.98 | 0 |
| Presentation 官方基准 | `31-presentation-m5-final` | 4.58 / 3.60 / 0.88 | 0 |
| Node 官方基准 | `32-node-m5-final` | 7.41 / 9.13 / 1.78 | 0，三格式大纲及完整流水线全部执行 |
| Core CRDT fuzz | `33-core-fuzz-final` | 1.21 / 1.53 / 0.10 | 0，7／7 |
| LAN HTTP Smoke | `34-lan-smoke-final` | 4.19 / 5.94 / 1.55 | 0，三格式读写／同画布、2 个 classic Worker、Word 打印 1 页、`errors: []` |
| 架构边界 | `35-boundaries-final` | 0.84 / 1.18 / 0.07 | 0 |
| 兼容规则 | `36-compat-final` | 1.33 / 1.92 / 0.08 | 0 |

| 最终基准来源 | 关键实测（原阈值不变） |
| --- | --- |
| Word 合成 1760 页 | 实际 1804 页，冷开 182.5ms（<1500）、TOC 513.5ms（<1000）、样式 15.4ms／合并 12.6ms（均 <50）、修订 15.2ms（<300）；输入最大 12.3ms（<50）、审阅最大 9.7ms（<30）、完整文档 DOM 峰值 6398（<8000） |
| 未修改 `stress-600p.docx` | 实际 542 页，冷开 119.3ms、无原生 TOC；样式 46.4ms（<50）、合并 26.5ms（<50）、修订 166.2ms（<300）；输入最大 21ms（<50）、审阅最大 15.4ms（<30），锚点、线程和 Undo／Redo 均通过 |
| 原稿的内存 TOC 变体 | 661 项目录，完整文档实际 558 页；TOC 306.2ms（<1000）、样式 34.2ms／合并 22.2ms（均 <50）、修订 150.4ms（<300）；审阅最大 14ms（<30）、完整文档 DOM 峰值 7531（<8000）；原文件未改 |
| Workbook | 500,000 行／10,000,000 实际格／5,000 公式；冷开 108.9ms（<2000）、编辑 3.8ms／模式 0.4ms（均 <50）；120 次绘制 p95 4.1ms、最大 4.6ms（每次 <16），帧间隔 p95 16.8ms、掉帧 0、DOM 峰值 15 |
| Presentation | 原 200 页／4K 图表／音视频负载；冷开 89.7ms（<1000）、冷跳第 150 页 3.7ms（<30），所有切页满足原 <30ms；帧间隔 p95 16.8ms（<25），42,211,674 字节峰值，64 缩略图缓存／12 缩略图 DOM／单页挂载，释放检查通过 |
| Node | document／presentation／workbook 大纲为 2.770／1.941／4.069ms（均 <10），readChunk／assetDigest 全为 0；DOCX／XLSX／PPTX 原生编辑导出和 PDF 完整流水线为 797.3／627.4／834.7ms，浏览器和上下文全部关闭 |

所有已测热路径摘要计数为 0，未新增业务哈希调用或 npm scripts；四项官方脚本及其性能断言与 `03f08b95` 字节一致，CSS 文件未改。未设置 `DOFFI_UPDATE_ACCEPTANCE=1`，未复制外部原稿或提交本地字体。保留全部初次失败；本轮原稿通过不改写之前 `realOriginalMeasured: false` 的历史报告，也不宣称整页／全状态 1:1 视觉、OS IME、精确旧浏览器或原生 Office／WPS 完整验收。未合并 main、发布包或启动全量远端 CI。

### 外部原稿补测与追加代码修复

用户补充原稿位置后，在 `/Users/danny/.gemini/antigravity/brain/4a4512f0-8dc4-43b2-be06-f095a3903f0e/scratch/stress-600p.docx` 定位文件；通过既有 `DOFFI_STRESS_DOCX` 参数直接读取原路径，没有复制进仓库或修改原稿。首次 `11-word-m5` 的合成文档通过报告单独保留；新增外部覆盖的 `13-word-original-m5` 退出 1：原稿样式操作 91.3ms（<50ms）、修订操作 589.9ms（<300ms），TOC 内存变体另有 `Invalid pinned block fragment page`。这是代码性能及功能问题，不能用合成来源通过代替原稿通过。

`14`／`15` 的方法诊断定位到 1540 条段落制表位定义的平方级旧条目查找、局部制表位变化引起的全局度量失效，以及刷新时给未挂载的逻辑选区端点创建 DOM pin。修复将 styles／numbering／tabs 的旧条目匹配改为一次建立 Map 后查找；制表位仅使所属脏段落失效，其他全局元数据／主题更新仍全局失效；刷新仅为实际挂载的输入边界创建对应页的 focus pin，保留冷选区与既有 IME／拖动保护。不增加哈希或异常吞掉逻辑。

追加回归先在 `16-word-red` 证明 200 条定义需 20,300 次键访问、局部 tab 更新触发全局清缓存和未挂载端点被 pin；修复后按线性工作量断言，合成 DOCX 的编辑／只读布局与独立新建预览一致，并覆盖逻辑选区端点仍保留、现有片段／IME／拖动 pin 契约。`17` 保留浏览器仍使用旧 Core dist 的局部失败；`18` 重建、`19` 定位检查和最终 `21-word-regressions`（3 文件／50 用例）通过，`20-final-types` 通过。四项官方基准的脚本、阈值、负载和断言均未修改。

`22-word-original-final` 原稿已通过（样式 34.8ms、修订 174.9ms），TOC 变体的完整文档亦通过（TOC 301.8ms、样式 30.6ms、修订 166.7ms），但该变体第一次采纳建议 127.8ms 超过 <30ms，整轮仍退出 1；未把它记为验收通过。`23` 使用基准既有诊断选项记录正常审阅 15.2／10.4／9.6／13.4ms，仅作为定位证据。随后进一步消除 Worker 重新投影产生相同定义值、新对象引用时的缓存重建：复用已有定义值比较，命中后更新缓存的记录引用；不重建未变定义及 CSS，不新增哈希。`24-definition-cache-red` 保留 200 条未变定义仍访问旧索引 400 次的失败，修复后为 0，并继续验证真正修改会失效、未变条目保留引用；`25` 的 41 项定义／日常编辑回归全部通过。最终门禁在这次源码变化后重新执行。


## 2026-12-12 macOS Microsoft Office 1:1 专题迁移

本次按用户追加授权，先迁移冻结 V1 在 macOS 集中比较产生的有效回归与对应能力。使用当前 Kernel、OpLog、分块源、渲染器和 React 工作台；逐旧断言与当前入口、开发失败和最终检查见 [专题记录](v3-office-parity-migration.md)及 [机器映射](../../tests/office-parity-v3/manifest.ts)。以下增量覆盖前表对应子集；整项和阶段 4～8 的其他流程仍开放。

| 关联清单 | 本轮承接的 macOS 专题子集 | 继续保留的范围 |
| --- | --- | --- |
| W03／W07～09／W22 | ruby／带圈字／首字下沉／字效、页面与节设置、页眉页脚故事输入、页面颜色／普通与艺术边框、符号／属性／日期和高级域 | 任意分节分栏／页码创建／水印、全部高级排版及域的产品流程；原生 macOS 当前源复验 |
| W11／W13／W14 | 表格属性／行例外／精确行高键盘、排序／拆表／分布／文本互转、选择窗格、绘图拖动缩放／层次／外观、独立文本框原位输入 | 任意复杂表格组合、跨 chunk 段落排序、完整裁剪／组合／端点绑定等未列专题 |
| W21／W23 | 五类书目、CITATION／BIBLIOGRAPHY／XE／INDEX／TA／TOA、模板／默认模板管理／封面元数据／部件／本地自动图文集／艺术字 | 外部模板服务、任意三维材质及未列高级引用流程 |
| W16／W24／W26／W27 | 有界通配符与特殊字符查找、批注导航／解决／删除、原生文字／格式修订录入、文本与授权 DOCX 正文比较、限制编辑及仅批注门控 | 完整文档合并、对象结构比较／结构修订录入矩阵、任意表单运行时与既有后续范围 |
| W29～31 | 真实连续草稿、专注／网格／大纲导航／拆分／阅读工具、25%～400% 与页面适配；表格／浮动／网格／字体／字符／目录的精确断言 | 完整全状态逐像素认证、全部大纲编排和跨环境功能／性能验收 |
| PPT／C06 | 小字号行框、原生起始页码／缓存身份、极小组合坐标与真实指针、重复格式原负载、字体迟到与诊断 | PowerPoint 当前源实机重存／视觉复验、M5 原门槛和其他 PPT 高级编辑范围 |

实现完成后的统一本地检查与原生延期项以专题记录为准。LibreOffice 专项、历史原生证据和固定性能门槛保持原记录。用户随后追加授权将本批迁移提交并推送到 `feat/v3-react-workbench-v1-style`；实现提交基于 `f118c561`，不合并 main 或发布包。

最终本地结果：构建／边界／兼容性／完整类型及 LAN HTTP Smoke 通过；31 个专题及架构入口共 223 项全部通过。全仓 184 文件、1943／1944 通过，唯一失败为原 520 行表格测量 513ms／<400ms 的 i3 VM 时限，保留原始退出 1，不调整门槛或单独重跑求绿。Core CRDT fuzz 7／7、独立 JS／React 19／Node 消费与原生输出／重开通过；全仓 Word synthetic wrapper 的两个 digest 计数均为 0。首轮 173 文件／1915 项的 9 项失败、633.6ms／<400ms 和 36.39999997615814ms／<30ms 等首错仍在专题记录与 `.cache/macos-parity/`。当前源码 macOS Microsoft Office 实机及四项官方 M5 性能验收待统一复验；不据本批宣称完整全状态逐像素认证或阶段 4～8 整体完成。

## 2026-12-12 · Mac 版 Microsoft Office 扩展复核

基于 `fa4aa385` 在当前分支补齐 Word 分页、连续视图、只读导航与统计、段落／字体、组合及上下文，Excel 重存元数据、合并删除、数字格式、弹窗／公式栏和缩放，PowerPoint 隐藏页与放映，以及三格式工作台和 41 个公开文件的原生导出重开。V1 与当前断言的 120 条映射、各次失败、支持边界和 Mac 实机步骤见[专题核对表](v3-office-parity-checklist.md)。

Ubuntu 合计核对 41 个相关测试文件，435 项通过。全仓复跑为 187 文件、2,008／2,009 通过，唯一失败是 520 行表格 465.59999990463257ms，原门槛低于 400ms。其后补齐两条独立工作台场景并修复色板 Esc，相关 6 文件 83 项、构建、完整类型、边界、兼容性与 LAN HTTP Smoke 均通过。保留首次 502.39999997615814ms 以及此前全部记录。本轮无原生 macOS 或 M5 验收。

## 2026-12-12 · Word 绘图与 PowerPoint 放映的六项差异

在 `60aa901a` 上继续复核冻结 V1，恢复空白形状首次文字编辑、形状格式选项卡的编辑文字入口、跨段落复制以及相对尺寸的组合和解组。复制与组合分别保留各自的段落约束。PowerPoint 放映时保留带 Meta、Ctrl、Alt 的导航按键给宿主，按实际放映顺序显示当前序号、总数及名称。参见[六项逐条核对](v3-office-parity-checklist.md#追加核对的六项功能)。

本轮只补已复现的功能差异。该批次留出的 Excel 缩放后 Ctrl+Enter 选区和数字格式撤销后的完整状态已在下一批补齐。原生 macOS Microsoft Office、逐像素对照及 M5 验收仍待执行，保留上述 i3 计时失败记录。

## 2026-12-12 · 从 `1644dae2` 复核 macOS Microsoft Office 断言

已逐项核对 [126 条映射、V1 原始行与实际断言](v3-office-parity-checklist.md#逐项追溯)。Excel 两处缺口都已补齐，修复了撤销样式后普通日志和压缩快照无法重开或导出、协作者仍使用新样式时本地撤销可能留下无效引用的问题。Word 补齐只读和编辑切换、富文本批注与持久 ID，修复固定宽度居中对象的组合位置。PowerPoint 修复放映按钮低对比度和上下布局。

[本机视觉对照和验证记录](v3-office-parity-checklist.md#视觉对照)包含两种视口的 49 组样例。连续视图、工作表空白网格、审阅区、图表等仍有可见差异。未改变原性能门槛，当前源码的原生 macOS Office 和 M5 性能验收仍待执行。

最终构建、边界、兼容性、类型与 LAN HTTP 通过。清单的 36 个目标文件 434 项全部通过。全仓 187 文件、2,025／2,026 通过，无跳过，仅 Word 520 行表格 437.6999999284744ms 超过原 400ms 门槛。另采集同场景七项功能条件均满足，仍保留计时失败。首次全仓中断、后续冷加载检查失败与修复证据见[本机回归记录](v3-office-parity-checklist.md#本机回归记录)。

## 2026-12-12 · `c66fc581` 审查修复

[macOS Microsoft Office 核对表](v3-office-parity-checklist.md)在原 126 条上追加 20 条可追溯记录，逐项列出数据完整性、渲染、输入、输出和开销检查。保留 V3 Kernel 与分块存储、现有渲染器、React 工作台和 C09 协作边界。V1 只用于对照样例与行为。没有引入旧 Session、请求／提案模型或新的热路径摘要。没有调整 i3 的计时门槛。原生 Word、Excel、PowerPoint 及本版 Apple M5 性能仍由 Mac 复验。

[本机验证](v3-office-parity-checklist.md#本轮本机验证)记录了 146 条映射、38 个目标文件 460／460 项通过的结果。全仓串行 2,058／2,059 通过，随后专项 82／82、XLSX 往返 27／27 通过。保留 Word 520 行表格 511.6ms 超过 400ms 门槛的失败及其后七项功能的独立验证。14 组截图包含 Excel 放大后像素差异增加的结果。

## 2026-12-12 · 阶段 4 前 M5 与原生 Office 复核

从 `798acae8` 开始，在 `feat/v3-pre-stage4-mac-acceptance` 上验收，交付分支为 `feat/v3-pre-stage4-office-fixes`。完整数据、覆盖范围和保留的失败见[实机验收](v3-pre-stage4-mac-acceptance.md)。本轮修复 Word 目录重排、单行跨栏和样式预览，PPT 讲义母版兼容打开、缩略图遮挡、默认字体诊断、备注页几何、母版主题输出和现代批注重存。三格式公开样例及历史合成源 68/68 严格往返。已用本机 Word、Excel、PowerPoint 和内置浏览器进行抽样验证，未用 WPS。

全仓在本轮通过 190 文件 2101 项，之后的带备注拖动另有实际鼠标回归和 127 项定向测试。Word 缓存预算调整后重新构建、检查边界、兼容与类型并运行 Word 原基准。520 行表格 233.1 ms，后续七项断言通过。Workbook、Presentation、Node 原基准通过，Core CRDT 7/7，LAN HTTP 通过。Word 目录变体降至 708.8 ms，最后一次原件样式 64.8 ms 超过 50 ms 门槛。保留全部原始失败和阶段覆盖界限。Word 混排分页、合并行高、Excel 现代线程、系统输入法和完整视觉对照仍有缺口，未进入阶段 4。

## 2026-12-12 · 阶段 4～8 集成分支 Wave 0

基于 `main@96f1593e` 在 `feat/v3-stage4-8-integration` 串行实施共享协作基础、增量注册、作用域补丁、语义切片、C09 宿主入口和 Ribbon 解耦。[Wave 0 验收记录](v3-stage4-8-wave0.md)列出八项独立门禁、完整实测值和开发期失败。工程检查、CRDT fuzz 7/7、定向 141/141、全仓 193 文件 2,124/2,124 和 LAN HTTP 冒烟均通过。Apple M5 四项原版基准独占串行通过，Word 原件实测，15 项热路径摘要计数均为 0。目录变体峰值 DOM 7,968，PPT 丢帧 1 次。Wave 1 等待用户确认。
