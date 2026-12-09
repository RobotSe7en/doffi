# V1 → v3 用户功能迁移清单

核对日期：2026-12-09。冻结对照：清理前主线 `a0573aacf72074ed021a24d457335e855fabadb9`；阶段 0／1 起点 `f0fb57bd`（#46），历史分支 `feat/v3-migration-excel-preview`；阶段 2 基于 main `b13f8bd9`，实施分支 `feat/v3-migration-workbench`。当前源的实现与验证见文末阶段 2 记录。以当前 v3 为唯一实现主线，历史版本仅用于核对真实行为与迁移有效测试，不恢复旧 Session、单 HTML 持久化包或全量单元格 DOM。

本清单登记已有用户功能的迁移工作，不替换 R1／R2／R3 编号、放宽既有性能门槛或重写历史验收。旧 [Office 覆盖表](office-feature-coverage.md)及[功能缺口](office-feature-gaps.md)记录的是 V1 阶段；其中的“已完成”和指向已删除代码的引用不能作为 v3 完成证明。

## 状态与关闭条件

- **已有**：当前代码存在对应实现和入口；仅限列出的范围，原有验收见 [v3 工作台记录](v3-workbench-acceptance.md)。不等于本轮重新完成原生 Office 或 OS IME 验收。
- **部分**：已有子集，须按“剩余工作”补齐；不能用一个通用 API 代替完整用户流程。
- **缺入口**：底层已有相关能力，但当前工作台没有对应控件或完整流程。
- **缺实现**：当前编辑/渲染链路未迁移。导入保留或导出重开不算预览、编辑完成。
- **待复验**：当前源保留了实现基础，但缺少足以证明 V1 行为等价的当前源测试。
- **本轮恢复**：实现与本轮定向测试一起记录在文末；不代表对象编辑或后续阶段已经完成。

每一项按 **来源保留 → 预览 → 事务/命令 → 工作台入口 → Undo/Redo → 原生导出重开 → 组合/性能证据**核对，分别登记，全部满足该项声明范围后才关闭。读取与预览不能产生文档修改或历史；字体、几何与图片加载失败要明确报告。所有缓存属于当前会话/视图，迟到结果不得进入新工作表。

阶段：0 清单；1 Excel 对象预览；2 SDK 公共工作台；3 三格式日常编辑；4 Word 页面/对象；5 Excel 完整流程；6 PPT 高级编辑；7 Word 引用/审阅/高级阅读；8 三格式整体验收。阶段 0／1 的历史记录保留；本轮交付阶段 2，阶段 3～8 继续开放，不以公共工作台交付提前关闭后续能力。

性能验收环境决定（2026-12-09）：用户明确当前 i3 运行在虚拟机中，性能不足，后续性能门槛由 MacBook Air M5 验证。保留既有阈值、负载、断言和本机测量记录；当前源的 M5 性能验收待执行。继续迁移及必要的功能、正确性验证，不再把当前 i3 虚拟机的时延超限作为继续实施的阻塞项。

## 公共界面与接入

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| C01 普通 JS / React 编辑器挂载 | 已有 | 保持宿主 Session 所有权、卸载释放、实例隔离；持续独立包消费检查 | 8 |
| C02 SDK 可复用完整工作台 | 阶段 2 完成 | 三格式 Plain JS 工作台、薄 React 包装、SSR、独立打包消费及 Playground 薄宿主已交付；当前源 M5 性能另列待复测 | 2 |
| C03 Office 选项卡和上下文选项卡 | 阶段 2 完成 | 真实可执行选项卡、只读折叠／回退与选区驱动上下文工具已交付；后续能力未放置占位选项卡 | 2 |
| C04 命令状态、混合格式和异步可用性 | 部分；阶段 2 已交付 | 已统一选区、只读、IME、在途命令和卸载门控，Word／PPT 当前格式混合态；阶段 3 继续补高级格式与完整命令等价，不用近似命令代替缺失能力 | 2、3 |
| C05 菜单、属性对话框和焦点恢复 | 部分；阶段 2 已交付 | 公共菜单、原生对话框及本阶段链接／表格／行列尺寸／重命名／图表数据窗口已交付，含键盘、校验、焦点与单步撤销；阶段 3 高级属性窗口仍开放 | 2、3 |
| C06 字体/字号与主题色菜单 | 部分 | 字体分组、可输入筛选、小数字号、缺字体提示、主题色和可逆悬停预览 | 3 |
| C07 右键菜单与快捷键 | 部分；阶段 2 已交付 | Word 正文／表格／行内图片右键、隔离的 1～2 字符 Alt Key Tips、已有真实命令快捷键已迁回；阶段 7 高级阅读／引用范围仍开放，不宣称完整 PPT／Excel 右键 | 2、7 |
| C08 文件/打印入口与宿主回调 | 部分；阶段 2 已交付 | 三格式宿主文件回调、Word 系统打印／预览、输出前草稿提交及 64 MiB 消息预算已交付；阶段 8 输出组合、跨环境和 M5 性能闭环仍开放 | 2、8 |
| C09 批注、建议覆层和宿主协作 | 部分 | 保持 v3 永久锚点与建议分支；核对勾选、上下文、资源、接受/拒绝及单次 Agent 撤回的产品入口 | 5～8 |
| C10 只读/编辑切换及资源释放 | 已有 | 保留同画布、只读保护、取消、Worker/监听器/URL 释放及来源不变测试 | 8 |

当前 SDK 依据：[Plain JS 公共入口](../packages/editor/src/workbench-v3/index.ts)、[React 包装](../packages/editor/src/react-v3/workbenches.ts)、[Word 工作台](../packages/editor/src/workbench-v3/word-workbench.ts)、[Excel 工作台](../packages/editor/src/workbench-v3/workbook-workbench.ts)、[PPT 工作台](../packages/editor/src/workbench-v3/presentation-workbench.ts)。Playground 三格式页面仅作薄宿主接入示例。V1 依据为冻结版本的 [`react-office`](https://github.com/RobotSe7en/doffi/tree/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/react-office) 和 [`workbench.ts`](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/workbench.ts)。

## Word

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| W01 正文输入、UTF-16、跨段落选择/拆并 | 已有 | 保持虚拟正文、冷片选区、中文组合输入、Undo/Redo；OS IME 实机证据单列 | 8 |
| W02 粗斜体、下划线、删除线、字色与高亮 | 已有 | 保持光标待输入格式和选区格式；补混合状态及格式窗口等价检查 | 3 |
| W03 高级字体与中文排版 | 缺入口/部分实现 | 上下标、双删除线、隐藏文字、18 种下划线、字符间距/升降、OpenType、着重号、拼音/带圈字/首字下沉/东亚版式 | 3、7 |
| W04 完整段落窗口与制表位 | 缺入口 | 首行/悬挂缩进、段前段后、精确行距、分页控制、大纲级别与制表位 | 3 |
| W05 样式库、样式编辑和格式刷 | 部分 | 当前只提供有限样式选择；恢复定义/修改样式、格式刷一次/连续、样式悬停预览 | 3 |
| W06 编号与多级列表 | 部分 | 保持基础两类列表；恢复预设、自定义编号、重启/续编、图片项目符号及关联样式 | 3、7 |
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
| W17 富格式/选择性粘贴 | 部分 | 核对来源样式、编号、表格、对象、注释和跨文档资源；恢复选择性粘贴窗口，避免内部格式字段丢失 | 3、7 |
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
| W31 完整排版的预览/编辑等价 | 待复验 | 固定字体逐项迁回布局断言，不以 OOXML 保留、历史截图或单一样例替代 | 4、7、8 |
| W32 内容控件 | 缺入口/缺实现 | 恢复已声明控件的创建、属性设置和填写，保留控件边界、选择和原生重开；不扩展任意表单运行时 | 7 |
| W33 文字/对象/区域选择 | 部分 | 核对左侧行选择、对象和矩形区域选择、V1 已有的多选子集及相应批注行为；完整非连续文字编辑原本未验收 | 4、7 |

当前依据：[v3 命令](../packages/editor/src/word-v3/commands.ts)、[输入](../packages/editor/src/word-v3/input.ts)、[功能区](../packages/editor/src/workbench-v3/word-workbench.ts)、[修订](../packages/editor/src/word-v3/review.ts)。V1 依据：冻结版本的 [`word-command-types.ts`](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/rich-text/word-command-types.ts) 与对应 router、controls、`tests/browser/word-parity-*.spec.ts`；历史原生证据见 [Word 实机记录](native-office-macos-acceptance.md)。

## Excel

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| X01 Canvas 网格、冻结、隐藏与行列几何 | 已有 | 保持两张网格 Canvas、零单元格 DOM、Worker 几何和大表门槛；RTL 网格等价另核对 | 8 |
| X02 三类基础图表预览 | 本轮恢复 | 柱/线/饼、当前引用/公式、字面向量、轴/标题/标签、过滤与诊断；见本轮测试范围 | 1 |
| X03 图片预览 | 本轮恢复 | 授权 CAS、裁剪、旋转/翻转、源层次、冻结分片与资源回收 | 1 |
| X04 形状与文本框预览 | 本轮恢复 | 已声明预设、主题外观和富文本；共享绘制器及有界可见对象层 | 1 |
| X05 原生可见经典备注框 | 本轮恢复 | 复用共享备注框绘制；完整线程面板和隐藏备注悬停交互仍属 X16 | 1、5 |
| X06 输入、公式栏、名称框和 IME | 已有 | 保持输入提交序列及焦点；不把支持单元格输入等同于局部富文本编辑 | 8 |
| X07 套用已有样式 | 已有 | 核对 1024 格应用限制及大选区提示；不能代替创建/修改单元格格式 | 3 |
| X08 完整单元格格式工具 | 缺入口/缺实现 | 字体、字号、粗斜体、颜色、填充、边框、数字格式/小数位、对齐、换行、旋转；共享命名样式关联 | 3 |
| X09 工作表/行列/合并/冻结 | 部分 | 基础操作已有；补工作表移动/复制/显隐、行列隐藏/恢复和 V1 结构组合 | 3、5 |
| X10 排序与筛选 | 部分 | 当前单键及等值筛选已有；恢复多键、条件/显示值、表内筛选及外围公式/合并语义 | 5 |
| X11 查找替换 | 部分 | 当前仅检索已加载片；补全表/全工作簿、值/公式、整格匹配、替换和取消 | 5 |
| X12 复制、剪切和选择性粘贴 | 部分 | 保持公式/样式基本复制；迁回 HTML、内部规则/表/名称/批注/对象、跳空和剪切引用联动 | 5 |
| X13 名称、智能表和表样式 | 缺入口/部分实现 | 创建/调整表与名称、计算列/汇总、结构引用、扩展和样式选项 | 5 |
| X14 条件格式与数据验证编辑 | 缺入口/缺实现 | 保持已有读取/绘制，补规则管理与七类验证；停止/警告/未知结果及一次历史 | 5 |
| X15 图表/图片/形状内部编辑 | 缺入口/缺实现 | 本轮只恢复预览；数据/标题/外观、裁剪/拖动、层次与锚定响应仍待迁移 | 5 |
| X16 经典备注与现代线程交互 | 缺入口/缺实现 | 查看/创建/回复/解决/重开/删除、范围锚点、needs_reanchor 及重定位 | 5 |
| X17 原生输出、PDF/PNG和打印设置 | 部分 | 输出已有；补页面设置入口，当前源与预览/打印一致性；原生实机历史问题单列 | 5、8 |
| X18 公式当前结果与依赖计算 | 已有/待复验 | 沿用第一方公式引擎与已选函数范围；图表不能使用导入缓存替代当前结果 | 1、8 |
| X19 网格缩放与对象坐标 | 缺入口/待复验 | 当前没有完整网格缩放流程；后续同步命中、浮动输入、对象及冻结裁剪 | 5 |
| X20 人机建议与批注提交流程 | 部分 | 保持 Kernel 分支能力；核对区域/表/全局上下文、产品入口及对象权限 | 5、8 |
| X21 单元格/绘图超链接 | 缺入口/部分实现 | 保留原生链接不等于能够查看/创建/修改/移除；恢复授权导航和相应选区交互 | 5 |
| X22 填充与清除 | 部分 | 当前基础填充柄已有；核对公式/数列/格式等模式、清除内容/格式/批注及合并/引用/规则联动；快速填充模式识别原本未实现 | 3、5 |

当前依据：[Canvas](../packages/render/src/workbook-v3/canvas-surface.ts)、[编辑器](../packages/editor/src/workbook-v3/editor.ts)、[功能区](../packages/editor/src/workbench-v3/workbook-workbench.ts)。V1 依据：[编辑验收矩阵](workbook-editing-acceptance.md)、冻结版本的 [`workbook`](https://github.com/RobotSe7en/doffi/tree/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/workbook) 及相应浏览器/原生组合测试。历史阶段验收不能直接关闭这些迁移项。

## PowerPoint

| 清单项 | 当前状态 | 剩余工作与验收点 | 阶段 |
| --- | --- | --- | --- |
| P01 单页预览与虚拟缩略图 | 已有 | 保持源层次/主题继承、冷页切换、资源 LRU；复杂图文等价持续复验 | 8 |
| P02 幻灯片新增/复制/删除/排序 | 已有 | 保持备注、资源、身份克隆及一次历史 | 8 |
| P03 文本/形状/图片/表格/三类图表插入 | 已有 | 仅已声明类型；核对原生导出可编辑及 Undo/Redo | 8 |
| P04 几何、排列、对齐与分布 | 已有 | 保持多选、拖动/缩放/旋转、翻转和单次提交；吸附等历史未完成项不冒充迁移回归 | 8 |
| P05 文字字体、段落与属性窗口 | 部分 | 当前粗斜体/下划线已有；补字体字号颜色、对齐、段落/文字布局和格式回显 | 3、6 |
| P06 对象外观和图片裁剪 | 部分 | 当前基础填充/描边已有；补完整已声明外观、裁剪、相对缩放与主题关联 | 6 |
| P07 组合与连接线 | 缺入口/部分实现 | 组合/取消组合 API 已有；补界面、端点绑定、组内选择和几何联动 | 6 |
| P08 表格结构与外观 | 部分 | 当前结构已有；补表格/单元格外观、精确尺寸、对齐方向及样式入口 | 6 |
| P09 图表数据与属性 | 部分 | 当前分类/系列常量编辑已有；补轴、标题、图例、外观、类型等已声明属性 | 6 |
| P10 主题、母版、布局、备注母版 | 缺入口/部分实现 | 恢复定义编辑面、引用切换、创建/克隆/删除、占位符和影响页提示 | 6 |
| P11 备注 | 已有/部分 | 文字编辑已有；核对定位/母版等范围。真正备注页/讲义视图不是本轮恢复项 | 6 |
| P12 批注与回复 | 部分 | 当前添加/解决已有；补完整线程、编辑/删除/回复、锚点及导航 | 6 |
| P13 对象/文字剪贴板 | 部分 | 保持当前原子克隆；核对富文本来源格式和系统剪贴板；跨文稿/整页迁移原本未完成 | 6 |
| P14 基础放映与输出 | 已有 | 保持从头/当前页、键盘翻页、退出焦点、原生/PDF/PNG；不计完整动画/演示者视图 | 8 |
| P15 协作建议与定义作用域 | 部分 | 保持分支覆层；补页面/全局宿主入口、定义权限、间接影响和差异审查 | 6、8 |
| P16 文稿尺寸与幻灯片背景 | 缺入口/部分实现 | 恢复当前文稿尺寸、页面背景及主题继承的设置和预览/输出一致性 | 6 |

当前依据：[编辑器](../packages/editor/src/presentation-v3/editor.ts)、[功能区](../packages/editor/src/workbench-v3/presentation-workbench.ts)、[属性面板](../packages/editor/src/workbench-v3/presentation-panels.ts)。V1 依据：冻结版本的 [`presentation-editor.ts`](https://github.com/RobotSe7en/doffi/blob/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/presentation-editor.ts) 及 `presentation/*-controls.ts`；旧宿主协议示例要随对应阶段改写，不能继续调用已退役 API。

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

现有 [Core 回归](../packages/core/tests/workbook-v3-preview.test.ts) 12 项及[真实浏览器回归](../packages/render/tests/workbook-v3-drawings-browser.test.ts) 9 项（含评审补充的 7 项 Core 回归），覆盖：

- 原生示例的柱／线／饼图、图片解码、形状、文本框与可见经典备注；预览和滚动不产生源修改或 Undo 历史。
- 当前公式结果取代导入缓存；跨冷片的 `SUM`／`AVERAGE` 保留加载后的分块描述；字面向量保持唯一来源；预算先于读取；只装载引用片和上游依赖片，下游公式不能占用图表读取预算；失效引用和不可求值结果保留诊断。
- 当前行列隐藏／取消隐藏覆盖原生状态及默认隐藏状态，保留相邻维度和合法元数据；Undo／Redo、分块包重开后仍一致。真实 Worker 中隐藏行／列时柱图由 6 根变为 4／3 根，撤销后恢复 6 根。
- 行插入、表名修改／互换、删除、Undo 与分块包重开。缺少新增来源表名字段的旧包，在首次目录编辑前记录表名；来源信息保存在 v3 共享数据中，不进入严格原生打印元数据。
- 旋转／裁剪、隐藏列、四个冻结分片及原生 XLSX 导出重开后的对象几何；超出已存储行列的对象仍使用当前尺寸。
- 延迟图片响应不能进入已切换的工作表；300 个大部分位于屏外的对象保持有界连接节点和资源读取；同一视图的安全 URL 复用并释放。
- 辅助 HTML 的事件属性、普通及转义外部 CSS URL 在挂入页面前被拒绝；未授权的原生部件和超预算资源不能通过预览接口读取。

验证环境为 Linux x64 虚拟机（用户于 2026-12-09 确认）、Intel Core i3-10100、Node 24.13.0、Chromium 156.0.8078.4。自动浏览器用例与大表基准使用仓库固定的 OFL `Doffi Sans SC`，来源与摘要见[字体清单](../apps/playground/src/assets/word-fonts/sources.json)；本机没有 `fonts/local/`。Playground 在 1600×1100 下实际打开 `07-three-charts.xlsx` 和 `08-images-shapes.xlsx`，核对三张图表、图片和两个文字对象、查看／编辑几何一致、两张 Canvas、零单元格 DOM及无页面异常；缺少 Inter 时显示 `Inter → system-ui` 提示。截图和机器报告仅保存在忽略的 `.cache/`，不作为原生 Office 等价证明。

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

本次新增及扩展的回归位于 [Core 预览](../packages/core/tests/workbook-v3-preview.test.ts)、[原生绘图往返](../packages/office/tests/xlsx-v3-drawings-regression.test.ts)、[真实浏览器预览](../packages/render/tests/workbook-v3-drawings-browser.test.ts)和 [Playground 工作流](../tests/playground-v3-workbench.test.ts)。最终源码的工作簿相关检查为 **48 文件／522 项通过**，涵盖冷图／新图零显示哈希、四路图片读取、暖滚动零屏外源克隆、单格编辑零辅助 HTML 重解析、纯滚动零图表读取／文字重测、空表零对象帧、首屏图片就绪、备注点击穿透、筛选与整列依赖、Worker 取消和原生锚点重开。详细日志为 `.cache/neon-review/workbook-related-tests.log`。

另有编辑器／Playground **2 文件／12 项通过**，合计 **50 文件／534 项**；覆盖通过真实工作表选项卡切表时清除旧图表诊断、返回后重新报告，以及原有输入、剪贴板和下载工作流。库构建、架构边界、静态兼容、应用／工具类型及 Playground 构建通过。工作台日志为 `.cache/neon-review/workbench-tests.log`。

同一 i3 虚拟机的独占诊断复用了 300 个屏外文本框样本：修复前连续三次滚动为 `661.3 / 596.3 / 547.4ms`，单格编辑为 `606.6ms`；修复后为 `11.9 / 4.0 / 3.5ms` 和 `9.5ms`。首屏 `ready` 时图片由 0 变为 1，显示哈希由 1 变为 0，空表三次滚动的对象事件由 3 变为 0。首次完整对象测量仍记录为 `536.8ms`，没有混入暖滚动样本。结果保存在 `.cache/neon-review/browser-probe-results.log`；这是本机诊断对照，不是固定资源容量或 M5 性能验收。

上述修复提交 `92570476` 的 M5 外部复验结果见下文；后续沿用原阈值与负载。当前 Chromium 功能回归不代替其他引擎、OS IME 或原生 Office／WPS 实机验收。

### Neon 复审的三处边界修复（2026-12-09）

用户转贴的 Neon 报告记录 `92570476` 在 Apple M5 上通过构建／静态检查、41 项相关测试及默认 1,000 万格 UI 基准：冷开 `110.8ms`、单格编辑 `3.2ms`、模式切换 `0.2ms`、单次绘制最大 `4.7ms`、帧间隔 p95 `16.8ms`、掉帧 `0`、峰值 DOM `15`、显示摘要调用 `0`。这些是 Neon 对该提交的外部实测，未在当前 i3 虚拟机上重跑；本节后续修复的 M5 复验仍待执行。

三处问题均由本地回归先复现，再作最小修复：删除唯一可见经典备注的锚定行时清空旧对象视图及滚动扩展，Undo／Redo 恢复相应状态；固定对象的结构事务前后统一使用不含瞬态筛选行的源行列轴，避免无关插删行写入 `-30pt` 偏移；原生输出仅在有轴编辑和相关部件时投影预览，仅对 drawing／VML／comments 关系目标补写锚点，并复用 XML 解析入口、限制 UTF-8 字节数、节点及深度、拒绝 DTD。保留原有坐标／公式重写和原生对象 XML。

最终源码在当前 Linux i3 虚拟机通过包构建、架构边界、静态兼容、应用／工具类型检查，以及 Core 预览／结构、XLSX 绘图往返／结构和 Chromium 对象预览 **5 文件／72 项测试**。覆盖四组移动／缩放标志、筛选后无关行插入／删除、Undo／Redo 和分块包重开、备注视图与滚动范围清理／恢复、无轴编辑时零预览投影、仅对相关部件补写锚点，以及 UTF-8 字节／节点／深度／DTD 边界。39 个本地文档链接与 `git diff --check` 通过；日志为 `.cache/neon-review/followup-final-{build,tests}.log` 和 `followup-types.log`。该次修复尚未重跑全仓、容量或 M5 性能验收，当时阶段 2 未开始；后续阶段 2 记录见下节。

### Apple M5 竞态修复与最终源验收（2026-12-09）

在 Apple M5（macOS arm64、Node `v24.16.0`、Chromium `158.0.8127.108`）复验 `a3f2420e` 时，[真实浏览器预览](../packages/render/tests/workbook-v3-drawings-browser.test.ts) 的冷开／滚动图片用例稳定触发 `expected 6 to be 5`：原因是在高速 M5 设备上，[Canvas 表面](../packages/render/src/workbook-v3/canvas-surface.ts)构造挂出 `ResizeObserver` 后，首帧初始回调在首屏图片 `readRange` 延迟期间到达且尺寸未变，仍无条件调用 `invalidate()` 取消了在途读取并迫使重试。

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
| [共享底座](../packages/editor/tests/workbench-v3-foundation.test.ts)（3 项） | 五维门控、状态去重、generation、同步观察者重入串行队列、LAN HTTP、ShadowRoot 样式／滚动、菜单／对话框键盘、首个按钮 busy／idle 与上下文扩展 |
| [Word SDK](../packages/editor/tests/word-v3-sdk-workbench.test.ts)（11 项） | 双实例、只读／同画布、混合格式／冷片、Key Tips、正文／表格／图片菜单、剪贴板／迟到读取、表格／链接事务、快捷键、系统／预览打印预算、窄屏与释放 |
| [Workbook SDK](../packages/editor/tests/workbook-v3-sdk-workbench.test.ts)（6 项） | 两 Canvas／零单元格 DOM、延迟 Worker／粘贴／公式队列、浮动／IME 门控、诊断、尺寸／重命名对话框、查找、宿主输出与审阅状态 |
| [PPT SDK](../packages/editor/tests/presentation-v3-sdk-workbench.test.ts)（7 项） | 三类上下文、文本／属性混合态、表格／图表事务、外部备注 IME、全屏／焦点、图片克隆 Undo、双实例／窄屏、剪贴板／打印、宿主文件插槽名称隔离与 onOpenFile 交接 |
| [React](../packages/editor/tests/react-v3.test.ts)（4 项，保留原 Editor 回归） | 三组件 Node SSR、真实 Plain JS 同行为、增量 props／回调、不重挂载、外部会话、迟到 ready 与异常回调清理 |
| [独立包](../tests/package-consumption.test.ts)（4 项，扩展原测试） | 五包许可证与退役路径、独立 Plain JS ES2019 零 React、React 19 与严格公共声明、Node 消费 |
| [Playground](../tests/playground-v3-workbench.test.ts)（5 项） | 三格式编辑／原生重开、LAN HTTP、同画布、诊断切表、Word Key Tips／右键／链接 Enter 与 Esc；原断言保留 |
| [输出预算](../tests/playground-v3-output.test.ts)（3 项） | 超限零资产读取／零发送、UTF-8 JSON 字节、弹窗及 URL 异常／关闭清理 |
| [原生 Word 合约](../packages/office/tests/docx-v3-editor-contract.test.ts) | 整段链接与段落标记投影、原生导出重开和历史恢复 |

环境为 Ubuntu 25.10 x86_64、Linux `6.17.0-22-generic`、KVM 虚拟机、Intel Core i3-10100 @ 3.60GHz（8 逻辑 CPU）、Node `v24.13.0`。实际 Chromium 版本及四项基准原始指标见下表。使用仓库 [OFL 字体清单](../apps/playground/src/assets/word-fonts/sources.json) 的 Doffi Serif SC／Sans SC／Fangsong SC／Kai SC；`fonts/local/` 不存在，没有下载或打包私有字体。共享浏览器 Harness 以 ES2019 构建并提供 LAN HTTP、classic Worker 和仓库字体。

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

环境为 macOS Darwin `27.2.0` arm64（`Apple M5`）、Node `v24.16.0`、pnpm `10.28.2`、Chromium `158.0.8127.108`。仓库本地 `fonts/local/` 存在（被 Git 忽略、不进提交和包产物），浏览器基准同时使用 [OFL 字体清单](../apps/playground/src/assets/word-fonts/sources.json)（如 `phase3-2` 记录 `Doffi Sans SC`）。外部 `stress-600p.docx` 在本机不存在（`DOFFI_STRESS_DOCX` 未设置，也未复制到仓库中）。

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

2026-12-09 开始实施；基于 main `f1cd5b63`，本地分支 `feat/v3-migration-daily-editing`。V1 `a0573aacf72074ed021a24d457335e855fabadb9` 仅用于核对行为。此段记录随实施更新，尚未关闭阶段 3 清单项。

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
