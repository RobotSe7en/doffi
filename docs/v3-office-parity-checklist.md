# V3 对照 macOS Microsoft Office 的迁移核对表

2026-12-12，在 `feat/v3-react-workbench-v1-style` 上从 `fa4aa385` 继续复核。以冻结的 V1 `a0573aacf72074ed021a24d457335e855fabadb9`、[11 月 24～27 日桌面验收原始记录](native-office-macos-acceptance.md)、[三款应用操作对照](playground-office-behavior-audit.md#2026-11-24-macos-桌面界面对照)和[首轮迁移记录](v3-office-parity-migration.md)为准。只对照 Mac 版 Microsoft Word、Excel、PowerPoint。沿用现有 Kernel、渲染器、React 工作台和原生文件编解码入口。

**本次在 `60aa901a` 上补齐 6 项已复现的功能差异。** 原有 120 条映射和 435 项通过记录保留在下文。新增 6 条来源映射，覆盖 4 项 Word 操作和 2 项 PowerPoint 放映行为。Excel 有两处断言仍待补强。macOS 原生 Office、完整像素对照和 M5 性能仍待复验。

## 追加核对的六项功能

- [x] Word 的空白形状可创建首个文字段落。创建和首次输入可分别撤销，重新进入不会重复创建。已核对 DOCX 文字内容与 SDK 重开。
- [x] Word 形状格式选项卡提供“编辑文字”。导入文本框在原处进入编辑，关闭属性窗口和退出文字编辑不移动纸张。
- [x] Word 可跨段落和分块多选复制。各副本跟随各自原对象，横纵各偏移 12pt，使用独立文字内容。一次撤销恢复全部段落，任一目标段落失效时整批不写入。
- [x] Word 组合和解组按渲染器提供的原生点数处理相对尺寸与对齐位置。操作前的百分比和对齐方式可一次撤销恢复。已核对缩放、只读与编辑几何、原生导出重开和过期版本拒绝。
- [x] PowerPoint 放映忽略带修饰键的导航。Chromium 验证 Meta+右箭头、Alt+PageDown、Ctrl+Home 均未翻页或拦截默认操作。Mac 实际键盘留待实机确认。
- [x] PowerPoint 放映标题栏显示当前序号、可播放总数及页名。普通放映跳过隐藏页，显式从隐藏页开始时计入该页，退出移除标题栏并返回原编辑页。

两项 Excel 测试缺口单独保留。缩放测试需覆盖 V1 原样例的 Ctrl+Enter 以及缩回后仍选中 B1，数字格式撤销测试需补齐全包可比状态校验。本轮未改动 Excel。

本轮在 Ubuntu i3 上核对 126 条映射的 V1 路径和 V3 测试入口。新增 6 条映射逐一匹配本轮实跑结果，两项放映行为共用同一条浏览器测试。另有两条 [Kernel 回归](../packages/core/tests/macos-word-parity.test.ts)覆盖跨分块复制、目标失效零写入、重复进入文字编辑和过期几何拒绝。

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
  "packages/editor/tests/macos-presentation-review.test.ts",
  "packages/editor/tests/word-v3-pin-fragments.test.ts",
  "packages/render/tests/word-v3-complete-layout.test.ts"
], { stdio: "inherit" })
process.exitCode = run.status ?? 1
JS
```

## macOS 后续验收

以下各项留空，待在同一台 Mac 上记录系统、Office、浏览器、已安装字体、文档来源和输出摘要。使用样例副本操作，实机原件、临时输出和本地字体留在仓库外或忽略目录。11 月旧版结果只作对照。

- [ ] Word 打开导出的 `02-table-merges.docx`，插入文字并保存。SDK 重开核对文字、三行合并表格和一页 A4 行高。
- [ ] Word 打开 `08-comments-revisions.docx`，检查有无恢复提示、范围与点批注、回复、已解决标签、修订、编辑保存和 SDK 再打开。
- [ ] Word 比较分页符、分节、标题导航、字体缩放和表格几何。核对 14／15 兼容模式缩进、默认表样式、行高、浮动文字边距、网格、居中绕排与字体回退。
- [ ] Word 对照两轮功能样例的原生显示、编辑、重存与导出 PDF。检查形状首次输入、跨段落复制、相对尺寸组合与解组、隐藏对象、批注、引文域、主题、模板、艺术字、图文集、目录、保护、字符特性及输入法。
- [ ] PowerPoint 打开 `01-rich-text.pptx` 加字重存并由 SDK 重开。在 `12-modern-comments.pptx` 查看线程和回复，另测编辑重存。在 `13-multi-slide.pptx` 试从头和当前页放映、跳过隐藏页、标题栏计数、带修饰键导航和退出。
- [ ] PowerPoint 使用授权的 11 页源件逐页比较 1280×721 导出图、字体、行框、项目符号、组合和细线。补测 Apple Color Emoji，分开记录幻灯片原尺寸与打印纸张尺寸。
- [ ] Excel 打开 `04-formulas-names.xlsx`，录入 D50 为 123、E50 为 `=D50*2`，原生保存并由 SDK 核对公式与缓存 246。复测 B2:D4 删除首行或首列的内容、公式和范围。
- [ ] Excel 在源件和导出的 `10-modern-threads.xlsx` 打开评论面板，检查线程可见性、修改及重存后的部件。V1 记录中两者都未显示，SDK 部件存在不能证明 Excel 已显示。
- [ ] Excel 用 `11-print-layout.xlsx` 显式选 A4 横向，核对两页打印预览。检查 125% 命中、公式栏、数字格式和字体菜单。
- [ ] 同一台 Mac 对照三款应用的外框、预览与编辑切换、输入法、键盘、字体加载和对话框。保留截图与差异，逐项记录通过、偏差或受阻。
- [ ] 在 M5 上独立执行现有四项性能基准和 520 行表格原门槛，记录实测耗时和阈值之后的断言。早期源码上的结果不覆盖本轮。

## 逐项追溯

点击编号可查看冻结版本中的路径、原始场景和变体数，点击测试名可查看当前断言。表内“通过”仅表示 Ubuntu 上实际匹配的 V3 用例全部通过。一条 V1 组合用例可以由多个 V3 用例覆盖，多条来源也可以共用一个回归。标题匹配只检查测试有执行，具体行为以各测试断言及上面的实机清单为准。

| 映射编号 | 核对内容 | V3 测试 | 本地结果 |
| --- | --- | --- | --- |
| [MAC-WORD-01](../tests/office-parity-v3/manifest.ts#L6) | 首轮 Word 页面、字效、拼音、公式和批注渲染 | [macos-word-parity](../packages/render/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-WORD-02](../tests/office-parity-v3/manifest.ts#L14) | 第二轮模板、艺术边框、艺术字和域渲染 | [macos-word-parity](../packages/render/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-WORD-03](../tests/office-parity-v3/manifest.ts#L22) | 表格缩进、样式继承、首格边距与兼容模式 14／15 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-04](../tests/office-parity-v3/manifest.ts#L30) | 内置表格样式、默认值和自定义值 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-05](../tests/office-parity-v3/manifest.ts#L38) | 精确行高与最大底边距 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-06](../tests/office-parity-v3/manifest.ts#L46) | 行级例外共用网格 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-07](../tests/office-parity-v3/manifest.ts#L54) | 浮动表格的单元格范围和物理原点 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-08](../tests/office-parity-v3/manifest.ts#L62) | 形状内文字的默认边距 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-09](../tests/office-parity-v3/manifest.ts#L70) | 外部文件中的浮动文字、字体与编辑 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-10](../tests/office-parity-v3/manifest.ts#L78) | 默认单倍行距和显式单倍行距 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-11](../tests/office-parity-v3/manifest.ts#L86) | 居中绕排配合段落对齐 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-12](../tests/office-parity-v3/manifest.ts#L94) | 浮动文字继承所在节的行网格 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-13](../tests/office-parity-v3/manifest.ts#L102) | 双删除线、下划线、隐藏文字和高级字符属性 | [macos-word-parity](../packages/render/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-WORD-14](../tests/office-parity-v3/manifest.ts#L110) | 索引与引证目录的页面几何 | [macos-word-parity](../packages/render/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-WORD-15](../tests/office-parity-v3/manifest.ts#L118) | 数字及中文数词等域开关 | [macos-word-fields](../packages/render/tests/macos-word-fields.test.ts) | 通过 |
| [MAC-WORD-16](../tests/office-parity-v3/manifest.ts#L126) | IF、COMPARE、SYMBOL 运算 | [macos-word-fields](../packages/render/tests/macos-word-fields.test.ts) | 通过 |
| [MAC-WORD-17](../tests/office-parity-v3/manifest.ts#L134) | 多级 XE 与 INDEX 页码合并 | [macos-word-fields](../packages/render/tests/macos-word-fields.test.ts) | 通过 |
| [MAC-WORD-18](../tests/office-parity-v3/manifest.ts#L142) | TA 与 TOA 按类别组织 | [macos-word-fields](../packages/render/tests/macos-word-fields.test.ts) | 通过 |
| [MAC-WORD-19](../tests/office-parity-v3/manifest.ts#L150) | 中文字体与自动行高 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-WORD-20](../tests/office-parity-v3/manifest.ts#L158) | 表格物理边距与传统 DOCX 回写 | [macos-word-layout](../packages/render/tests/macos-word-layout.test.ts) | 通过 |
| [MAC-UI-01](../tests/office-parity-v3/manifest.ts#L166) | 网格线、大纲、阅读、拆分与适配缩放 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-02](../tests/office-parity-v3/manifest.ts#L174) | 排序、文字和表格互转、属性及上下文 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-03](../tests/office-parity-v3/manifest.ts#L182) | 边框、符号、修订和保护 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-04](../tests/office-parity-v3/manifest.ts#L190) | 引文源与模板对话框 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-05](../tests/office-parity-v3/manifest.ts#L198) | 封面增删、撤销、文档部件、艺术字与样式集 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-06](../tests/office-parity-v3/manifest.ts#L206) | 页眉页脚上下文与双击 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-07](../tests/office-parity-v3/manifest.ts#L214) | 选择窗格改名、显隐、重排 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-08](../tests/office-parity-v3/manifest.ts#L222) | 浮动文字拖动、缩放、取消和双击编辑 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-09](../tests/office-parity-v3/manifest.ts#L230) | 粘贴方式、日期域、空白页与审阅 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-10](../tests/office-parity-v3/manifest.ts#L238) | 字体预览、停靠窗格、表格网格与功能区 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-11](../tests/office-parity-v3/manifest.ts#L246) | 字体、隐藏标记、字符边框和大小写 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-PPT-NUM](../tests/office-parity-v3/manifest.ts#L254) | PPT 起始页码及非法值 | [macos-pptx-parity](../packages/office/tests/macos-pptx-parity.test.ts) | 通过 |
| [MAC-PPT-FONT](../tests/office-parity-v3/manifest.ts#L262) | 东亚字体继承与非活动声明 | [macos-pptx-parity](../packages/office/tests/macos-pptx-parity.test.ts) | 通过 |
| [MAC-PPT-CSS](../tests/office-parity-v3/manifest.ts#L270) | 6,000 次重复格式的导入、编辑和重开 | [macos-pptx-parity](../packages/office/tests/macos-pptx-parity.test.ts) | 通过 |
| [MAC-PPT-STRUT](../tests/office-parity-v3/manifest.ts#L278) | 小字号行框和基线 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
| [MAC-PPT-FIELD](../tests/office-parity-v3/manifest.ts#L286) | 幻灯片域和打印页码 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
| [MAC-PPT-TINY](../tests/office-parity-v3/manifest.ts#L294) | 极小组坐标、细线和绘图条件 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
| [MAC-PPT-BULLET](../tests/office-parity-v3/manifest.ts#L302) | 自定义方块项目符号的色彩与大小 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
| [MAC-FONT-LATE](../tests/office-parity-v3/manifest.ts#L310) | 迟到字体、选区与输入法 | [macos-font-parity](../packages/editor/tests/macos-font-parity.test.ts) | 通过 |
| [MAC-WORD-DRAFT](../tests/office-parity-v3/manifest.ts#L318) | 草稿连续排版与物理打印分离 | [macos-word-draft](../packages/render/tests/macos-word-draft.test.ts) | 通过 |
| [MAC-CORE-GUARD-01](../tests/office-parity-v3/manifest.ts#L326) | 页面、节、书目、模板及保护事务 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-02](../tests/office-parity-v3/manifest.ts#L334) | 拼音与 UTF-16 范围、保留原格式 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-03](../tests/office-parity-v3/manifest.ts#L342) | 页眉页脚故事的原子插入 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-04](../tests/office-parity-v3/manifest.ts#L350) | 插入、删除、格式修订与保护限制 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-05](../tests/office-parity-v3/manifest.ts#L358) | 中西文比较修订的单步历史 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-06](../tests/office-parity-v3/manifest.ts#L366) | 表格排序、均分、拆分、转换和撤销 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-07](../tests/office-parity-v3/manifest.ts#L374) | 对象外观、名称、显隐和层序 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-08](../tests/office-parity-v3/manifest.ts#L382) | 六种封面、文档部件与样式集 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-09](../tests/office-parity-v3/manifest.ts#L390) | 两个分页符和仅允许批注的保护 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-10](../tests/office-parity-v3/manifest.ts#L398) | 多对象外观及原子删除 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-11](../tests/office-parity-v3/manifest.ts#L406) | 排序和互转后保留对象及文本锚点 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-CORE-GUARD-12](../tests/office-parity-v3/manifest.ts#L414) | 全部标记与文档选项的原子性 | [macos-word-parity](../packages/core/tests/macos-word-parity.test.ts) | 通过 |
| [MAC-NATIVE-GUARD-01](../tests/office-parity-v3/manifest.ts#L422) | 导出拼音、艺术边框、书目、模板与页面 | [macos-word-kernel-parity](../packages/office/tests/macos-word-kernel-parity.test.ts) | 通过 |
| [MAC-NATIVE-GUARD-02](../tests/office-parity-v3/manifest.ts#L430) | 修订、比较及保护的原生回写 | [macos-word-kernel-parity](../packages/office/tests/macos-word-kernel-parity.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-01](../tests/office-parity-v3/manifest.ts#L438) | 书目、五种引文样式与原生部件 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-02](../tests/office-parity-v3/manifest.ts#L446) | XE、INDEX、TA、TOA 及嵌套域 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-03](../tests/office-parity-v3/manifest.ts#L454) | 图片项目符号写出与 VML 读入 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-04](../tests/office-parity-v3/manifest.ts#L462) | 附加模板和最大 31 磅艺术边框 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-05](../tests/office-parity-v3/manifest.ts#L470) | 页面底色、垂直对齐、行号与断字 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-06](../tests/office-parity-v3/manifest.ts#L478) | 拼音、首字下沉与原生文字效果 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-07](../tests/office-parity-v3/manifest.ts#L486) | 表格斜线、拆表及纵合并限制 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-08](../tests/office-parity-v3/manifest.ts#L494) | 对象名称、显隐及层序的 OOXML | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-09](../tests/office-parity-v3/manifest.ts#L502) | 正文和表格行排序的 OOXML | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-10](../tests/office-parity-v3/manifest.ts#L510) | 解决与重开批注线程 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-11](../tests/office-parity-v3/manifest.ts#L518) | 文档比较生成原生修订 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-12](../tests/office-parity-v3/manifest.ts#L526) | 双删除线、下划线及隐藏文字写出 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-13](../tests/office-parity-v3/manifest.ts#L534) | 非法字符位置的错误码 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-NATIVE-EXACT-14](../tests/office-parity-v3/manifest.ts#L542) | 浮动文字原位编辑与重开 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-FIND-EXACT](../tests/office-parity-v3/manifest.ts#L550) | 通配符、特殊字符查找与替换 | [macos-word-find-parity](../packages/editor/tests/macos-word-find-parity.test.ts) | 通过 |
| [MAC-DATE-EXISTING](../tests/office-parity-v3/manifest.ts#L558) | 中文与 ISO 日期格式 | [word-v3-fields-eval](../packages/render/tests/word-v3-fields-eval.test.ts) | 通过 |
| [MAC-THEME-PAINT](../tests/office-parity-v3/manifest.ts#L566) | 主题色和主题字体在文字与形状上的重绘 | [macos-word-theme-parity](../packages/render/tests/macos-word-theme-parity.test.ts) | 通过 |
| [MAC-WRAP-CLOSURE](../tests/office-parity-v3/manifest.ts#L574) | 居中对象两侧排版、复制、输入与打印 | [macos-word-wrap-parity](../packages/render/tests/macos-word-wrap-parity.test.ts) | 通过 |
| [MAC-COMP-MIME](../tests/office-parity-v3/manifest.ts#L582) | 现代批注部件类型、范围及富文本 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-COMP-POINT](../tests/office-parity-v3/manifest.ts#L590) | 多条范围批注与点批注的消息 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-UI-12](../tests/office-parity-v3/manifest.ts#L598) | 光标和空段落中的点批注编辑 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-PPT-GLYPH](../tests/office-parity-v3/manifest.ts#L606) | 实际中日韩字形与全角空格诊断 | [macos-presentation-fonts](../packages/editor/tests/macos-presentation-fonts.test.ts) | 通过 |
| [MAC-PPT-DEFAULT-FONT](../tests/office-parity-v3/manifest.ts#L614) | 排除 SDK 默认字体误报 | [macos-presentation-fonts](../packages/editor/tests/macos-presentation-fonts.test.ts) | 通过 |
| [MAC-POINT-KERNEL](../tests/office-parity-v3/manifest.ts#L622) | 点批注的永久间隙与回收保护 | [kernel-item-point-anchors](../packages/core/tests/kernel-item-point-anchors.test.ts) | 通过 |
| [MAC-POINT-NATIVE](../tests/office-parity-v3/manifest.ts#L630) | 点批注原生重开保持位置 | [macos-word-native-assertions](../packages/office/tests/macos-word-native-assertions.test.ts) | 通过 |
| [MAC-QUICKPARTS-KERNEL](../tests/office-parity-v3/manifest.ts#L638) | 文档部件的合并单元格及嵌套内容 | [macos-word-building-blocks](../packages/core/tests/macos-word-building-blocks.test.ts) | 通过 |
| [MAC-QUICKPARTS-NATIVE](../tests/office-parity-v3/manifest.ts#L646) | 文档部件原生结构与重开 | [macos-word-building-blocks](../packages/office/tests/macos-word-building-blocks.test.ts) | 通过 |
| [MAC-FLOAT-COLD-HINTS](../tests/office-parity-v3/manifest.ts#L654) | 浮动表格跨块冷加载与缓存失效 | [macos-word-table-hints](../packages/core/tests/macos-word-table-hints.test.ts) | 通过 |
| [MAC-UI-PROTECTION](../tests/office-parity-v3/manifest.ts#L662) | 宿主只读和文档保护 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-UI-DEFAULT-TEMPLATE](../tests/office-parity-v3/manifest.ts#L670) | 默认模板设置与新文档 | [word-v3-default-template](../packages/editor/tests/word-v3-default-template.test.ts) | 通过 |
| [MAC-SHARED-SIZES-EXISTING](../tests/office-parity-v3/manifest.ts#L678) | 三款应用字号与高级字符属性 | [workbench-v3-foundation](../packages/editor/tests/workbench-v3-foundation.test.ts) | 通过 |
| [MAC-SHARED-CHROME-EXISTING](../tests/office-parity-v3/manifest.ts#L686) | 独立宿主、ShadowRoot、菜单和对话框 | [workbench-v3-foundation](../packages/editor/tests/workbench-v3-foundation.test.ts) | 通过 |
| [MAC-WORKBOOK-FONTS-EXISTING](../tests/office-parity-v3/manifest.ts#L694) | Excel 字体分组、预览还原与加载 | [workbook-v3-daily-workbench](../packages/editor/tests/workbook-v3-daily-workbench.test.ts) | 通过 |
| [MAC-PPT-FONTS-EXISTING](../tests/office-parity-v3/manifest.ts#L702) | PowerPoint 组合框与对话框字体加载 | [presentation-v3-sdk-workbench](../packages/editor/tests/presentation-v3-sdk-workbench.test.ts) | 通过 |
| [MAC-HIDDEN-REFLOW](../tests/office-parity-v3/manifest.ts#L710) | 隐藏文字开关触发可见及离屏重排 | [macos-word-view-review](../packages/render/tests/macos-word-view-review.test.ts) | 通过 |
| [MAC-MARKS-ZERO-DOM-EXISTING](../tests/office-parity-v3/manifest.ts#L718) | 标记层与悬停不污染源文档 | [word-v3-sdk-workbench](../packages/editor/tests/word-v3-sdk-workbench.test.ts) | 通过 |
| [MAC-HIDDEN-ACTIVE](../tests/office-parity-v3/manifest.ts#L726) | 隐藏文字开关使在途测量失效 | [macos-word-view-review](../packages/render/tests/macos-word-view-review.test.ts) | 通过 |
| [MAC-THEME-PERSISTENCE](../tests/office-parity-v3/manifest.ts#L734) | 主题字体和封面持久化 | [macos-word-theme-persistence](../packages/core/tests/macos-word-theme-persistence.test.ts) | 通过 |
| [MAC-COVER-PROPERTIES-NATIVE](../tests/office-parity-v3/manifest.ts#L742) | 封面标题和作者的原子回写 | [macos-word-cover-properties](../packages/office/tests/macos-word-cover-properties.test.ts) | 通过 |
| [MAC-AUTOTEXT-STORAGE](../tests/office-parity-v3/manifest.ts#L750) | 自动图文集的持久化及校验 | [word-v3-auto-text](../packages/editor/tests/word-v3-auto-text.test.ts) | 通过 |
| [MAC-AUTOTEXT-WORKBENCH](../tests/office-parity-v3/manifest.ts#L758) | 自动图文集跨文档复用和重开 | [word-v3-auto-text-browser](../packages/editor/tests/word-v3-auto-text-browser.test.ts) | 通过 |
| [MAC-DOCX-COMPARISON](../tests/office-parity-v3/manifest.ts#L766) | 工作台选取真实修订 DOCX 比较 | [word-v3-compare-document](../packages/editor/tests/word-v3-compare-document.test.ts) | 通过 |
| [MAC-DOCX-COMPARISON-KERNEL](../tests/office-parity-v3/manifest.ts#L774) | 拒绝过期的比较结果 | [macos-word-comparison](../packages/core/tests/macos-word-comparison.test.ts) | 通过 |
| [MAC-DOCX-COMPARISON-READER](../tests/office-parity-v3/manifest.ts#L782) | 修订文件预算及异常处理 | [macos-word-comparison-reader](../packages/office/tests/macos-word-comparison-reader.test.ts) | 通过 |
| [MAC-PAGES](../tests/office-parity-v3/manifest.ts#L790) | 长文档 40 段完整、手动分页、三种输出 | [macos-word-pages](../packages/render/tests/macos-word-pages.test.ts) | 通过 |
| [MAC-NAV](../tests/office-parity-v3/manifest.ts#L798) | 分节和长文档的预览与编辑跳页 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-READ](../tests/office-parity-v3/manifest.ts#L806) | 只读查找、UTF-16、字数统计和连续视图 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-READ-WORKSPACE](../tests/office-parity-v3/manifest.ts#L814) | 工作台查找、标题导航与统计 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-READ-PUBLIC](../tests/office-parity-v3/manifest.ts#L822) | 公开命令不改变源文档与历史 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-PARAGRAPH](../tests/office-parity-v3/manifest.ts#L830) | 580px 段落窗口、字符／行换算、取消及撤销 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-FONT-EDIT](../tests/office-parity-v3/manifest.ts#L838) | 下划线颜色、字符缩放、非法值和导出重开 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-GROUP](../tests/office-parity-v3/manifest.ts#L846) | 组合父子多选、移动、复制、删除、撤销和解组 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-OBJECT](../tests/office-parity-v3/manifest.ts#L854) | 图片裁剪及图表编辑、上下文标签与菜单 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-CLIPBOARD](../tests/office-parity-v3/manifest.ts#L862) | 对象菜单剪切、粘贴和撤销 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-PPT-SHOW](../tests/office-parity-v3/manifest.ts#L870) | 放映跳过隐藏页、显式启动、恢复焦点和原页 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
| [MAC-CHROME-WORD](../tests/office-parity-v3/manifest.ts#L878) | Word 外框、字体与段落组宽、样式折叠 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-CHROME-PPT](../tests/office-parity-v3/manifest.ts#L886) | PowerPoint 外框、适应窗口及放映控件 | [presentation-v3-sdk-workbench](../packages/editor/tests/presentation-v3-sdk-workbench.test.ts) | 通过 |
| [MAC-CHROME-EXCEL](../tests/office-parity-v3/manifest.ts#L894) | Excel 外框及图标 | [workbook-v3-daily-workbench](../packages/editor/tests/workbook-v3-daily-workbench.test.ts) | 通过 |
| [MAC-XLSX-ZOOM](../tests/office-parity-v3/manifest.ts#L902) | 125% 下 B1 点击、公式输入、撤销和缩放还原 | [workbook-v3-daily-workbench](../packages/editor/tests/workbook-v3-daily-workbench.test.ts) | 通过 |
| [MAC-XLSX-NUMBER](../tests/office-parity-v3/manifest.ts#L910) | 12 项数字格式逐项导出重开与撤销 | [workbook-v3-daily-workbench](../packages/editor/tests/workbook-v3-daily-workbench.test.ts) | 通过 |
| [MAC-XLSX-RESAVE](../tests/office-parity-v3/manifest.ts#L918) | Excel 重存元数据、公式缓存与本地路径清除 | [macos-excel-resave](../packages/office/tests/macos-excel-resave.test.ts) | 通过 |
| [MAC-XLSX-INVALID](../tests/office-parity-v3/manifest.ts#L926) | 五种非法或不支持的重存结构及错误码 | [macos-excel-resave](../packages/office/tests/macos-excel-resave.test.ts) | 通过 |
| [MAC-XLSX-MERGE](../tests/office-parity-v3/manifest.ts#L934) | 删除合并首行与首列、引用重写、导出重开和撤销 | [macos-excel-resave](../packages/office/tests/macos-excel-resave.test.ts) | 通过 |
| [MAC-OFFICE-REOPEN](../tests/office-parity-v3/manifest.ts#L942) | 9 DOCX、16 PPTX、16 XLSX 公开样例往返 | [macos-office-roundtrip](../packages/node/tests/macos-office-roundtrip.test.ts) | 通过 |
| [MAC-ISOLATION](../tests/office-parity-v3/manifest.ts#L950) | 独立宿主的字体、视图、选项卡、色板定位和双实例隔离 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-XLSX-DIALOG](../tests/office-parity-v3/manifest.ts#L958) | 格式弹窗层级、货币和公式栏确认／取消共用撤销历史 | [workbook-v3-daily-workbench](../packages/editor/tests/workbook-v3-daily-workbench.test.ts) | 通过 |
| [MAC-SHAPE-TEXT](../tests/office-parity-v3/manifest.ts#L966) | 空白形状首次输入、DOCX 导出重开、撤销和重做 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-SHAPE-RIBBON](../tests/office-parity-v3/manifest.ts#L974) | 导入文本框，从形状格式进入编辑文字，纸张位置和历史不变，Esc 恢复开始选项卡 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-COPY-PARAGRAPHS](../tests/office-parity-v3/manifest.ts#L982) | 跨段落复制，每个副本留在各自的原段落，文字独立，整批一次撤销 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-RELATIVE-GROUP](../tests/office-parity-v3/manifest.ts#L990) | 按显示位置及尺寸组合和解组，验证 125% 缩放、107pt 高度、导出重开和撤销 | [word-macos-parity-workbench](../packages/editor/tests/word-macos-parity-workbench.test.ts) | 通过 |
| [MAC-PPT-SHOW-KEYS](../tests/office-parity-v3/manifest.ts#L998) | 放映时带 Meta、Ctrl、Alt 的导航键不翻页，保留默认行为 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
| [MAC-PPT-SHOW-LABEL](../tests/office-parity-v3/manifest.ts#L1006) | 放映标题栏显示当前序号、可播放总数和页名，包含显式选中的隐藏页 | [macos-presentation-parity](../packages/editor/tests/macos-presentation-parity.test.ts) | 通过 |
