# 工作台与宿主接入

`@doffi/editor` 提供零 React 的三格式核心编辑器：`mountWordV3Editor`、`mountWorkbookV3Editor`、`mountPresentationV3Editor`。`@doffi/editor/react` 提供 `WordEditor`、`WorkbookEditor`、`PresentationEditor` 薄封装，以及原生 React 实现的完整 `WordWorkbench`、`WorkbookWorkbench`、`PresentationWorkbench`。宿主拥有 Kernel 会话、身份、授权字节、存储与模型执行。

## v3 SDK 公共工作台

Plain JS 工作台与 DOM 控件工厂已退役，源码 `workbench-v3/` 和旧包装 `react-v3/` 均已删除。完整工作台、共享 Office 控件和工作台辅助函数统一从可选 React 入口导入；普通编辑器入口及 core/render/office/node 不依赖 React。React 是 `>=18.2.0 <20` 的可选 peer；SDK 不依赖 `react-dom`。

```tsx
import { useRef } from "react";
import { WordWorkbench } from "@doffi/editor/react";
import type { WordKernelSession } from "@doffi/core";
import type { WordV3WorkbenchInstance } from "@doffi/editor/react";

export function Host({ session }: { readonly session: WordKernelSession }) {
  const workbench = useRef<WordV3WorkbenchInstance | undefined>(undefined);
  return <WordWorkbench session={session} title="协作.docx" mode="edit"
    onWorkbenchChange={value => { workbench.current = value; }}
    hostActions={{ onOpen: chooseFile, onExportNative: saveDocx }} />;
}
declare function chooseFile(): void;
declare function saveDocx(): Promise<void>;
// 回调由宿主实现，处理其获授权的文件和存储。
```

三个工作台通过 props 驱动 `title`、`mode`、`busy`、`activeTab`、`hostActions`、`className`、`fonts` 与 `missingFonts` 更新，保留同一编辑器和画布。省略 `mode` 时由工作台管理；受控 `mode` 变化不回呼 `onModeChange`，用户切换模式时才通知宿主。仅改变其他 props 不重放模式切换，也不干扰 IME、在途模式切换或命令。省略先前传入的字体和缺失字体配置会清空宿主菜单配置；省略 `busy` 恢复空闲。

会话变化后在 effect 中创建新实例，旧实例的迟到 ready 错误不会送入新会话。React 卸载和句柄 `dispose()` 均幂等释放视图、监听、预览、Worker 与临时 URL，并保留外部会话；宿主最后自行释放会话。挂载回调抛错时释放已挂载视图并交给 Error Boundary。三个工作台支持无 DOM 的 Node SSR，render 阶段不读取会话样式；React 18/19 接入共用同一套 API。

统一句柄提供：

| 成员 | 行为 |
| --- | --- |
| `element` / `editor` / `ready` | React 根元素、零 React 底层编辑器及就绪 Promise |
| `commands()` / `subscribeCommands(listener)` | 读取或订阅选区、混合态、只读、IME 与在途命令状态 |
| `executeCommand(id)` | 进入串行命令与事务边界；未知或不可用命令以 `InvalidOperation` 拒绝 |
| `setMode(mode)` / `setTab(id)` | 命令式切换；React 宿主通常通过 props 更新 |
| `dispose()` | 先同步标记已释放，再幂等清理；保留外部会话 |
| Workbook `flush()` / `settled()` / `setAgentRuns(ids)` | 提交输入和公式草稿、等待队列、设置宿主授权的可撤回任务 |
| Presentation `flush()` / `settled()` | 提交外部备注和文本草稿，等待命令与画布 |

旧 `update()` 句柄已移除。宿主可以通过 `contextualTabExtensions` 提供 `render(): ReactNode` 与 `isVisible()`，通过 `contextMenuExtensions` 扩展真实功能。上下文选项卡保持挂载并用 `hidden` 切换；只读时禁用编辑选项卡，默认回到开始并折叠功能区。

## Office 操作样式与共享控件

样式参照冻结 V1 [`react-office`](https://github.com/RobotSe7en/doffi/tree/a0573aacf72074ed021a24d457335e855fabadb9/packages/editor/src/react-office)：40px 标题栏、32px 选项卡、74px 圆角白卡功能区、无 fieldset 外框的分组分隔线、两行紧凑图标与大小按钮层级、固定卡宽且可横向滚动的 Word 样式库、25px 状态栏。Word 工作台隐藏画布内重复的“新建批注”按钮；独立 `WordEditor` 默认保留它，也可配置 `chrome: { newAnnotationButton: false }`。

阶段 4～8 的常规功能区页签、分组、画廊及可由当前表格选区判断的上下文外观已提前展示，未迁移的命令灰色禁用。只有明确等价的当前命令参与执行，未知入口不会按旧 ID 或近似名称转发。Word 在队列／IME 结束后应用最后一次受控模式变更，标题或忙碌状态刷新保留当前页签。

PPT 默认保留完整画布；“视图 → 备注”展开备注区，“开始 → 排列 → 对象属性”或对象格式页签展开检查器。缩略图上的幻灯片操作在悬停／键盘聚焦时显示。Workbook 的已有样式、尺寸和编辑入口收纳于对应下拉菜单，保持事务及撤销语义。

样式在所属 Document／ShadowRoot 中单次 append 注入，使用 `.doffi-wb-root`、`.doffi-wb-menu`、`.doffi-wb-dialog` 作用域。菜单使用 fixed 定位并钳制视口边界；窗口使用原生 `<dialog>` 和 `showModal()`；不需要 portal 或 `react-dom`。Word 的 Alt Key Tips 按实例隔离，支持 1～2 字符，上下文、组合输入和弹窗状态参与门控。LAN HTTP 不要求安全上下文 UUID 或剪贴板 API。

以下公共组件及其 Props 类型从 `@doffi/editor/react` 导出：

| 组件 | 行为 |
| --- | --- |
| `OfficeChrome` | 标题、快速访问、模式、选项卡、功能区、内容与状态栏；自动保存、首页、保存与撤销等快速访问；通过“文件菜单”访问文件操作及宿主额外入口 |
| `RibbonGroup` / `RibbonTool` / `RibbonSplitButton` / `RibbonRow` / `RibbonStack` / `RibbonDivider` | 统一命令状态、选区保护、启动器与两行布局 |
| `OfficeMenu` | 受控菜单、分隔线清理、活动复选菜单项、键盘导航、外部点击／所属根滚动关闭 |
| `OfficeComboBox` | 字体分组、筛选、最近使用、缺字体提示、60ms 防抖加载、显式用户触发本机枚举与可逆悬停 |
| `OfficeColorMenu` | 动态 10×6 主题色、标准色、15 色突出显示、自定义 hex、自动／无色／无填充与最近颜色 |
| `OfficeDialog` | 动态隐藏／禁用页签、全部面板常驻、跨页签非法字段定位、异步提交、关闭重开隔离与焦点恢复 |
| `OfficeFieldList` / `OfficeDockedPane` | 属性字段即时草稿与筛选列表；左／右／浮动停靠、同侧互斥、Esc 关闭 |
| `OfficeIcon` | 共享 SVG 图标；命令文字保留精确 ARIA 名称与 title |

无界面辅助函数包括 `createWorkbenchId`、`createWorkbenchCommandQueue`、`createWorkbenchCommandRegistry`、`parseOfficeFontSize`、`officeSizeLabel`、字号／数字格式预设和 `printWordV3Session`。Word 字号支持中文初号～八号及 1～1638 pt／0.5 步长；Excel 1～409／0.5；PPT 功能区 1～3600／0.1、字体窗口 1～4000／0.1。非法输入不截断或近似。

所有悬停预览只改变视图，关闭、失焦、Esc、组合输入和卸载时清理，不写 Kernel、不增加 Undo、不改源字体名。属性窗口先编辑草稿，确认后经同一事务边界提交，保留单步撤销、混合态和修订冲突检查。

## 文件、打印与日常格式

新建、打开、原生导出、PDF／PNG、返回首页和自动保存通过 `WorkbenchHostActions` 连接宿主。`headerExtras` 接收 ReactNode，显示在标题栏“文件菜单”内；未配置的操作禁用并显示原因。Word 默认提供系统打印／打印预览，使用目标文档中的真实 Shadow DOM，并保留页数、节点和排版预算及 afterprint／URL 清理。Workbook／Presentation 的 `onPrint` 应先同步打开窗口，再等待 `workbench.flush()`，保留浏览器用户手势。

| 格式 | 已迁移的阶段 2／3 入口 |
| --- | --- |
| Word | 字体／段落／制表位／边框底纹窗口、样式库与样式窗格、九级编号和授权 PNG 图片项目符号、格式刷、五种选择性粘贴、查找替换、大纲、表格／图片／链接、批注和修订审阅 |
| Workbook | Canvas 网格、公式栏／名称框、字体／对齐／数字、六页签单元格格式、嵌套命名样式窗口、工作表移动／独立复制／可见性、行高列宽、填充／清除、诊断和建议审阅 |
| Presentation | 虚拟缩略图、单页舞台、外部备注、对象检查器、字体／段落文本布局、表格／图表数据、对象排列、批注与 F5 放映 |

工作簿仍使用两张 Canvas、零单元格 DOM 和有界节点；React 只负责工作台界面。图像上传经宿主授权字节、格式校验和 CAS 资源接口处理。宿主授权的 `agentRunIds` 才进入 Workbook 的单次任务撤回入口。功能和性能证据见 [迁移清单](v3-feature-migration.md)；阶段 4～8 的底层功能、真实 OS IME 与精确旧浏览器／原生 Office 的未验证边界保持原记录。
