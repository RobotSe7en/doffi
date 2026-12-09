# 工作台与请求／提案闭环

R1-09 在已有预览、选择和批注交互上增加多批注请求、宿主交接、固定提案导入、候选差异及整批应用。普通 JavaScript 和可选 React 包装使用同一界面。文档源、事务、锚点及历史仍由 `core` 会话管理；模型执行、身份和正式存储由宿主负责。

## v3 SDK 公共工作台

阶段 2 的公共工作台以 DOM 为权威实现，React 复用相同挂载函数。原有 `WordEditor`／`WorkbookEditor`／`PresentationEditor` 保持不变。普通 JS 入口没有 React、Office 或 Node 依赖；样式随 JS 输出，按 Document／ShadowRoot 单次注入。

```ts
import { mountWordV3Workbench } from "@doffi/editor";

// 会话与文件字节由宿主授权、创建和管理。
const workbench = mountWordV3Workbench(container, {
  session,
  title: "协作.docx",
  mode: "readonly",
  fonts: hostFonts, // 宿主授权的 WordWebFont 定义，按需加载。
  hostActions: { onOpen: chooseFile, onExportNative: saveDocx },
});
await workbench.ready;
workbench.update({ title: "新标题.docx", mode: "edit" });
if (workbench.commands().find(command => command.id === "bold")?.enabled) {
  await workbench.executeCommand("bold"); // 用户有选区时执行；不可用命令明确拒绝。
}
await workbench.dispose(); // 默认保留宿主会话。
```

工作簿与演示文稿的调用形式是 `mountWorkbookV3Workbench(container, session, options)` 和 `mountPresentationV3Workbench(container, session, options)`。通过 `commands()`／`subscribeCommands()` 读取选区、只读、IME、在途与卸载状态；未知或禁用命令以 `InvalidOperation` 拒绝。`setTab()`、`setMode()`、`update()` 增量更新 chrome。宿主可通过 `contextualTabExtensions` 的 `isVisible()` 和 `contextMenuExtensions` 注册真实功能，SDK 不放置尚未实现的选项卡。

React 入口的三个 `*Workbench` 接收同名选项及 `session`、`onWorkbenchChange`、`onEditorChange`；`title`／`mode`／`busy`／`activeTab`／`hostActions`／`className`／`fonts`／`missingFonts` 可响应更新，不重建会话或画布。省略 `mode` 时由工作台管理模式；传入 `mode` 的宿主用 `onModeChange` 回写。构造期的画布、资源与扩展配置随会话挂载；工作台字体菜单的 `fonts`／`missingFonts` 增量更新不重建画布，省略已传入的字体配置时清空菜单的宿主配置，React 卸载始终保留外部会话。三组件可在无 DOM 的 Node 环境 SSR。

原生、PDF／PNG、打开和新建由 `WorkbenchHostActions` 连接宿主；未配置的操作禁用并显示原因。Word 默认内置系统打印与打印预览，使用目标文档中的实际 Shadow DOM，支持显式页数、节点和排版预算。工作簿和 PPT 的 `onPrint` 应先同步打开窗口，再等待 `workbench.flush()`，以保留浏览器用户手势；普通导出回调调用前已经提交草稿。工作簿的可撤回 Agent 任务 ID 通过 `agentRunIds`／`setAgentRuns()` 由宿主显式提供。

公共控件均从普通 JS 入口导出，样式在所属 Document／ShadowRoot 中隔离注入，ID 使用 `createWorkbenchId()`，LAN HTTP 不需要 `crypto.randomUUID()`：

| 组件 | 接入与行为 |
| --- | --- |
| `createWorkbenchComboBox(parent, options)` | `options` 接收数组或读取函数；`commit` 应用一个值，`section` 分组，`onHover(value|null)` 做可逆视图预览；`fonts` 提供授权字体，`missingFonts` 仅提示且保留源字体名。支持筛选、键盘、60 ms 防抖字体样本与显式用户触发的可选本机字体枚举；返回 `update`、`setValue`、`setOptions`、`setDisabled`、`open`、`close`、`dispose`。 |
| `parseOfficeFontSize(kind, raw, surface?)` | Word 中文初号～八号及 1～1638 pt／0.5 步长；Excel 1～409／0.5；PPT Ribbon 1～3600／0.1、字体对话框 1～4000／0.1。非法输入返回 `undefined`，不截断或近似。 |
| `createWorkbenchColorMenu(parent, options)` | 动态 10×6 主题色矩阵、标准色、15 色 Word 突出显示、自定义 hex／颜色输入与自动／无颜色／无填充；分裂按钮保留最近应用色，`onHover(color|null)` 不写文档。“自动”沿用冻结 V1 的默认黑色（`#000000`）语义。 |
| `attachWorkbenchFieldList(input, values, signal?, fontPreview?)` | 给原生属性输入框附加可筛选列表，保留输入框身份；释放后恢复原始 ARIA 属性和 DOM 位置。 |
| `createWorkbenchDockedPane(document, options)` | `body` 放置格式内容，`show`／`close`／`dispose` 管理生命周期；同一容器同侧互斥，关闭或 Esc 恢复焦点，卸载不触发文档修改。 |
| `createWorkbenchGroup(parent, label, launcher?)`、`createWorkbenchSplitButton` | 启动器和主按钮使用 `{id,target}` 连接统一命令状态，菜单项仍执行同一事务命令。 |
| `createWorkbenchDialog(document, options)` | 支持 `width`、`extraFooterButtons`、多页签与异步提交；`selectTab`／`setTabDisabled`／`setTabHidden` 控制页签，隐藏页签中的非法字段会自动切页并聚焦。 |

预览回调必须在关闭、失焦、Esc、提交、滚动、IME 开始和卸载时还原；回调属于视图层，不能写 Kernel、增加 Undo 或改源字体名。上传／粘贴图片仍由宿主授权字节，经格式校验与 CAS 资源入口处理。

阶段 3 的日常格式入口继续通过 `commands()` 和 `executeCommand(id)` 暴露，属性窗口先编辑草稿，确认后提交一个事务和一个 Undo 步骤。菜单和窗口的命令状态跟随当前选区、混合格式、只读、IME 与异步在途状态；不能执行时提供原因。

| 格式 | 工作台入口与命令示例 |
| --- | --- |
| Word | 开始页提供字体／中文字号、颜色、字符效果、段落、样式库、列表与格式刷。`font-dialog` 打开字体双页签，`paragraph-dialog` 打开段落三页签，`tabs-dialog` 设置制表位，`paragraph-borders` 设置边框和底纹；`styles-pane`／`list-pane` 管理样式和编号，`paste-special` 提供五种选择性粘贴。`format-marks` 是视图开关，格式刷单击一次、双击连续、Esc 退出。 |
| Excel | 开始页提供字体、对齐、数字、命名单元格样式、单元格结构、填充与清除。`format-cells` 打开六页签设置单元格格式，`decimal-increase`／`decimal-decrease` 调整小数位，`named-style-new` 新建原生命名样式，`sheet-manager` 管理移动、复制和可见性；`fill-down`／`fill-right`／`fill-up`／`fill-left` 与 `fill-series` 填充，`clear-all`／`clear-contents`／`clear-formats` 清除。同步格式应用保留 1024 格上限，超限显示明确提示。 |
| PowerPoint | 开始页支持文字选区及未进入文字编辑态的单个／多个文本对象整体格式。`font-dialog` 提供字体、字符间距双页签，`paragraph-dialog` 设置段落和文本框布局；`text-bullet`／`text-numbering` 设置列表，`text-level-down`／`text-level-up` 调整级别，`text-align-*` 设置水平对齐，`line-spacing`／`text-anchor` 打开行距和垂直对齐菜单。 |

Word 高级东亚排版和文本效果、Excel 局部单元格富文本及规则／表的复杂结构组合、PPT 文字方向／分栏／高级列表与母版深层继承仍按迁移清单保留给后续阶段。

范围和当前源验证见 [V1 → v3 迁移清单](v3-feature-migration.md)。下面 R1-09 内容保留为 V1 历史设计，不是当前 v3 的公共 API，也不表示阶段 5～8 的宿主请求／提案 UI 已恢复。

## 核心 API

`createDocumentSession(model, options)` 返回 `DocumentSession`，包含原有 `DocumentEditingSession` 方法及以下入口：

```ts
const request = session.buildInteractionRequest({
  annotationIds: ["a-summary", "a-heading"],
  supportedOperations: ["replaceText", "setStyle"],
});
const candidate = session.prepareProposal(request, proposal);
// candidate.preview、changes、changedAnnotationIds 供查看；准备不会改变文档。
session.commit(candidate);
// 拒绝时使用 session.discard(candidate)。
```

请求包含当前修订下开放批注的冻结副本。文字所在行内节点提升到完整区块；父子区块重叠时合并，并保持文档顺序。原生富批注包含完整批注正文。空白区域提供所属容器的完整子树。当前采用保守上下文：保留有序的全部样式、解释区块需要的完整元数据以及当前包内可用资源描述，资源字节不进入请求。

默认 `DEFAULT_INTERACTION_LIMITS` 为 4 MiB 请求 JSON、10,000 个具有稳定身份的源节点及 256 个资源描述。`limits: { maxBytes, maxNodes, maxAssets }` 可整体覆盖；各项必须为正安全整数，最终请求还受会话文档包大小预算约束。超限明确失败，不截断子树、不丢弃已选批注。生成请求不创建修订、历史或文档变更事件。

`prepareProposal` 验证版本、文档及请求关联、当前修订、批注副本、完整源区块、样式／元数据／资源和操作子集。操作目标必须位于请求完整子树内；HTML 仍通过原事务解析及安全校验。请求可 JSON 保存后传回；相同文档 ID 不提供访问授权，宿主负责绑定主体和会话。

应用有效内容变化时，提案声明已处理且映射有效的批注与内容在同一修订、同一撤销步骤中提交。未声明批注保持开放；映射失败的目标保留 `needs_reanchor`。空提案或没有净内容变化的提案不自动解决批注、不推进修订，也不清除重做历史。旧请求、旧提案和旧候选均按修订拒绝；查看旧差异不表示可以应用。

## 普通 JavaScript 挂载

```ts
import { mountDocumentWorkbench } from "@doffi/editor";

const view = mountDocumentWorkbench(container, session, {
  onSubmitAnnotations: async (request) => host.submitDocumentRequest(request),
  onError: (error) => host.showError(error),
});
// 宿主取得对应原请求及返回产物后：
view.loadProposal(request, proposal);
// 宿主销毁自己的界面；session 仍由宿主管理。
view.dispose();
```

界面提供开放批注复选、生成请求、下载请求 JSON、统一提交、提案 JSON 文件导入、逐处差异、候选预览、整批应用及拒绝。内容差异显示前后文字，并可展开查看结构和样式。应用后的文档包下载由宿主通过 `session.serialize()` 和 `office` ZIP 入口完成。

公开视图保留 `selection/fonts/setMode/setZoom/openWordNavigation/focusAnnotation/ready/dispose`，并提供 `request/buildRequest/submitAnnotations/loadProposal/applyProposal/rejectProposal`。宿主可用 `await view.setEditing(true)` 切换正文输入，通过 `executeTextCommand` 执行字号、字重、斜体、下划线、文字颜色或左／中／右对齐；编辑命令复用正文输入的选区、事务和撤销历史，未进入编辑或输入法组合期间明确拒绝。Word 的 `find`、`outline`、`wordCount` 查询也可在预览模式执行；`openWordNavigation(action)` 随当前视图打开对应面板，不改变文档或历史。`formatState()` / `onFormatStateChange` 报告当前文字与混合格式；`clipboard("copy" | "cut" | "paste")` 复用原生输入的安全序列化，浏览器不允许读取剪贴板时可使用键盘粘贴。`updateFields()` 显式更新页码与目录。`ready` 等待当前正文及候选预览。卸载释放监听、候选、预览及资源 URL，不销毁外部会话；晚到提交和文件读取结果不重新挂载界面。

工作台一次审阅一个候选；应用或拒绝当前提案后再生成新请求或载入下一份提案。界面在审阅期间禁用对应入口，公开 API 也返回明确的 `InvalidOperation`，保留当前候选。该流程只需一个候选的数量及字节预算，不会叠加未提交候选。

`onEvent` 提供 `selectionChanged`、`annotationsSubmitted` 和 `proposalReady`。提交事件表示宿主成功接受交接，不表示模型执行完成或文件已保存。宿主提交失败返回 `HostSubmissionFailed`，文档与批注不变；未配置提交回调时仍可下载请求。

## React 与 Playground

可选入口 `@doffi/editor/react` 导出 `DocumentWorkbench`，接受 `session`、工作台选项及 `onViewChange`。会话由宿主创建和释放；普通入口不导入 React，非 React 消费者不需要安装 React。回调变化通过最新引用传递，不重建文档视图；会话及上下文配置变化才重新挂载。

同一入口导出 SDK 自带的 `OfficeWorkspace`、`OfficeTitleBar`、`OfficeRibbon`、`OfficeStatusBar`、相应 Props、`OfficeActions` 和 `OfficeIcon`。`OfficeWorkspace` 组合标题栏、功能区、内容容器和状态栏；Playground 使用同一组件。字体框、菜单、图标、禁用状态和作用域样式随 SDK 提供，不需要复制 Playground 组件或引入它的 CSS。`mode: "edit" | "preview"` 控制界面：预览下默认收起“开始”的编辑面板，禁用编辑标签，仍可打开文件、审阅和视图面板。样式与导航身份按组件实例隔离，支持一个页面挂载多个工作台。普通 JavaScript 的原有 DOM 工作台继续可用；React UI 不改变普通入口的依赖。

```tsx
import { DocumentWorkbench, OfficeWorkspace } from "@doffi/editor/react";
import type { OfficeWorkspaceProps } from "@doffi/editor/react";
import type { DocumentSession } from "@doffi/core";

export function WordHost({ session, chrome }: {
  session: DocumentSession;
  chrome: Omit<OfficeWorkspaceProps, "children">;
}) {
  return <OfficeWorkspace {...chrome}>
    <DocumentWorkbench session={session} appearance="workspace" annotationTrigger="command" />
  </OfficeWorkspace>;
}
```

宿主传入文件名、命令状态、当前格式、缩放及打开／保存／导出回调。两行功能区、字体／字号列表、色板、菜单定位、SVG 图标和格式弹窗由 SDK 提供。Word 样式库按容器宽度收起。普通 DOM 的 Word／PPT 字体与 Excel 单元格格式弹窗共用 Office 对话框样式；取消不写入文档，确认沿用共享事务与历史。标题栏的自动保存仅在宿主提供保存策略时启用。

| `OfficeRibbonProps` 字段 | 责任 |
| --- | --- |
| `kind`、`mode`、`tab`、`onTab` | 文档种类、编辑／预览与当前标签；`kind` 为 `document`、`presentation` 或 `workbook`。 |
| `commands`、`onCommand` | 传入原生视图的命令状态，并执行同一个原生命令入口。 |
| `formatState`、`onTextCommand` | 传入当前格式与类型化文字命令回调；内容和历史仍由 SDK 原生编辑器及核心会话管理。异步工作簿提交完成后才移动字段焦点。 |
| `onObjectFormat` | PPT 对象填充／轮廓回调，调用编辑器 `formatObjects`，一次应用到选中对象。 |
| `actions` | 宿主提供已授权的打开、保存和导出等回调及其可用性；组件不自行读取文件、存储或执行模型。 |
| `layout`／`onLayout`、`zoom`／`onZoom` | 宿主的显示偏好与 SDK 视图控制接线，不创建另一份文档源。 |
| `busy` | 当前模式切换、导入或其他待完成操作的界面状态。 |

正文预览／编辑由工作台的 `await view.setEditing(boolean)` 切换；`editable: false` 隐藏编辑入口。关闭编辑会卸载正文输入及其格式工具栏，保留预览和批注。`await view.settled()` 可在画布可见时等待当前修订的分页；返回预览会自行等待有效分页，隐藏的预览不会随每次输入重复重建。纯读取需求可以直接挂载 `mountDocumentPreview`，不包含编辑工具栏。显示模式和入口可用性不能代替宿主权限控制。

Playground 提供报告协作样例和固定提案，使用公开 React 入口。固定示例提案调整当前请求的关联身份和修订后仍经过完整校验；它只能用于包含相应节点和内容的报告。界面交接给本地演示宿主，不执行模型。测试覆盖双批注请求、提案、应用、撤销重做、文档包下载重开及实际 DOCX 导入语义。

Playground 首页提供三种格式的样例卡片、协作样例和本地文件选择／拖放入口。打开文档后显示快速访问、SDK 的 `OfficeWorkspace` 外框和格式专用画布。Word 默认打开正文编辑，可切回只读预览，模式偏好存于 `doffi:editing`。预览时默认收起正文编辑面板，并保留读取和批注入口。Word 分页视图可按物理页码跳转。PPT 可将幻灯片适应窗口，以及从头或从当前页放映。Excel 缩放保持公式栏和工作表标签的显示尺寸，并调整读取窗口。以上视图操作不产生修订。三种格式的编辑命令沿用各自原生视图的事务和历史。导出位于“文件菜单 → 文件和导出…”，请求与提案位于“审阅”。文档列表默认收起，显示偏好存于 `doffi:library`。SDK 的 `appearance: "workspace"` 提供画布及批注外观。

字体／字号字段接受直接输入，保留当前选区并沿用共享历史；字体／字号菜单和色板由 SDK 提供；字段旁不再显示黄色叹号，字体替代仍保留在 SDK 渲染报告中。已核对行为、修复和剩余差异见 [Office 行为核对](playground-office-behavior-audit.md)。

页面左侧选择区支持单击选择实际显示的一行、拖动扩展至多行、双击选择段落及三击／Ctrl 单击选择正文。换行定位使用当前文本几何与 UTF-16 字符边界，不按固定字符数估算。选择本身不提交修订；后续格式或输入沿用现有事务与历史。表格行选择尚未接入此选择区。

返回首页及文档切换保留各自的会话、修订及撤销历史，刷新页面后清除；不提供正式存储。选择文字／对象／区域后，通过“新建批注”打开非模态批注框；选择本身不弹框，填写和取消不推进修订。批注右栏默认收起，可通过“审阅 → 显示批注”切换，新建批注时也会展开。Playground 不显示修订调试状态；SDK 默认视图仍保留原有状态信息及选择触发批注行为，可用 `annotationTrigger: "command"` 切换为显式命令。窄屏将文档列表改为横向排列，批注卡片移到画布下方；功能区和 Office 画布在各自容器内滚动。开发服务默认监听 `0.0.0.0`，可通过 `pnpm --filter @doffi/playground dev --port 5174 --strictPort` 启动。

[R1-11 富文本输入](rich-text.md)、[R1-12 分页／PDF 渲染](pagination-rendering.md)及 [R1-13 原生 DOCX 导出](docx-export.md)已实现。第一轮历史与延期的宿主验收见[第一轮细则](iteration-1.md)；[第二轮 PPT](iteration-2.md)已实现格式操作、只读依赖、全局作用域及批注回复，见[PPT 工作台](presentation-workbench.md)。当前进入[第三轮 Excel](iteration-3.md)，工作簿协作尚未实现。

Playground 的 DOCX／PDF 下载、修订守卫、导出报告及独立打包消费验收见 [Word 闭环](word-closure.md)。
