# SDK 架构

应用先准备有写权限的空存储，通过新建函数或原生导入填充它。随后打开格式会话，用编辑器或工作台挂载。输出前等待命令完成并刷新会话，再从同一份已提交存储导出。打开失败时丢弃本次暂存区，保留用户上一份文档。

| 层 | 公开入口 | 责任 |
| --- | --- | --- |
| 核心 | `@doffi/core` | 包清单、资源、操作日志、协作内核、三种格式的会话与投影 |
| 原生文件 | `@doffi/office` | 有界 ZIP、OOXML 和分块包之间的读写，原生保留信息与报告 |
| 展示 | `@doffi/render`、`@doffi/render/contracts` | 页面、网格、幻灯片、打印契约和字体诊断 |
| 交互 | `@doffi/editor`、`@doffi/editor/react` | DOM 控制器、输入和选区、React 工作台与宿主动作 |
| 服务端 | `@doffi/node` | 文件分派、语义读取、候选操作、日志处理、托管 Chromium 输出 |

## 依赖边界

Core 不能依赖 UI、Office 或宿主。Office 和 Render 使用 Core，编辑器读取 Core 和 Render。Node 负责服务端适配。Playground 是调用者，必须经公开入口组合这些能力。

跨包实现只保留 `@doffi/core/internal`，供 Office、Render、Editor 和 Node 使用。这里保留 Word 与演示文稿的 HTML 模型，工作簿只提供列式读取、计算、引用解析和展示等内部工具。Node 仅允许在 Agent 适配器中导入 `createWorkbookReferenceResolver`。工作簿打印合成器由 Render 在包内调用。

公开入口不得转导出内部模块，公开声明也不能经别名或嵌套签名带出内部模型。包导出表提供解析边界，无法替代授权。检查实现见[依赖检查](../scripts/check-boundaries.mjs)和[声明检查](../scripts/check-declarations.mjs)。

## 端到端路径

- **Word** 按正文块、样式和页面故事读取，虚拟画布把来源位置映射到可见片段，输入回到会话。完整分页供精确导航与打印。
- **工作簿** 会话直接读取列式瓦片和范围日志。增量与全量计算、筛选、条件规则和图表共用列式读取视图，绘图、批注和尺寸由展示元数据投影提供。交互端按视口绘制 Canvas。托管 Chromium 通过 `mountWorkbook` 打开一个内联只读会话，用同一份数据和公式结果合成 DOM 打印页与视觉层。详见[渲染与打印](rendering.md)。
- **演示文稿** 以页和对象为编辑目标，渲染时合成主题、母版和版式。共享定义的修改有独立授权。

[数据模型](data-model.md)说明来源身份。[宿主集成](dagent-integration.md)说明谁可以读写以及如何提交。
