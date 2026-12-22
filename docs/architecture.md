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

| 精确子路径 | 仓库内允许来源 |
| --- | --- |
| `@doffi/core/internal` | office、render、editor、node |
| `@doffi/render/internal` | editor、node |

子路径为跨包复用显式列出 JS 与声明文件。公开入口不得转导出它们，公开声明也不能经别名或嵌套签名带出内部模型。包导出表提供解析边界，无法替代授权。检查实现见[依赖检查](../scripts/check-boundaries.mjs)和[声明检查](../scripts/check-declarations.mjs)。

## 端到端路径

- **Word** 按正文块、样式和页面故事读取，虚拟画布把来源位置映射到可见片段，输入回到会话。完整分页供精确导航与打印。
- **工作簿** 按工作表和列式瓦片取数，视口绘制与打印分开。计算桥和打印投影继续复用内部实现。
- **演示文稿** 以页和对象为编辑目标，渲染时合成主题、母版和版式。共享定义的修改有独立授权。

[数据模型](data-model.md)说明来源身份。[宿主集成](dagent-integration.md)说明谁可以读写以及如何提交。
