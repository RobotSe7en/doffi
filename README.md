<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/doffi-logo-on-dark.svg">
    <img src="docs/assets/doffi-logo-color.svg" alt="doffi" width="420">
  </picture>
</p>

<p align="center">
  <strong>让人与智能体，共同编辑同一份文档。</strong>
</p>

<p align="center">
  <a href="#文档"><img alt="中文文档" src="https://img.shields.io/badge/docs-中文文档-blue"></a>
  <a href="https://www.typescriptlang.org/"><img alt="TypeScript" src="https://img.shields.io/badge/TypeScript-3178C6?logo=typescript&amp;logoColor=white"></a>
  <a href="docs/development.md"><img alt="Node.js 24+" src="https://img.shields.io/badge/Node.js-24%2B-5FA04E?logo=nodedotjs&amp;logoColor=white"></a>
  <a href="LICENSE"><img alt="License: AGPL-3.0-only" src="https://img.shields.io/badge/license-AGPL--3.0--only-green"></a>
</p>

<p align="center">
  <a href="#快速开始">快速开始</a> · <a href="#文档">文档</a> · <a href="docs/api-migration.md">API 迁移</a> · <a href="CHANGELOG.md">变更日志</a>
</p>

doffi 是独立的 TypeScript Office SDK。应用可以导入 DOCX、XLSX 和 PPTX，在浏览器里编辑、批注和审阅，导出可继续编辑的原生文件，也可以在 Node 中生成 PDF 或 PNG。

同一份分块数据供编辑器、远端参与者和 Agent 使用。宿主决定用户身份、数据权限、持久化和网络传输。Agent 通过语义读取和候选操作接入，模型执行由宿主负责。

## 快速开始

当前工作区版本为 `0.1.0`，各包暂保持 `private: true`（先通过 GitHub Release 分发源码与打包产物，暂未发布至公共 npm）。请使用 Node.js 24 和 pnpm 10.28.2 在仓库根目录运行。

```sh
pnpm install --frozen-lockfile
pnpm browser:install
pnpm dev
```

打开终端打印的 Playground 地址。可以选择本地文件，也可以在根地址后附加 `?word=1`、`?workbook=1` 或 `?presentation=1`。预览和编辑共用同一个会话。

### 在 Node 中导入并导出

以下函数接收宿主已授权的 DOCX 字节。成功后返回可编辑文件和报告，调用方可以先检查报告再保存。

```ts
import {
  emptyChunkPackage, importOfficeToChunkedPackage, exportChunkedPackageToOffice
} from "@doffi/node"

export async function reopenDocx(bytes: Uint8Array, documentId: string) {
  const store = emptyChunkPackage("document", documentId)
  await importOfficeToChunkedPackage(bytes, store, { kind: "docx", documentId })
  return exportChunkedPackageToOffice(store, { verifyReopen: true })
}
```

工作簿通过 XLSX 导入或已有的列式分块包打开。计算、筛选、图表和[打印](docs/rendering.md)直接读取列式数据。旧版 v1 HTML 工作簿已停止支持，迁移时请使用原始 XLSX。

浏览器接入从[新建和打开会话](docs/document-session.md)开始，随后[挂载编辑器或 React 工作台](docs/workbench.md)。已有调用方先看[API 迁移表](docs/api-migration.md)。

## 文档

| 任务 | 指南 |
| --- | --- |
| 理解 SDK | [架构](docs/architecture.md) · [公共契约](docs/contracts.md) · [数据模型](docs/data-model.md) · [分块包格式](docs/document-format.md) |
| 交互与协作 | [会话](docs/document-session.md) · [工作台](docs/workbench.md) · [编辑协议](docs/editing-protocol.md) · [Agent 集成](docs/dagent-integration.md) |
| 文件与输出 | [Office 编解码](docs/office-codecs.md) · [渲染与打印](docs/rendering.md) · [中文字体](docs/fonts.md) |
| 开发与交付 | [开发指南](docs/development.md) · [测试与性能](docs/testing-performance.md) · [迁移表](docs/api-migration.md) · [变更日志](CHANGELOG.md) · [仓库约定](AGENTS.md) |

历史计划、原生对照、失败记录和旧版指南收录在[归档目录](docs/archive/)。其中的源码位置、API 和机器数据对应当时的提交。

## 许可

版权所有 © 2026 RobotSe7en。第一方代码、文档和示例按 **AGPL-3.0-only** 或另行签订的商业许可提供，详见 [LICENSE](LICENSE)、[NOTICE](NOTICE) 和[商业授权说明](COMMERCIAL-LICENSE.md)。第三方依赖、ECMA 材料及字体保留各自许可。
