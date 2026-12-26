# 公共契约

以各包 `package.json` 的 `exports` 为入口。模块使用 ESM，纯类型请用 `import type`。主入口和 `@doffi/editor/react` 显式列出每个值与类型。`dist` 中出现一个文件并不代表允许深层导入。

| 任务 | 入口与主要类型 |
| --- | --- |
| 新建、读取、修改 | `@doffi/core` 的 `ChunkManifest`、`ChunkPackageStore`、格式会话 |
| 导入、导出 | `@doffi/office` 中各格式的 Options、Result 和 Report |
| 浏览器画布、输出参数 | `@doffi/render`、`@doffi/render/contracts` |
| 直接控制编辑器 | `@doffi/editor` 的三种挂载函数和控制器 |
| 使用功能区与宿主菜单 | `@doffi/editor/react` 的三个 Workbench 组件与实例类型 |
| 服务端输出、Agent 操作 | `@doffi/node`。开发转换中间件独立位于 `@doffi/node/dev` |

## 在输入边界验证

TypeScript 类型在运行时被擦除。对来自宿主的对象使用对应 Schema，收到编码包或原生字节使用对应的解码入口。结构校验通过后，宿主还需要检查文档访问权、版本和资源授权。

```ts
import { ChunkManifestSchema, type ChunkManifest } from "@doffi/core"

export function acceptManifest(value: unknown, authorizedId: string): ChunkManifest {
  const manifest = ChunkManifestSchema.parse(value)
  if (manifest.documentId !== authorizedId) throw new Error("文档身份不匹配")
  return manifest
}
```

Core 的 `schemas/*.json` 按导出表逐个提供，包含资产、文档清单、元数据、锚点、批注和错误等结构。`DocumentManifest` 与分块清单 `ChunkManifest` 的用途不同，不能互相断言。

`WorkbookManifestSchema` 仍可校验清单结构。内部文档模型和默认文档 ZIP 写入接口拒绝结构有效的 v1 HTML 工作簿，返回 `UnsupportedFormat`。结构损坏的清单返回 `InvalidDocument`。现有 XLSX 使用[原生导入](office-codecs.md)，列式工作簿使用 `WorkbookPackageStore`。

## 托管打印契约

`@doffi/render` 与 `@doffi/render/contracts` 均导出 `BrowserRenderBridge` 和 `BrowserWorkbookPackage` 类型。桥接实现必须提供 `mountWorkbook(input: BrowserWorkbookPackage, options?: RenderOptions): Promise<BrowserRenderResult>`。输入包含清单、样式、主题、分块快照与操作日志，以及授权的显示资源。每个分块的快照和日志字段均可选。

旧 `mount`、`paintWorkbookVisuals` 及 `@doffi/render/internal` 已删除。应用通过 [Node 输出接口](rendering.md)提交存储与打印选项。内部读取视图和展示元数据不进入公开声明。

## 变更检查

新增公开能力时同步更新显式出口、声明与[打包消费测试](../tests/fidelity/core-contracts/package-consumption.test.ts)。内部路径和内部实现类型都要经过[两层门禁](../scripts/check-declarations.mjs)。更新已有消费者见[迁移表](api-migration.md)。
