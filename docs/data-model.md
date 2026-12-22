# 数据模型

`ChunkManifest.kind` 区分 `document`、`workbook` 和 `presentation`。`documentId` 表示文档，`chunkId` 定位分块，`nodeId` 定位块内对象。保存引用时带上所属文档和版本，避免把另一份文档的同名对象误当作目标。

## 文本与对象

Word 的段落包含带格式的文本和内联对象。选区偏移按 UTF-16 代码单元解释，避免在代理项中间切分字符。段落跨页后有多个页面片段，逻辑节点仍是一份。演示文稿中，同一个共享布局对象可出现在多页，更新前要区分本页覆盖与共享定义。

内核用 `ItemId` 的参与者与序号标识操作或文本项。`item-range` 锚点保留端点、偏向和引用后备文本，`node-item` 关联对象，`cell-coord` 关联工作表坐标。引用文本可供人工判断，不能凭相似文本自动授权修改。

## 工作簿

| 类型 | 适用场景 |
| --- | --- |
| `WorkbookCell` | 列式单元格的值、公式、错误标志与样式 ID |
| `WorkbookSheetDescriptor` / `WorkbookSheet` | 列式工作表描述 / 工作表元数据 |
| `WorkbookSheetRange` / `WorkbookRange` | 带工作表身份的范围 / 纯坐标 |
| `WorkbookFilterState` | 可传递的筛选状态 |
| `WorkbookSharedData`、`WorkbookAssetReference` | 共享定义、资源引用 |
| `WorkbookPackageStore` | 工作簿分块和资源存储 |
| `WorkbookCanvasVisualRule` | Render 画布使用的视觉规则 |

每块覆盖 256 行、32 列。类型、数值、字符串索引和样式索引分别存放。空值使用 `null`，不要把数值零和空单元格合并。会话负责公式、排序与筛选后的投影。

```ts
import type { WorkbookCell } from "@doffi/core"

export function isEmpty(cell: WorkbookCell) {
  return cell.value === null && !cell.formula && !cell.error
}
```

[包格式](document-format.md)说明持久化边界。[编辑协议](editing-protocol.md)说明并发身份。
