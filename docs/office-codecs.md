# 原生 Office 文件

将宿主授权的 `Uint8Array` 和新建的目标存储交给导入函数。成功后用返回的 `manifest` 和 `chunkIds` 打开会话。先等编辑提交，再从存储导出可编辑文件。

| 格式 | 从 `@doffi/office` 导入 | 导出 | 重点检查 |
| --- | --- | --- | --- |
| DOCX | `importDocxToChunkedPackage` | `exportChunkedPackageToDocx` | 原生保留项、批注锚点和无法表达的修订 |
| XLSX | `importXlsxToChunkedPackage` | `exportChunkedPackageToXlsx` | 单元格、公式、工作表、对象和批注 |
| PPTX | `importPptxToChunkedPackage` | `exportChunkedPackageToPptx` | 页面、共享定义、媒体关系和批注损失 |

```ts
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "@doffi/office"
import type { ChunkPackageStore } from "@doffi/core"

export async function inspectRoundTrip(store: ChunkPackageStore, bytes: Uint8Array, documentId: string) {
  const input = await importDocxToChunkedPackage(bytes, store, {
    documentId, unsupportedContent: "preserve"
  })
  const output = await exportChunkedPackageToDocx(store)
  return {
    bytes: output.bytes,
    preserved: input.report.preserved,
    lostAnnotations: output.report.unexportedAnnotations
  }
}
```

DOCX 可选择 `unsupportedContent: "reject"`，PPTX 有 `strict` 和 `compatible` 两种模式。原生保留项可能只能回写或显示占位。发现未知、损坏、超预算输入时向调用方报告失败，避免覆盖原文件。ZIP 条目、解压总量、关系目标和 XML 仍由对应编解码器校验。

浏览器可以把各格式的编解码工作交给 Worker。Node 提供 `detectOfficeKind`、`importOfficeToChunkedPackage` 和 `exportChunkedPackageToOffice`。`verifyReopen` 用于导出后复读，不能代替桌面 Office 的外部验收。固定版面输出见[渲染](rendering.md)。
