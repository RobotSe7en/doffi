# 画布与 PDF、PNG 输出

预览只需要当前视口。Word 的后台分页会逐步修正页数，工作簿只绘制可见网格，演示文稿按页合成。需要固定版面、打印区或精确页号时，从已保存的分块包启动一次输出任务。

```ts
import type { ChunkPackageStore } from "@doffi/core"
import { renderToPdfPng } from "@doffi/node"

export async function exportPreview(store: ChunkPackageStore, signal: AbortSignal) {
  const result = await renderToPdfPng(store, {
    format: "png", pageIndex: 0, scale: 1, timeoutMs: 60_000, signal
  })
  return { mime: result.mimeType, bytes: result.bytes, report: result.report }
}
```

- `format: "pdf"` 输出整份 PDF。PNG 从零开始编号，省略 `pageIndex` 时通过 `pages` 读取多页结果。
- 工作簿打印通过 `workbook` 传入 `WorkbookPrintSettings`。沿用现有打印投影和分页实现，调用者无需构造旧只读模型。
- 用 `webFonts` 对齐[字体](fonts.md)。保留报告和 Chromium 版本，排查缺字、页数、物理尺寸和裁剪差异。
- 宿主为每个任务设置输入、输出、像素和时间预算，使用 `AbortSignal` 取消。服务端单次任务使用独立的托管 Chromium。执行文件位置和字体加载器只由可信宿主提供。

`@doffi/render/contracts` 提供输出契约。基于浏览器内部脚本的桥接函数只服务于渲染任务，应用应通过对应公开入口调用。
