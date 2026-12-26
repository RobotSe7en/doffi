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
- 工作簿打印通过 `workbook` 传入 `WorkbookPrintSettings`，默认按顺序打印所有可见工作表。可在 `sheets` 中指定工作表，用 `areas` 覆盖该表保存的打印区域。
- 用 `webFonts` 对齐[字体](fonts.md)。保留报告和 Chromium 版本，排查缺字、页数、物理尺寸和裁剪差异。
- 宿主为每个任务设置输入、输出、像素和时间预算，使用 `AbortSignal` 取消。服务端单次任务使用独立的托管 Chromium。执行文件位置和字体加载器只由可信宿主提供。

## 工作簿公式与媒体

`workbook.formulaValues` 默认为 `"current"`。打印前执行一次全量计算，打印区域或图表缺少所需的当前结果时会返回 `UnsupportedFeature`。选择 `"cached"` 可按保存的公式缓存打印，页面带有未重算提示。报告中的 `formulaValues` 记录实际模式，`formulaCells` 按 `valid`、`imported`、`stale`、`unavailable` 统计打印的公式单元格。

Node 在启动浏览器前检查输入预算，对照清单校验并去重 `shared.assets` 声明的 PNG、JPEG 和 WebP。保留供原生导出的 XML 部件不作为显示资源传输。

[托管打印桥](contracts.md)通过一次 `BrowserRenderBridge.mountWorkbook` 传入工作簿分块包。Chromium 在一个内联只读会话中加载跨表依赖和日志生成的瓦片。单元格、过滤结果、条件格式、图表、数据条和图标集共用同一份读取视图和计算上下文。DOM 分页保留 PDF 可选文本。任务结束时释放页面、字体和会话。
