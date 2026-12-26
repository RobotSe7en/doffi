# 创建并管理会话

宿主先选择文档 ID 和授权存储。一次新建或导入只使用一个空暂存区，等待初始化成功后再挂载。下面的内存示例适用于最小验证，关闭进程后数据不会保留。

```ts
import { InMemoryChunkStore, createWordDocument, createWordKernelSession } from "@doffi/core"

export async function createDraft(documentId: string, actorId: string) {
  const store = new InMemoryChunkStore({
    formatVersion: 2, documentId, kind: "document",
    outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {}
  })
  const manifest = await createWordDocument(store, { documentId, title: "草稿" })
  const session = createWordKernelSession({
    actorId, store, clientOptions: { inlineFallback: true }
  })
  try {
    await session.open()
    return { manifest, session, store }
  } catch (error) {
    await session.dispose()
    throw error
  }
}
```

`inlineFallback` 显式在当前线程运行。浏览器大文档应部署[对应 Worker](development.md)，为各参与者分配明确身份。恢复既有文档时将原存储传给会话，跳过新建。

## 另外两种格式

```ts
import { createPresentation, type ChunkPackageStore, InMemoryWorkbookChunkStore } from "@doffi/core"
import { importXlsxToChunkedPackage } from "@doffi/office"

export function newSlides(store: ChunkPackageStore, documentId: string) {
  return createPresentation(store, { documentId, size: { unit: "pt", width: 960, height: 540 } })
}

export async function openXlsx(bytes: Uint8Array, documentId: string) {
  const store = new InMemoryWorkbookChunkStore({
    formatVersion: 2, documentId, kind: "workbook",
    outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {},
  })
  const result = await importXlsxToChunkedPackage(bytes, store, { documentId })
  return { result, store }
}
```

对应会话工厂为 `createPresentationKernelSession` 和 `createWorkbookKernelSession`。不要复用其他文档的会话、视口缓存或未提交编辑。

### 工作簿表头与协作

`openXlsx` 返回已导入的存储。将它传给 `createWorkbookKernelSession`，等待 `session.open()` 完成。打开时会话先绑定范围日志，再按瓦片检查智能表标题行。每个标题都必须是与列名一致的常量文本。旧版 HTML 工作簿的迁移见[迁移表](api-migration.md)。

在同一智能表中，可用一次 `setCells` 交换或修改多个标题。事务同步改写结构化引用，保留计算列中手动填入的值和清空的单元格。需要整列替换公式时，通过 `editTable` 修改 `calculatedFormula`。

接受建议时，会话按当前坐标复核表头归属。若建议会让标题与列名不一致，整批建议保持待审。同步时应完整传递结构变更和配套单元格操作。收到 `RevisionConflict` 后重新读取当前状态，再决定如何处理冲突。

## 保存与释放

1. 使用[工作台](workbench.md)或会话命令完成编辑。先确认输入法组合和浮动单元格编辑已经提交。
2. 等待异步命令、会话刷新以及宿主自己的持久化确认。用已提交的存储执行[导出](office-codecs.md)。失败时保留可恢复的版本。
3. 关闭时卸载 UI、释放会话和宿主拥有的连接。给 UI 传入外部会话时明确释放责任，避免两个视图同时释放共享会话。
