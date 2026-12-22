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

## 保存与释放

1. 使用[工作台](workbench.md)或会话命令完成编辑。先确认输入法组合和浮动单元格编辑已经提交。
2. 等待异步命令、会话刷新以及宿主自己的持久化确认。用已提交的存储执行[导出](office-codecs.md)。失败时保留可恢复的版本。
3. 关闭时卸载 UI、释放会话和宿主拥有的连接。给 UI 传入外部会话时明确释放责任，避免两个视图同时释放共享会话。
