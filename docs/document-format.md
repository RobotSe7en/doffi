# 分块包与交换格式

一个文档由清单、样式、块快照、增量日志、资源和可选的建议分支组成。`ChunkPackageStore` 定义这些对象的读写能力。宿主可以映射到内存、文件或对象存储，且应隔离租户、文档与版本。

## 按需读取

1. 用 `readManifest()` 取得字节，调用 `decodeChunkManifest` 校验。当前清单的 `formatVersion` 为 2。未知版本停止处理并保留原件。
2. 从 `outline` 和 `chunkIndex` 确定要打开的块。`readChunk` 可以返回快照和后续操作日志。快照检查点有独立版本，不能从清单版本推断。
3. `readStyles` 提供样式令牌和主题 CSS。按 `assetIndex` 授权资源并用 `readRange` 读取范围。资源摘要用于标识内容，不能当访问令牌。
4. `writeChunkDelta` 追加操作。压实时用 `commitChunkSnapshot` 提交快照和时钟，避免截掉并发到达的后续操作。建议分支单独读写。

```ts
import { decodeChunkManifest, type ChunkPackageStore } from "@doffi/core"

export async function inspect(store: ChunkPackageStore) {
  const manifest = decodeChunkManifest(await store.readManifest())
  return { kind: manifest.kind, chunks: Object.keys(manifest.chunkIndex) }
}
```

## 离线交换

Node 的 `doffi-chunked-envelope` 版本 1 包含 Base64 编码的清单、块、资源、可选分支以及样式。只在明确的交换边界生成完整信封。日常输入、视口滚动和远端增量继续使用块接口。

```ts
import { readChunkedPackageEnvelope, writeChunkedPackageEnvelope } from "@doffi/node"
import type { ChunkPackageStore } from "@doffi/core"

export async function roundTrip(store: ChunkPackageStore, maxBytes: number) {
  const message = await writeChunkedPackageEnvelope(store, maxBytes)
  return readChunkedPackageEnvelope(message, maxBytes)
}
```

需要在桌面 Office 编辑时使用[原生编解码](office-codecs.md)。
