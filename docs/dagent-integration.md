# 宿主与 Agent 接入

doffi 提供读取和生成操作的 SDK。模型调用、工具编排、鉴权、存储事务、审阅界面与广播属于宿主。接入一个 Agent 不需要在 SDK 里部署模型服务。

## 读取授权上下文

先限定文档和分块，再用 `readDocumentOutline` 浏览结构或 `readSemanticChunk` 读取目标。精确按页读取需要来自同一文档和版本的分页映射。以下示例的 `chunkId` 已经经过宿主权限检查。

```ts
import type { ChunkPackageStore } from "@doffi/core"
import { readSemanticChunk } from "@doffi/node"

export function readForReview(store: ChunkPackageStore, chunkId: string) {
  return readSemanticChunk(store, {
    chunkIds: [chunkId], maxChunks: 1, maxBytes: 512 * 1024
  }, { concurrency: "scoped" })
}
```

保留返回的 `scope`，只把任务需要的语义数据交给模型。`strict` 校验文档版本，`scoped` 使用宿主保留的读取范围检查相关改动。读取范围自身不赋予写权限。

## 生成候选操作

```ts
import type { ChunkPackageStore } from "@doffi/core"
import {
  buildOpsFromAgentPatch, validateAgentPatchForCommit,
  type AgentPatch, type AgentReadScope
} from "@doffi/node"

export async function prepareSuggestion(
  store: ChunkPackageStore, patch: AgentPatch, scope: AgentReadScope,
  actorId: string, agentRunId: string
) {
  const policy = { concurrency: "scoped" as const, scope }
  const candidate = await buildOpsFromAgentPatch(store, patch, {
    ...policy, actorId, agentRunId, mode: "suggestion_overlay"
  })
  return {
    candidate,
    recheck: (current: ChunkPackageStore) =>
      validateAgentPatchForCommit(current, patch, policy)
  }
}
```

`buildOpsFromAgentPatch` 在隔离会话中产生候选。宿主要把候选和原始请求绑定，在同一个受权事务内重读当前版本、调用 `recheck`、按分支追加操作。任何一步失败就放弃本次提交。成功持久化后才广播对应同步帧。记录参与者、运行 ID 和[审阅结果](editing-protocol.md)，避免在跨租户日志保存原始正文。
