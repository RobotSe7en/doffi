# 编辑、同步与审阅

## 操作和顺序

用户输入经控制器转换为格式命令。`OpEnvelope` 记录 `opId`、`clock`、`chunkId`、`branchId`、`actorKind` 与 `payload`，Agent 操作可带 `agentRunId`。参与者 ID 和递增序列组成操作身份。离线恢复时继续已有序列，不能给两个写入者分配同一个序列空间。

`VersionVector` 按参与者记录进度。宿主追加日志前检查身份、权限与提交前置条件。重放已经接受的操作时遵循内核的合并语义，避免再次用当前投影判断旧条件。撤销和重做经会话发起，保留远端历史。

## 联机

`SyncTransport` 将连接和事件交给宿主。`connect(documentId)` 后发送和接收二进制同步帧，`onSyncFrame` 返回取消订阅函数。`sendPresence` 和 `onPresence` 用于在线状态和光标。离开时取消订阅并断开连接。在线提示可以失效，不能据此判断内容已经落盘。

Node 的 `mergeOpLogs` 和 `compactChunkSnapshot` 可用于日志处理。压实前保存版本边界，写回时保留新增日志。网络重连、广播、身份绑定和持久化确认由宿主实现。

## 建议与直接写入

`main` 存放已提交操作，`sug:<id>` 标识建议分支。人和智能体共享格式命令。建议可供审阅，在接受前与主分支分开保存。切换到 `direct_commit` 需要宿主明确授权。结构提案需要人工复核，共享定义另有权限。

Agent 提交的一批文本修改按数组顺序应用，后续 UTF-16 偏移相对于前序操作后的内容。读集过期时重新读取目标，避免在过期偏移上猜测位置。详细过程见[Agent 接入](dagent-integration.md)。
