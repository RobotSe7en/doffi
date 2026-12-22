# Workbook v3 Sub-Phase 3.1 验收

基线：`cdd144b`（`feat/docx-perf-ux@714b72a` 的共享契约提交）。蓝绿实现仅新增 `core/workbook-v3`、`office/xlsx-v3`、对应测试和本阶段基准；V1算法与共享入口未修改。公共入口与classic静态Worker已由主代理在 `a77576f` 统一接线；Playground实际浏览器Worker完成编辑、重算与Transferable投影检查。

## 核心与 Worker 检查

256×32 稀疏列式Tile、稳定字符串/样式池、BitSet、Fenwick、固定平面二进制快照和可转移视口帧。空格无Tile；公式数组按需分配；仅变更格有LWW印记。快照冷加载直接进入轻量解码器，一次隔离宿主可变字节后使用typed views，无通用CRDT大数组或递归Zod克隆。

`WorkbookKernelSession` 可明确选择inline或宿主注入的真实Worker。Worker拥有整份列式内核；存储/可选同步transport保留宿主侧，通过有界反向RPC供给授权字节。Node worker_threads回归验证实际异线程编辑、公式、排序/typed筛选和viewport ArrayBuffer转移。默认Worker路径为静态workbook-worker.js（宿主可覆盖URL/factory）；Node/显式主线程需clientOptions.inlineFallback=true。无隐式网络服务。

复用第一方公式解析、依赖矩形索引、scalar函数、1900日期、显示locale和sort/cut引用重写。冷公式依赖按需加载。Undo/revert用新操作补偿，并跳过已被后续操作覆盖的格或筛选值；建议采纳/拒绝决策参与同步。握手只发versionVector，回包按缺失版本过滤并分批发送。

## 原生往返检查

SAX逐单元格直接落Tile；未生成HTML单元格表格。原生高级对象/批注通过既有第一方映射器读取为nativeMetadata与有界auxiliaryContent；不绕行V1单元格包。复用既有ZIP安全边界、OOXML工作表扫描/样式/共享公式/元数据读取器。原生ZIP各part通过XML与媒体预检后存CAS，未编辑对象/样式/图表字面量/条件规则/经典和现代批注均逐字节保留。导出仅替换变更格记录，保留原始sheet其余字节和其它parts。

11份代表fixture逐part字节一致性，SAX共享字符串总引用/unique声明及整数索引保留既有严格检查，错误声明在CAS写入前失败，以及编辑→公式→范围排序/Undo→筛选→导出→现有第一方importXlsx重开、cut部分范围公式精确片段、危险XML和命名空间补格均有回归。

## 筛选、计算缓存与排序闭环

Typed筛选是单条LWW事务，支持有界差量协作、补偿Undo/Redo、Agent建议采纳及direct_commit撤回；持久化筛选条件后，冷开仍只读首Tile。位图与Fenwick是派生状态，加载新Tile或编辑受影响行时局部更新。导出复用第一方autoFilter writer，写原生行隐藏来源标记与_FilterDatabase名称；清除及Undo后可由既有importXlsx重开。SUBTOTAL随当前筛选重算。

派生公式缓存单独跟踪dirty坐标，不伪造内容LWW印记；导出先完成必要加载与重算，再写当前公式缓存。回归明确覆盖原生A1=1/B1=A1+1缓存2，单独编辑A1=99，导出重开B1=100。范围型图表导出复用第一方引用解析与拓扑计算，从当前Tile即时更新numRef/strRef缓存，包含系列名称、类别、数值及公式结果，保留UTF-8/UTF-16编码与补充平面字符的源偏移；只替换缓存的原始XML切片，不重写整个图表。原生numLit/strLit向量（含混合图表中的literal）逐字节保留其唯一来源。无法解析的引用、无法计算的公式或超出点数/元数据预算的缓存明确失败，不返回静默旧值。工作簿仍保留auto/fullCalcOnLoad/forceFullCalc作为原生后续编辑提示，report的updatedChartReferences/updatedChartPoints记录本次即时更新，chartCachesRequireRecalculation=false。

排序保留数值TypedArray比较快路径；混合类型遵循既有第一方规则：空格双向末尾、错误稳定相等、NFC、忽略撇号/连字符、locale与大小写规则。中文及混合值回归对照既有editor比较器；排序范围外公式地址保持，cut引用保留精确片段。

## 子线定向验证

独立worktree执行 `pnpm exec vitest run packages/core/tests/workbook-v3-*.test.ts packages/office/tests/xlsx-chunk-roundtrip.test.ts --reporter=dot`：**4文件、47项通过**，含真实Node Worker。80Tile批量回归实测并发不超过既定16，保留64反向RPC硬上限；没有放宽maxPending，也未运行容量压测。core构建和不改共享入口的临时public声明映射下office类型检查通过。全量工程/兼容/V1回归及真实容量由主代理最终集成源串行执行，不把子线定向测试替代整体门禁。

## 性能与范围

由主代理串行运行 `node scripts/phase3-1-workbook-benchmark.mjs`。脚本固定500,000×20真实填充值，含5000个独立公式（前5000行T列各引用本行A列），逐Tile落磁盘，实际Worker冷开只读首Tile；全量预热耗时另列，随后测排序置换、筛选、视口、编辑/Undo/Redo。计数spy插入真实assetDigest实现，非估算常数。脚本默认只写原始 JSON；显式 `DOFFI_UPDATE_ACCEPTANCE=1` 才更新本文基准段，并保留 `<!-- integrated-engineering -->` 及其后的全部内容。

高级对象原生语义通过CAS原件保留；本阶段尚无Canvas 2D高级对象展示/编辑UI（属3.2及以后）。未运行Excel/WPS实机，不作此类声明。未以简单往返扩大为原生未知内容的完整语义可编辑性验收。全部工程与容量结果以主代理最终源串行运行记录为准。

## 内存优化与失败证据

首次实际容量的Worker `heapUsed + external`采样峰值为364.482MB，超过350MB；[失败原始数据](../evidence/v3-phase3-1/memory-before.json)保留。`e8cf7ed` 消除已转移Tile帧的第二份背板，只在真实Worker完整帧接收边界发放一次性所有权；普通／inline／partial decoder仍隔离宿主字节并执行完整轻量验证。公式复用模板AST和稳定块描述，只更新可见性相关依赖；无受影响公式时不创建求值器。Worker元数据只在manifest、加载集或建议版本变化时发送。

[分配回归](../../packages/core/tests/workbook-v3-allocation.test.ts)和[Worker回归](../../packages/core/tests/workbook-v3-worker.test.ts)覆盖真实80Tile零snapshot slice、宿主字节隔离、非法帧、普通公式过滤不重建、直接／defined-name SUBTOTAL依赖和值、公式修改／删除、相同数量但审阅状态变化的建议、flush与增量元数据。既有第一方AGGREGATE当前返回unavailable；测试验证其可见性依赖会重新送算，不伪造函数数值支持，也未改V1函数库。

首次优化重测通过，采样327.490MB；[完整样本](../evidence/v3-phase3-1/optimized-first.json)保留。最终顺序验收数据见下表。全部使用原500,000×20数据、5000公式、原门槛、原5ms采样，不调用GC或改变isolate限制。完整进程RSS包含host准备与Worker，始终单列，未将其称为小于350MB；350,000,000字节门槛针对Worker堆与external计费内存，采样不会证明同步阻塞内部瞬时峰值。

<!-- phase3-1-benchmark -->
## 500,000 行 × 20 列独占实测

运行：2026-12-04 16:46:06 +08:00；公式 5000 个（前5000行T列各引用本行A列；单格编辑重算是增量微基准，不泛化为所有公式容量）；actual node:worker_threads; transferable host storage RPC。host快照准备 261.70 ms（计时外，逐Tile落磁盘）。冷开仅 1 个Tile；全量预热 121.55 ms 单列报告。排序指标为已加载列式数据生成置换表，物理范围排序事务另有正确性回归，未冒充50万行原地重写性能。

| 指标 | 实测 | 门槛 |
| --- | ---: | ---: |
| 冷开 / ms | 84.157 | <500 |
| 编辑+公式重算 / ms | 5.583 | <50 |
| 排序置换 / ms | 58.829 | <300 |
| 筛选 / ms | 38.980 | <300 |
| 50×20 Worker视口帧含RPC / ms | 0.470 | <5 |
| Worker采样峰值heapUsed+external / MB | 327.468 | <350 |
| Worker采样峰值ArrayBuffers / MB | 17.084 | 如实列出 |
| 进程RSS采样峰值 / MB | 529.007 | 含host与Worker |
| 热路径真实assetDigest spy | 0 | 0 |

结果：**通过**。内存为5ms采样峰值；Worker external包含ArrayBuffer，未重复相加。原始JSON：[metrics.json](../evidence/v3-phase3-1/metrics.json)。

<!-- integrated-engineering -->
## 最终集成工程检查

最终运行时代码 `af42e2f`：包构建、边界、ES2019／旧浏览器静态兼容、工具类型（Node编译器heap 8GiB）和Playground构建通过。完整测试 406 文件、4,451 通过、2项起点已有失败、零跳过；新增功能无失败。4项独立packed消费全部实际执行通过。完整命令、两个基线失败、各线commit、公共入口与三线原始证据见[三线本地验收](v3-parallel-acceptance.md)。整体测试退出1，未宣称全库全绿。


## Wave A.5 审计修复（2026-12-04）

在线收到 opBatch 后不再回发 stateVector；握手补发缺失操作后仅在对方至少一个 actor 的 seq 严格领先时发送本地向量，移除 peerVectors 回显缓存。双在线单格编辑严格断言 1 个 opBatch、0 个 stateVector；双端断线各自编辑后，仅由一端发起向量即可双向补齐。

构造时缓存未隐藏基础行高，筛选不再逐行 `rowDimensions.find`；状态或有效行高不变不写 Fenwick。100,000 行／2,000 段自定义行高的筛选与清除合计必须 <200ms，且逐行恢复精确；另覆盖原生隐藏行不写及自动测量／最低默认行高恢复。viewport 循环外复用表与位图。操作提交保留严格信封、有限普通数据、循环／预算与整批预检，但不为丢弃结果序列化 OpLog；显式 flush 才写增量。manifest 字节缓存隔离宿主读取，所有 manifest 变更均置脏；已验证的自定界 delta 原字节直接拼接。

工作表与共享字符串通过 SAX 成功验证后记录 part 路径，最终保留检查跳过其全树重建；其他 XML／rels／VML 仍严格验证，错误源继续在任何 CAS 写入前失败。回归用真实 validateXml spy 核对流式与剩余 part 边界。

最终 Core 定向 7 文件／62 项、Office 定向 3 文件／70 项均通过（包含其他两线指定文件）。默认基准不修改受控文档，显式更新保留集成段；500,000×20／5,000 公式串行重测与证据见 [Wave A.5 集成记录](v3-parallel-acceptance.md#wave-a5-审计修复验收2026-12-04)。没有修改 V1 或放宽原门槛。
