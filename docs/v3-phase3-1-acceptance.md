# Workbook v3 Sub-Phase 3.1 验收

基线：`cdd144b`（`feat/docx-perf-ux@714b72a` 的共享契约提交）。蓝绿实现仅新增 `core/workbook-v3`、`office/xlsx-v3`、对应测试和本阶段基准；V1算法与共享入口未修改。公共入口和静态Worker打包由主代理合入后统一接线。

## 核心与 Worker 检查

256×32 稀疏列式Tile、稳定字符串/样式池、BitSet、Fenwick、固定平面二进制快照和可转移视口帧。空格无Tile；公式数组按需分配；仅变更格有LWW印记。快照冷加载直接进入轻量解码器，一次隔离宿主可变字节后使用typed views，无通用CRDT大数组或递归Zod克隆。

`WorkbookKernelSession` 可明确选择inline或宿主注入的真实Worker。Worker拥有整份列式内核；存储/可选同步transport保留宿主侧，通过有界反向RPC供给授权字节。Node worker_threads回归验证实际异线程编辑、公式、排序/typed筛选和viewport ArrayBuffer转移。默认Worker路径为静态workbook-worker.js（宿主可覆盖URL/factory）；Node/显式主线程需clientOptions.inlineFallback=true。无隐式网络服务。

复用第一方公式解析、依赖矩形索引、scalar函数、1900日期、显示locale和sort/cut引用重写。冷公式依赖按需加载。Undo/revert用新操作补偿，并跳过已被后续操作覆盖的格或筛选值；建议采纳/拒绝决策参与同步。握手只发versionVector，回包按缺失版本过滤并分批发送。

## 原生往返检查

SAX逐单元格直接落Tile；未生成HTML单元格表格。原生高级对象/批注通过既有第一方映射器读取为nativeMetadata与有界auxiliaryContent；不绕行V1单元格包。复用既有ZIP安全边界、OOXML工作表扫描/样式/共享公式/元数据读取器。原生ZIP各part通过XML与媒体预检后存CAS，未编辑对象/样式/图表字面量/条件规则/经典和现代批注均逐字节保留。导出仅替换变更格记录，保留原始sheet其余字节和其它parts。

11份代表fixture逐part字节一致性，SAX共享字符串总引用/unique声明及整数索引保留既有严格检查，错误声明在CAS写入前失败，以及编辑→公式→范围排序/Undo→筛选→导出→现有第一方importXlsx重开、cut部分范围公式精确片段、危险XML和命名空间补格均有回归。

## 筛选、计算缓存与排序闭环

Typed筛选是单条LWW事务，支持有界差量协作、补偿Undo/Redo、Agent建议采纳及direct_commit撤回；持久化筛选条件后，冷开仍只读首Tile。位图与Fenwick是派生状态，加载新Tile或编辑受影响行时局部更新。导出复用第一方autoFilter writer，写原生行隐藏来源标记与_FilterDatabase名称；清除及Undo后可由既有importXlsx重开。SUBTOTAL随当前筛选重算。

派生公式缓存单独跟踪dirty坐标，不伪造内容LWW印记；导出先完成必要加载与重算，再写当前公式缓存。回归明确覆盖原生A1=1/B1=A1+1缓存2，单独编辑A1=99，导出重开B1=100。工作簿同时设置auto/fullCalcOnLoad/forceFullCalc；范围型图表缓存通过该明确重算标记交给原生Office刷新，导出report如实标注，未声称旧chart XML缓存已同步改写。原生literal向量字节保持其唯一来源。

排序保留数值TypedArray比较快路径；混合类型遵循既有第一方规则：空格双向末尾、错误稳定相等、NFC、忽略撇号/连字符、locale与大小写规则。中文及混合值回归对照既有editor比较器；排序范围外公式地址保持，cut引用保留精确片段。

## 子线定向验证

独立worktree执行 `pnpm exec vitest run packages/core/tests/workbook-v3-*.test.ts packages/office/tests/xlsx-chunk-roundtrip.test.ts --reporter=dot`：**4文件、42项通过**，含真实Node Worker。core构建和不改共享入口的临时public声明映射下office类型检查通过。全量工程/兼容/V1回归及真实容量由主代理最终集成源串行执行，不把子线定向测试替代整体门禁。

## 性能与范围

由主代理串行运行 `node scripts/phase3-1-workbook-benchmark.mjs`。脚本固定500,000×20真实填充值，含5000个独立公式（前5000行T列各引用本行A列），逐Tile落磁盘，实际Worker冷开只读首Tile；全量预热耗时另列，随后测排序置换、筛选、视口、编辑/Undo/Redo。计数spy插入真实assetDigest实现，非估算常数。脚本写原始JSON并把本次实测追加到本文。

高级对象原生语义通过CAS原件保留；本阶段尚无Canvas 2D高级对象展示/编辑UI（属3.2及以后）。未运行Excel/WPS实机，不作此类声明。未以简单往返扩大为原生未知内容的完整语义可编辑性验收。全部工程与容量结果以主代理最终源串行运行记录为准。
