# Workbook v3 Sub-Phase 3.1 验收

基线：`cdd144b`（`feat/docx-perf-ux@714b72a` 的共享契约提交）。蓝绿实现仅新增 `core/workbook-v3`、`office/xlsx-v3`、对应测试和本阶段基准；V1算法与共享入口未修改。公共入口和静态Worker打包由主代理合入后统一接线。

## 核心与 Worker 检查

256×32 稀疏列式Tile、稳定字符串/样式池、BitSet、Fenwick、固定平面二进制快照和可转移视口帧。空格无Tile；公式数组按需分配；仅变更格有LWW印记。快照冷加载直接进入轻量解码器，一次隔离宿主可变字节后使用typed views，无通用CRDT大数组或递归Zod克隆。

`WorkbookKernelSession` 可明确选择inline或宿主注入的真实Worker。Worker拥有整份列式内核；存储/可选同步transport保留宿主侧，通过有界反向RPC供给授权字节。Node worker_threads回归验证实际异线程编辑、公式、排序/typed筛选和viewport ArrayBuffer转移。默认Worker路径为静态workbook-worker.js（宿主可覆盖URL/factory）；Node/显式主线程需clientOptions.inlineFallback=true。无隐式网络服务。

复用第一方公式解析、依赖矩形索引、scalar函数、1900日期、显示locale和sort/cut引用重写。冷公式依赖按需加载。Undo/revert用新操作补偿，并跳过已被后续操作覆盖的格；建议采纳/拒绝决策参与同步。握手只发versionVector，回包按缺失版本过滤并分批发送。

## 原生往返检查

SAX逐单元格直接落Tile；未生成HTML单元格表格。原生高级对象/批注通过既有第一方映射器读取为nativeMetadata与有界auxiliaryContent；不绕行V1单元格包。复用既有ZIP安全边界、OOXML工作表扫描/样式/共享公式/元数据读取器。原生ZIP各part通过XML与媒体预检后存CAS，未编辑对象/样式/图表字面量/条件规则/经典和现代批注均逐字节保留。导出仅替换变更格记录，保留原始sheet其余字节和其它parts。

11份代表fixture逐part字节一致性，以及编辑→公式→范围排序/Undo→筛选→导出→现有第一方importXlsx重开、cut部分范围公式精确片段、危险XML和命名空间补格均有回归。

## 性能与范围

由主代理串行运行 `node scripts/phase3-1-workbook-benchmark.mjs`。脚本固定500,000×20真实填充值，含5000个独立公式（前5000行T列各引用本行A列），逐Tile落磁盘，实际Worker冷开只读首Tile；全量预热耗时另列，随后测排序置换、筛选、视口、编辑/Undo/Redo。计数spy插入真实assetDigest实现，非估算常数。脚本写原始JSON并把本次实测追加到本文。

高级对象原生语义通过CAS原件保留；本阶段尚无Canvas 2D高级对象展示/编辑UI（属3.2及以后）。未运行Excel/WPS实机，不作此类声明。未以简单往返扩大为原生未知内容的完整语义可编辑性验收。全部工程与容量结果以主代理最终源串行运行记录为准。
