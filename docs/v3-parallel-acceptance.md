# v3 三线并行本地验收

日期：2026-12-04（Asia/Shanghai）。基线 `714b72a`，共享契约 `cdd144b`，最终运行时代码 `af42e2f`。主代理与三个独立git worktree完成实现，保留独立提交；全部顺序合入 `feat/docx-perf-ux`，没有push。本文及原始证据提交不改变已测运行时代码。

三线新增测试与声明的专项基准全部通过；完整测试仍有两项起点已记录的失败，因此**整体测试未全绿**。350MB容量指标测Worker的heapUsed+external，完整进程RSS另列，未替换计费口径或放宽门槛。

## 独立 worktree 提交

| 子线 | 分支 | 独立逻辑提交 |
| --- | --- | --- |
| DOCX | feat/v3-word-editor | `db66bc2` / `656a71e` / `7e42b3b` |
| XLSX | feat/v3-workbook | `056f753` / `bdf372e` / `2f37644` / `57122b3` / `e8cf7ed` |
| PPTX | feat/v3-presentation | `b44590c` / `9223e83` |

共享契约 `cdd144b`；Word会话原子命令与公共渲染工厂 `90a0212` / `7b376bc` / `6962350` / `ff6c63d`；统一入口与Playground `a77576f`；布局收敛复用与顺序测量租约 `0c7731e` / `6fc9089`；片段pin `ca7f6f8`；Workbook错误／样式预检 `c91f48c`。worktree位于 `/private/tmp/doffi-v3-word`、`/private/tmp/doffi-v3-workbook`、`/private/tmp/doffi-v3-presentation`，保留供审计。

## 包构建

`pnpm build:packages`：通过，包含五包ES2019输出、17份结构schema与classic静态Kernel/Workbook Worker。

## 架构边界

`pnpm check:boundaries`：通过。没有新增Office转换器、富文本／CRDT核心库、Agent Runtime、鉴权或网络服务。

## 兼容检查

`pnpm check:compat`：通过。ES2019 / Chrome109 / Firefox115 ESR / LAN HTTP为静态规则与输出目标；本次实际浏览器为Chromium 158.0.8127.108，未冒充精确旧版本实机验证。

## 工具类型检查

`NODE_OPTIONS=--max-old-space-size=8192 pnpm exec tsc --project tsconfig.tools.json`：通过。编译器heap提升不改变SDK运行期350MB门槛，也未关闭检查。

## 全量单测与浏览器测试

`pnpm run test:built --maxWorkers=1 --reporter=json --outputFile=.cache/v3-integration/accepted-tests.json`：406文件，4,451通过／2失败／0跳过，退出1。新增三线、原生往返、真实Worker、编辑／虚拟边界与4项独立packed消费均实际运行；浏览器和压力负载不并发。

| 基线失败 | 结果 |
| --- | --- |
| [compact-history](../packages/core/tests/compact-history.test.ts) parking | releaseTree预期1次，实际0次 |
| [workbook-display-locale](../packages/core/tests/workbook-display-locale.test.ts) de-CH | 当前Node24 ICU采用直撇号，断言要求弯撇号 |

两项在实现起点已复现，亦记录于[Phase1](v3-phase1-acceptance.md)与[2.1](v3-phase2-1-acceptance.md)。本轮遵守V1冻结，没有修改算法或放松断言。先前 `pnpm exec` 未向pack测试传递npm_execpath的问题已改用仓库script入口解决；最终无跳过。完整文件计数和失败堆栈见[工程JSON](evidence/v3-parallel-engineering.json)，未据此宣称全库全绿。

## Playground 与静态 Worker

`pnpm --filter @doffi/playground build` 和 `node scripts/v3-parallel-smoke.mjs`：通过。默认V1，显式 `?word-v3=1` 开Word v3，同一画布查看／编辑，支持返回默认工作台。真实浏览器classic Workbook Worker完成4→9的编辑、公式结果10、130字节二进制帧，frame与transferable共用背板，无pageerror。

## 三线独占基准

工程门禁及完整测试结束后依次执行Word→XLSX→PPTX。Node v24.16.0，Apple M5。全部采用最终源的首个完整顺序样本，没有删掉离群点或失败记录。

| 子线 | 最终实测 | 结果 |
| --- | --- | --- |
| [Word 2.3](v3-phase2-3-acceptance.md) | 2000页合成＋真实598实测页；真实切换0.50ms／输入14.80ms／审阅17.60ms；DOM峰值4606 | 通过 |
| [Workbook 3.1](v3-phase3-1-acceptance.md) | 500000×20、5000公式；冷开84.16ms／编辑5.58ms／排序置换58.83ms／筛选38.98ms／视口0.47ms；Worker采样327.47MB | 通过 |
| [Presentation 4.1](v3-phase4-1-acceptance.md) | 200页／200个4096×2304指针／1个去重资源；冷开4.18ms／第150页0.35ms；移动／文字／Undo／Redo均摊0.187／0.135／0.148／0.143ms | 通过 |

三线热路径真实assetDigest spy均0。Workbook真实Node Worker，仅冷读1Tile、全量预热121.55ms另计；Worker heap+external为5ms采样，external已包含ArrayBuffer，不重复相加，无法证明同步阻塞内部瞬时峰值。完整进程RSS采样峰值为529.01MB，包含host准备及Worker，未声称RSS低于350MB。排序是生成置换表，物理范围排序正确性另由单测覆盖。Word/PPT基准使用显式inlineFallback；实际Worker RPC另有独立用例。

Word早期审阅55.5ms、Workbook早期内存364.48MB均未达标，原始失败样本与优化前后的完整样本保留于各自证据目录。未改变阈值、实际填充值、公式数或内存统计；未调用GC。

## 差异与文档检查

`git diff --check`与本轮Markdown相对链接检查通过。冻结V1路径改动为0；锁文件未改；没有提交本地字体、真实DOCX原件、依赖目录或生成dist。源文件列表、SHA-256计算方法和测试报告摘要见[工程JSON](evidence/v3-parallel-engineering.json)。

## 验收范围

本次没有执行OS输入法实机、精确Chrome109/Firefox115实机或Excel/WPS/PowerPoint运行时验证。Word使用真实Chromium composition事件及editable DOM；原件文件名600p不作为Word原生页数证明。DrawingML不同ASCII/HANSI和剪切／奇异变换解组等不可表达项继续显式拒绝，详见PPT记录；未知原生保留不等同于全部语义可编辑。Workbook Canvas 2D UI、PPT v3渲染／缩略图／播放UI及V1切净仍为后续阶段。
