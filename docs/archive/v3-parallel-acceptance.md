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
| [compact-history](../../packages/core/tests/compact-history.test.ts) parking | releaseTree预期1次，实际0次 |
| [workbook-display-locale](../../packages/core/tests/workbook-display-locale.test.ts) de-CH | 当前Node24 ICU采用直撇号，断言要求弯撇号 |

两项在实现起点已复现，亦记录于[Phase1](v3-phase1-acceptance.md)与[2.1](v3-phase2-1-acceptance.md)。本轮遵守V1冻结，没有修改算法或放松断言。先前 `pnpm exec` 未向pack测试传递npm_execpath的问题已改用仓库script入口解决；最终无跳过。完整文件计数和失败堆栈见[工程JSON](../evidence/v3-parallel-engineering.json)，未据此宣称全库全绿。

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

`git diff --check`与本轮Markdown相对链接检查通过。冻结V1路径改动为0；锁文件未改；没有提交本地字体、真实DOCX原件、依赖目录或生成dist。源文件列表、SHA-256计算方法和测试报告摘要见[工程JSON](../evidence/v3-parallel-engineering.json)。

## 验收范围

本次没有执行OS输入法实机、精确Chrome109/Firefox115实机或Excel/WPS/PowerPoint运行时验证。Word使用真实Chromium composition事件及editable DOM；原件文件名600p不作为Word原生页数证明。DrawingML不同ASCII/HANSI和剪切／奇异变换解组等不可表达项继续显式拒绝，详见PPT记录；未知原生保留不等同于全部语义可编辑。Workbook Canvas 2D UI、PPT v3渲染／缩略图／播放UI及V1切净仍为后续阶段。

## Wave A.5 审计修复验收（2026-12-04）

基线 `feat/docx-perf-ux@ab6cc5f`。本轮仅修改 9 个 v3 运行时文件、相关测试／基准及验收证据；V1 冻结路径、共享入口、依赖和门槛均未改。三线修复分别见 [Word 2.3](v3-phase2-3-acceptance.md)、[Workbook 3.1](v3-phase3-1-acceptance.md) 与 [Presentation 4.1](v3-phase4-1-acceptance.md)。没有 push 或运行远端 CI。

### 工程门禁

`pnpm build:packages`、`pnpm check:boundaries`、`pnpm check:compat` 和 `NODE_OPTIONS=--max-old-space-size=8192 pnpm exec tsc --project tsconfig.tools.json` 全部退出 0。

### 三线定向与新增回归

按任务单文件范围执行：Core 7 文件／62 项，Office 3 文件／70 项（含 PPTX 原有 41 项加 2 项），Editor 4 文件／18 项，合计 **14 文件／150 项通过、0 失败**。浏览器使用真实 Chromium 与本机临时 HTTP 服务。测试范围未替代前文完整库测试或原生 Office 实机验收；前文历史失败记录保留。

### Word 串行基准

2000 页合成与真实 stress-600p.docx（渲染器实测 598 页）顺序执行。原有切换／输入 <50ms、建议审阅 <30ms、DOM <8,000、热路径 SHA=0，以及复制／IME／真实表格拖拽／协作／销毁全部硬断言通过。

| 来源 | 切换最大 ms | 输入最大 ms | 审阅最大 ms | DOM 峰值 | Ctrl+A 后冷正文块 | 选区读取 |
| --- | ---: | ---: | ---: | ---: | ---: | --- |
| synthetic-2000-pages | 0.100 | 6.500 | 5.100 | 261 | 99 → 98 | 仅 s0.c99 |
| stress-600p.docx | 1.200 | 14.300 | 17.000 | 5116 | 301 → 300 | 仅 s0.c303 |

实际 copy 冷加载后按独立正文遍历核对精确全文；冷选区及编辑热路径 assetDigest 均为 0。新增 IME 中滚动的 Canvas 视口对齐也通过。初版冷读探针把初始 overscan 尚未结束的 s0.c2 读取归因给 Ctrl+A；[初次数据](../evidence/v3-wave-a5/word-cold-before.json)与[定位数据](../evidence/v3-wave-a5/word-viewport-before.json)保留。最终探针仅等待原视口＋原 overscan 测量，布局收敛取消旧工作时重新核验当前窗口；不做全量预热，仍严格要求选区只新增末端读取。最终 [Word 原始样本](../evidence/v3-wave-a5/word.json)。

### Workbook 串行基准及脚本副作用

固定 500,000×20 实际数据与 5,000 公式：冷开 77.316ms（1 Tile），全量预热 116.570ms 单列；编辑重算 5.127ms、排序置换 57.188ms、筛选 29.821ms、视口 0.401ms。Worker heapUsed+external 采样峰值 327.586MB <350MB，进程 RSS 单列 530.579MB，热路径 assetDigest=0；全部原硬断言通过。见 [Workbook 原始样本](../evidence/v3-wave-a5/workbook.json)。

默认运行前后 git status、完整 git diff 和受控文档内容摘要一致；显式 DOFFI_UPDATE_ACCEPTANCE=1 更新后，独占行标记后的整个集成段（含本轮附录）字节一致，检查后恢复文档。独占行匹配避免误用正文内引用的同名标记。见 [副作用核验](../evidence/v3-wave-a5/workbook-side-effects.json)与[显式更新样本](../evidence/v3-wave-a5/workbook-optin.json)。

附加显式更新检查曾采到 366.872MB Worker 峰值并退出 1，[失败原始样本](../evidence/v3-wave-a5/workbook-optin-before.json)保留。没有改 Worker isolate、GC、5ms 采样、350MB 门槛或数据负载；最终默认与显式更新运行均在原门槛内。一次通过不证明所有运行／同步阻塞期间的瞬时内存上限，原采样边界保持。

### Presentation 串行基准

固定 200 页／200 个高清媒体指针、1 个 CAS：冷开 4.235ms、冷跳第 150 页 0.358ms；移动／文本／Undo／Redo 均摊分别 0.179／0.125／0.137／0.126ms。热路径 assetDigest=0、媒体读取=0，dispose 清零；全部原硬断言通过。见 [Presentation 原始样本](../evidence/v3-wave-a5/presentation.json)。

工程摘要、修改运行时文件清单与可复算 SHA-256 见 [checks.json](../evidence/v3-wave-a5/checks.json)。本轮未宣称全库 CI、OS IME、Chrome 109／Firefox 115 或 Excel／WPS／PowerPoint 实机验收通过。
