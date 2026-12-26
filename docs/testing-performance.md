# 测试与工作台性能基准

## 从哪里开始

在仓库根目录使用 Node.js 24、pnpm 10.28.2 和 Chromium。原生 PDF 对照需要 PATH 中有 Poppler 的 `pdftotext` 和 `pdfinfo`。先执行 `pnpm install --frozen-lockfile`、`pnpm browser:install`、`pnpm build`。修改 SDK 或 Playground 后重新构建，基准会读取当前构建的包和 Worker。

| 命令 | 用途 |
| --- | --- |
| `pnpm check` | 边界、构建、兼容、类型和单 worker 全仓回归 |
| `pnpm test` | 构建 SDK，运行 fidelity 和 perf-kernel 两个 Vitest 项目 |
| `pnpm test:fidelity macos-1to1` | 按目录筛选原生 Office 对照。省略路径时运行完整 fidelity |
| `pnpm perf:kernel` | 单 worker 运行内核回归、驻留、520 行表格耗时和统计规则 |
| `pnpm test:fidelity:smoke` | 通过局域网 HTTP 访问生产 Playground，检查三种格式打开、模式切换和下载。需要可用的局域网接口 |
| `pnpm perf:daily --list` | 列出可筛选的场景编号，无需启动浏览器 |
| `pnpm perf:stress --list` | 列出容量、长会话、原始阶段压测的分组和单项入口 |

[常规 CI](../.github/workflows/ci.yml) 构建一次，随后并行执行 fidelity、perf-kernel 和 LAN Smoke。fidelity 按文件分三片，每片一个 worker，Node 分页测试随所在分片执行一次。任一测试任务失败，其他任务仍会跑完，失败任务可以单独重跑。[手动工作流](../.github/workflows/perf-benchmark.yml) 可选择 daily、原始阶段压测或长会话，保留运行报告。容量组包含需要本机私有文件的用例，在本地执行。

共享 Linux runner 的硬件和负载会变化。常规 CI 用 `DOFFI_PERF_TIMING=report` 在任务摘要记录实测毫秒数和原参考值，达到或超过参考值时告警。功能断言、资源上限、无效采样和执行异常仍会导致失败。本地默认按原阈值严格校验，非基准机也可用 `DOFFI_PERF_TIMING=report pnpm perf:kernel` 查看报告。daily 的同机基线比较规则不变。

520 行 Word 表格拆分后首次在独立 Chromium 页面测得 [582.3 ms，超过 400 ms](https://github.com/RobotSe7en/doffi/actions/runs/50261317847/job/155020406153)。为恢复拆分前的页面预热条件，现固定记录一次冷启动和一次同页预热后的测量。两次分别新建存储、会话和画布，并验证末行可见。仅第二次对照 400 ms，两次结果均保留。

## 工作簿集成检查

验证文件退场时，先清除本工作树的构建产物，再构建并检查独立消费。旧的增量输出可能混入打包文件。

```sh
rm -rf packages/*/dist .cache/tsbuild
pnpm build
pnpm check
pnpm perf:kernel
pnpm test:fidelity:smoke
pnpm pack:packages
pnpm test:fidelity boundaries package-consumption document-zip macos-1to1 --maxWorkers=1
```

边界与消费测试检查内部声明泄漏、已删除的 Render 内部子路径、`mountWorkbook` 类型、旧版 HTML 工作簿拒绝行为和打包内容。比较产物大小时同时记录 `packages/render/dist/browser-script.js` 与 `packages/core/dist/workbook/columnar/workbook-worker.js` 的原始和 gzip 字节数。

## 日常场景

```sh
pnpm perf:daily --quick
pnpm perf:daily --quick --tier ultra
pnpm perf:daily --scenario W-02,W-08 --runs 1
pnpm perf:daily --only excel --tier heavy
pnpm perf:daily --only ppt --headed
pnpm perf:daily --scenario W-09,X-10,P-08 --cpu-throttle 4
pnpm perf:daily --only word --tier ultra
```

| 工作台 | 导航与视图 | 编辑与协作 |
| --- | --- | --- |
| [Word](../tests/performance/daily/word.mjs) | W-01～07 冷开、滚动、远跳、缩放、视图、模式切换 | W-08～15 输入、IME、选区、剪贴板、历史。W-16～20 格式和面板。W-21～26 表格、图片、修订、协作和内存 |
| [Excel](../tests/performance/daily/excel.mjs) | X-01～07 冷开、纵横滚动、浮动层、换表、远跳、模式切换 | X-08～12 录入、重算、剪贴板和历史。X-13～18 拖选、填充、尺寸、格式、结构、筛选排序。X-19～22 查找、批注、协作和内存 |
| [PowerPoint](../tests/performance/daily/ppt.mjs) | P-01～06 冷开、切页、缩略图、缩放、模式切换 | P-07～10 文本、IME、格式、备注和批注。P-11～15 对象和历史。P-16～20 表格、图表、主题、页面管理、放映、协作和内存 |

[样本生成器](../tests/performance/shared/fixtures.mjs) 使用固定种子和 ZIP 时间，报告记录实际输入的 SHA-256。标准档为约 40 页 Word、5,000 行 × 20 列 Excel、30 页 PPT。重度档为约 150 页、50,000 行 × 20 列和 100 页。超长档以 Word 为主，完整工作台必须实测到 3,000 页、150 个正文分块。页眉、批注等独立故事不计入正文分块。可用 `--tier ultra --scenario X-01,X-02` 或 `--tier ultra --scenario P-01,P-02` 单测选配的 50 万行和 300 页样本。超大表采用原容量生成器的单工作表结构。

使用 `DOFFI_BENCH_DOCX`、`DOFFI_BENCH_XLSX`、`DOFFI_BENCH_PPTX` 原位读取本机文件。例如 `DOFFI_BENCH_DOCX=/path/to/doc.docx pnpm perf:daily --scenario W-01,W-02`。只在内存中将原始字节提供给本机浏览器。请选择适合该文件结构的场景，部分编辑动作依赖生成样本的标题、表格和对象位置。外部样本不能覆盖仓库基线。错误日志可能含文档片段，保留在本机。

## 数据怎么读

[运行器](../tests/performance/daily/run-daily.mjs) 用 Vite 生产构建装载三个 React 工作台、Playground 随附字体和真实 Workbook Worker。每种格式单独启动 Chromium 和浏览器上下文，串行运行。每种格式首次从内存中的原始字节导入至工作台可交互，单独记录一次冷开。之后复用页面和只读导入快照，每次挂载复制独立的存储数据并新建会话、协作通道和工作台。生成样本缓存在 `.cache/perf-fixtures/`，按档位、生成器、依赖锁文件和样例内容区分，命中后校验 SHA-256。所有文件读写和哈希都在启动 Chromium 前完成。外部文档不进入缓存。

- 默认按原方案完整预热一次，实测三轮。单轮按事件计算分位，再逐指标取各实测轮次的中位数。`--runs 1` 保留所选场景的完整预热，适合抽测和对比。单独的 `--quick` 每种格式先做六次往返滚轮预热，然后实测一轮，不允许比较或写入正式基线。快测标准档覆盖 68 项，快测超长档默认选择 W-01～04、08、12、14、17、25、26，也可用 `--scenario` 自选。
- [轮次调度](../tests/performance/daily/rounds.mjs) 和[场景复位](../tests/performance/daily/isolation.mjs) 在计时前定位视口与选区，退出只读模式，收起侧栏并关闭修订。每个场景结束时通过 `finally` 清理面板和模式，检查实际状态。普通编辑在同一会话内撤销本地修改。冷场景分别从原始快照挂载。P-18 的新增、复制、拖放和删除在同一会话内撤销，P-20 新接入的远端会重放这些页面结构变更及撤销历史。场景异常时记录失败，再挂载新会话继续。
- W-02、W-03、W-04、W-14 各自从仍有冷正文块的状态开始。W-03 按变化中的估算滚动范围分段快滑。W-04 按当前估算定位中间和最后一块的页码，等界面页码上限同步，核对数值与表单有效性，再点击转到。对齐时核对实际页码，稳定后若发生重编号，必须有更新过的分页版本，且原目标正文仍在当前页。W-14 单独圈定全选期间的读取，核实选区横跨首尾，允许读取末尾端点，禁止额外唤醒中间冷块。后台分页另计。每轮结束再另行挂载执行完整分页和精确跳转，超长档核对 3,000 页、150 个正文块和第 1,500、2,990、1 页。独立原始样本为 `W-04-exact`，汇总在 `W-04.exactNavigation`。
- 点击、键盘、滚轮和拖拽由 Playwright 驱动，IME 通过 Chromium CDP 更新候选并提交，核对组合事件数量。[探针](../tests/performance/shared/probe.mjs) 使用同一浏览器时钟，从离散事件时间戳计时，事件分派后先等已入队的工作台命令，避免排序、筛选等操作尚未交给引擎时提前结束计时。PPT 使用工作台公开的 `settled()` 等待命令、编辑器和投影。Word 和 Excel 先等待命令队列，再等编辑器空闲，Word 包括 `editor.idle()` 的编辑队列与视图刷新。记录 `engineMs` 后等待工作台同步和两次连续的动画帧回调，再记录 `inputToPaintMs`。它估计积压输入完成后的可见时间，不能精确定位显示器上每个字形首次出现的时刻。每条事件的差值单独聚合。命令队列可以包含界面准备，因此差值不能精确拆分引擎和 React 各自占用的 CPU 时间。若绘制早于引擎完成，直接判失败。
- `firstFeedbackMs` 记录从事件开始立即等待双帧的参考值，可能包含空帧。`keyboardToPaintMs` 仅统计键盘与输入提交。`drainMs` 从最后一个离散事件或滚轮事件到探针收尾，包含场景后续等待。`wheels` 单独保存滚轮时间戳与位移，纯滚动场景要求收到滚轮和连续帧，离散输入列为空。浏览器 Event Timing 与上述指标分列展示。
- 连续帧间隔严格超过 20、33.3、50 ms 分别计数。掉帧率为超过 33.3 ms 的比例。长任务的 TBT 只累加超过 50 ms 的部分。画布耗时与整帧耗时分别报告。
- DOM 峰值包含工作台界面，X-22 的 100 节点检查只计网格编辑区。CDP 分开记录主线程与 Worker 堆。各格式末项以本轮开始时的堆采样为增量起点，包含期间的独立挂载和释放。每次释放工作台后检查画布和媒体残留。W-26 汇总一轮高频操作，未进行 30 分钟墙钟耐久测试。只跑末项时也只覆盖所选动作，单次堆变化不能证明没有泄漏。
- 页面异常、工作台错误、热路径摘要、非预期画布重建或全量冷块读取、任一输入至绘制达到 2,000 ms 都会导致失败。冷开单独统计。预热同样执行门禁。超限后继续采集并保留失败，出现失败或缺轮时不能写基线。报告内有数据只表示采集到了样本，通过情况以失败清单和退出码为准。

## 同机只读对照

关闭其他重负载任务，在同一台机器逐条执行。保留首次失败、退出码和完整报告。版本、输入字节、档位和运行参数应与基线一致。任何样本变化都要先核对 SHA-256，不能覆盖已有基线消除差异。

```sh
pnpm perf:kernel
pnpm perf:daily --compare auto
pnpm perf:daily --tier heavy --compare auto
pnpm perf:daily --tier ultra --only word --compare auto
pnpm perf:daily --tier ultra --scenario X-01,X-02
pnpm perf:stress --only official
```

每次运行的原始样本、`metrics.json`、`report.md` 在 `.cache/perf-runs/<时间戳>/`。基线仅包含指纹、样本标识和汇总，按平台、架构、CPU、档位和限速存入 [baselines](../tests/performance/baselines/)。`--compare auto` 使用同机型基线，也可以指定 JSON 路径。仅比较相同版本、运行模式、档位、样本、限速和视口等配置。旧版 v1 无法与 v2 对比。工作树有改动时 `dirty` 为真，`gitSha` 只标识起始提交。

[比较器](../tests/performance/shared/metrics.mjs) 同时检查相对和绝对变化。耗时增加超过 15% 且超过 3 ms、掉帧率增加超过 2 个百分点且多掉至少 2 帧、TBT 增加超过 20% 且超过 25 ms 时标记 REGRESSED。引擎、输入至绘制、差值、帧与画布耗时仍对 P50、P95、P99 和最大值逐项比较。Chromium 的 Event Timing 按 8 ms 量化，单独列为 REFERENCE，保留原阈值判定 `thresholdStatus`，不把该参考值的量化抖动当成核心指标退化。默认打印退化项并写入完整对比表。指定 `--fail-on-regression` 时退化也会返回退出码 1。

## 原容量验收

`pnpm perf:stress` 串行调度原 phase2-4、phase3-2、phase4-2、phase5-1。可用 `--only phase4-2` 抽样，或用 `--only long-session` 和 `--only capacity` 分组执行。容量组会生成大文件并需要通过 `DOFFI_STRESS_DOCX` 指向本机原件。单独执行依赖生成文件的子项前，先运行相应样本生成项。长会话入口支持 `--only word-long --smoke`，该选项只验证 90 页探针。

工作簿容量检查按以下顺序独立执行。浏览器脚本需要当前 Playwright 对应的 Chromium。使用非默认安装目录时，设置 `PLAYWRIGHT_BROWSERS_PATH`。

```sh
pnpm perf:stress --only native-xlsx
pnpm perf:stress --only complex-xlsx
pnpm perf:stress --only native-browser
pnpm perf:stress --only complex-browser
pnpm perf:stress --only node-excel
pnpm perf:stress --only excel-long
```

分别记录 50 万行 × 20 列的官方滚动掉帧、日常冷开与滚动、热路径 `assetDigest` 次数和长会话结果。千万格 Worker 的峰值按各自 `heapUsed + external` 计算，须低于 350,000,000 字节。局部导出要求读取少于 10 次。复杂排序后的全表导出另按源瓦片和目标瓦片检查。单独报告进程 RSS。

`official` 遇到非零退出会停止。按日志中的 `Running` 行确认已执行的阶段，仅补跑尚未执行的项目，保留首次结果。若未提供外部原件，核对 Word 报告的 `realOriginalMeasured`。合成输入不能证明测过外部文件。同机对照需分别报告场景执行失败和比较器标记的回退，即使进程正常退出也要检查两者。

## 历史证据

见[三档基线和历次失败](archive/testing-performance.md)、[原生对照清单](archive/v3-office-parity-checklist.md)、[分阶段验收](archive/v3-stage8-acceptance.md)和[功能迁移记录](archive/v3-feature-migration.md)。历史证据只适用于各自的代码、样本和设备。
