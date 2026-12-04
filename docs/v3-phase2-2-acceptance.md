# Word v3 Sub-Phase 2.2 验收记录

日期：2026-12-04。基于 `feat/docx-perf-ux@acecb54`。**部分实现，尚未通过 Sub-Phase 2.2 总验收。**

用户在本次任务中明确选择：保持现有边界，不增加宿主预计算布局索引契约，记录“精准冷跳未完成”。该决定不放宽首屏、DOM、主线程阻塞、其余排版语义或工程门禁。

## 实现与边界

新增实现位于 [`packages/render/src/word-v3/`](../packages/render/src/word-v3/index.ts)，直接消费 `WordKernelSession`，没有转换回完整 V1 文档包，也没有在渲染热路径调用 `assetDigest`。

- `chunk-dom.ts`：通过 DOM 工厂实例化源树，拒绝可执行元素、事件属性、非 CAS 图片与带外部资源的 CSS；普通超链接保留为惰性的 `data-word-link`，不生成外部 `href`。在 CSS/SVG 组合前校验 chunk 中的类型化 Word 元数据记录；局部 Document 能力把既有装饰模块的查询、节点盘点和插入根限制在当前 scope。复用文字、编号、表格、行例外、上下文间距、标点、字宽、制表位、网格、绘图、公式、脚注、原生内容和控件模块；编号读取 descriptor 的起算值。测量前按当前单元的有效字体触发 `loadWordWebFonts`，字体探针按池复用并在销毁时清空。
- `layout-index.ts`：节内 chunk 高度和节页带采用两层 Fenwick 前缀和。保留 chunk 尾部的半页余量；单块更新不重建后续页数组，页号在查询时派生。支持页/滚轴/块定位、估算标识和视口上方高度变化补偿。
- `measure-pool.ts`：每个画布只有一个隐藏容器，一次处理一个 chunk 的一个正文块或表格行；按视口、邻近、后台优先级调度，合作式检查预算并通过宏任务让出。支持抢占、取消、局部失效及顺序测量。每个单元之后清空容器，内存中保留惰性页片段数据而非离屏 DOM。
- `virtualized-canvas.ts`：双向正文窗口、4～8 页 overscan、纸张/正文/页眉页脚整体物理卸载、块/页钉住、单块失效、超长滚轴比例映射和资源释放。单次附加页面前检查实时 stage 的 `<8,000` 节点预算；过密内容或过量钉住触发明确的 `ResourceLimitExceeded`，不会为适配预算静默解除已有钉住。
- `page-dom.ts` / `print-v3.ts`：视口与完整输出共用测量和页片段绘制；大表在数据层先选行，页面只实例化当前行段、重复表头和上下占位行。图片在页面附加后才通过会话的 CAS/LRU 获取字节；视图自建的 Blob URL 在最后一个页面引用释放时撤销。
- 新增公共入口 `mountVirtualizedWordCanvas`、`WordLayoutIndex`、`OffscreenMeasurePool`、`renderWordV3Print` 及相关类型。原公共入口保持。

没有修改 `preview.ts`、`pagination.ts`、`page-virtualizer.ts`、`packages/editor/`、PPTX/XLSX 实现。既有共享模块的变更为：`word-numbering.ts` 增加可选起算参数，省略时保持原有行为；`word-font-probe.ts` 增加私有探针字体释放并防止取消后迟到加载重新注册；`word-paragraph-marks.ts` 按最近的段落祖先定位末尾标记，兼容运行投影包装层。core 的信封 shape 校验补上 `value !== undefined`，新增缺失 `map-set.value` 的 snapshot/oplog 二进制负向案例。

## Chromium 实测方法

```bash
pnpm build:packages
DOFFI_STRESS_DOCX=/Users/danny/.gemini/antigravity/brain/4a4512f0-8dc4-43b2-be06-f095a3903f0e/scratch/stress-600p.docx \
DOFFI_WORD_V3_REPORT=.cache/phase2-2-delivery-final.json \
  node scripts/phase2-2-word-virtualization-benchmark.mjs
```

使用真实 Playwright/Chromium，每份来源独立启动浏览器；按现有本地 `fonts/local/sources.json` 和仓库开源字体配置加载，不下载字体、不提交字体字节。导入、宿主字节存储准备和浏览器脚本装载在冷开计时之前。首屏计时从 `session.open()` 开始到首屏片段附加完成。Kernel 使用显式 inline fallback，此配置不冒充 Worker 性能。

合成包包含 2,000 个显式分页段落，20 段/chunk，共 100 个正文 chunk。原件大小 84,899 字节，SHA-256 为 `74c6f8467971c7c6ab192ca89b089ad8eab1344fe8a519d377820334628de6df`；原件未复制或提交。文件名“600p”不代表本字体配置下必须分页为 600 页，也不构成 Word 原生分页一致性证据。

`assetDigest` 计数由构建时插入真实实现的 spy 获得，存储准备后清零，覆盖 open、测量、滚动、跳转与局部编辑失效。媒体计数来自真实 `readRange`。DOM 峰值由 stage 的 MutationObserver 与各阶段盘点记录，未把纸张节点数量当作正文 DOM 数量。

主线程阻塞采用 Chromium trace：捕获与测量单元相交的 **完整 `CrRendererMain / ThreadControllerImpl::RunTask`**，包括内核读取、字体回调、布局和相交的微任务，排除任务之间的异步等待；保守保留整个相交任务。测试用 20 ms 同步忙等校准，捕获不到任务时脚本失败，不能返回虚假的 0。`maxSliceWallMs` 另列为含字体等待的墙钟上界，不拿它冒充主线程占用。

运行环境：Apple M5 / darwin arm64 / Node v24.16.0 / Chromium 158.0.8127.108。完成时间：2026-12-04 11:42:48 +08:00。每份原始来源均保留最终运行源的独立浏览器首样本，不删除离群值。

| 指标 | 2,000 页合成包 | 真实 stress-600p.docx | 原门槛 | 结果 |
| --- | ---: | ---: | --- | --- |
| 首屏挂载 / ms | 131.900 | 110.400 | <150 | 通过 |
| 初始 / 中段滚动 / 尾页 stage 节点 | 28 / 148 / 80 | 200 / 3674 / 2214 | <8,000 | 通过 |
| 初始 / 中段 / 尾页整个渲染子树节点 | 34 / 154 / 86 | 206 / 3680 / 2220 | <8,000 | 通过 |
| stage 峰值节点 | 164 | 4005 | <8,000 | 通过 |
| 整个渲染子树峰值节点 | 170 | 4011 | <8,000 | 通过 |
| 离屏池峰值子孙节点 | 23 | 261 | 一次一个局部单元 | 有界 |
| 冷态尾节点定位 / ms | 117.400 | 24.000 | <200 | 耗时通过；页号仍为估算 |
| 顺序测量后尾页跳转 / ms | 2.200 | 5.600 | <200 | 仅证明已测量状态 |
| 测量相关完整主线程任务峰值 / ms | 11.428 | 16.297 | ≤16；目标≤10 | 真实原件超过 16 ms，未通过；10 ms 目标亦未达 |
| 单元墙钟上界（含异步等待）/ ms | 97.000 | 58.300 | 另列，不冒充主线程占用 | 保留原始值 |
| 热路径 assetDigest 次数 | 0 | 0 | 0 | 通过 |
| 冷开媒体读取次数 | 0 | 0 | 0 | 通过 |
| 尾块编辑失效新增冷块读取 | 0 | 0 | 0 | 通过 |
| dispose 后实时 / 离屏子节点 | 0 / 0 | 0 / 0 | 0 / 0 | 通过 |
| 最终实测页数 | 2000 | 663 | 按本次字体实际排版 | 无 Word 页数等价声明 |
| 全量顺序测量耗时 / ms | 29233.500 | 299928.900 | 如实保留，无此吞吐门槛 | 仍有后台工作量优化空间 |
| 精准冷跳 | false | false | 目标物理页号精确 | 未完成 |

合成包冷开只读 `s0.c0`；真实原件只读 `s0.c0`、`story.hdr.111`、`story.ftr.112`。整体脚本 `passed=false`、退出码 1：精准冷跳未完成，且真实原件的主线程峰值超过 16 ms。没有以已测量页跳转或尾节点定位替代精准冷跳，也没有用修复前较低的 trace 样本替换最终值。

实际字体解析报告随原始 JSON 保存：合成包记录了 `Noto Serif CJK SC → Doffi Serif SC` 和 `Liberation Serif → Doffi Sans SC` 两项替代；真实原件的四组请求/选择结果未报告替代。两份来源的已记录字体均完成 glyph audit，缺字计数为 0。此报告不等于 Word 原生字形或排版一致性。

[原始 JSON 证据](evidence/v3-phase2-2/metrics.json)保留精确浮点值、字体文件名/版本/来源/许可证/清单 SHA-256、原件 SHA-256、trace 单元/任务数量和运行源指纹。最终运行源指纹为 `3429a9bc8894f505f857b98c1825352bd1418db5679a4b8c01bc2fa52e9a9f71`；按 JSON 中的文件顺序，将每个相对路径、NUL 和文件字节依次送入 SHA-256 已复核一致。

## 自动化与工程门禁

### 包构建与架构边界

`pnpm build:packages`、`pnpm check:boundaries` 通过。现有公共导出保留，新增入口随 render 的 ES2019 浏览器产物构建。

### D9 兼容

`pnpm check:compat` 通过：ES2019 / Firefox 115 ESR / Chrome 109 / LAN HTTP 静态规则零违规。

### 工具与测试类型检查

`pnpm exec tsc --project tsconfig.tools.json` 通过。

### 聚焦单元与 Chromium 集成回归

`pnpm exec vitest run packages/render/tests/word-v3-browser.test.ts packages/render/tests/word-v3-layout-index.test.ts packages/render/tests/word-v3-chunk-dom.test.ts packages/core/tests/chunk-package-codec.test.ts --reporter=dot`：4 份文件、33 项全部通过。

### core / render / office 全包回归

`pnpm exec vitest run packages/core/tests packages/render/tests packages/office/tests --reporter=dot`：303 份文件，3,349 项通过、2 项失败，共 3,351 项；render/office 及本次新增回归全部通过。未把全包结果标为全绿。

两项失败与 [2.1 已记录基线](v3-phase2-1-acceptance.md#测试与门禁)一致，未修改其实现或预期：

1. `packages/core/tests/compact-history.test.ts:311`：parking 场景预期 `releaseTree` 调用一次，实际零次。
2. `packages/core/tests/workbook-display-locale.test.ts:32`：当前 Node/ICU 的 de-CH 分组符为 ASCII 撇号，既有预期为 U+2019。

### 文档与变更边界检查

两份 Markdown 的本地链接零缺失，`git diff --check` 通过。任务禁止修改的 V1 入口、editor 和 PPTX/XLSX 实现均无变更。

新回归覆盖：3,000 页前缀查询和后续页偏移、混合纸张节的滚轴锚定、冷编号与样式链接编号、100 chunk/2,000 页的物理回收、500 页之外的双重钉住/解钉、钉住期间的 DOM 身份、插字与拆段局部失效及无关 DOM 身份、520 行大表的有界行/表头/占位行、跨块合段与字符起点、多栏余量、读取挂起时抢占取消、连续远跳的后一次目标保护、空文档、scope 隔离和恶意内容拒绝，以及段落末尾标记的字号/编辑/撤销、探针字体释放和迟到字体加载清理。

视口/打印等价案例使用现有六份独立 DOCX：合并表格、图片、多节样式、字段、批注修订和中文字体；顺序测量后逐页比较总页数与每页首尾源节点归属。这证明这些来源在两条 v3 输出路径上使用同一页边界，不代替 Word 原生像素对照或完整高级排版验收。

## 尚未完成的验收

1. **精准冷跳未完成**：2.1 descriptor 只有顶层节点、表行、节设置与编号起算，没有前文的分页断点。当前冷跳先测量目标 chunk 并按估算前缀定位；顺序测量后才有完整精确页带。不能把尾节点定位耗时或已测量后的页跳转当作第 1,800 页冷态精准跳转通过。
2. **切片硬上限以 trace 实测为准**：最终合成包为 11.428 ms，真实原件为 16.297 ms，真实原件超过 16 ms，本项未通过；≤10 ms 目标也未达到。默认 10 ms 是合作式预算，既有同步装饰/断行调用尚不能在函数内部任意抢占；若完整任务超过 16 ms，仍算未通过。不能通过剔除字体、GC 或改用平均值关闭此项。
3. **高级排版闭环仍有缺口**：当前节按独立页带组织；连续节衔接、跨 chunk 的 keep-with-next、复杂纵向合并的大表续行、完整缓存域行块优化，以及复杂脚注续页/原生缓存和图片编号的按需 CAS 装饰，尚未完成独立几何验收。现有模块的局部复用和六份打印归属案例不足以声明这些任务单要求全部完成。
4. 本次不接编辑器，不声明 IME、活动光标或表格拖拽已接线；仅提供钉住契约。也不切除 V1，不变更 Node 现有导出路径，不声明旧引擎实机复验或全量 Word 原生像素等价已通过。

上述未完成项保留原门槛；[统一架构](v3-unified-architecture.md) 的 Sub-Phase 2.2 保持未勾选。
