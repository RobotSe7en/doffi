# Word v3 Sub-Phase 2.2 验收记录

日期：2026-12-04。Sub-Phase 2.2.5 基于 `feat/docx-perf-ux@bb88640`。**本任务单的修复、性能与工程硬门槛全部通过，已勾选 Sub-Phase 2.2。**

流式冷跳采用用户已明确的契约：**估算滚轴即时定位目标块/目录，后台秒级测量收敛精确全局页号**。不增加宿主页码预计算索引契约。`coldTailOrdinalExact: false` 如实保留为信息字段，不再使脚本失败；冷态目标定位与收敛后的物理页跳转仍分别计时。

## 实现与蓝绿边界

运行时代码仅修改 [`packages/render/src/word-v3/`](../../packages/render/src/word-v3/index.ts)，其余代码变更限于对应测试和两份基准/浏览器脚本。本次没有修改 V1 `preview.ts`、`pagination.ts`、`page-virtualizer.ts`、`packages/editor/` 或 PPTX/XLSX 实现，没有修改 core、Office 转换器和共享 V1 排版器。

- **样式隔离与 CSSOM**：持久测量池不接收源 `html`/`body` 内联样式。每批创建临时工作容器并恢复该批 ancestry，结束即卸载；不同节的自定义变量与内联样式不累积。视口/打印的同一个 ShadowRoot 各只有一个 `data-sdk-source-styles` 主题节点，局部 Document 与 `head` 查询返回该共享节点；正文批次不插入/移除主题样式。仅主题本身变化时更新内容。
- **字体与惰性源**：池复用已就绪字体族、字体请求样式签名、探针 Promise/完成状态和测量缓存；相同源样式/脚本角色跳过预加载阶段的 computed-style 全遍历及字体异步等待。新样式、主题或字体请求仍走完整加载路径，失败加载不记为已完成。`article.outerHTML` 改为按需 getter；有界源 CSS 校验缓存避免反复解析同一内联样式。
- **有界批测与调度**：普通连续段落最多 8 块且源节点成本不超过 200；遇表格、续段或显式分页边界截断。超大表最多 12 行/批，同时限制 120 单元格和约 200 源节点，单个不可再拆的行仍保留原有行布局。部分页尾按实际可容纳行缩小批次，再在下一页加入重复表头，永不将整张多行表入池。仅最后一段实际 computed `keep-with-next` 生效时实例化下一块探针，表格探针只取第一行。
- **任务预算与进度**：`schedule`/checkpoint 优先用 MessageChannel，缺失时回退真实计时器；检查点按最多 5 ms 留出后续同步工作的余量。后台每约 40 ms 的工作流给浏览器一次有 50 ms 超时的空闲/绘制机会，支持立即被视口请求抢占，避免连续消息队列饿死增量 DOM 回收。Trace 仍计入所有与测量单元相交的完整任务和其中的 GC。只有 viewport 批次发布部分进度，background/nearby 只在 chunk 完成时通知；显式 `measureAll()` 在收敛后更新视口，避免每次前缀变化反复重测/重建相同尾部 DOM，滚动仍可请求交互窗口。
- **按需排版与片段提取**：批次没有表格、脚注引用、绘图、公式、控件、原生对象、编号/样式链接编号或制表位时，跳过各自排版器；对应特性存在时保留原排版器。整元素完全位于页内且无需过滤故事标签/页隙时直接提取数据；只有跨边界部分使用 Range 二分，并保留裁切祖先的精确 UTF-16 投影。
- **页片段与 DOM 预算**：所有 `.word-v3-fragment>*` 的上下 margin 清零，位置由测量坐标唯一决定。新页挂载前只数一次节点，`Mounted.nodeCount` 与舞台总数增量维护；加入新页将达到 8,000 时，按距离视口由远到近收缩 overscan，候选新页也参与距离比较。可见页和所有显式钉住页始终受保护，只有这些必需页本身达到预算才报 `ResourceLimitExceeded`，不再全舞台扫描。

## Chromium 最终实测与前后对照

```bash
pnpm build:packages
DOFFI_STRESS_DOCX=/Users/danny/.gemini/antigravity/brain/4a4512f0-8dc4-43b2-be06-f095a3903f0e/scratch/stress-600p.docx \
DOFFI_WORD_V3_REPORT=docs/evidence/v3-phase2-2/metrics.json \
  node scripts/phase2-2-word-virtualization-benchmark.mjs
```

最终运行完成于 **2026-12-04 14:09:27 +08:00**，退出码 0，报告 `passed=true`。每份来源独立新建 Chromium；最终源各保留第一个完整样本，没有删除离群值。此前开发诊断用于定位重复测量、分配和 GC，不替代最终源样本。脚本再次运行到同一报告路径时会保留 `baseline` 和 `previousRuns`。

环境：Apple M5 / darwin arm64 / Node v24.16.0 / Chromium 158.0.8127.108。使用现有 `fonts/local/sources.json` 与仓库开源字体，不下载或提交字体。导入、宿主字节存储准备和脚本装载在冷开计时之外；首屏从 `session.open()` 到正文首屏挂载计时。Kernel 使用显式 inline fallback，不冒充 Worker 性能。

合成包为 2,000 个显式分页段落、20 段/chunk、100 个正文 chunk。真实原件 84,899 字节，SHA-256 `74c6f8467971c7c6ab192ca89b089ad8eab1344fe8a519d377820334628de6df`，没有复制或提交原件；“600p”文件名不构成原生 Word 分页证据。

| 指标 | 2,000 页合成：原基线 → 2.2.5 | 真实 DOCX：原基线 → 2.2.5 | 门槛/口径 |
| --- | ---: | ---: | --- |
| 首屏挂载 / ms | 131.900 → **128.900** | 110.400 → **122.500** | <150 |
| stage 峰值节点 | 164 → **164** | 4005 → **4253** | <8,000 |
| 整个渲染子树峰值节点 | 170 → **170** | 4011 → **4259** | <8,000 |
| 离屏池峰值子孙节点 | 23 → **16** | 261 → **223** | 有界批次 |
| 冷态尾块定位 / ms | 117.400 → **7.700** | 24.000 → **3.400** | <200 |
| 收敛后尾页跳转 / ms | 2.200 → **1.100** | 5.600 → **6.300** | <200 |
| 全量顺序测量 / ms | 29233.500 → **782.300** | 299928.900 → **7174.600** | 合成 <4,000；真实 <20,000（目标 <10,000） |
| 测量相关完整主线程任务峰值 / ms | 11.428 → **7.605** | 16.297 → **9.095** | ≤16；两份均达到 ≤10 目标 |
| 热路径 assetDigest 次数 | 0 → **0** | 0 → **0** | 0 |
| 冷开媒体读取次数 | 0 → **0** | 0 → **0** | 0 |
| 尾块编辑失效新增冷块读取 | 0 → **0** | 0 → **0** | 0 |
| dispose 后实时 / 离屏子节点 | 0 / 0 → **0 / 0** | 0 / 0 → **0 / 0** | 0 / 0 |
| 单元墙钟上界（含异步字体等待）/ ms | 97.000 → **96.800** | 58.300 → **61.600** | 另列，不冒充主线程占用 |
| 最终实测页数 | 2000 → **2000** | 663 → **598** | 按当前共享分页和字体配置；无 Word 原生页数声明 |
| coldTailOrdinalExact | false → **false** | false → **false** | 信息项；按下述流式冷跳契约验收 |

合成吞吐改善 **37.37×**，真实文档 **41.80×**，均超过 20×。真实文档页数由旧的逐块测量结果 663 变为连续批次流的 598；该值如实保存，不作为 Word 原生排版一致性声明。

stage 初始/中段/尾部节点分别为 `80 / 148 / 80` 和 `288 / 4202 / 2462`；整个渲染子树对应为 `86 / 154 / 86` 和 `396 / 4208 / 2468`。MutationObserver 覆盖临时测量容器及页面的真实 DOM 峰值，不把纸张数量当作正文节点数。合成冷开只读 `s0.c0`；真实原件只读 `s0.c0`、`story.hdr.111`、`story.ftr.112`。真实 `assetDigest` 实现 spy 覆盖 open、测量、滚动、跳转和局部编辑失效，媒体计数来自实际 `readRange`。

Trace 采用完整 `CrRendererMain / ThreadControllerImpl::RunTask`，只要任务与测量单元相交即保留整个任务，包括内核读取、字体回调、布局、微任务及 GC，不扣除异步等待之外的工作。两份最终来源分别先以 20 ms 同步忙等校准，完整任务测得 **20.110 ms / 20.184 ms**；捕获不到任务或校准不足 18 ms 时脚本失败。JSON 另存测量任务/单元数量和最长 10 个完整任务，未以单元墙钟、平均值或剔除 GC 的值替代峰值。

字体解析、替代及 glyph audit 随 JSON 保留。合成包保留 `Noto Serif CJK SC → Doffi Serif SC` 与 `Liberation Serif → Doffi Sans SC` 的替代报告；真实原件四组请求/选择未报告替代。已记录字体缺字计数均为 0，不等于 Word 原生字形或像素一致性。

[完整原始 JSON](../evidence/v3-phase2-2/metrics.json) 的 `baseline` 保留原始全部结果、字体清单和源指纹，顶层保存本次全部结果。按文件顺序，将每个相对路径、NUL 和原始文件字节依次送入 SHA-256：

- 本次运行源：`51a568f27b357615d2754583040fa6229820244071ad64d37dc0cd4dcd1fbc9a`。
- 本次基准/Trace 脚本：`f9044a982b9c7f37c6108922fca2172eb4c805569a60b2c6f09947fa335ea011`。
- 原始基线运行源：`3429a9bc8894f505f857b98c1825352bd1418db5679a4b8c01bc2fa52e9a9f71`。

## 构建与架构边界

`pnpm build:packages`、`pnpm check:boundaries` 通过。V1/editor/PPTX/XLSX 受保护路径无变更；浏览器产物继续以 ES2019 构建。

## 兼容门禁

`pnpm check:compat` 通过，ES2019 / Firefox 115 ESR / Chrome 109 / LAN HTTP 静态规则零违规。本次真实性能观测为上述 Chromium 版本，不扩大为旧引擎实机验证声明。

## 工具类型检查

`pnpm exec tsc --project tsconfig.tools.json` 通过。

## core 定向回归

`pnpm --filter @doffi/core exec vitest run tests/chunk-package-codec.test.ts`：1 文件、7 项通过。本次没有重跑或宣称整个 core 包全绿；历史基线的 `compact-history` 和 Node/ICU `de-CH` 两项失败未在本任务中修改。

## V3 定向与六份 DOCX 视口/打印等价

```bash
pnpm --filter @doffi/render exec vitest run \
  tests/word-v3-layout-index.test.ts tests/word-v3-chunk-dom.test.ts \
  tests/word-v3-browser.test.ts --testTimeout=5000 --reporter=dot
```

**3 文件、32 项通过**，无单测放宽到 5,000 ms 以上；浏览器测试文件本身也将 testTimeout 固定为 5,000 ms。六份来源为合并表格、图片、多节样式、字段、批注修订、中文字体；逐页总数与首尾源节点归属一致。该对照验证两条 V3 输出路径的分页归属，不代替 Word 原生像素验收。

新增/扩展回归覆盖两节不同 body 自定义变量及仅前节变量不泄漏、连续测量后池样式恒定、共享主题无增删、h4/table margin 坐标一致、每页约 1,100 节点的十页密集表格自动收缩 overscan、可见页保留和过量显式钉住拒绝、禁止舞台全量节点扫描、普通块合批及后台零部分通知、520 行表格从挂载到测完 **<400 ms**、按需首行 keep 探针、整块提取零 Range 几何调用、裁切祖先的 UTF-16 偏移、MessageChannel 缺失时的定时器回退和销毁时唤醒 checkpoint。

## render / office 全包回归

`pnpm exec vitest run packages/render/tests packages/office/tests --reporter=dot`：最终运行源 **164 文件、1,532 项全部通过**，耗时 65.55 s。最终 V3 源的 32 项定向检查亦通过。

## 文档与本地提交检查

本地 Markdown 链接、JSON 前后证据/运行源和基准脚本 SHA-256、受保护路径及 `git diff --check` 均核验。仅作聚焦本地提交，不 push，不发布包。

## 保留的声明范围

本任务没有接线编辑器、IME、活动光标或表格拖拽，也没有切除 V1 或改写 Node 现有导出路径。Sub-Phase 2.3/2.4 仍未勾选。

原记录中未完成独立几何验收的高级场景继续保留：连续节衔接、跨 chunk 的复杂 keep 链、复杂纵向合并大表续行、完整缓存域行块、复杂脚注续页/原生缓存及图片编号按需 CAS 装饰。局部复用与六份 V3 打印归属对照不扩大为这些场景的完整高级排版验收。本次勾选依据为用户指定的 2.2.5 任务单硬门槛和已调整的流式冷跳契约。
