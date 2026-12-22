# Word v3 Sub-Phase 2.3 验收记录

日期：2026-12-04。实现基点为 `cdd144b`，复用主代理后续提供的 Word v3 会话接口和现有分页 DOM factory。下文保留独立 worktree 的开发样本，末节记录主代理合入源的双来源独占实测；工程总门禁与基线失败见最终整体验收。

## 实现与蓝绿边界

新增代码限于 [`packages/editor/src/word-v3/`](../../packages/editor/src/word-v3/index.ts)、对应测试、本基准脚本和本记录。未修改 V1 编辑器、V1 Office 转换算法或 V1 渲染器。共享入口和 Playground 接线由主代理完成。

`mountWordV3Editor(host, { session, mode, canvas, onError })` 接收已打开的 `WordKernelSession`，返回同一 `VirtualizedWordCanvas` 上的 `ready`、`setMode`、`commands`、`selection`、`collaboration`、`tableResize`、`idle()` 和 `dispose()`。默认只读；默认不销毁宿主 session，只有 `disposeSession: true` 时一并销毁。查看／编辑切换仅更新编辑属性，保留正文页和段落对象。

- 聚焦、IME、表格拖拽分别持有独立 pin 租约。IME 和拖拽期间延后模型投影更新；滚动与后台测量仍保留活跃段落。结束／失焦／取消／销毁释放相应租约。
- `beforeinput`、原生回退 `input`、`composition*` 和键盘命令共用 WordKernelSession。逻辑光标保留永久 ItemID；Undo 删除原节点后按 ItemID 迁移。模型提交和光标恢复期间抑制陈旧原生 `selectionchange` 回写。
- 局部刷新直接复用测量池已裁切的 `WordDomData`，大表使用原有 `projectWordTablePageSlice`。keyed morph 在当前挂载页内更新，保留活跃段落及祖先链；不为刷新释放 focus pin。新媒体按需读取 CAS，并释放编辑器创建的 URL 和缓存 pin。
- 逻辑全选只加载首尾语义端点；文本提取和复制按需读取受影响块，绝不挂载冷页。跨块替换／删除通过 `replaceTextRanges` 进入一次事务和一次 Undo；同节段落链允许合并，跨节文本替换保留节边界。高亮只把视口内已挂载片段的相交矩形绘制到单个 Canvas 2D，不创建逐片段 DOM。
- 跨段格式统一调用 `formatTextRanges`，整次格式命令仅产生一次 Undo。命令控制器覆盖字符／四字体角色、段落／标题／编号、表格结构与尺寸、CAS 插图、分页符／域、修订审阅和永久批注。表格列与行提供实际指针命中 handle。
- 建议覆层提供逐 hunk 和整 branch 的采纳／拒绝；直写模式提供按 run 撤回，并保留后续人类编辑。Presence 节流发送永久坐标，远端标签只出现在已挂载页。SDK 不持有网络连接服务、身份或 Agent Runtime。

## 构建与架构检查

开发 worktree 的 `pnpm exec tsc --build tsconfig.json`、`pnpm check:boundaries`、`pnpm check:compat` 和 `pnpm exec tsc --project tsconfig.tools.json` 已通过。最终源检查结果见[三线集成验收](v3-parallel-acceptance.md)。

## 模型定向测试

```bash
pnpm exec vitest run packages/editor/tests/word-v3-selection.test.ts --reporter=dot
```

5 项覆盖 501 个冷块全选／复制、精确 UTF-16 与永久端点、跨块删除合段的单步 Undo、四字体与表格／永久批注命令、Undo/Redo 后被删除段落的光标迁移。热路径 spy 指向实际运行的 `assetDigest` 模块。

## Chromium 开发功能样本

```bash
pnpm exec vitest run packages/editor/tests/word-v3-browser.test.ts --reporter=verbose
```

最近开发样本两个浏览器用例全部通过，分别耗时 3.046 s 和 0.891 s；空白文档首空段覆盖原生元素边界输入及中文组合输入。真实 Chromium 进程退出码 0：2,000 个实测物理页，IME 组合期间顺序测量并跳至第 500 页。全部检查均为硬断言，未放宽门槛。

| 指标 | 开发样本 | 门槛 |
| --- | ---: | ---: |
| 查看／编辑切换最大耗时 | 0.1 ms | <50 ms |
| 单字输入与局部刷新最大耗时 | 9.6 ms | <50 ms |
| 四种建议审阅最大耗时 | 13.9 ms | <30 ms |
| 完整渲染子树峰值元素数 | 411 | <8,000 |
| 热路径 assetDigest | 0 | 0 |
| 模式窗口正文 childList 变化 | 0 | 0 |
| 全选前／后的挂载页数 | 12 / 12 | 不因全选挂全篇 |
| 销毁前活动 pin／销毁后 pin | 4 / 0 | 销毁归零 |
| 销毁后 host 子节点数 | 0 | 0 |

功能断言包含 Enter／段首 Backspace／Ctrl+Z/Y、焦点节点身份、带图片和域的中文组合文本保留、全选及跨 500 页 Shift+Click 的独立文本前缀与 ClipboardEvent 精确比对、Playwright 实际鼠标列宽／行高拖拽及落盘重开、人类与 Agent 并发、四种审阅、邻段聚焦下 Agent 新表采纳的 DOM 可见性与焦点身份、Presence、保留人类后续编辑的 run 撤回，以及销毁后监听不再提交输入。

中文输入自动化使用 Chromium composition 事件和其真实 contenteditable DOM 缓冲区，不冒充操作系统输入法实机验收。剪贴板标准路径在模型范围预取后同步写 ClipboardEvent，兼容 LAN HTTP；若用户在冷范围仍加载时立即复制，则按需完成后尝试浏览器 legacy copy，浏览器拒绝该权限时显式报错并要求再次复制，不声称绕过浏览器权限。

## 最终双来源基准

```bash
DOFFI_STRESS_DOCX=/Users/danny/.gemini/antigravity/brain/4a4512f0-8dc4-43b2-be06-f095a3903f0e/scratch/stress-600p.docx \
DOFFI_WORD_V3_EDITOR_REPORT=/tmp/doffi-phase2-3.json \
node scripts/phase2-3-word-editor-benchmark.mjs
```

脚本独立依次新建 Chromium，合成 2,000 页与指定真实 DOCX 都通过才退出 0。JSON 保留时间、Node／CPU／Chromium 版本、全部原始指标与失败项；导入和授权宿主字节准备在交互计时之外，Kernel 使用显式 inline fallback，不将此结果标为 Worker 性能。真实文件名不作为原生 Word 页数证据。

最终双来源结果见本文末节。现有 Sub-Phase 2.2 未声明的高级排版范围继续保留，本文不扩大为原生 Word 像素一致性、操作系统 IME 或 Chrome 109／Firefox 115 实机验证。

## 视口选区 Canvas 补丁

为避免密集正文全选时产生数千个矩形 DOM 节点，选区层改为同一 ShadowRoot 中的单个视口 Canvas 2D。其 CSS 尺寸仅为可见滚动容器的 `clientWidth/clientHeight`；设备比例最多 2，位图每边最多 4,096 像素，不随全文高度增长。滚动、宿主尺寸变化和窗口 resize 都更新位置与绘制；销毁时断开监听、ResizeObserver 并将位图宽高置零。

本补丁的 Chromium 开发回归为 3 项全部通过，耗时分别为 3.187 s、0.820 s 和 0.908 s。新增密集来源包含 1,200 个独立文字片段，断言全选前后完整渲染子树元素数相同，只有一个高亮 Canvas 且没有子节点；读取真实 Canvas 像素 alpha 验证可见选区确实绘出。滚动及宿主 resize 后仍有可见选区，模拟 `devicePixelRatio=8` 时位图仍受上界限制，清除选区后像素透明，销毁后位图宽高为零。

2,000 页功能样本同时保留全部既有硬断言：模式切换最大 0.1 ms、打字局部刷新最大 9.9 ms、建议审阅最大 12.6 ms、热路径 SHA 为 0、完整渲染子树峰值 389。脚本 JSON 新增 `selectionCanvasConstant` 与 `selectionBitmapBounded` 硬断言。该处为开发样本；最终真实 stress 数据见本文末节。

<!-- integrated-acceptance -->
## 合并源双来源独占实测

运行：2026-12-04 16:45:49 +08:00，Node v24.16.0，Apple M5，Chromium 158.0.8127.108。完整原始样本：[metrics.json](../evidence/v3-phase2-3/metrics.json)。

| 来源 | 实测页数 | 切换最大 / ms | 输入刷新最大 / ms | 建议审阅最大 / ms | DOM峰值 | 热路径SHA |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| synthetic-2000-pages | 2000 | 0.100 | 2.700 | 7.200 | 261 | 0 |
| stress-600p.docx | 598 | 0.500 | 14.800 | 17.600 | 4606 | 0 |

两来源均通过全部硬断言，切换／输入 <50ms、审阅 <30ms、DOM <8,000、热路径 SHA=0；全选前后均仅挂载12页，跨500页Shift+Click、精确剪贴板、IME中途滚动、表格真实指针拖拽及落盘、并发建议和按run撤回、dispose清零全部通过。真实原件为84,899字节，SHA-256 `74c6f8467971c7c6ab192ca89b089ad8eab1344fe8a519d377820334628de6df`；598页是当前渲染器实测，不作为原生Word页数证据。

早期合并源真实审阅曾为55.5ms，超过30ms；保留[未达标诊断](../evidence/v3-phase2-3/review-before.json)。修复在布局推进收敛且源／样式上下文一致时复用未变化的后缀，样式、复杂续页或无法证明一致时回退重测；没有放宽计时或断言。[布局回归](../../packages/editor/tests/word-v3-layout-refresh.test.ts)比较全新预览与编辑分页的源节点和几何，并验证动态标题CSS。顺序测量的显式租约避免滚动窗口误取消测量。

[片段固定回归](../../packages/editor/tests/word-v3-pin-fragments.test.ts)覆盖224页长段中部112→219、200页巨表中部100→195；输入／IME／拖拽只钉住实际片段及±2页，挂载峰值均14页，DOM峰值分别2,672／457，活跃节点身份不变，销毁后pin与host均为零。双参pinBlock旧行为保留，新可选pageIndex拒绝非法页。该补充不替代OS输入法或旧浏览器实机验收。

<!-- integrated-engineering -->
## 最终集成工程检查

最终运行时代码 `af42e2f`：包构建、边界、ES2019／旧浏览器静态兼容、工具类型（Node编译器heap 8GiB）和Playground构建通过。完整测试 406 文件、4,451 通过、2项起点已有失败、零跳过；新增功能无失败。4项独立packed消费全部实际执行通过。完整命令、两个基线失败、各线commit、公共入口与三线原始证据见[三线本地验收](v3-parallel-acceptance.md)。整体测试退出1，未宣称全库全绿。


## Wave A.5 审计修复（2026-12-04）

基线 `feat/docx-perf-ux@ab6cc5f`。`parts()` 和同步 `clipboardText()` 只遍历 `sectionIndex !== undefined` 的正文 chunk；两节之间夹入页眉／页脚的合成包验证 Ctrl+A 复制、整段替换／删除、一步 Undo/Redo 与持久化重开均保留 story。跨节替换保留节容器，避免请求非法的跨节段落合并。

表格柄限定 `.word-v3-body table[data-node-id]`，正文与页面祖先缺失时跳过；页眉含表格的浏览器回归覆盖只读→编辑与滚动，0 错误、0 页眉拖拽柄。滚动仅更新选区 Canvas，结构装饰仅随内容／挂载页／模式／Presence 变化刷新；完整测量后的纯滚动保持页、正文表格柄与 Presence 子节点身份，折叠光标 0 矩形、0 source span 几何扫描。段落顺序用按 `WordChunkView` 隔离的 WeakMap 缓存，并验证结构编辑后刷新。

`changedSelection()` 仅对最多 4 个正文 chunk 预取；代数、选区身份变化及 dispose 阻止后续旧读。大选区保留冷模型；copy/cut／格式／删除仍按需加载。浏览器基准先在冷开状态触发 Ctrl+A，再实际分派 copy 进入异步 textarea 回退，独立按全部正文节点核对精确全文；原有同步 ClipboardEvent 与跨 500 页 Shift+Click 断言保留。

最终定向：Editor 4 文件／18 项、Core 编辑契约与 Office DOCX 编辑契约均通过。工程门禁、串行双来源基准与原始 JSON 见 [Wave A.5 集成记录](v3-parallel-acceptance.md#wave-a5-审计修复验收2026-12-04)。没有修改 V1 或放宽原门槛。
