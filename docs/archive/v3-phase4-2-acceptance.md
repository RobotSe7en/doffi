# Presentation v3 Sub-Phase 4.2 实现与验收

> 2026-12-05 集成验收：最终代码 `2d3b640b` 的门禁、定向测试、独占基准及实机边界统一见 [Wave B 总验收](v3-wave-b-acceptance.md)；以下保留各线局部记录。真实 Word 目录变体 1,033.7ms 未达原 <1s 目标，按用户最新指示不再作为阻断，原始失败标志与退出码均保留。

日期：2026-12-04（Asia/Shanghai）。独立分支 `feat/v3-presentation-42`，共同起点 `6daa42b`。本记录区分本线局部验证与主代理合入后的 Wave B 总验收；不把尚未运行的最终独占基准写成通过。

## 实现范围

- [单页舞台](../../packages/render/src/presentation-v3/slide-stage.ts) 只挂载当前页，前后 ±1 页只预热 `SlideChunkView` 数据，不预读媒体。主画布在查看／编辑间保持同一个 DOM 实例。共享定义经[局部场景投影](../../packages/render/src/presentation-v3/scene.ts) 解析母版、版式、主题、占位符与继承形状，不组装 V1 整包 DOM。
- 几何／自定义路径、连接线和基础图表复用第一方算法；表格、组合、四字体角色、段落、列表、文本方向、当前 CRDT 标记与批注标记从当前页源投影。宿主字体按当前页实际请求加载；`auditFonts()` 提供局部替代／缺字诊断，源字体名称保持在 CRDT 中。
- [媒体调度](../../packages/render/src/presentation-v3/media-scheduler.ts) 默认预算 120,000,000B，计入 CAS 字节、Blob 字节、解码像素和在途读取。视频／音频优先使用宿主授权的可播放 URL；回退读取以 256KiB 小块推进，快速切页取消后续读取并忽略旧结果。同一 CAS 的并发读取合并。图像先复用核心栅格头尺寸算法预检真实像素，再创建 Blob／解码，未声明或错误的自然尺寸不能绕过预算；零 SHA、零 WebCodecs。
- [缩略图](../../packages/render/src/presentation-v3/thumbnail-strip.ts) 使用独立低清 Canvas 投影与虚拟窗口，位图 LRU 最多 64 项。24,000,000B 总预算包括缓存、可见 Canvas 与临时位图转换，生成转换串行；`createImageBitmap` 仅为检测后的增强，标准 Canvas 回退可用。缩略图不会读取非活跃页的媒体；可复用宿主提供的已解码活跃图片，其余媒体显示图像占位。页面编辑只失效对应 chunk 的缩略图。
- [编辑器](../../packages/editor/src/presentation-v3/editor.ts) 提供对象选择／框选／多选、移动、八向尺寸手柄、旋转、对齐、层级、组合／解组、页插入／复制／重排／删除、补偿 Undo／Redo、就地富文本输入、表格单元格与备注。所有提交调用 `PresentationKernelSession`；拖拽与 IME 保持活跃输入 DOM。建议面板支持逐 hunk／整分支接受拒绝、Presence 呼吸框与直写任务撤回，放映复用同一舞台和媒体调度。
- `dispose()` 移除事件、订阅、rAF、舞台与编辑 DOM、可见 Canvas、缓存位图和媒体 Blob URL；宿主仍拥有 Session 的关闭时机。

## 局部构建

独立 worktree 已运行 render/editor 的 TypeScript 增量构建。共享入口由 Lead 在 Step 2 统一导出；本线未修改共享 `index.ts`。本地仅为编译在忽略的 dist 中临时连接导出；测试浏览器在 `.cache/` 生成同样的 API shim。Lead 需在 core 共享入口导出 `wordImageSize as readChunkImageDimensions`，算法本身不变。

## 架构与兼容检查

`node scripts/check-boundaries.mjs` 与 `node scripts/check-compat.mjs` 已通过。未新增依赖、禁用第三方编辑器、网络服务、宿主状态、鉴权或 LLM 代码。V1 冻结路径、历史两项测试、共享入口与 Playground 改动为 0。

## 定向单测

显式文件：

- [媒体与 LRU](../../packages/render/tests/presentation-v3-media.test.ts)：Range 分块、缓存／URL 复用、并发 CAS 去重、过期读取取消、总预算、图像真实尺寸预检、原生流 URL 优先、非法 URL 拒绝、位图 close 与 Canvas 归零。
- [场景](../../packages/render/tests/presentation-v3-scene.test.ts)：单页懒加载、母版继承、当前 CRDT 变换。
- [真实浏览器](../../packages/editor/tests/presentation-v3-browser.test.ts)：单页与 200 页缩略图虚拟化；真实 pointer 移动／缩放与 Undo／Redo；中文 composition 事件和 UTF-16／四字体 mark；表格／备注与页增删复制重排；Presence、建议采纳和直写撤回；Canvas 回退与销毁；实际 PCM WAV／WebM 经授权 HTTP Range URL 的原生播放；第一方图表／组合／字体角色；实际 UI 编辑→原生 PPTX 导出→v3 重开，核对当前文本、形状、图片、几何和备注。

最后一次完整浏览器执行为 9 项通过、0 失败、0 skipped，真实 Chromium；随后媒体 CAS 并发去重与栅格预检的非浏览器定向测试为 2 文件／10 项通过、0 失败。主代理会在最终合入源重新执行全部三个文件。没有修改两项既有失败单测，也未宣称全库全绿。

## 独占压力脚本

[phase4-2-presentation-ui-benchmark.mjs](../../scripts/phase4-2-presentation-ui-benchmark.mjs) 构建 200 页、200 个 4096×2304 图片指针、200 图表、母版形状、10 音频和 10 视频指针，含实际 PCM WAV 与由标准录制器准备的短 WebM。计时从已准备内存分块包的 Session 打开及 UI 挂载开始，包含首帧／媒体就绪；原生导入、fixture 准备和浏览器 bundle 加载位于计时外。

脚本断言冷开 <1,000ms、冷跳第150页和所有声明切页 <30ms、同画布切换 <50ms、缩略图帧间隔 p95 <25ms 与掉帧比例 <10%、总缓存 <150,000,000B、LRU ≤64、单页 DOM、流 URL 优先与媒体正文整包读取为0、IME、热路径 assetDigest=0、销毁归零。完整对象／页／协作与原生重开交互硬断言同时由上述定向浏览器测试承担。原始帧间隔和所有切页样本完整保留，失败样本不丢弃。

默认只 stdout 与 `.cache/phase4-2-presentation-ui/metrics.json`。只有显式 `DOFFI_UPDATE_ACCEPTANCE=1` 才更新本文末尾专有测量段。最终串行基准尚待 Lead 执行并在 Wave B 总报告落盘原始证据。

## 验证边界

真实浏览器测试的中文输入为原生 editable DOM 上的 composition 事件与 UTF-16 断言，不冒充 OS 输入法硬件实机验证。Chrome 109、Firefox 115.40 ESR 与 LAN HTTP 非安全上下文的本轮实机验证尚未执行；静态 ES2019 门禁不替代这些环境。PowerPoint／WPS 的原生编辑、排版和播放未实机覆盖。缩略图为低清导航投影，非静态 Office 视觉一致性证据；未读取的非活跃媒体显示占位。

当前 PPT 图片导入／导出和上传验证均限定 PNG、JPEG、WebP；EMF 原件保留并使用其 PNG 预览。尺寸预检与该既有可渲染范围一致，未新增 GIF／BMP／SVG 支持声明。

V1 代码仍保留，本线不执行 Wave C 物理切净。


## 背景与原生文本适配补强（待最终浏览器重验）

修正导入源将背景图放在 slide/layout/master 的直接 `img[data-office-background-image="true"]` 子节点、而非根属性路径的映射。背景按 slide→layout→master 解析已授权 CAS。文字适配补齐 `autoFit=normal/shape`、`fontScale`、`lineSpacingReduction` 及占位符继承；只更改当前视图字体和几何，不回写源 CRDT。新增纯函数与场景回归已执行，新增真实浏览器背景／缩放／行距／自动适配回归已编写，等待 Lead 独占时段执行。旧 source76932ef9 压力指标不能作为补强后的最终验收。

## 原子交互、IME 交接与分类型缩略图补强（待最终浏览器重验）

多对象移动、对齐、层级、删除、解组和多目标格式统一走共享 `applyAtomicEdits()`，一次 Kernel 提交与一次 Undo；并发插入将原文本打散时，文本替换删除片段和新插入也在同一原子批次中提交，并按永久身份保留不属于用户选区的并发字符。查看模式切换在正文或备注 IME 组合中延后，组合提交后才关闭编辑缓冲，避免丢字。文本框快捷键 Undo／Redo 直接走 Session。

缩略图按 column／line／pie 保留真实图表种类；数值范围、分类位置与线段裁剪复用第一方图表算法，纯算法三项回归通过。新增 `presentation-v3-interaction-closure-browser.test.ts` 覆盖全部八向手柄、旋转、框选多选、键盘移动／多选原子 Undo、工具栏对齐层级、多选删除、正文与备注 IME 切换、并发文本片段原子替换、拒绝 hunk／整分支、实际全屏放映导航。测试已编写，需 Lead 授予浏览器独占后执行，不能依据旧样本宣称这些新增硬断言已过。

## 补强后的定向验证（2026-12-05）

本轮上述待验证项已在独立 worktree 执行：3 个明确浏览器文件共 **29 项通过、0 失败、0 skipped**，另 4 个纯函数／场景／媒体文件 **16 项通过**。render/editor TypeScript 构建、边界、ES2019 静态兼容与 `git diff --check` 通过。浏览器完整列表为：

- [原始 UI 与原生重开](../../packages/editor/tests/presentation-v3-browser.test.ts)：9 项。
- [完整手势／原子审阅交互](../../packages/editor/tests/presentation-v3-interaction-closure-browser.test.ts)：17 项，实际逐一拖动八向缩放与旋转手柄、鼠标框选、键盘移动、点击对齐／层级／拒绝按钮、实际全屏进入／翻页／退出；多目标格式与最外层解组、并发文本片段替换均核对单次 Undo；正文和备注组合输入期间延后只读切换，备注组合输入期间拒绝切页。
- [图片背景与文本适配](../../packages/render/tests/presentation-v3-background-fit-browser.test.ts)：3 项，核对背景 CAS 实际解码、字号／行距缩放和 normal／shape 自适应，并断言视图变化不改源几何。

原始 JSON 保留于独立 worktree `.cache/presentation-v3-review/browser-before.json` 和 `browser-final.json`；主代理在 Wave B 证据目录收集最终副本。完整 29 项先运行通过，随后添加备注 IME 切页保护再完整运行，最终仍为 29／29。浏览器原生退出全屏的 `fullscreenchange` 也同步恢复编辑 UI。

这份补强验证没有重新执行压力基准。旧 `source76932ef9` 的冷开、切页、滚动与缓存指标保留为旧验收，必须由 Lead 用最终源的串行独占样本替换；不据旧指标将新源性能门槛勾为通过。

## 输入队列竞态补强（2026-12-05）

模式请求以递增 token 校验执行前与 await 后状态，旧只读请求不能覆盖较新的编辑请求或关闭其输入框。文本 capture／format 从同一 projection 与永久 ItemIds 重算批次，提交 `expectedProjections`；仅对精确 projection guard 的 RevisionConflict 最多重映射重试 8 次，其他错误直接失败。Undo／Redo 并入同一输入队列，使用原生缓冲代次保护期间新键入与新组合输入；沿最近存活身份重放增量，稳定后才收口 DOM。

新增四个确定性真实 Chromium 用例（本地 apply 阻塞、待处理 remote 帧及 managed-store Undo 阻塞）全部通过：模式请求取消保留活跃输入；remote 已排队时输入保留 X、格式不误改 Y；Undo 期间新 E 得到 ABE 且 DOM 同步；异步关闭期间新 IME 保持并拒绝切页。最终明确 3 个浏览器文件共 **33 通过、0 失败、0 skipped**；原始 JSON 位于独立 worktree `.cache/presentation-v3-races/targeted-before.json`（21 项）与 `browser-final.json`（33 项）。未重跑压力基准，性能结论仍等待 Root 最终源独占验收。
