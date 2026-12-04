# Word v3 Sub-Phase 2.4 验收记录

日期：2026-12-04（Asia/Shanghai）。共同起点 `6daa42b`，独立分支 `feat/v3-word-24`。

本记录是 Track 1 的实现与交接记录；**尚未签收完整 2.4**。Step 2 的共享 Core TOC/reply 契约、完整排版缺口修复、主代理合入后的串行压力验收与 Node/Browser PDF 对照仍需完成。V1 文件与两项历史基线测试未改，未 push，也未执行原生 Office、旧浏览器或操作系统 IME 实机验收。

## 已落地实现

- `WordV3Annotations` 在同一虚拟画布上绘制单 Canvas 批注高亮，展示视口内标记，复用一个线程面板与输入缓冲，提供新建、精确定位、`replyTo` 线程回复、解决／重新打开；另有逐条及批量修订审阅面板；滚动仅更新位置和 Canvas，不重建线程 DOM。新建评论当前显式要求单段非空文字选择。
- `WordV3Fields.refreshToc()` 用只读视图候选及独立布局索引预量 TOC，复用已完成块度量，按起始 inset 失效重测；在页码缓存收敛后只调用一次会话事务。没有临时二进制编码、SHA、快照落盘或第二个权威文档。Core 原子命令由主代理补入。
- 打印和虚拟页共用物理页标签与 TOC 增量页码投影。候选当前覆盖 simple-field 的 embed/opaque 结果；复杂 begin/end 跨段原生 TOC 的候选替换尚未完成，不据此声明复杂目录已验收。
- `refresh()` 为内容分支记录已装饰状态，恢复空段光标前只执行一次 `decorate()`；结构装饰仍只随实际内容、模式与挂载结构变化刷新。
- 修复原生 `tblHeader` 属性差异：v3 同时识别 `data-word-repeat-header`（原生导入）与原有 `data-word-tbl-header`，不修改 V1 导入器。

## 非浏览器定向检查

独立 worktree 从已有授权依赖复制并保留相对 workspace links，`node_modules/@doffi/core` 指向本 worktree `packages/core`。离线安装缺少 react tarball，未联网、未改锁文件。

`pnpm build:packages` 及 `pnpm exec tsc --build tsconfig.json` 通过。

`packages/office/tests/docx-v3-complete-roundtrip.test.ts` 通过：合成原生 DOCX 包含四字体、网格、上下文间距、脚注／尾注、页眉／页脚、表格行例外和 220 条 ins/del；经 v3 永久锚点前插／删除、批量接受、原生导出重开及单步 Undo 保留所需语义。原生重开可重新分配源节点／批注身份；没有把 OOXML 身份重新分配误报为分块 ItemId 漂移。

`packages/editor/tests/word-v3-selection.test.ts` 8 项通过。新增 `word-v3-toc-candidate.test.ts` 覆盖 662 行的候选源、永久 embed ItemId 与原始对象零变更。

## 真实 Chromium 排版回归

新增 `packages/render/tests/word-v3-complete-layout.test.ts` 保留硬断言，当前**失败**，不能据此宣称视口／打印全特性等价。实际 8 个物理页与每块高度一致（8=8），原生表头别名修复后所有表格页均存在重复表头；热路径 SHA=0。首次全面几何／story 检查发现：

1. 同一首块含脚注与后续两个字体／标点／网格段落时，后两段没有进入最终物理片段，需修正测量／片段累计。
2. `composeWordNotes` 追加的 endnotes 流被 `measure-pool` 的源 batch 过滤排除，尾注正文未进入输出；还需正确处理 docEnd/sectEnd 归属。
3. 表格片段文字与当前源一致，但部分 live/print `.word-v3-fragment` 包裹高度不同；需继续核查可见文字／单元格几何与总表高度占位。

自动化 composition 事件仍只是 Chromium 的真实 contenteditable 缓冲回归，不是 OS IME 实机。上述失败将在总验收原始证据中保留，修复后应重跑相同文件，不放松断言。

## 专项压力脚本

`node scripts/phase2-4-word-acceptance.mjs` 默认仅 stdout 与 `.cache/v3-phase2-4/metrics.json`；只有 `DOFFI_UPDATE_ACCEPTANCE=1` 才更新本文末尾的独占测量段。脚本依次测 1,760 页／662 标题／220 修订／跨页表格合成来源与已授权真实 DOCX，明确断言冷开 <1,500ms、TOC <1,000ms、修订 <300ms、旧 2.3 模式／输入 <50ms、DOM <8,000 与热路径 SHA=0；原 2.3 真实鼠标拖拽、IME、协作与 dispose 断言一并复用。脚本未在独立线跑完整压力负载；最终指标由主代理合入后独占执行，不虚填测量值。

## V1 Word 物理切净只读清单

本轮不删除也不修改这些路径。Wave C 需先完成蓝绿闭环、迁移下列直接依赖和测试，再执行切净。下面按实际相对模块引用解析，记录基点上直接导入／动态类型引用的调用方；`@doffi/*` 公共 API 的间接消费者仍应随公共入口蓝绿切流检查。

### `packages/core/src/document/html.ts`

- `packages/core/src/document-session.ts`
- `packages/core/src/document/annotations.ts`
- `packages/core/src/document/edit.ts`
- `packages/core/src/document/presentation.ts`
- `packages/core/src/document/state.ts`
- `packages/core/src/document/text-revision.ts`
- `packages/core/src/document/word-container.ts`
- `packages/core/src/document/word-format.ts`
- `packages/core/src/document/word-row-omissions.ts`
- `packages/core/src/document/word-table-run.ts`
- `packages/core/src/document/word.ts`
- `packages/core/src/session/anchors.ts`
- `packages/core/src/session/presentation-context.ts`
- `packages/core/src/session/presentation-geometry.ts`
- `packages/core/src/session/presentation.ts`
- `packages/core/src/session/resources.ts`
- `packages/core/src/session/table-edit.ts`
- `packages/core/src/session/word-block-content.ts`
- `packages/core/src/session/word-cell-revisions.ts`
- `packages/core/src/session/word-comments.ts`
- `packages/core/src/session/word-content-comments.ts`
- `packages/core/src/session/word-content-move.ts`
- `packages/core/src/session/word-content-range.ts`
- `packages/core/src/session/word-content-revisions.ts`
- `packages/core/src/session/word-content.ts`
- `packages/core/src/session/word-control-edit.ts`
- `packages/core/src/session/word-drawing-edit.ts`
- `packages/core/src/session/word-edit.ts`
- `packages/core/src/session/word-format-revisions.ts`
- `packages/core/src/session/word-inline-content.ts`
- `packages/core/src/session/word-list-content.ts`
- `packages/core/src/session/word-list-edit.ts`
- `packages/core/src/session/word-math-edit.ts`
- `packages/core/src/session/word-native-ranges.ts`
- `packages/core/src/session/word-native-resources.ts`
- `packages/core/src/session/word-paragraph-mark.ts`
- `packages/core/src/session/word-reference-edit.ts`
- `packages/core/src/session/word-replacement-context.ts`
- `packages/core/src/session/word-reset-text.ts`
- `packages/core/src/session/word-revisions.ts`
- `packages/core/src/session/word-row-revisions.ts`
- `packages/core/src/session/word-section-edit.ts`
- `packages/core/src/session/word-split-continuation.ts`
- `packages/core/src/session/word-story-container.ts`
- `packages/core/src/session/word-story-copy.ts`
- `packages/core/src/session/word-styles.ts`
- `packages/core/src/session/word-table-edit.ts`
- `packages/core/src/session/word-table-styles.ts`
- `packages/core/src/session/word-text-format-edit.ts`
- `packages/core/src/session/word-tracked-structure.ts`
- `packages/core/src/session/word-watermark.ts`
- `packages/core/src/session/workbook-content.ts`
- `packages/core/src/session/workbook-interaction-budget.ts`
- `packages/core/src/session/workbook-object-text.ts`
- `packages/core/src/word-query-view.ts`
- `packages/core/src/word-v3/table-review.ts`
- `packages/core/src/workbook/charts.ts`
- `packages/core/src/workbook/comments.ts`
- `packages/core/src/workbook/content.ts`
- `packages/core/src/workbook/model.ts`
- `packages/core/src/workbook/objects.ts`
- `packages/core/src/workbook/source.ts`
- `packages/core/tests/core-optimizations.test.ts`
- `packages/core/tests/word-table-prepare-perf.test.ts`

### `packages/render/src/pagination.ts`

- `packages/render/src/preview.ts`
- `packages/render/src/word-fields-eval.ts`
- `packages/render/tests/pagination-virtualization.test.ts`

### `packages/editor/src/rich-text.ts`

- `packages/editor/src/index.ts`
- `packages/editor/src/presentation-editor.ts`
- `packages/editor/src/workbench.ts`
- `packages/editor/tests/shared-preview.test.ts`

清理次序：先迁移公共入口和宿主渲染／输入分支，再迁移独立消费与原生往返测试；最后检查 `rg` 的残余引用、构建产物、边界与旧浏览器静态兼容。此清单只做盘点，不授权 Wave B 修改冻结文件。

<!-- phase2-4-measurements -->

尚无主代理最终串行测量样本。
