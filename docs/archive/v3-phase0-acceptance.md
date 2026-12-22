# v3 Phase 0 交付与验收

2026-12-03，按 [统一架构第 7.3 节](v3-unified-architecture.md#73-立即可派发的-phase-0--phase-1-codex-并行清单) 实现 A0/A3/B1，并修复 Gemini 提出的四项问题。原始 DOCX 的首次 A0 完整事务仍超过 350ms，**Phase 0 的严格性能验收尚未全部通过**。此次交付不包含 Phase 1 的 CRDT、分块包或 Worker，也未切换持久化格式。

## 实现

| 拆分项 | 完成内容 | 自动回归 |
| --- | --- | --- |
| `p0-a0-edit-peek` | `DocumentEdit.hasSource` 仅查索引，不分配视图；move 标记清理按需用 `peekSource` 读取只读视图。修订循环不再逐条生成全树快照。采样同时发现 `removeSource` 逐次调用全树 `textPositions`，现按删除子树和祖先计算相对位置，缓存当前准备期间的子树长度；其他文本变更使缓存失效。 | [批量接受／拒绝、原子性、撤销重做、重开、局部映射与完整位置参考对拍](../../packages/core/tests/word-revisions.test.ts)；现有 DOCX 行／单元格／移动修订回归。 |
| `p0-a3-toc-lines` | TOC/TOF/TOA/BIBLIOGRAPHY 和多行 INDEX 使用扁平行块；保留 TOA 类名。页码变化复用行、标题和脚本节点；只有新字符／脚本才重新探测域字体。纯单栏目录先批量读取行矩形，再前向插入页间隙。分页模式由分页器统一重建索引，连续模式保留索引更新。 | [662 行节点复用](../../packages/render/tests/word-tof-convergence.test.ts)、[每行一次矩形读取且无内联 Range 扫描](../../packages/render/tests/render-perf-optimizations.test.ts)、[去重 reindex](../../packages/render/tests/preview-dirty-flag.test.ts)。 |
| `p0-b1-shared-host` | 工作台拥有一个 iframe、缩放舞台与 `SourceProjection`；交互面板保留批注侧栏。编辑器在首次进入编辑时创建，此后保留，使用 AbortController 交接输入／拖拽监听器；修订节点直接查现有源索引。保留原生选区，缺省光标与格式状态在下一帧更新，显式 focus 立即初始化光标。退出编辑先收齐 IME 和待处理布局，还原编号内容、编辑属性和 user-select；独立组件仍可自行挂载。共享画布按 session 对象身份隔离。 | [默认／workspace 模式、缩放、零重解析、输入、历史、批注、待处理宿主事务、快速切换和 IME](../../tests/browser/workbench.spec.ts)、[跨 session 拒绝](../../packages/editor/tests/shared-preview.test.ts)。 |

插入目录和插图目录现在只有一次插入提交；该提交的渲染自动完成域求值与页码收敛。把派生值写回源仍由现有“更新页码与目录”命令显式执行，避免第二次自动提交、额外撤销步骤和全篇刷新。

## 审查修复

- 只读冷开不再创建编辑器；挂起编辑器的 ready 回调不再调用 activate。退出编辑恢复原始编号节点及可访问性属性，修订着色通过既有 SourceIndex 查找，避免全篇 `[data-node-id]` 扫描。
- 共享画布的挂起编辑器忽略字体回调，由当前活跃的只读交互层完成字体更新；恢复编辑不会再次消费同一字体事件。独立编辑器仍保留挂起期间的字体待更新状态。
- workspace 的交互工具栏仅在编辑态隐藏，默认只读宿主仍能使用文字／对象／矩形选择和缩放。
- 存在性判断改用 hasSource，不再构造并冻结 peekSource 视图。

[单元回归](../../packages/editor/tests/editor-browser-audit-fixes.test.ts)覆盖挂起初始化零 activate 和零扫描、异步字体零待更新标记；[浏览器回归](../../tests/browser/workbench.spec.ts)覆盖真实编号 DOM 还原、可访问性、工具栏、缩放，以及首次创建和已保留编辑器两种异步字体场景。字体用例在进入编辑后继续 focus、等待帧和 settled，断言零 HTML 解析、根节点身份不变，防止把全篇重建延后到模式 Promise 之后。

## 性能与口径

环境：Node.js `24.16.0`，本机 Chrome `158.0.8127.107`，Playwright 视口 `1280×800`。浏览器几何用例加载仓库自带 `Noto Serif CJK SC` 并断言字体已加载；字体文件为 [serif-regular.woff2](../../apps/playground/src/assets/word-fonts/serif-regular.woff2)，SHA-256 为 `83426e642e3a31068ad0821ee44aaf3b944e0fdceaf6f48ecc3ea26e448a5b18`，沿用现有字体许可。

| 负载 | 本机结果 | 验收 |
| --- | --- | --- |
| 73,044 个源节点、3,489,186 字节 HTML、220 条修订；分别接受／拒绝，各三轮完整 `session.prepare` + `session.commit`（每轮后撤销还原，撤销不计时） | 接受 `248.687 / 214.698 / 208.986 ms`；拒绝 `163.082 / 157.401 / 152.382 ms`；每轮一个 `parseCurrent` 检查点 | 六轮均 `<350 ms`；[可复现脚本](../../scripts/phase0-word-benchmark.mjs) |
| 662 个标题的目录插入、域收敛和完整布局 | 最终浏览器复测 `1,403 ms`，662 行，16 个行间页间隙，34 页总布局；没有目录行越出页内容区；一个修订、一个撤销步骤 | `<1.5 s` |
| 600 页、72,824 个源节点、220 条修订；查看→编辑→查看→编辑→查看，首次包含编辑器创建 | `5.5 / 0.8 / 2.2 / 0.6 ms`；冷开编辑器数为零，切换零 HTML 解析；iframe、源节点及 session 快照身份不变 | 每次 `<50 ms` |

上述三个负载分别由脚本或浏览器测试构造。此前记录的 600 页 `0.6～1.4ms` 包含只读期的提前初始化，已撤回，不能作为首次切换结果。模式耗时计量到 `await setEditing()` 返回；缺省光标和格式状态在下一帧更新，显式 focus 会立即初始化光标。

用户随后提供历史 `stress-600p.docx`，大小 84,899 字节；从原件重新导入得到 73,137 个源节点、7,897,445 字节 HTML、220 条修订。文件保留在用户授权的外部路径，通过参数／环境变量读取，不纳入 Git。

| 原件复测 | 本机结果 | 结论 |
| --- | --- | --- |
| 完整 prepare + commit，各三轮，撤销还原不计时 | 接受 `396.538 / 264.744 / 242.008 ms`；拒绝 `306.441 / 250.404 / 242.898 ms`；每轮一个 parseCurrent 检查点 | 首轮超过 `<350ms`，基准脚本如实返回失败；后续五轮达标。未以热态样本替代首轮。 |
| 只读冷开及首次模式切换 | 冷开 `13,195ms`，编辑器数为零；固定字体布局 879 页；四次切换 `21.0 / 4.6 / 9.8 / 4.6ms`，零 HTML 解析，源和 iframe 身份不变 | 模式切换 `<50ms`；冷开仍需后续架构工作，不宣称达到 Phase 1～5 门禁。 |
| 退出编辑 → 只读态加载新 Web 字体 → 再进入编辑 | 切换 `9.8ms`；focus、下一帧和 settled 后仍零 HTML 解析、根节点身份不变 | 没有第二次全篇字体渲染。 |

原件使用同一份仓库字体，映射宋体／Calibri／Cambria 到 Noto Serif；879 页是该固定替代字体下的实测布局，不是 Word 原生页数一致性声明。这次补做的是原件的当前实现复测，没有修改前同环境的同源对照。

## 检查

- `pnpm build:packages`、`tsc --project tsconfig.tools.json`、`pnpm check:boundaries`、Playground 类型检查与生产构建通过。
- 扩大到整个 core、相关 Word render、全部 editor 单元测试及原生 DOCX 修订回归后，**2,262 项通过，2 项既有失败**；下节逐项列明，未计为通过。
- 审查修复后相关单元／DOCX 回归 **248 项通过**；最终相关浏览器检查 **20 项通过**，覆盖新增的只读／字体回归、原件、目录、域缓存与复制、JS/React 工作台、600 页切换和 IME。进一步的完整独立交互检查有 4 项既有失败，见下节。
- `git diff --check` 及本次新增文档的相对文件链接检查通过。

复现性能与浏览器验收：

```bash
pnpm build:packages
node scripts/phase0-word-benchmark.mjs
# 原件基准保留 350ms 门槛，当前首轮超限时返回非零。
node scripts/phase0-word-benchmark.mjs /path/to/stress-600p.docx
pnpm --filter @doffi/playground build
DOFFI_BROWSER_CHANNEL=chrome node scripts/playwright.mjs test \
  tests/browser/workbench.spec.ts tests/browser/pagination.spec.ts \
  --project=chromium \
  --grep 'Phase 0|public Word reading|React Playground|page fields and TOC|field.*cache|field display'
# 加 DOFFI_PHASE0_DOCX=/path/to/stress-600p.docx 启用原件浏览器复测。
```

基准只作为显式本地性能验收，不挂到普通提交／推送的日常 CI。浏览器用例把小型 JSON 指标写入 Playwright 测试输出目录。

## 扩展检查中的既有失败

以下六项均使用修改前 `643746a` 的源码快照在同一环境复现，错误与当前源一致；没有通过修改预期或跳过断言掩盖失败。

| 检查 | 既有失败 |
| --- | --- |
| `compact-history.test.ts`：parking large structural states | 期望旧树释放一次，实际零次。 |
| `workbook-display-locale.test.ts`：regional separators | `de-CH` 期望弯引号分组符 `’`，本机返回直引号 `'`。 |
| `interaction.spec.ts`：hidden instruction caches | 嵌套域的可见选区得到对象占位符，未得到预期的 `outer result`。 |
| `interaction.spec.ts`：object selection supports ordered node sets | 本机 macOS Chrome 的 Control 点击未得到预期多对象选区。 |
| `interaction.spec.ts`：regions hit multiple nodes | 重新锚定后未出现预期的“待处理”状态。 |
| `interaction.spec.ts`：host styles stay isolated and unmount releases listeners and image URLs | URL 创建次数预期 3，实际 4。 |

这些失败保留为后续问题，不将本次局部验收表述为全仓库 CI 全绿。此次未提交、推送或发布。
