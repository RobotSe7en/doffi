# v3 Office fidelity 实施与验收

基线：`origin/main@9a26c7cbc0906ce9a31bf0d360f8146848faaa83`。工作分支：`feat/v3-office-fidelity`。

本轮按 Wave 1（A/C/D 文件隔离并行）→ 汇合门禁 → Wave 2（B）执行。仅包含自动化单测、共享浏览器渲染与烟测；不包含本机 Microsoft Office / WPS 互操作，静态兼容检查也不代表精确旧浏览器实机验证。

## Track A：Word v3 精细排版

恢复三个独立排版 compositor，未恢复 V1 预览／分页／会话。浮动表与居中环绕在局部 batch 模型上检查节点存在，保留 `page.index` 的零基下标；奇偶按物理 `page.number` 计算。续表绘制使用源逻辑 rowspan、排除重复表头并传递 rowOffset，避免分页 DOM 增大 rowspan 后错误索引。

浮动对象与相邻普通流块有界同批测量，在分页循环内收敛 placement／center-wrap／notes，并在抓取片段前绘制续表。绝对浮动载体不进入流内底边计算；片段去除载体定位避免双偏移。页面与编辑器分别协调 body／behind／front 图层，behindText 位于纸面之上，越出正文边距的对象不被正文裁切。普通文本／表格不激活浮动表与居中环绕，也不增加其 layout pass。居中环绕单元修复离屏池 `visibility:hidden` 误判正文隐藏的问题。

新增 9 项真实 Chromium 回归，包含 margin／page 浮动表、页边距定位、front／behind 方形及紧绕图形、正常与多行切片续表、普通文本／表格惰性门控；以逐字 Range 实测文字避让，检查实际可见、坐标、编辑与 undo 几何一致及零摘要。相关四套件预检 45 项通过；既有 520 行表格测量为 438.60ms，未达原 `<400ms` 门槛，保留失败，最终源另作全库实测。

保留本轮已声明的边界：同页较晚 batch 中的 `v="margin"` 浮动对象不会回溯重排已提交的早批次。

全库集成检查另外发现纯脚注超限消息被新的浮动收敛消息替换。`eef8ea6f` 恢复纯脚注的既有错误消息，浮动对象未收敛仍使用专属消息；原预算与 DOM 清理套件 10/10 通过，未修改既有断言。

## Track C：Word v3 富文本剪贴板

`WordKernelSession.pasteContent` 将段落、字符 marks、四字体角色、链接、列表、表格网格和内联图片放入一个 Kernel 批次，支持单步撤销／重做。先验证完整载荷、预算和全部媒体格式，再入队处理私有副本；只带 path/sha256 的图片必须匹配本会话已授权资产。跨父选区保留单元格和节的所有权。新增段落／表格使用连续位置键，新文字 marks 直接引用本次插入的 ItemID。

同步且有界的已加载选区提供语义 HTML 和严格内部 JSON；冷选区仍使用原 textarea／`execCommand("copy")` 纯文本路径。外部 HTML 仅提取白名单格式，不读取远程图片；宿主 `paste` 及原生事件支持 keepSource／mergeFormat／plainText，只读态禁止剪切和粘贴。

新增 5 项测试通过，包含两项真实 Chromium 测试：内部富文本／表格／同文档图片 copy → parse → paste、一次 undo/redo、恶意 HTML、非法控制字符、三模式、多行文本、只读拦截、伪造 CAS、文本／块／16 MiB 媒体预算。真实复制阶段 `assetDigest === 0`，将 `loadAsset` 改为抛错仍无调用。现有大型冷复制套件由汇合及最终验收另行记录。

## Track D：三格式 v3 OOXML 回归

新增 DOCX 15、PPTX 18、XLSX 13 项测试，针对性运行 **46/46 通过**（38.27s，`/tmp/doffi-d-all.log`）。每例使用真实 v3 会话编辑及撤销／重做，flush 后导出并再次导入、导出、重开；DOCX 强制 `blocksPerChunk: 2`。无相应编辑命令的高级内容通过相邻内容编辑及原生 XML／部件保留断言验证。

覆盖页面与分节属性、Word 四字体／Ruby／文字效果／东亚布局、表格几何及混合修订、OMML／原生图表／浮动图片／内容控件／复杂域／批注；PPT 母版与布局、路径／组／连接线／旋转渐变与图片、图表数据与轴／marker／标签、表格合并及行列、备注与经典／现代批注、过渡及动画残余；XLSX 补齐四个独立样例（含 10,000 行与稀疏远格）、1900 闰日／locale、依赖重算／排序／精确剪切引用／筛选／隐藏列宽、未编辑富文本、命名样式、特殊格式、Table／legacy 与 x14 规则、图表字面量及双源批注。

实际修复的 OOXML Codec 缺陷：CSS 规范化会将 `--word-text-shadow` 的角度与 hash 颜色连接成 `45#44546a`，旧导出正则要求空白，导致 `w14:shadow` 丢失。`office/src/export/properties.ts` 接受数字与颜色相邻，新增经典／现代效果共存的两次严格重开回归。

数据绑定 opaque SDT 保留既有兼容模式边界：原生残余两次无损重开，严格导入明确拒绝，不将其记为严格模式支持。被动原生属性支持严格重开。没有臆造 v3 Session 方法或扩展本轮原生 Office 实机验收。

## Wave 1 汇合门禁

源码提交：C `e2bd6974`、D `a127ad22`、A `e0adea28`。随后冻结 Wave 1 源码串行执行：

| 检查 | 结果 |
| --- | --- |
| `pnpm check:boundaries` | 退出码 0，0 违规 |
| `pnpm build` | 退出码 0 |
| `pnpm check:compat` | 退出码 0，0 违规 |
| 指定六套件：A、C、既有 editor browser、三格式 D | **6 文件 / 64 用例通过**，72.50s，退出码 0 |

日志：`/tmp/doffi-fidelity-wave1-{boundaries,build,compat,tests}.log`。通过后才开始 Track B。

## Track B：Word v3 域与目录刷新

恢复两个独立纯函数模块，修复 ES2019 字符串替换兼容及 IF 尾部开关解析。DOM 表与完整数据树矩阵共用算术求值；拆表不依赖当前可见行，数值图片只应用一次。v3 有界域引擎支持表格公式、IF／COMPARE／QUOTE／SYMBOL、日期时间、属性、SEQ、引用与书目、格式开关及最多八层嵌套；仅命中域时进入，语言缓存排除域结果段落。

共享 bookmarkTargets 保存 inline marker 到 chunk／顶级块的派生索引，删除／撤销／flush 维护。PAGEREF 不加载冷块；SECTIONPAGES 使用 O(1) 节页数查询。seqStart 与可选 seqEffects 记录起点和每个 chunk 的增量／重置变换，使 \c／\r 和编辑后的计数传播无需读取冷块；普通 chunk 使用 O(1) 书签守卫，无 SEQ 时不保存空摘要。所有新增字段在原 canonical Schema 内验证，未增加重复 Schema 或 WeakMap 通道。

页码、节、引用及 STYLEREF 在页面／页眉页脚求值，多 run 域只显示一次，并仅更新 Text 节点，保留全部源 span 身份和偏移。真实嵌套 IF 的指令子域缓存不再独立绘制。含实际 SEQ 的 chunk 禁用尾部片段复用并读取最新起点，普通 chunk 不因继承 seqStart 而扫描共享描述符。TOF（包括普通段落题注）、INDEX、TOA、BIBLIOGRAPHY 经过全篇收集、隔离候选测量及收敛／并发验证后单批提交；旧复杂缓存范围与嵌套字段一并退役，保留原标题 TOC 入口与行为。

新增 Core 索引／目录 7 项和 render 域 **15 项**针对性测试通过（render 5.27s）；现有 Word session 与 Core 新例共 30 项通过。浏览器覆盖普通／40 行切片表格公式预览 → 数值编辑 → 重测 → undo、两节四页页眉页脚、嵌套／多 run 域及源身份集合保留、60 页冷书签零读取及零摘要、四类目录单通知／undo／redo与两次严格 DOCX 重开、晚 SEQ 在旧布局描述符与尾部复用条件下的 2 → 3 → undo 2。最终全库结果另见下表。Track B 源码提交：`fb8aa5ee`。

## 最终验收

实测环境：Linux 6.17.0-22-generic x86_64、Intel Core i3-10100、Node.js 24.13.0、pnpm 10.28.2、Chromium 156.0.8078.4，`fonts/local/sources.json` 缺席，使用仓库已有开源字体。保持既有性能门槛、负载与 Schema 边界，不新增哈希旁路或 WeakMap 权限通道。`.cache/`、`dist/`、`fonts/local/` 和外部压力文件不进入提交。

以 `eef8ea6f` 为最终源码，先 `tsc --build --clean tsconfig.json`，再清除五包 `dist/` 与 `.cache/tsbuild` 后验证。清理采用固定路径清单，并拒绝符号链接和仓库外路径。

| 检查 | 实测结果 |
| --- | --- |
| `pnpm check:boundaries` | 退出码 0，0 违规 |
| `pnpm build` | 退出码 0；589 个 ES2019 库产物、7 个结构 Schema、Worker 与 Playground 构建通过 |
| `pnpm check:compat` | 退出码 0，0 违规 |
| `NODE_OPTIONS=--max-old-space-size=8192 pnpm typecheck:built` | 退出码 0 |
| `ls -1 scripts/ \| wc -l` | **16** |
| 全库 `vitest run --maxWorkers=1` | **119/119 文件、1297/1297 用例通过**，0 失败／0 跳过，297.74s，退出码 0 |
| Node 包目录独立分页测试 | **1/1 通过**，9.21s，退出码 0 |
| `v3-wave-b-smoke.mjs` | **passed: true**，三格式打开／编辑／下载与同画布切换通过、两个 classic Worker、Word 打印 1 页、页面错误 0；LAN HTTP `secureContext: false`，退出码 0 |

最终日志统一位于 `/tmp/doffi-fidelity-final-{clean,boundaries,build,compat,types,tests,node-cwd,smoke}.log`。

全库包含六个计划新增回归套件的 75 项、额外 Core 索引／目录 7 项、`tests/package-consumption.test.ts` 的四项真实 tarball 消费，以及原 `packages/editor/tests/word-v3-browser.test.ts`。冷全选与冷复制、复制摘要为零、三格式打包和原始性能断言均通过。本次最终源无需使用 i3 性能失败例外；前文保留的 438.60ms 仅是 Track A 汇合前的一次预检结果。

交付仅位于 `feat/v3-office-fidelity`；`main` 保持起始 `9a26c7cb`，没有发布 npm 包。根脚本和 Git 跟踪清单复核均为 16 项；没有跟踪构建／缓存／本地字体或外部压力文件。精确 Firefox 115 ESR／Chrome 109 及 Microsoft Office／WPS 未作实机验证，静态兼容门禁与本轮 Chromium 自动化结果各按其实际范围记录。
