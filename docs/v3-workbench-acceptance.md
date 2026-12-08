# 三格式 v3 交互编辑与 Playground 工作台验收

本轮基于 `origin/main@12dc35fb67fbc71ba1b39e816b8f816ca7e8f7cf`，集成分支为 `feat/v3-workbench`。按 Wave 0 → Wave 1 三轨 → Wave 2 三轨 → Wave 3 顺序实施；并行轨各用独立 worktree，合回后清理。未推送、未合并 main、未发布包。

## 环境与结果口径

Ubuntu x86_64、Intel Core i3-10100、Node.js 24.13.0、pnpm 10.28.2。真实压力文件仅从 `/home/danny/stress-600p.docx` 读取，不进入仓库。浏览器、字体、最终实测数值在统一验收后补充。

用户在实施中明确：当前 i3 的处理器瓶颈应如实记录，后续由 MacBook M5 复测。本轮保留全部原有阈值与负载；性能失败单列，不冒充通过。当前 Chromium 与静态兼容门禁不替代精确 Chrome 109、Firefox 115 ESR、原生 Office 或 OS IME 实机验证。

## Wave 0：公共前置

提交 `c2f9d59a`：

- Word 为 `doffi-bullet` / `doffi-decimal` 按需写入 Kernel 编号定义记录，缓存、flush 与包组装共同保留定义；未知自定义编号仍拒绝。
- Presentation 验证并持久化填充、透明度和描边 CSS；原子克隆文本、图形、表格、图表与 CAS 媒体子树，重分配身份、保留 marks 与未 flush 的图片引用。
- Vite 根据实际 `examples/xlsx/*.xlsx` 目录映射全部顶层示例。
- 新增两个 Office 原生重开测试文件，扩充 Word / Presentation Kernel 会话回归测试。

| 检查 | 本机结果 |
| --- | --- |
| core / office build | 通过 |
| `tsc --project tsconfig.tools.json` | 通过 |
| 全 core + 两个 Office fidelity 文件 | 808 passed / 2 failed；仅既有 Kernel CPU 性能断言失败 |
| 最终前置源码：Word / Presentation session + 两个 fidelity 文件 | 49 passed / 0 failed，7.86s |
| 单独复测 Kernel fuzz | 10,024 op / 5 副本 2213.10ms（要求 <2000ms）；5000 中间编辑 + 200 marks 363.35ms（要求 <250ms） |

日志：`/tmp/doffi-wave0-tests.log`、`/tmp/doffi-wave0-fuzz-recheck.log`、`/tmp/doffi-wave0-final-targeted.log`、`/tmp/doffi-wave0-types.log`。前置全测的两项性能失败与 [Wave C 的 i3 记录](v3-wave-c-acceptance.md) 同类；不调整测试断言。

## 后续 Wave 与最终验收

实施中。此文件不声明尚未执行的验收通过。

## Wave 1：编辑层与补充事务契约

三轨在 `wt-wave1-word` / `wt-wave1-workbook` / `wt-wave1-presentation` 基于同一个前置提交实施，编辑导出均带格式前缀，未修改 `packages/editor/src/index.ts`。发现的真实会话缺口由集成分支单独补齐：

- `8fd6415e`：Word / Presentation 历史只读状态、Word 删除线/高亮标记及共享 HTML 投影；PPT 剪切粘贴可在一次克隆事务中删除源对象。
- `e998946c`：空白表格段落保留选区锚点，样式关联列表可显式关闭。
- `7fea6ba8`：Workbook 行列、合并、冻结与工作表目录通过 Kernel Op 批次和同一历史边界保存；classic Worker 公开接口和增量状态同步；冻结和新增空表不拉取冷 tile。原生 XLSX 输出链路同步扩展，避免仅保存 UI 状态。

补充 Workbook 验证覆盖无冷读取、结构批次 Undo/Redo、已删除工作表恢复、公式引用重写、筛选列移动、非法目录批次原子拒绝、远端冷 tile 合并与并发公式继续重算。七个 core Workbook 文件共 46 项通过；两个独立读审发现的问题已修复，复核脚本均保留在 `/tmp/`，没有新增根脚本。

Word 轨实际测试文件与计划略有差异：基线不存在 `word-v3-fields-browser.test.ts` / `word-v3-clipboard-browser.test.ts`。执行了现有 `word-v3-clipboard.test.ts`、`word-v3-complete-interaction.test.ts`、选区与 TOC 套件。Word 轨 40 项通过，滚动保持 `mutations === 0` / `spanBounds === 0`；Workbook 轨 10 项 classic Worker 浏览器用例通过；Presentation 轨 38 项通过。集成后 `@doffi/editor build`、boundaries、compat 全部通过；全 Editor 17 文件 / 100 用例通过，87.97s（`/tmp/doffi-wave1-all-editor.log`）。
