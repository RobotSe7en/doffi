# 变更日志

本文件记录 doffi SDK 的版本变更。`0.x` 阶段为初始预览版本，公开 API 仍可能按版本迭代演进；正式发布至公共 npm 前，各包通过 GitHub Release 提供对应源码标签与打包产物。

## [0.1.0] - 2026-12-22

首个 GitHub Release 预发布版本（Pre-release），基于 Milestone A 规范化后的五包 SDK 契约。

### 包含的包与能力

- **`@doffi/core`**：宿主驱动的分块包存储契约（`ChunkPackageStore`、`ChunkManifest`）、JSON Schema 导出、CRDT 协作与建议分支、Word / 工作簿 / 演示文稿会话、列式工作簿引擎以及内核与工作簿 Worker（`@doffi/core/worker`、`@doffi/core/workbook-worker`）。
- **`@doffi/office`**：有界 ZIP 适配器与 DOCX、XLSX、PPTX 原生导入导出及保留信息报告，支持浏览器独立编解码 Worker。
- **`@doffi/render`**：Word 虚拟化分页画布、工作簿 Canvas 网格、演示文稿舞台、字体诊断与渲染输出契约（`@doffi/render/contracts`）。
- **`@doffi/editor`**：原生 DOM 编辑器控制器（`mountWordEditor`、`mountWorkbookEditor`、`mountPresentationEditor`）与可选 React 18/19 工作台组件（`@doffi/editor/react`）。
- **`@doffi/node`**：格式识别与分派、离线交换信封、Agent 语义读取与候选操作校验、日志压实、托管 Chromium PDF/PNG 输出、开发转换中间件（`@doffi/node/dev`）及 `doffi` CLI。

### 发布产物与离线安装包用法

本版本通过 GitHub Release 提供源码标签 `v0.1.0`、5 个打包文件与校验和：

- `doffi-core-0.1.0.tgz`
- `doffi-office-0.1.0.tgz`
- `doffi-render-0.1.0.tgz`
- `doffi-editor-0.1.0.tgz`
- `doffi-node-0.1.0.tgz`
- `SHA256SUMS.txt`

由于各包尚未发布至公共 npm，包间依赖在 `.tgz` 内指向 `"0.1.0"`。在外部 pnpm 项目中安装时，请下载全部 5 个压缩包并同时配置 `dependencies` 与 `pnpm.overrides`（npm 对应 `overrides`）：

```json
{
  "dependencies": {
    "@doffi/core": "file:./vendor/doffi-core-0.1.0.tgz",
    "@doffi/office": "file:./vendor/doffi-office-0.1.0.tgz",
    "@doffi/render": "file:./vendor/doffi-render-0.1.0.tgz",
    "@doffi/editor": "file:./vendor/doffi-editor-0.1.0.tgz",
    "@doffi/node": "file:./vendor/doffi-node-0.1.0.tgz"
  },
  "pnpm": {
    "overrides": {
      "@doffi/core": "file:./vendor/doffi-core-0.1.0.tgz",
      "@doffi/office": "file:./vendor/doffi-office-0.1.0.tgz",
      "@doffi/render": "file:./vendor/doffi-render-0.1.0.tgz",
      "@doffi/editor": "file:./vendor/doffi-editor-0.1.0.tgz",
      "@doffi/node": "file:./vendor/doffi-node-0.1.0.tgz"
    }
  }
}
```

### 已知边界与兼容说明

- **私有包与依赖锁定**：五包仍保持 `private: true`，暂未发布至公共 npm；第三方运行时依赖保持精确锁定（如 `@doffi/node` 的 `playwright-core@1.64.1`、`@doffi/core` 的 `zod@4.1.12`）。
- **包内子路径**：`@doffi/core/internal` 与 `@doffi/render/internal` 仅供包间复用，不属于稳定公开契约，外部宿主不应直接导入。
- **验证范围**：静态兼容规则覆盖 ES2019、Chrome 109、Firefox 115 ESR 与非安全 LAN HTTP；自动化运行时回归基于 Node.js 24 与 Chromium，不构成 Firefox 115 ESR、Chrome 109、操作系统原生 IME 或完整桌面 Microsoft Office 等价性的运行时认证。
- **迁移参考**：从 `2e188f89` 升级的工作区调用方请参阅 [API 迁移对照](docs/api-migration.md)。

### 许可与对应源码

第一方代码、文档与示例按 **AGPL-3.0-only** 或另行签订的商业许可提供，详见 [LICENSE](LICENSE)、[NOTICE](NOTICE) 与 [COMMERCIAL-LICENSE.md](COMMERCIAL-LICENSE.md)。Git 标签 `v0.1.0` 及本 Release 随附源码归档即对应本发行版本的源码与构建材料；每个 `.tgz` 产物内均附带规范许可文件及适用的 ECMA-376 声明。
