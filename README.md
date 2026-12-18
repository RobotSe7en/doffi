<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/doffi-logo-on-dark.svg">
    <img src="docs/assets/doffi-logo-color.svg" alt="doffi" width="420">
  </picture>
</p>

<p align="center">
  <strong>让人与智能体，共同编辑同一份文档。</strong>
</p>

<p align="center">
  <a href="#文档"><img alt="中文文档" src="https://img.shields.io/badge/docs-中文文档-blue"></a>
  <a href="https://www.typescriptlang.org/"><img alt="TypeScript" src="https://img.shields.io/badge/TypeScript-3178C6?logo=typescript&amp;logoColor=white"></a>
  <a href="docs/development.md"><img alt="Node.js 24+" src="https://img.shields.io/badge/Node.js-24%2B-5FA04E?logo=nodedotjs&amp;logoColor=white"></a>
  <a href="LICENSE"><img alt="License: AGPL-3.0-only" src="https://img.shields.io/badge/license-AGPL--3.0--only-green"></a>
</p>

<p align="center">
  <a href="#快速开始">快速开始</a> |
  <a href="#架构">架构</a> |
  <a href="#文档">文档</a> |
  <a href="docs/implementation-plan.md">路线图</a> |
  <a href="COMMERCIAL-LICENSE.md">商业授权</a>
</p>

**doffi** 是面向人和宿主智能体协作的 TypeScript 办公文档 SDK 与可嵌入工作台。它以分块协同包与 CAS 媒体指针保存内容、样式、资源和批注，提供 Office 编解码、浏览器编辑、永久锚点批注和人机协作。Word、PPT 和 Excel 共用第一方 Kernel、OpLog 与协作边界，各自保留适合的布局和编辑方式。

用户可以直接修改文档，也可以由宿主智能体生成受控 Op，进入建议覆层或经授权直接提交。SDK 不持有模型运行时、身份或网络房间；宿主通过普通 JavaScript、可选 React 包装或无状态 Node API 接入。

> **当前进度**　三格式公共入口现使用 v3 分块协同包与 Kernel 会话。Word 使用虚拟正文，Excel 使用 Canvas 网格，PPT 使用单页舞台；`@doffi/node` 提供无状态编解码、切片、Op、压缩与 PDF/PNG。项目尚未发布 npm 包。Wave C 本地验收与未验证边界见 [验收记录](docs/v3-wave-c-acceptance.md)。

---

## 核心理念

**1. 一份可保存的文档源。**
分块快照、OpLog、共享样式、资源指针与批注共同组成版本化协同包。HTML/CSS、编辑器 DOM、分页测量和公式计算结果均由源派生。

**2. 人工与智能体共享事务。**
输入、对象操作、批注和模型提案均经过类型化事务。完整批次先校验，再提交一个修订和一个撤销步骤；候选预览保持隔离，Op 携带明确的版本上下文。

**3. 保留每种格式的语义。**
Word 使用流式正文与分页，PPT 使用固定画布与定位对象，Excel 使用分块来源、虚拟网格与第一方公式计算。共享协作协议，同时保留段落、幻灯片、单元格各自的结构。

**4. 原生格式处理与边界可核验。**
OOXML 读写、样式映射、公式解析和引用重写由本项目实现；ZIP、XML、哈希等通用能力复用成熟库。导入对不支持或超预算的结构明确失败，导出报告无法表达的批注等损失；独立来源、实际 Office 重存和固定字体参考共同验证已声明范围。

**5. 宿主拥有产品与智能体运行。**
SDK 管理分块文档、选区、批注、建议覆层和 OpLog。宿主提供身份、授权字节、资源、正式存储、同步传输、模型执行与部署。SDK 可独立运行，也可嵌入宿主现有的工作空间。

## 支持进度

以下状态均限于各格式已声明的支持范围；完整 OOXML 兼容性仍需逐项验收。

当前 v3 用户功能迁移及入口缺口见 [V1 → v3 迁移清单](docs/v3-feature-migration.md)。下表及 [Office 功能覆盖表](docs/office-feature-coverage.md)包含历史阶段能力，不能直接作为 v3 界面等价证明。

逐项状态见 [Office 功能覆盖表](docs/office-feature-coverage.md)，按 DOCX、PPTX、XLSX 记录功能项、完成状态、预览与编辑支持及依据。

| 格式 | 读取与预览 | 编辑与协作 | 原生输出与独立闭环 |
| --- | --- | --- | --- |
| Word / DOCX | 段落、样式、表格、图片、字段、经典批注与文字修订 | 基础文字、列表、表格、批注与修订审阅；[macOS 1:1 专题](docs/v3-office-parity-migration.md)恢复页面、对象、引用与视图子集，其余高级流程见迁移清单 | DOCX、PDF/PNG、JS/React/Node 打包与重开链路已接通 |
| PPT / PPTX | 主题、母版、布局、对象、三类基础图表、备注与两类批注 | 基础对象、文字、表格、图表数据、备注与批注；主题、母版等高级入口待迁移 | PPTX、PDF/PNG 与独立打包链路已接通；历史外部编辑证据另见验收文档 |
| Excel / XLSX | Canvas 网格、样式、公式源与规则；图表、图片、形状、文本框及可见经典备注框预览已恢复 | 单元格、行列、合并、基础排序筛选；高级数据、对象与批注编辑入口待迁移 | Playground 可下载可编辑 XLSX、文档包及 PDF/PNG；CLI 支持工作簿打印；独立打包已接入检查 |

V1 Excel 编辑阶段的历史验收覆盖一万行、20 万实际单元格、2 万公式及固定资源下的四引擎读取／编辑；当前 v3 用户功能迁移状态以上述清单为准。范围与证据见[读取验收](docs/workbook-reading-acceptance.md)、[编辑验收矩阵](docs/workbook-editing-acceptance.md)及 [PR #31](https://github.com/RobotSe7en/doffi/pull/31)。

自动外部 Office 验收使用固定的 LibreOffice 25.8.1.1。[macOS 桌面 Office 抽样](docs/native-office-macos-acceptance.md)记录 Word、PowerPoint 和 Excel 的实际编辑、重存、已知差异，以及删除合并区域首行／首列的 Excel 对照。Excel 网页版名称语义观测仅适用于所记录的案例。WPS 尚未实机验证。R1-15 达智集成验证延期，R1-16 的宿主验收仍有未完成项。正式宿主存储、多人实时共同编辑与发布准备见[整体计划](docs/implementation-plan.md)。

## 快速开始

### 运行 Playground

准备 Node.js 24 和 pnpm 10.28.2，在仓库根目录运行：

```bash
pnpm install --frozen-lockfile
pnpm dev
```

打开终端显示的本地地址，首页直接进入 Word、PPT 或 Excel v3，可新建、打开本地 Office 文件、加载内置样例并导出下载。

默认启动读取 [`fonts/local/`](fonts/README.md) 中的本地字体清单；该目录不存在时使用仓库内开源字体。浏览器和 PDF／PNG 服务使用同一配置，本地字体不进入 SDK 包。

### 使用 SDK

五个库使用 `@doffi/*` 包名，通过 workspace 或本地 tarball 消费。Node.js 通过宿主提供的字节和存储适配器编解码，不持有身份、网络房间或模型运行状态：

```ts
import { readFile, writeFile } from "node:fs/promises";
import {
  emptyChunkPackage, importOfficeToChunkedPackage,
  exportChunkedPackageToOffice, readDocumentOutline,
} from "@doffi/node";

const store = emptyChunkPackage("document", "host-authorized-document");
await importOfficeToChunkedPackage(
  new Uint8Array(await readFile("input.docx")), store,
  { documentId: "host-authorized-document" },
);
console.log(await readDocumentOutline(store));
const { bytes } = await exportChunkedPackageToOffice(store, { verifyReopen: true });
await writeFile("output.docx", bytes);
```

v3 分块导入和可编辑导出的原生文件默认上限为 256 MiB（`@doffi/office` 的 `DEFAULT_OFFICE_FILE_BYTES`）。Playground、Node 和 CLI 使用同一默认值。宿主可用 `maxInputBytes`、`maxOutputBytes` 或各格式选项收紧限制。CLI 的 `--max-bytes` 还会检查序列化后的包大小，Base64 编码会增加字节数。

| 检查对象 | 默认上限 |
| --- | --- |
| DOCX、PPTX 单部件 / 解压总量 | 128 MiB / 512 MiB，分别最多 8,192 / 16,384 个部件 |
| XLSX 流式工作表 / 解压总量 | 768 MiB / 1,024 MiB，最多 2,400 万个单元格、100 万个公式 |
| 单块快照、共享样式与字典 | 各 96 MiB、600 万个值 |
| 本地 Kernel 和 Workbook Worker 消息 | 128 MiB，按协议估算对象开销 |
| Node 单次快照合并输入 | 128 MiB，含快照与操作日志 |

这些值用于拒绝超限输入。实际可流畅编辑的规模取决于内容复杂度和设备内存，压缩文件大小无法预测峰值内存。通用 ZIP、协作同步、操作日志和 PDF/PNG 输出各有独立限制。可用 `pnpm exec vitest run tests/fidelity/core-contracts/v3-native-limits.test.ts` 检查三种格式的边界和保存重开，只使用仓库内的小样例。

浏览器公开 `mountWordV3Editor`、`mountWorkbookV3Editor`、`mountPresentationV3Editor`；可选的 `@doffi/editor/react` 提供 `WordEditor`、`WorkbookEditor`、`PresentationEditor` 三个薄封装，接收宿主拥有的对应 Kernel 会话。普通 JavaScript 宿主无需 React。

完整 Office 工作台统一从 `@doffi/editor/react` 导入 `WordWorkbench`、`WorkbookWorkbench`、`PresentationWorkbench`，使用原生 React 控件和恢复的 V1 紧凑 macOS Office 操作样式。阶段 4～8 的常规功能区界面已提前展示；未迁移的操作灰色禁用，不表示底层功能已经完成。Plain JS 工作台及 DOM 控件工厂已移除；普通 JS 宿主继续使用零 React 核心编辑器 `mount*V3Editor`。标题、模式、忙碌状态、字体和宿主回调更新保留同一画布，外部会话由宿主释放。React 18/19、Node SSR、ShadowRoot 和 LAN HTTP 接入详见[接入说明](docs/workbench.md#v3-sdk-公共工作台)。原生来源保留在 [DOCX](examples/docx/)、[PPTX](examples/pptx/) 与 [XLSX](examples/xlsx/)。

### 开发与验证

```bash
pnpm check          # 架构边界、构建、类型、工程测试及 Playground 构建
pnpm pack:packages  # 在 .cache/packages 生成五个本地 tarball
```

浏览器安装、原生参考环境和独立打包验证见[本地开发](docs/development.md)。CI 通过显式工作流或 PR 的 `run-ci` 标签启动；普通本地提交不会触发远程验收。

## 架构

```mermaid
flowchart TD
  Host["宿主应用：身份、存储、智能体执行"] --> Editor["editor：工作台、输入、选择与批注"]
  Host --> Office["office：ZIP 与原生 Office 读写"]
  Editor --> Render["render：预览、字体与页面投影"]
  Editor --> Core["core：文档源、事务、锚点、提案与历史"]
  Render --> Core
  Office --> Core
  Node["node：CLI、转换进程、PDF/PNG"] --> Office
  Node --> Render
  Node --> Core
```

箭头表示代码依赖。`core` 定义格式模型与协作契约，`office` 负责原生格式转换，`render` 提供共享画布，`editor` 负责浏览器交互，`node` 管理服务端转换与渲染进程。

宿主通过受控 Op 与建议分支对接智能体，通过授权资源接口提供字节。文档 ID、节点 ID 和缓存键只用于关联；身份、权限与正式版本提交均由宿主控制。模块职责、运行环境和状态边界见[总体架构](docs/architecture.md)与[达智集成](docs/dagent-integration.md)。

## 项目结构

```text
packages/
  core/             文档模型、严格契约、事务、公式、锚点与历史
  render/           共享预览、字体、分页与源投影
  editor/           零 React 核心编辑器、输入适配及 React 工作台
  office/           ZIP/XML 适配、原生 Office 导入导出
  node/             无状态 API、CLI、受管理的 Chromium 与 PDF/PNG
apps/playground/    独立 React + Vite 演示宿主
docs/               设计、使用说明、验收记录与品牌素材
examples/           独立 DOCX/PPTX/XLSX 来源与开源字体
scripts/            构建、打包、协议生成与工程检查
tests/fidelity/     契约、编解码、渲染、工作台、原生 Office 对照与共享夹具
tests/performance/  内核回归、日常交互、容量压测与硬件基线
```

各包通过公开入口消费能力。`core` 与 `office` 可用于浏览器及 Node；`@doffi/editor` 主入口提供零 React 核心编辑器，完整 React 工作台和共享控件位于可选的 `@doffi/editor/react` 入口。

## 文档

| 入口 | 内容 |
| --- | --- |
| [测试与性能基准](docs/testing-performance.md) | 日常回归、三格式工作台交互、容量验收与硬件基线对比 |
| [总体架构](docs/architecture.md) · [三格式数据模型](docs/data-model.md) · [文档格式](docs/document-format.md) | 模块边界、唯一文档源与格式语义 |
| [结构契约](docs/contracts.md) · [文档模型](docs/document-model.md) · [事务与历史](docs/document-session.md) | 校验、读取、隔离候选、修订与撤销 |
| [工作台](docs/workbench.md) · [交互协议](docs/editing-protocol.md) · [选择与批注](docs/preview-interaction.md) | 普通 JS/React 接入、请求与提案 |
| [DOCX 读取](docs/docx-import.md) · [富文本输入](docs/rich-text.md) · [DOCX 导出](docs/docx-export.md) · [Word 闭环](docs/word-closure.md) | Word 支持范围、编辑与独立验收 |
| [PPTX 读取](docs/pptx-import.md) · [PPT 编辑](docs/presentation-editing.md) · [PPT 工作台](docs/presentation-workbench.md) · [PPTX 输出](docs/pptx-export.md) | 幻灯片对象、协作与原生输出 |
| [工作簿模型](docs/workbook-model.md) · [公式与引用](docs/workbook-formulas.md) · [读取验收](docs/workbook-reading-acceptance.md) · [编辑验收](docs/workbook-editing-acceptance.md) | Excel 分块模型、计算、范围和证据 |
| [分页与渲染](docs/pagination-rendering.md) · [中文字体](docs/fonts.md) · [资源与 ZIP](docs/resources-and-zip.md) | 页面投影、字体诊断与资源预算 |
| [Office 功能覆盖表](docs/office-feature-coverage.md) · [功能缺口](docs/office-feature-gaps.md) · [macOS 实机验收](docs/native-office-macos-acceptance.md) · [DOCX 性能与体验审计](docs/docx-performance-ux-audit.md) | 按 DOCX、PPTX、XLSX 记录功能状态、实机证据与性能 UX 审计 |
| [整体计划](docs/implementation-plan.md) · [Word](docs/iteration-1.md) · [PPT](docs/iteration-2.md) · [Excel](docs/iteration-3.md) | 交付顺序、已定范围和阶段门槛 |
| [本地开发](docs/development.md) · [CI 执行](docs/ci-performance.md) · [技术选型](docs/technology-selection.md) · [开发约定](AGENTS.md) | 环境、命令、检查与依赖边界 |

## 许可

版权所有 © 2026 RobotSe7en。第一方代码、文档和示例按 **AGPL-3.0-only** 或另行签订的商业许可提供，详见 [LICENSE](LICENSE)、[NOTICE](NOTICE) 和[商业授权说明](COMMERCIAL-LICENSE.md)。第三方依赖、ECMA 材料及字体保留各自许可。
