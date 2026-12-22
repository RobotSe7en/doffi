# 开发与验证

使用 Node.js 24、pnpm 10.28.2 和 Chromium。在仓库根目录安装并构建。原生 PDF 对照还使用 Poppler 的 `pdftotext` 与 `pdfinfo`。

```sh
pnpm install --frozen-lockfile
pnpm browser:install
pnpm build
pnpm dev
```

## 构建与 Worker

各包只使用声明过的入口。`@doffi/core/worker` 发布内核脚本，`@doffi/core/workbook-worker` 发布工作簿脚本。后者指向 `dist/workbook/columnar/workbook-worker.js`，须与解析其 URL 的 `worker.js` 保持同目录。由打包器重写 URL 或由宿主显式传入可加载的 Worker 地址。不要把 IIFE 当普通 ESM 模块执行。

移动源目录后清理五包 `dist` 和 `.cache/tsbuild`，再执行下列检查。单测按文件筛选适合开发过程，全仓回归包含真实 tarball 的 Plain JS、React 和 Node 消费以及声明边界检查。

```sh
pnpm check:boundaries
pnpm build
pnpm check:compat
pnpm typecheck:built
pnpm exec vitest run --maxWorkers=1
pnpm test:fidelity:smoke
```

## 浏览器边界

目标为 ES2019、Chrome 109、Firefox 115 ESR 和非安全局域网 HTTP。不能依赖 `crypto.subtle`、`SharedArrayBuffer`、CSS `:has()` 或 `content-visibility`。静态检查与 Chromium 烟测覆盖不同问题，记录实测的浏览器版本。

浏览器回归默认映射 `doffi.lan` 到本机。若环境拦截该域名，将 `DOFFI_LAN_HOST` 设为当前开发机可访问的局域网 IPv4，在可信网络执行。测试服务会监听该地址。剪贴板专用的安全上下文另用回环地址。

## 交付

按[架构边界](architecture.md)修改实现与测试，维护[迁移表](api-migration.md)与[变更日志](../CHANGELOG.md)。各包当前版本为 `0.1.0` 并暂保持 `private: true`；发版产物使用 `pnpm pack:packages` 生成 5 个 `.tgz` 归档。不要提交缓存、构建目录、私有文件、字体或临时压缩包。性能验证按[测试指南](testing-performance.md)串行运行。
