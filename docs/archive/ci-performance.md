# CI 执行与阶段验收

本轮优化保留一万行支持目标。用户已选择：真实容量用例移出日常 CI，阶段合并前单独全量验收。其余功能、安全、失败、取消、像素及外部 Office 检查保持；约 5 分钟为日常 CI 关键路径优化目标，实际结果须用 GitHub runner 验证。

[PR #26 最终工作流](https://github.com/RobotSe7en/doffi/actions/runs/42246509253)的 21 个作业已全部成功：从首个构建作业开始到日常汇总完成为 320 秒（5 分 20 秒），容量专项单独通过。该轮包含已授权的容量分流，不能将其当作原全量范围的同负载耗时。

## 原始记录和诊断

[PR #25 最终 CI](https://github.com/RobotSe7en/doffi/actions/runs/42223783754) 的浏览器作业共 2732 秒：Word/PPT 707 秒，现代工作簿 1299 秒，旧 Word/PPT 179 秒，旧工作簿 431 秒。工程检查 190 秒、Office 352 秒、Safari 112 秒。逐步骤记录见[基线](../evidence/ci-performance-baseline.json)。

[本机 A/B](../evidence/browser-test-overhead.json)在同一浏览器、固定 viewport、独立 context 内各执行相同六次网格渲染，每组四次并轮换顺序。完整首页与完整 trace 平均 1.94 秒；空白宿主与 API trace 0.99 秒。840KB 输入的逐字节数组传输约 3.58 秒，Base64 约 0.041 秒。后者只测测试协议传输；这些诊断不替代 CI 前后对比，也不证明 SDK 导入耗时变化。

复现时先独占启动生产预览端口 4173，再运行：

```sh
PLAYWRIGHT_BROWSERS_PATH="$PWD/.playwright" node scripts/probe-browser-test-overhead.mjs
```

## 日常模式

普通提交／推送和 PR 创建只自动执行 `Quick checks`：差异空白检查、包边界和固定摘要的 actionlint 工作流校验。它不构建 SDK，不启动浏览器或 Office，也不取消正在运行的完整验收。

actionlint 1.7.7 仅用于 Linux CI，采用 MIT 许可；官方 Linux amd64 归档 SHA-256 为 `023070a287cd8cccd71515fedc843f1985bf96c436b7effaecce67290e7e0757`。缓存命中后仍核验归档，再解包工具与许可，不进入 SDK 发布包。

完整 `CI` 仅在显式添加 `run-ci`／`stage-acceptance` 标签或手动触发时运行。草稿转为待审也不自动运行，以免随后请求阶段容量时重复启动并取消完整任务。普通推送、无关标签和合并到 main 不重复执行整套。已存在的触发标签需要移除后重新添加才能再次请求；修改标签以外的推送不会自动重跑。验收后若修改了阶段 PR，须主动对最终 HEAD 再次发起验收，旧提交绿灯不能代替。

```sh
gh pr edit <PR> --add-label run-ci
gh workflow run ci.yml --ref <branch>
```

- SDK 与 Playground 只构建一次，同一 workflow 的后续 job 下载该次不可变产物；类型、边界及测试照常检查。本地 `pnpm check` 也只构建一次。
- 浏览器按四个引擎和 Word／PPT／工作簿分为独立 job，每个仍 `workers:1`。文件集合保留原矩阵；固定资源验收继续独占顺序执行。
- 每片安装实际 UI 引擎；Word／PPT 还安装受管理 PDF/PNG 导出所需的 Chromium，缓存键包含完整工具集合。WebKit／Firefox 工作簿片不安装无关引擎。
- SDK 探针使用同源空白宿主，实际 Playground、远程 HTTP 和工作台流程保留原首页。每例仍新建独立 context/page，不复用模型或 Worker。
- 成功用例不采集完整 trace。首次失败保留错误与截图，随后的一次诊断重跑记录完整 trace；`failOnFlakyTests:true` 使首次失败仍导致 CI 失败。固定资源性能测试明确禁止重试及截图，保留首次失败样本。
- 测试包使用 Base64 跨协议传输，SDK 仍接收独立字节数组，原始来源和容量断言不变。
- Office 按 Word／PPT／工作簿拆分，官方归档缓存按固定 SHA-256 复用；安装器仍核验摘要、重新解包并核对版本。独立打包与实际 Office 编辑／重开保留。
- 每个浏览器分片输出逐用例 JSON 和执行摘要，Office 输出各命令耗时。汇总 job 只有所有分片成功才成功。

`DOFFI_CI_MODE=daily` 只用于日常 CI。六项原生容量单元检查延后；浏览器 `@scale` 用例通过显式过滤延后，原断言保留。工作簿实际打开、切换、失败保留和授权资源仍有小样例覆盖。原生样例的字节、规范及负例审计继续执行；日常 Calc 重开省略一万行项。默认本地检查和参考记录命令保持完整模式，`--record` 永远不产生部分参考基线。

固定资源编辑覆盖默认 `mountWorkbookEditor`、混合响应绘图、实际选择和按键反馈、100 次输入和可见依赖公式、完整撤销／重做历史、两类万行取消及原生源重开。汇总器核对当前主线程／Worker 脚本和原生源摘要。带采样器或缩短样本的诊断不能计入验收。`4ee0710` 的本机四引擎编辑已通过，见[记录](../evidence/workbook-editing-budget.json)；后续源码仍须复测。大表集成保留实际 Playground 导入取消与导出重试、Worker 有界读取和滚动、复制和取消。重复的两项非固定资源百次编辑由固定资源用例覆盖，跨格式切换使用小表。

原生公式语料拆为每日小样例与阶段容量两部分；共享公式跟随者、打印名称及图表／规则／表格公式的独立来源检查继续每天执行。

## 阶段合并前

阶段 PR 显式加上 `stage-acceptance` 标签，或手动运行 CI 并开启 `stage_acceptance`。最终 HEAD 必须同时通过全部日常检查和 `workbook-scale`，各分片必须实际成功。标签保留期间的新提交不自动重跑；集中修复完成后重新发起一次，旧 HEAD 的结果不能代替。

原生 XLSX 参考、输出和容量单元检查由一个 job 执行。Chromium、Firefox、WebKit 和旧版 Chromium 各用独立 runner 执行公开来源／生产者矩阵及关键大表集成。每个浏览器依次独占执行固定资源读取和编辑，使用四逻辑 CPU、8 GiB、无交换。汇总器核对各 runner 的核心及同核线程分组，原始 CPU 编号随各自资源记录保存。保留四引擎合计 128 项公开读取、20 万实际单元格、2 万公式、40 块，以及首屏、交互、DOM、内存和取消门槛。[汇总脚本](../../scripts/workbook-scale-acceptance.mjs)核对同一最终提交上所有分片的实际执行、当前包摘要和资源条件，成功后写入验收记录。

```sh
node scripts/install-acceptance-fonts.mjs --system-fonts
FONTCONFIG_FILE="$PWD/.cache/acceptance-fonts/fonts.conf" pnpm check:workbook-scale
```

完整 Firefox 工作簿日常集在 `b87098d` 上实际运行约 16.4 分钟（348 通过、3 跳过、6 个夹具失败，均已修复并定向复核）。工作簿浏览器作业总时限为 30 分钟。Word 的旧版 Chromium 作业在 R3 输出验收耗尽 15 分钟后，单独延长到 30 分钟。其他 Word 和 PPT 浏览器作业仍为 15 分钟。容量验收四个引擎分片各限 30 分钟，原生分片限 15 分钟。

前提为 Linux/systemd/cgroup v2、至少四个可用逻辑 CPU、已固定的四个浏览器、字体及 LibreOffice 环境。脚本需要无交互 sudo 创建临时受限服务；不更改持久系统服务。

分片日志和测量值上传为 `workbook-scale-shard-*`。成功汇总后的正式结果位于 `.cache/workbook-scale-acceptance/` 并上传为 `workbook-scale-acceptance`。汇总器的 `--output <file>` 写入显式结果路径；原 `--record` 入口仍用于明确更新已提交证据，普通 CI 不改写参考基线。

## 固定字体的实际浏览器前置检查

`97af0b5` 的远端容量首次运行有 115 项现代集成通过，两项 Firefox 大表编辑各首次／诊断重跑均超过 360 秒，未进入旧引擎及固定资源步骤。固定字体文件位于应用 `.cache` 时，`fc-match` 虽指向正确摘要，Firefox Canvas 与公开矩阵却报告 Noto CJK 替代；完整自动行高因此不能复用，每次编辑重新测量 20 万格。本机用同一 FONTCONFIG 重现，三次诊断的预览各约 15 秒，原日志与 profile 保留，未将诊断算验收。

显式 `--system-fonts` 将相同摘要字节安装到[标准系统字体目录](https://help.gnome.org/system-admin-guide/fonts.html)下由 manifest 摘要命名的独立目录。已有不同字节拒绝覆盖；来源、版本、许可和摘要保持原固定记录。默认无该开关仍使用应用缓存。只有 CI Office／容量 setup 显式调用，SDK 运行时不安装或下载字体，也不更改浏览器安全偏好或允许替代字体复用。

[字体前置脚本](../../scripts/check-acceptance-fonts.mjs)在长容量流程前核验仓库规范 manifest、五份实际文件摘要和当前 Fontconfig 选择，再在默认 Firefox context 中测量四个 CJK family／weight，保留不存在字体的负例。正负测量及来源写入阶段 artifact 的 `font-environment.json`。这避免 shell 字体可见却浏览器不可见时继续运行长测试；其成功仍不能代替完整日常／容量。

## 固定 Office 的远程客户端

`7491c13` 的[远端日常／容量运行](https://github.com/RobotSe7en/doffi/actions/runs/42706072977)中，容量完整通过：128 份矩阵、八项容量单元、所有大表集成及固定资源四引擎读取／编辑。编辑 p95 为 149.9／394／255／245.8ms；Firefox 浏览器保守高水位约 1895MiB。日常仅工作簿原生远程编辑及其汇总失败。前序 CLI 转换成功不等于远程 UNO 可用。

在 Ubuntu 24.04 隔离环境，以相同原始字节、默认／显式服务端 home 和相同字体作六组对照：

| 客户端组合 | 服务端 Python home | 最小文档 | 混合文档 |
| --- | --- | --- | --- |
| 系统 Python 3.12.3／pyuno 24.2.7 | 默认 | getSheets 成功，getByIndex 断桥 | 相同断桥 |
| 系统 Python 3.12.3／pyuno 24.2.7 | 显式归档 home／path | 同样断桥 | 同样断桥 |
| 同归档 Python 3.11.13／pyuno 25.8.1.1 | 相同显式归档 home／path | 实际写入并重开通过 | 实际 B2=6、完整 producer 观测匹配 |

此矩阵确认该环境应采用同归档客户端，不推广为所有跨版本 UNO 都不兼容。固定版本 [loader 源码](https://raw.githubusercontent.com/LibreOffice/core/libreoffice-25.8.1.1/pyuno/source/loader/pyuno_loader.cxx)的 home 初始化差异解释了检查环境的必要性，但单独设置服务端 home 未修复断桥。监控的进程是 `oosplash` 启动器；其尚存活不能证明实际 `soffice.bin` 尚存活。

26 个远程原生命令显式经 [运行器](../../scripts/workbook-native.mjs)校验原归档摘要、清理继承引导环境，并使用官方 `program/python`；适配器核验实际导入的 `uno.py` 来自同一归档，拒绝意外的系统客户端。每项作业在私有目录使用保留 basename 的精确输入副本，Office 的锁／恢复文件不会接触跟踪夹具。原始输入、producer 文件和全部观测／XSD／OPC 断言保持。

XML 验证由[独立审计入口](../../scripts/workbook_acceptance.py)选择已有 lxml venv 或系统解释器，清除归档 Python／UNO 引导环境后执行原官方 schema 检查，失败仍非零退出。它不向归档 Python 安装额外包，不进入 SDK。手动复现原生操作也应使用 `pnpm check:workbook-*` 或 `node scripts/workbook-native.mjs scripts/check-workbook-….py --verify-native`，不混用系统 pyuno。

## 原生绘图的字体隔离

`9eb9c4e` 的原生运行已越过远程客户端失败，随后在绘图轴检查的字体先决条件失败：历史清单包含作者整台机器数百份字体，Ubuntu 缺少与来源无关的字体。原始清单及其摘要保留，不重新记录 producer 或几何基线。

三项绘图轴／移动排序／对象复制检查现在从其不可变 XLSX 的 XML／VML 提取声明字体，另固定 Noto Color Emoji 回退。每种字体的四个样式必须匹配同 family，实际 basename／SHA-256 必须存在于原始参考清单。将这些精确字节复制到私有目录，继承 Fontconfig 渲染与别名规则后用 `reset-dirs` 清空环境字体搜索目录；完整活动清单必须等于所选集合，任何目录逃逸都失败。该隔离只存在于独立验收进程，不改变 SDK 或浏览器环境。

来源摘要、各样式解析和完整活动字体清单写入 Office artifact 的 `font-gates/`。本机和 Ubuntu 24.04 的 27 项绘图／备注轴操作、6 项移动排序和 8 项对象复制均与原有 producer 观测完全相同，并通过原官方 XSD／OPC 检查。全部原生操作、原始输入／producer 字节、几何和观测断言保持；该定向成功仍不能替代最终 HEAD 的完整日常／容量。

## 编辑增量路径的后续容量修复

`0ea15d8` 的[完整运行](https://github.com/RobotSe7en/doffi/actions/runs/42717332485)通过全部 49 项工作簿原生命令，四引擎日常 1430 项通过、6 项既定 IME 跳过、失败及 flaky 为零。Safari 首次在创建会话时超时，未开始 SDK 测试；单项重跑通过。容量中的 Firefox 100 次编辑 p95 为 554ms，超过 500ms，原失败和全部样本保留；该运行不能计作阶段通过。

CPU 诊断确认三项可复用工作。计算图按不可变来源块保存完整依赖数／易变标记，逐块及变更记录身份确认顺序，完整计入原逻辑步数和限制；动态学习依赖后重新生成摘要。公式记录身份相同时，完整输出 UTF-16 预算由旧总量加实际求值的最终文本长度差得到，集合去重，记录表改变则执行完整扫描。事务序列化后已散列的私有字节使用本次准备专属 WeakMap，候选验证仍比较描述符并完整解析；公共打开仍重新散列副本，进度／测量回调不取得私有字节身份。

新增跨块／收紧预算、独立 UTF-16 总量、增长／缩短／标量类型变化及公共导出原地篡改拒绝回归。两位原审查者分别只读复核全部差异，无新增 P0／P1／P2。未加诊断的完整 Firefox 100 次先为 489ms，加入后两项后为 449ms；首屏 23.624s、计算 3.373s、浏览器保守高水位约 1753MiB，全部输入反馈、历史、取消及完整包重开通过。CPU／内存、100 次样本和全部 SDK 门槛保持，后续提交仍须完整日常及四引擎容量。
