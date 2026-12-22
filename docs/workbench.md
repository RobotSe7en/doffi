# 浏览器编辑器与 React 工作台

先[打开会话](document-session.md)。页面需要提供有实际宽高的容器，宿主负责接收错误、保存、下载和关闭。直接挂载适合自定义工具栏，工作台提供功能区、面板和文件菜单。

## 直接挂载

```ts
import type { WordKernelSession } from "@doffi/core"
import { mountWordEditor } from "@doffi/editor"

export async function attach(host: HTMLElement, session: WordKernelSession) {
  const editor = mountWordEditor(host, { session, mode: "edit", disposeSession: false })
  try {
    await editor.ready
    return editor
  } catch (error) {
    await editor.dispose()
    throw error
  }
}
```

| 调用 | 返回控制器 |
| --- | --- |
| `mountWordEditor(host, { session, mode })` | `WordEditorController` |
| `mountWorkbookEditor(host, session, options)` | `WorkbookEditorController` |
| `mountPresentationEditor(host, session, options)` | `PresentationEditorController` |

通过控制器访问选区、命令和审阅能力。例如 Word 查找使用 `editor.find(query, options)`，批量替换使用 `editor.replaceAll`。等待 `editor.idle()` 后再读取最新视图。卸载时调用 `editor.dispose()`，上例中的会话由调用方另行关闭。

## React

```ts
import { createElement } from "react"
import { WordWorkbench, type WordWorkbenchProps } from "@doffi/editor/react"

export function DraftView(props: WordWorkbenchProps) {
  return createElement(WordWorkbench, {
    ...props, onError: props.onError ?? console.error
  })
}
```

将打开的会话传给 `WordWorkbench`、`WorkbookWorkbench` 或 `PresentationWorkbench`。通过 `onWorkbenchChange` 取得当前实例，等待 `ready` 后执行命令。实例被移除时清空引用。由宿主控制模式时同步处理 `onModeChange`，不要在输入法组合期间重建会话。

[Playground](../apps/playground/src/App.tsx) 展示文件选择、模式切换和下载。开发页支持 `?word=1`、`?workbook=1` 和 `?presentation=1`。在 LAN HTTP 下不能假设系统剪贴板 API 可用，保留普通粘贴和文件输入路径。
