# 字体与排版复现

文字换行取决于字体文件、字重、字形覆盖和度量。保留输入文档的拉丁、东亚及复杂文字字体角色，预览中的替换不要写回源字体名。

## 浏览器

Playground 附带中文开源替代字体，来源、版本与许可见[清单](../apps/playground/src/assets/word-fonts/sources.json)。开发机可在被忽略的 `fonts/local/` 下登记有权使用的文件和 `sources.json`。缺字、回退及浏览器合成的粗体可能影响分页。不要将本机字体纳入 SDK 包或提交记录。

## Node

用 `NodeWebFont` 传入已授权的文件路径或字节加载器。别名只用于约定的字体匹配。仅作缺失时回退的字体设置 `fallbackOnly`。示例中的字节由宿主提供。

```ts
import type { NodeWebFont } from "@doffi/node"

export function fallback(bytes: Uint8Array): NodeWebFont {
  return {
    family: "Doffi Serif SC", aliases: ["宋体", "SimSun"],
    fallbackOnly: true, load: () => bytes
  }
}
```

排查[渲染差异](rendering.md)时先比对源文件、字体字节、可用字重、浏览器版本和页面设置。保留字体替换诊断与原始参考，不能用当前输出反向更新预期。
