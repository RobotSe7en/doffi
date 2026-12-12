import { gallery, stack, type RibbonCatalogSection } from "../ribbon-structure.js";

export const ppt: Readonly<Record<string, readonly RibbonCatalogSection[]>> = {
  插入: [
    ["幻灯片", ["新建幻灯片", "newSlide", "newSlide"]],
    ["表格", ["表格", "table", "insertTable"]],
    ["图像", ["图片", "image", "insertImage"], ["屏幕截图", "image"]],
    ["Cameo", ["Cameo", "image"]],
    [
      "插图",
      ["形状", "shapes", "insertShape"],
      stack(["连接线", "arrow", "connector"], ["肘形连接线", "arrow", "elbow"]),
      ["图标", "shapes"],
      ["3D 模型", "shapes"],
      ["SmartArt", "diagram"],
      ["图表", "chart", "insertChart"],
    ],
    [
      "链接",
      ["缩放定位", "slides"],
      stack(["链接", "link"], ["动作", "arrow"]),
    ],
    ["批注", ["批注", "comment", "newComment"]],
    [
      "文本",
      ["文本框", "textBox", "insertTextBox"],
      ["页眉和页脚", "header", "definitions"],
      ["艺术字", "textBox"],
      stack(
        ["日期和时间", "file", "insertDateTime"],
        ["幻灯片编号", "numbering", "definitions"],
        ["对象", "file"],
      ),
    ],
    ["符号", ["公式", "textBox"], ["符号", "textBox"]],
    ["媒体", ["视频", "slides"], ["音频", "mic"]],
  ],
  设计: [
    [
      "主题",
      gallery([
        "Office 主题",
        "Helena",
        "拱道",
        "Modulo",
        "社论",
        "红利",
        "障子",
        "沙丘",
      ]),
    ],
    [
      "变体",
      ["变体", "palette", "definitions"],
      stack(
        ["颜色", "palette", "definitions"],
        ["字体", "textBox", "definitions"],
        ["背景样式", "fill", "slideBackground"],
      ),
    ],
    [
      "自定义",
      ["版式", "grid", "slideLayout"],
      ["幻灯片大小", "orientation", "slideSize"],
    ],
    ["设计建议", ["设计建议", "sparkles"]],
  ],
  切换: [
    ["预览", ["预览", "slides"]],
    [
      "切换到此幻灯片",
      gallery(
        ["无", "平滑", "淡入/淡出", "推入", "擦除", "分割", "显示"],
        "transition",
      ),
      ["效果选项", "arrow"],
    ],
    [
      "计时",
      stack(["持续时间", "file"], ["声音", "mic"], ["应用到所有", "slides"]),
      stack(["单击鼠标时", "cursor"], ["自动换片间隔", "file"]),
    ],
  ],
  动画: [
    ["预览", ["预览", "slides"]],
    ["进入效果", gallery(["出现", "淡入", "飞入", "浮入"], "transition")],
    ["强调效果", gallery(["脉冲", "放大/缩小", "旋转"], "transition")],
    [
      "动画",
      ["退出效果", "arrow"],
      ["路径动画", "arrow"],
      stack(["效果选项", "arrow"], ["动画窗格", "panel"], ["触发器", "cursor"]),
      ["动画刷", "brush"],
    ],
    ["计时", stack(["开始", "file"], ["持续时间", "file"])],
  ],
  幻灯片放映: [
    [
      "开始幻灯片放映",
      ["从头播放", "slides", "slideShowFromStart"],
      ["从当前幻灯片播放", "slides", "slideShowFromCurrent"],
      ["演示者视图", "slides"],
      ["自定义放映", "slides"],
    ],
    [
      "设置",
      ["设置幻灯片放映", "slides"],
      ["隐藏幻灯片", "slides", "hideSlide"],
      ["排练计时", "file"],
      ["录制", "mic"],
      stack(
        ["播放旁白", "mic"],
        ["使用计时", "file"],
        ["显示媒体控件", "slides"],
      ),
    ],
    ["字幕", stack(["始终使用字幕", "textBox"], ["字幕设置", "textBox"])],
  ],
  录制: [
    ["Cameo", ["Cameo", "image"]],
    ["录制", ["从头开始", "mic"], ["从当前幻灯片开始", "mic"]],
    ["录制选项", ["清除录制", "eraser"], ["重置为 Cameo", "image"]],
  ],
  审阅: [
    ["校对", ["拼写", "proof"], ["同义词库", "book"]],
    ["辅助功能", ["检查辅助功能", "proof"]],
    ["语言", ["翻译", "globe"], ["语言", "globe", "fontSettings"]],
    ["更改", stack(["全部标记为已读", "check"], ["显示更改", "edit"])],
    [
      "批注",
      ["新建批注", "comment", "newComment"],
      stack(["删除", "close", "deleteComment"], ["上一条", "arrow", "prevComment"], ["下一条", "arrow", "nextComment"]),
      ["显示批注", "comment", "comments"],
    ],
    ["保护", ["始终以只读方式打开", "shield"], ["限制权限", "shield"]],
    ["墨迹", ["隐藏墨迹", "pen"]],
    ["协作", ["载入固定示例提案", "sparkles", "proposal"]],
  ],
  视图: [
    [
      "演示文稿视图",
      ["普通", "slides", "preview"],
      ["大纲视图", "list"],
      ["幻灯片浏览", "grid"],
      ["备注页", "file", "editNotes"],
      ["阅读视图", "book", "slideShowFromCurrent"],
    ],
    [
      "母版视图",
      ["幻灯片母版", "slides", "definitions"],
      ["讲义母版", "file"],
      ["备注母版", "file", "definitions"],
    ],
    [
      "显示",
      stack(["标尺", "margins"], ["网格线", "grid"], ["参考线", "grid"]),
      ["备注", "file", "editNotes"],
    ],
    [
      "缩放",
      ["缩放", "search", "zoom"],
      ["适应窗口大小", "slides", "fitSlide"],
    ],
    ["宏", ["宏", "file"]],
  ],
};
