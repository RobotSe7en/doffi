import { gallery, stack, type RibbonCatalogSection } from "../ribbon-structure.js";

export const word: Readonly<Record<string, readonly RibbonCatalogSection[]>> = {
  插入: [
    [
      "页面",
      ["封面", "file", "w:coverPage"],
      stack(
        ["空白页", "file", "w:insertBlankPage"],
        ["分页符", "pageBreak", "w:pageBreak"],
      ),
    ],
    ["表格", ["表格", "table", "wordTableMenu"]],
    [
      "插图",
      ["图片", "image", "w:insertImage"],
      ["形状", "shapes", "wordShapeMenu"],
      ["连接线","arrow","w:insertConnector"],
      ["图标", "shapes"],
      ["3D 模型", "shapes"],
      ["SmartArt", "diagram"],
      ["图表", "chart", "w:insertChart"],
      ["屏幕截图", "image"],
    ],
    ["媒体", ["媒体", "slides"]],
    [
      "链接",
      ["链接", "link", "w:insertLink"],
      stack(
        ["书签", "bookmark", "w:bookmarks"],
        ["交叉引用", "file", "w:crossReference"],
      ),
    ],
    ["批注", ["批注", "comment", "newComment"]],
    [
      "页眉和页脚",
      ["页眉", "header", "w:editHeader"],
      ["页脚", "footer", "w:editFooter"],
      ["页码", "numbering", "wordPageNumberMenu"],
    ],
    [
      "文本",
      ["文本框", "textBox", "w:insertTextBox"],
      ["文档部件", "file", "w:quickParts"],
      ["艺术字", "textEffects", "w:wordArt"],
      ["首字下沉", "textBox", "w:dropCap"],
      stack(
        ["域", "file", "w:insertField"],
        ["日期和时间", "file", "w:insertDateTime"],
        ["文档属性", "file", "w:docProperties"],
      ),
      ["内容控件", "edit", "wordControlMenu"],
    ],
    [
      "符号",
      ["公式", "textBox", "w:insertEquation"],
      stack(
        ["高级符号", "textBox", "w:symbols"],
        ["拼音指南", "pinyin", "w:ruby"],
      ),
    ],
  ],
  布局: [
    [
      "页面设置",
      ["文本方向", "textDirection", "w:pageSettings"],
      ["页边距", "margins", "wordMarginsMenu"],
      ["方向", "orientation", "wordOrientationMenu"],
      ["大小", "file", "wordPageSizeMenu"],
      ["栏", "columns", "wordColumnsMenu"],
      stack(
        ["分隔符", "pageBreak", "wordBreaksMenu"],
        ["行号", "numbering", "wordLineNumbersMenu"],
        ["断字", "file", "wordHyphenationMenu"],
      ),
    ],
    ["缩进和间距", { wordIndentSpacing: true }],
    [
      "排列",
      ["位置", "grid", "w:drawingSettings"],
      ["选择区域","grid","w:selectRegion"],
      ["自动换行", "lineSpacing", "wordWrapMenu"],
      stack(
        ["前移一层", "arrow", "w:bringForward"],
        ["后移一层", "arrow", "w:sendBackward"],
        ["选择窗格", "panel", "w:selectionPane"],
      ),
      stack(
        ["对齐", "left", "wordAlignMenu"],
        ["组合", "grid", "w:groupDrawings"],
        ["旋转", "refresh", "wordRotateMenu"],
      ),
    ],
  ],
  引用: [
    [
      "目录",
      ["目录", "list", "w:toc"],
      stack(
        ["添加文字", "textBox", "wordAddTextMenu"],
        ["更新目录", "refresh", "fields"],
      ),
    ],
    [
      "脚注",
      ["插入脚注", "file", "w:insertFootnote"],
      ["插入尾注", "file", "w:insertEndnote"],
      stack(
        ["下一条脚注", "arrow", "w:nextFootnote"],
        ["显示备注", "file", "w:showNotes"],
      ),
    ],
    [
      "引文与书目",
      ["插入引文", "book", "w:insertCitation"],
      stack(
        ["引文", "book", "w:citations"],
        ["样式", "file", "wordBibStyleMenu"],
        ["书目", "book", "w:bibliography"],
      ),
    ],
    [
      "题注",
      ["插入题注", "image", "w:caption"],
      stack(
        ["插入表目录", "list", "w:insertTof"],
        ["更新表格", "refresh", "fields"],
        ["交叉引用", "file", "w:crossReference"],
      ),
    ],
    [
      "索引",
      ["标记条目", "bookmark", "w:markIndexEntry"],
      stack(
        ["插入索引", "list", "w:insertIndex"],
        ["更新索引", "refresh", "fields"],
      ),
    ],
    [
      "引文目录",
      ["标记引文", "bookmark", "w:markToaCitation"],
      stack(
        ["插入引文目录", "list", "w:insertToa"],
        ["更新表格", "refresh", "fields"],
      ),
    ],
  ],
  设计: [
    [
      "文档格式",
      ["主题", "palette", "wordThemeMenu"],
      gallery([
        "文档",
        "独特",
        "典雅型",
        "流行",
        "正式",
        "手稿",
        "现代",
        "新闻纸",
        "透视",
        "简单",
      ]),
      stack(
        ["颜色", "palette", "wordColorSchemeMenu"],
        ["字体", "textBox", "wordFontSchemeMenu"],
        ["段落间距", "lineSpacing", "wordParaSpacingMenu"],
      ),
      stack(
        ["设为默认值", "check", "w:saveDefaultTemplate"],
        ["文档模板", "file", "w:templateSettings"],
      ),
    ],
    [
      "页面背景",
      ["水印", "image", "w:watermark"],
      ["页面颜色", "fill", "wordPageColorMenu"],
      ["页面边框", "table", "w:pageBorders"],
    ],
  ],
  邮件: [
    ["创建", ["信封", "file"], ["标签", "file"]],
    [
      "开始邮件合并",
      ["开始邮件合并", "file"],
      ["选择收件人", "book"],
      stack(["编辑收件人列表", "edit"], ["筛选收件人", "list"]),
    ],
    [
      "编写和插入域",
      ["插入合并域", "textBox"],
      stack(["规则", "list"], ["更新标签", "refresh"]),
    ],
    [
      "预览结果",
      ["预览结果", "book"],
      stack(
        ["第一条记录", "arrow"],
        ["上一条记录", "arrow"],
        ["查找收件人", "search"],
      ),
    ],
    ["完成", ["完成并合并", "check"]],
  ],
  审阅: [
    [
      "校对",
      ["编辑器", "editor"],
      stack(
        ["拼写和语法", "proof"],
        ["同义词库", "book"],
        ["字数统计", "numbering", "w:wordCount"],
      ),
    ],
    ["语音", ["大声朗读", "book"]],
    ["辅助功能", ["检查辅助功能", "proof"]],
    ["语言", ["翻译", "globe"], ["语言", "globe", "w:fontSettings"]],
    [
      "批注",
      ["新建批注", "comment", "newComment"],
      stack(
        ["删除", "close", "deleteComment"],
        ["解决", "check", "resolveComment"],
        ["上一条批注", "arrow", "prevComment"],
      ),
      stack(
        ["下一条批注", "arrow", "nextComment"],
        ["显示批注", "comment", "comments"],
      ),
    ],
    [
      "修订",
      ["修订", "edit", "w:toggleTrackChanges"],
      ["审阅", "file", "wordReviewDisplayMenu"],
    ],
    [
      "更改",
      ["接受", "check", "wordAcceptMenu"],
      ["拒绝", "close", "wordRejectMenu"],
      stack(
        ["上一条修订", "arrow", "w:prevRevision"],
        ["下一条修订", "arrow", "w:nextRevision"],
      ),
    ],
    ["比较", ["比较", "file", "compareDocx"]],
    ["保护", ["保护", "shield", "w:protection"]],
    ["墨迹", ["隐藏墨迹", "pen"]],
    ["协作", ["载入固定示例提案", "sparkles", "proposal"]],
  ],
  视图: [
    [
      "视图",
      ["页面视图", "file", "view:pages"],
      ["Web 版式", "globe", "view:continuous"],
      stack(["大纲", "list", "w:outlineView"], ["草稿", "file", "view:draft"]),
    ],
    [
      "沉浸式",
      ["专注", "file", "focusMode"],
      ["沉浸式阅读器", "book", "immersiveReader"],
    ],
    [
      "显示",
      stack(
        ["网格线", "grid", "gridlines"],
        ["导航窗格", "panel", "w:outline"],
      ),
    ],
    [
      "缩放",
      ["缩放", "search", "zoom"],
      ["100%", "search", "zoom100"],
      stack(
        ["单页", "file", "zoom:singlePage"],
        ["多页", "file", "zoom:multiplePages"],
        ["页宽", "file", "zoom:pageWidth"],
      ),
    ],
    ["窗口", ["拆分", "columns", "splitWindow"]],
  ],
};
