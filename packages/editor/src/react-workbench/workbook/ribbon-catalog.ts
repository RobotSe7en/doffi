import { gallery, stack, type RibbonCatalogSection } from "../ribbon-structure.js";

export const excel: Readonly<Record<string, readonly RibbonCatalogSection[]>> = {
  插入: [
    [
      "表格",
      ["数据透视表", "table"],
      ["建议的数据透视表", "table"],
      ["表格", "table", "tables"],
    ],
    ["Forms", ["Forms", "file"]],
    ["图片数据", ["来自图片", "image"]],
    [
      "插图",
      ["图片", "image", "drawings"],
      ["形状", "shapes", "drawings"],
      stack(["图标", "shapes"], ["3D 模型", "shapes"], ["SmartArt", "diagram"]),
      ["屏幕截图", "image"],
    ],
    ["控件", ["复选框", "check"]],
    [
      "图表",
      ["建议的图表", "chart", "drawings"],
      stack(
        ["柱形图", "chart", "drawings"],
        ["折线图", "chart", "drawings"],
        ["饼图", "chart", "drawings"],
      ),
      stack(
        ["层次结构", "chart"],
        ["统计", "chart", "drawings"],
        ["X Y (散点图)", "chart", "drawings"],
      ),
      stack(
        ["瀑布图", "chart"],
        ["组合图", "chart", "drawings"],
        ["地图", "globe"],
      ),
    ],
    ["迷你图", ["迷你图", "chart"]],
    ["筛选器", ["切片器", "grid"], ["日程表", "grid"]],
    ["链接", ["链接", "link", "hyperlinks"]],
    ["批注", ["新建批注", "comment", "newComment"]],
    [
      "文本",
      ["文本框", "textBox", "drawings"],
      stack(["页眉和页脚", "header"], ["艺术字", "textBox"], ["对象", "file"]),
    ],
    ["符号", ["公式", "textBox"], ["符号", "textBox"]],
  ],
  页面布局: [
    [
      "主题",
      ["主题", "palette"],
      stack(["颜色", "palette"], ["字体", "textBox"]),
    ],
    [
      "页面设置",
      ["页边距", "margins", "printSettings"],
      ["方向", "orientation", "printSettings"],
      ["大小", "file", "printSettings"],
      ["打印区域", "grid", "printSettings"],
      stack(
        ["分隔符", "pageBreak", "pageBreaks"],
        ["背景", "image"],
        ["打印标题", "header", "printSettings"],
      ),
      ["页面设置", "file", "printSettings"],
    ],
    ["调整为合适大小", stack(["宽度", "orientation", "scaleWidth"], ["高度", "orientation", "scaleHeight"])],
    ["工作表选项", stack(["网格线", "grid", "printGridlines"], ["标题", "header", "printHeadings"])],
  ],
  公式: [
    [
      "函数库",
      ["插入函数", "textBox", "insertFunction"],
      ["自动求和", "numbering", "autoSum"],
      stack(["最近使用", "file"], ["财务", "numbering"], ["逻辑", "numbering"]),
      stack(
        ["文本", "textBox"],
        ["日期和时间", "file"],
        ["查找和引用", "search"],
      ),
      stack(["数学和三角函数", "numbering"], ["其他函数", "numbering"]),
    ],
    [
      "定义的名称",
      ["名称管理器", "bookmark", "names"],
      stack(
        ["定义名称", "bookmark", "defineName"],
        ["在公式中使用", "bookmark", "useName"],
        ["根据所选内容创建", "bookmark", "defineName"],
      ),
    ],
    [
      "公式审核",
      stack(
        ["追踪引用单元格", "arrow"],
        ["追踪从属单元格", "arrow"],
        ["删除箭头", "arrow"],
      ),
      stack(
        ["显示公式", "textBox"],
        ["错误检查", "proof"],
        ["监视窗口", "panel"],
      ),
    ],
    [
      "计算",
      ["计算选项", "file"],
      stack(
        ["立即计算", "refresh", "recalculate"],
        ["计算工作表", "refresh", "recalculateSheet"],
      ),
    ],
  ],
  数据: [
    [
      "获取和转换数据",
      ["获取数据 (Power Query)", "file"],
      ["来自图片", "image"],
    ],
    [
      "查询和连接",
      ["全部刷新", "refresh"],
      stack(["查询和连接", "link"], ["属性", "file"], ["工作簿链接", "link"]),
    ],
    ["数据类型", gallery(["股票", "货币", "地理"])],
    [
      "排序和筛选",
      stack(
        ["升序", "sort", "sortAscending"],
        ["降序", "sort", "sortDescending"],
      ),
      ["排序", "sort", "sortSettings"],
      ["筛选", "list", "filters"],
      stack(
        ["清除", "eraser", "clearFilter"],
        ["重新应用", "refresh", "reapplyFilter"],
        ["高级", "list", "filters"],
      ),
    ],
    [
      "数据工具",
      ["分列", "columns"],
      ["分析数据", "chart"],
      ["快速填充", "table", "fillSeries"],
      ["删除重复项", "table"],
      ["数据验证", "check", "rules"],
      ["合并计算", "table"],
    ],
    ["预测", ["模拟分析", "chart"]],
    [
      "分级显示",
      ["组合", "grid", "worksheets"],
      ["取消组合", "grid", "worksheets"],
      ["分类汇总", "table"],
    ],
  ],
  审阅: [
    [
      "校对",
      ["拼写", "proof"],
      stack(["同义词库", "book"], ["工作簿统计信息", "numbering"]),
    ],
    ["辅助功能", ["检查辅助功能", "proof"]],
    ["语言", ["翻译", "globe"]],
    ["更改", ["显示更改", "edit"]],
    [
      "批注",
      ["新建批注", "comment", "newComment"],
      stack(
        ["删除", "close", "deleteComment"],
        ["上一条批注", "arrow", "prevComment"],
        ["下一条批注", "arrow", "nextComment"],
      ),
      ["显示批注", "comment", "comments"],
    ],
    ["注释", ["注释", "file", "newNote"]],
    [
      "保护",
      ["保护工作表", "shield"],
      ["保护工作簿", "shield"],
      ["始终以只读方式打开", "shield"],
    ],
    ["墨迹", ["隐藏墨迹", "pen"]],
  ],
  视图: [
    [
      "工作表视图",
      ["默认", "file"],
      stack(["保留", "save"], ["退出", "close"], ["新建", "plus"]),
    ],
    [
      "工作簿视图",
      ["普通", "grid", "preview"],
      ["分页预览", "file"],
      ["页面布局", "file"],
      ["自定义视图", "file"],
    ],
    [
      "显示",
      ["导航", "panel", "worksheets"],
      stack(["标尺", "margins"], ["网格线", "grid", "gridlines"], ["编辑栏", "textBox"]),
      stack(
        ["标题", "header", "headings"],
        ["数据类型图标", "grid"],
        ["焦点单元格", "cursor"],
      ),
    ],
    [
      "缩放",
      ["缩放", "search", "zoom"],
      ["100%", "search", "zoom100"],
      ["缩放到所选比例", "search"],
    ],
    [
      "窗口",
      ["新建窗口", "file"],
      ["全部重排", "grid"],
      ["冻结窗格", "grid", "freezeMenu"],
      ["拆分", "columns"],
      stack(
        ["隐藏", "file", "worksheets"],
        ["取消隐藏", "file", "worksheets"],
        ["切换窗口", "file"],
      ),
    ],
    [
      "宏",
      stack(["查看宏", "file"], ["录制宏", "mic"], ["使用相对引用", "grid"]),
    ],
  ],
  自动化: [
    [
      "Office 脚本",
      ["新脚本", "file"],
      ["查看脚本", "file"],
      gallery([
        "取消隐藏所有行和列",
        "冻结所选内容",
        "从所选内容中创建子表",
        "空行计数",
      ]),
    ],
  ],
};
