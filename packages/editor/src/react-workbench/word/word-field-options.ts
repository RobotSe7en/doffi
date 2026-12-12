import type { WordBibliographyStyle, WordCitationSource } from "@doffi/core";

// First-party dialog choices from the frozen V1 Word catalog (a0573aac).
export const SOURCE_TYPES: readonly (readonly [WordCitationSource["sourceType"], string])[] = [
  ["Book", "书籍"],
  ["JournalArticle", "期刊文章"],
  ["ConferenceProceedings", "会议论文集"],
  ["Report", "报告"],
  ["InternetSite", "网站"],
  ["DocumentFromInternetSite", "网站文档"],
  ["BookSection", "书籍章节"],
  ["ArticleInAPeriodical", "定期刊物文章"],
  ["ElectronicSource", "电子资料来源"],
  ["Misc", "其他"],
];

export const BIB_STYLES: readonly (readonly [WordBibliographyStyle, string])[] = [
  ["APA", "APA (第 7 版)"],
  ["MLA", "MLA (第 9 版)"],
  ["GB7714", "GB/T 7714-2015"],
  ["Chicago", "Chicago (第 17 版)"],
  ["IEEE", "IEEE"],
];

export const TOA_CATEGORY_OPTIONS: readonly (readonly [string, string])[] = [
  ["1", "1 - 案例"],
  ["2", "2 - 法规"],
  ["3", "3 - 其他引文"],
  ["4", "4 - 规则"],
  ["5", "5 - 条约"],
  ["6", "6 - 条例"],
  ["7", "7 - 宪法条文"],
  ["8", "8 - 类别 8"],
  ["9", "9 - 类别 9"],
  ["10", "10 - 类别 10"],
  ["11", "11 - 类别 11"],
  ["12", "12 - 类别 12"],
  ["13", "13 - 类别 13"],
  ["14", "14 - 类别 14"],
  ["15", "15 - 类别 15"],
  ["16", "16 - 类别 16"],
];

export const FIELD_CATALOG: readonly {
  readonly name: string;
  readonly category: string;
  readonly template: string;
  readonly desc: string;
}[] = [
  { name: "PAGE", category: "编号", template: " PAGE ", desc: "插入当前页的页码。" },
  { name: "NUMPAGES", category: "编号", template: " NUMPAGES ", desc: "插入文档总页数。" },
  { name: "SECTION", category: "编号", template: " SECTION ", desc: "插入当前节编号。" },
  { name: "SECTIONPAGES", category: "编号", template: " SECTIONPAGES ", desc: "插入当前节的总页数。" },
  { name: "SEQ", category: "编号", template: ' SEQ 图 \\* ARABIC ', desc: "按顺序为章节、图表或条目编号（支持 \\r、\\c、\\n、\\h）。" },
  { name: "DATE", category: "日期和时间", template: ' DATE \\@ "yyyy年M月d日" ', desc: "插入当前日期。" },
  { name: "TIME", category: "日期和时间", template: ' TIME \\@ "HH:mm:ss" ', desc: "插入当前时间。" },
  { name: "CREATEDATE", category: "日期和时间", template: ' CREATEDATE \\@ "yyyy-MM-dd" ', desc: "插入文档创建日期。" },
  { name: "SAVEDATE", category: "日期和时间", template: ' SAVEDATE \\@ "yyyy-MM-dd" ', desc: "插入文档最后保存日期。" },
  { name: "PRINTDATE", category: "日期和时间", template: ' PRINTDATE \\@ "yyyy-MM-dd" ', desc: "插入文档打印日期。" },
  { name: "AUTHOR", category: "文档信息", template: " AUTHOR ", desc: "插入文档属性中的作者名称。" },
  { name: "TITLE", category: "文档信息", template: " TITLE ", desc: "插入文档标题。" },
  { name: "SUBJECT", category: "文档信息", template: " SUBJECT ", desc: "插入文档主题。" },
  { name: "KEYWORDS", category: "文档信息", template: " KEYWORDS ", desc: "插入文档关键字。" },
  { name: "COMMENTS", category: "文档信息", template: " COMMENTS ", desc: "插入文档备注/摘要。" },
  { name: "FILENAME", category: "文档信息", template: " FILENAME ", desc: "插入当前文档文件名。" },
  { name: "TEMPLATE", category: "文档信息", template: " TEMPLATE ", desc: "插入附加模板名称。" },
  { name: "NUMWORDS", category: "文档信息", template: " NUMWORDS ", desc: "插入文档总字数。" },
  { name: "NUMCHARS", category: "文档信息", template: " NUMCHARS ", desc: "插入文档总字符数。" },
  { name: "LASTSAVEDBY", category: "文档信息", template: " LASTSAVEDBY ", desc: "插入最后修改者姓名。" },
  { name: "REVNUM", category: "文档信息", template: " REVNUM ", desc: "插入文档修订次数。" },
  { name: "DOCPROPERTY", category: "文档信息", template: ' DOCPROPERTY "Author" ', desc: "插入指定文档属性值（Author/Title/Subject/Category/Words/Pages 等）。" },
  { name: "STYLEREF", category: "链接和引用", template: ' STYLEREF "Heading 1" ', desc: "插入页面中最近指定样式（如标题 1）的文本，常用于页眉。" },
  { name: "REF", category: "链接和引用", template: ' REF Bookmark1 \\h ', desc: "插入书签内容（支持 \\p 相对位置、\\n/\\r/\\w 编号、\\h 超链接）。" },
  { name: "PAGEREF", category: "链接和引用", template: ' PAGEREF Bookmark1 \\h ', desc: "插入书签所在页码（支持 \\p、\\h）。" },
  { name: "NOTEREF", category: "链接和引用", template: ' NOTEREF NoteBookmark \\h ', desc: "插入脚注或尾注引用标记。" },
  { name: "CITATION", category: "索引和目录", template: " CITATION Source1 ", desc: "插入引文源的文内引用。" },
  { name: "BIBLIOGRAPHY", category: "索引和目录", template: " BIBLIOGRAPHY ", desc: "生成当前文档的书目/参考文献列表。" },
  { name: "INDEX", category: "索引和目录", template: ' INDEX \\h "A" \\c "2" ', desc: "汇总所有 XE 索引标记生成多栏索引。" },
  { name: "TOA", category: "索引和目录", template: ' TOA \\h \\c "1" \\p ', desc: "汇总所有 TA 标记生成引文目录。" },
  { name: "TOC", category: "索引和目录", template: ' TOC \\o "1-3" \\h \\z \\u ', desc: "按标题大纲级别生成文档目录。" },
  { name: "IF", category: "等式和公式", template: ' IF { PAGE } = 1 "首页" "续页" ', desc: "根据条件比较结果输出真值或假值（支持嵌套 { ... } 域）。" },
  { name: "COMPARE", category: "等式和公式", template: " COMPARE 10 > 5 ", desc: "比较两个值，真返回 1，假返回 0。" },
  { name: "=", category: "等式和公式", template: " =SUM(ABOVE) ", desc: "计算算术或表格公式表达式。" },
  { name: "SET", category: "链接和引用", template: ' SET DocVer "v1.0" ', desc: "定义可在后续 REF 域中引用的文档变量。" },
  { name: "QUOTE", category: "文档信息", template: ' QUOTE "doffi" \\* Upper ', desc: "输出指定文字并可结合 \\* / \\# / \\@ 开关格式化。" },
  { name: "SYMBOL", category: "等式和公式", template: " SYMBOL 0x2605 ", desc: "按 Unicode 码点插入特殊字符。" },
];

export const SWITCH_SNIPPETS: readonly (readonly [string, string])[] = [
  ["", "无附加开关"],
  [" \\* Upper", "全部大写 (\\* Upper)"],
  [" \\* Lower", "全部小写 (\\* Lower)"],
  [" \\* FirstCap", "句首大写 (\\* FirstCap)"],
  [" \\* Caps", "词首大写 (\\* Caps)"],
  [" \\* ROMAN", "大写罗马数字 (\\* ROMAN)"],
  [" \\* roman", "小写罗马数字 (\\* roman)"],
  [" \\* ALPHABETIC", "大写字母 (\\* ALPHABETIC)"],
  [" \\* CHINESENUM3", "中文小写数字 (\\* CHINESENUM3)"],
  [" \\* CHINESENUM2", "中文大写数字 (\\* CHINESENUM2)"],
  [" \\* CardText", "英文基数词 (\\* CardText)"],
  [" \\* Ordinal", "英文序数 (\\* Ordinal)"],
  [' \\# "#,##0.00"', "千分位小数 (\\# \"#,##0.00\")"],
  [' \\@ "yyyy年M月d日"', "中文日期 (\\@ \"yyyy年M月d日\")"],
];

export const SYMBOL_GROUPS: readonly (readonly [string, readonly string[]])[] = [
  ["常用标点", ["·", "—", "…", "§", "※", "★", "☆", "●", "○", "■", "□", "▲", "△", "◆", "◇", "✓", "✗", "✔", "✘", "☑", "☐"]],
  ["数学符号", ["±", "×", "÷", "≠", "≈", "≤", "≥", "∞", "√", "∑", "∏", "∫", "∂", "∆", "∇", "∈", "∉", "⊂", "⊃", "∪", "∩", "∀", "∃", "∴", "∵", "°", "′", "″", "‰", "‱"]],
  ["箭头", ["←", "→", "↑", "↓", "↔", "↕", "↖", "↗", "↘", "↙", "⇐", "⇒", "⇑", "⇓", "⇔", "➜", "➤", "➥", "↩", "↪"]],
  ["希腊字母", ["α", "β", "γ", "δ", "ε", "ζ", "η", "θ", "λ", "μ", "ν", "ξ", "π", "ρ", "σ", "τ", "φ", "χ", "ψ", "ω", "Γ", "Δ", "Θ", "Λ", "Π", "Σ", "Φ", "Ψ", "Ω"]],
  ["货币与法律", ["¥", "$", "€", "£", "¢", "₩", "₹", "₽", "©", "®", "™", "℃", "℉", "№", "℗", "℠"]],
  ["带圈数字", ["①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧", "⑨", "⑩", "⑪", "⑫", "⑬", "⑭", "⑮", "⑯", "⑰", "⑱", "⑲", "⑳", "⑴", "⑵", "⑶", "⑷", "⑸", "Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ", "Ⅴ"]],
];
