# 华理开题报告

适用《华东理工大学本科生毕业论文格式规范》第一部分、第二部分（一）及装订顺序。`source/` 包含规范原件和用 Word 转换的附件 2。 [规范原件](source/附件1：华东理工大学本科生毕业论文格式规范.docx) · [附件 2](source/附件2：开题报告和文献翻译格式模板.docx)

```powershell
uv run md2word new '.\开题报告' --template 华理开题报告
uv run md2word build '.\开题报告'
uv run md2word make-reference 'templates/华理开题报告'
```

在 `meta.yaml` 填写 `title`、`class`、`author`、`student-id`。长题名可用 YAML 的 `|-` 写成两行，页眉和文件名以空格连接。骨架只生成前四章。正文用 `[@key]` 引用 `refs.bib`，工具生成带编号的「参考文献」章。 [profile.yaml](profile.yaml)

CSL 沿用华理毕业论文包的 GB/T 7714-2015 顺序编码样式，源文件于 2026-11-28 下载，许可为 CC BY-SA 3.0。 [Zotero 样式库](https://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric)

## 规范条款 → profile 字段

| 条款 | 要求 | 对应字段或操作 |
| --- | --- | --- |
| 一 1 | 使用学校发放的封面 | `binding.external_front_matter` |
| 一 2 | A4，双面打印 | `page.paper`、`page.duplex` |
| 一 3 | 上 2.8 cm，其余边距 2.5 cm，页眉页脚距 2 cm | `page` |
| 一 4–5 | 标准字间距、1.25 倍行距，西文字体 Times New Roman，中文默认宋体 | `defaults`、`fonts`、各 `roles` |
| 二(一)1 | 黑体小二粗体题名，学生信息黑体四号，分别设置段前和段后 | `front_matter`、`roles.title`、`roles.student_line`、`metadata_defaults` |
| 二(一)2 | 中文摘要和关键词分别另起一行左对齐，标签黑体小四，内容宋体小四，续行顶格 | `roles.abstract_body`、`roles.abstract_label_zh`、`roles.keywords*`、`abstract` |
| 二(一)3 | 五个一级标题依序随文接排，参考文献为第 5 章 | `required_chapters`、`roles.heading_1`、`roles.bibliography_title`、`bibliography.numbered` |
| 二(一)3 引用三(三)、三(四) | 正文、二三级标题、图表公式、引文与参考文献著录 | `roles.body`、`roles.heading_2`、`roles.heading_3`、`numbering`、`table`、`figure`、`bibliography` |
| 二(一)4 | 左题名附报告类型，右端阿拉伯数字页码，五号 | `sections.body` 对应条目、`roles.header` |
| 二(三)1–4 | 封面、开题报告、译文、原文按序装订 | 本包生成开题报告。封面、译文和外文原文由作者按序装订。 |

## 决策记录

1. 附件 2 页眉中的「2」为样例文字。独立稿从 1 起编，用 PAGE 域和右对齐制表位定位，保留原样式 0.75 磅下边框。
2. 附件 2 的 `Title` 使用主题西文字体等线 Light。按规范一第 5 条，西文统一为 Times New Roman。摘要和关键词保留附件 2 中同段的冒号后内容，换行顶格。
3. 前四章由作者填写。第 5 章由工具生成并参与一级标题编号，按附件 2 的章标题间距随文接排。引用与条目按规范三（四）和同校论文包著录。
4. 图表沿用同校论文包的三线表和同页规则。附件 2 示例的图表题含居中后偏移的直接缩进，工具将题注按版心居中。表内文字用宋体五号，按论文包用单倍行距。

### 命名样式对照

以下数值按 Word 样式继承读取。模板通过直接格式设置的页眉、摘要和图表细节按上面的记录处理。

| 模板样式 → 本包样式 | 样式实际值 → 配置值 | 决策依据 |
| --- | --- | --- |
| `标题2` → `Heading 2` | keep_with_next：False → True；keep_lines：False → True | 按实际二级标题和西文字体要求设值，标题与下文同页。 |
| `标题3` → `Heading 3` | keep_with_next：False → True；keep_lines：False → True | 按实际三级标题排版要求和正文接续方式设值。 |
| `Title` → `Title` | font_latin：等线 Light → Times New Roman；font_hansi：等线 Light → Times New Roman；keep_with_next：False → True；keep_lines：False → True；outline_level：1 → 未设置 | 按题名文字要求与示例段距设值，并把标题和其后信息留在同一页。 |
| `Normal Table` → `Table` | size_pt：未设置 → 10.5；alignment：left → center | 把三线表样例实际单元格的字号、居中和换行规则写进表格样式。 |
| `Header` → `Header` | size_pt：9.0 → 10.5；alignment：center → left；first_line_chars：2.0 → 0；right_tab_pt：415.3 → 453.6 | 按实际所需的页眉规则设置字体、对齐与制表位，按当前页边距计算版心。 |
| `Footer` → `Footer` | size_pt：9.0 → 10.5；alignment：left → center；first_line_chars：2.0 → 0；right_tab：none → 未设置；right_tab_pt：415.3 → 未设置 | 沿用工具的页脚基础样式，所用模板以配置决定页码位置。 |
| `班级` → `学生信息` | first_line_chars：2.0 → 0；keep_with_next：False → True；keep_lines：False → True | 按规范中的学生信息要求转为独立样式，居中并与下文同页。 |
