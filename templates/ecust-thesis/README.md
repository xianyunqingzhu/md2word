# 华东理工大学本科毕业论文模板包

本包适用《华东理工大学本科生毕业论文格式规范》的第一部分「总体要求」和第三部分「论文」。缺少细节时参考学校论文模板的实际样式和示例。参考文献按 GB/T 7714-2015 顺序编码制著录。[学校模板转换件](source/论文格式模板.docx)。学校规范和国标原文的获取方式见[仓库说明](../../README.md#模板包)。

## 使用

在项目根目录运行命令。从 [profile.yaml](profile.yaml) 生成 [reference.docx](reference.docx)，修改配置后可重新生成。

```powershell
uv run md2word make-reference templates/ecust-thesis
uv run pytest tests/test_reference.py
```

`reference.docx` 提供纸张、段落、行内文字和表格的样式。`sections`、`numbering`、`table` 等字段也供论文生成步骤使用。该步骤把正文、目录和页码写进具体论文。配置里的 `<<` 表示复用前文的一组值，当前角色中单列的字段优先。行内样式套在同一段的部分文字上，例如先用「关键词」排整段，再把「关键词标签」或「关键词内容」套到相应文字上。

### 参考文献样式文件

[gb-t-7714-2015-numeric.csl](gb-t-7714-2015-numeric.csl) 于 2026-11-28 从 Zotero 样式库下载，原样保存。上游样式名为 `china-national-standard-gb-t-7714-2015-numeric`，文件内版本时间为 2024-09-18，许可为 CC BY-SA 3.0。[下载地址](https://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric)

## 规范条款 → profile 字段

### 一、总体要求

| 条款 | 要求 | 对应字段或操作 |
| --- | --- | --- |
| 一 1 | 采用学校统一印发的论文封面 | `binding.external_front_matter[0]`，装订前添加 |
| 一 2 | A4、双面打印 | `page.paper`、`page.width_cm`、`page.height_cm`、`page.duplex`。双面打印由打印时选择 |
| 一 3 | 上 2.8 cm，下、左、右 2.5 cm，页眉页脚 2 cm | `page.top_cm`、`bottom_cm`、`left_cm`、`right_cm`、`header_cm`、`footer_cm` |
| 一 4 | 标准字间距，通常为 1.25 倍行距 | `fonts.character_spacing_pt`、`defaults.run.character_spacing_pt`、`defaults.paragraph.line_spacing`。图片段按本阶段要求单倍 |
| 一 5 | 非汉字 Times New Roman，汉字默认宋体 | `fonts.latin`、`fonts.east_asia`、`defaults.run.font_latin`、`defaults.run.font_east_asia`，标题等特殊角色在 `roles` 下覆盖 |

### 三、论文

| 条款 | 要求 | 对应字段或操作 |
| --- | --- | --- |
| 三(一) 第 1 段 | 中文先、英文后，各自占一页，罗马数字页码五号、页脚居中并连续 | `sections` 依序为 `abstract_zh`、`abstract_en`，均设 `single_page`，使用 `roles.footer`。中英文标点由作者按对应语言写入 |
| 三(一) 第 2 段 | 中英文摘要标题小二、居中、前后各 12 磅。中文黑体，英文 Times New Roman 粗体 | `roles.abstract_title_zh`、`roles.abstract_title_en` |
| 三(一) 第 2 段 | 摘要正文小四，首行两格。中文约 300 字，最多 500 字 | `roles.abstract_body`、`abstract.zh_recommended_chars`、`abstract.zh_max_chars` |
| 三(一) 第 3 段 | 关键词标签另起一行、左对齐、段前 12 磅、小四。中文黑体，英文 Times New Roman 粗体 | `roles.keywords`、`roles.keywords_label_zh`、`roles.keywords_label_en` |
| 三(一) 第 3 段 | 内容用宋体或 Times New Roman 小四，3–5 个，逗号分隔，末尾无标点，多行顶格 | `roles.keywords_content`、`roles.keywords.first_line_chars`、`abstract.keywords_*` |
| 三(一) 第 4 段 | 页眉左端顶格为题目，五号 | `sections` 中两节的 `header_left`、`roles.header` |
| 三(二) 第 1 段 | 目录单独成节，罗马数字页码五号、页脚居中 | `sections` 中的 `toc`、`roles.footer`。接续摘要页码的依据见下文 |
| 三(二) 第 1 段 | 目录标题黑体小二，居中，前后各 12 磅 | `roles.toc_title` |
| 三(二) 第 1 段 | 按大纲生成 1–3 级标题及对应页码。各级分别为黑体四号、小四、五号 | `toc.outline_levels`、`roles.toc_1` 至 `roles.toc_3`、标题角色的 `outline_level` |
| 三(二) 第 2 段 | 页眉左端顶格为题目，五号 | `sections` 中 `toc.header_left`、`roles.header` |
| 三(三) 1 | 三级阿拉伯数字标题，编号后一个半角空格 | `numbering.heading`、`numbering.label_separator` |
| 三(三) 1 | 一级黑体小二、居中、前后各 12 磅、换页。二级黑体四号、三级黑体小四，均左对齐、段前 12 磅 | `roles.heading_1` 至 `roles.heading_3` |
| 三(三) 2 | 正文小四 | `roles.body`、`defaults.run.size_pt` |
| 三(三) 3 | 图表居中、按章编号、编号后一个半角空格 | `roles.figure.alignment`、`table.alignment`、`numbering.figure`、`numbering.table`、`numbering.label_separator` |
| 三(三) 3 | 图题在图正下方，宋体五号粗体 | `figure.caption_position`、`roles.figure_caption` |
| 三(三) 3 | 表题在表正上方，宋体五号粗体。三线表不跨页，内容、备注宋体五号 | `table.caption_position`、`table.*_border_pt`、`table.allow_split`、`roles.table_caption`、`roles.table_body`、`roles.table_style`、`roles.table_note` |
| 三(三) 4 | 公式编辑器，公式另起一行缩进两格、五号。按章编号、编号五号右对齐 | `roles.equation`、`roles.equation.right_tab`、`roles.equation_number`、`numbering.equation`。公式由 Pandoc 生成 Word 原生公式 |
| 三(三) 5 | 方括号内顺序编号、五号上标。重复引用沿用首次序号，同文末条目对应 | `roles.citation`、`numbering.citation*`、`bibliography.csl` |
| 三(三) 6 | 正文页眉左题目、右阿拉伯页码，五号 | `sections` 中的 `body`、`roles.header` |
| 三(四) 第 1 段 | 参考文献另页，续正文页码。标题黑体小二、居中、前后 12 磅。条目小四、首行两格 | `sections` 中的 `bibliography`、`roles.bibliography_title`、`roles.bibliography_entry`。作者核实条目已公开发表且有必要列入 |
| 三(四) 第 2 段 | 按正文引文顺序著录，编号后一个半角空格，著录内容遵循国标 | `bibliography.entry_prefix`、`bibliography.csl`。GB/T 7714-2015 的第 9.1 节、第 10.1 节和附录 A 对应顺序编码与条目示例 |
| 三(五) | 致谢另页、续编。标题黑体小二居中、前后 12 磅，内容同正文 | `sections` 中的 `acknowledgments`、`roles.acknowledgments_title`、`roles.body`。内容是否实事求是、客观公正由作者核对 |
| 三(六) 1 | 封面 | `binding.external_front_matter[0]` |
| 三(六) 2 | 任务书 | `binding.external_front_matter[1]` |
| 三(六) 3 | 作者声明 | `binding.external_front_matter[2]` |
| 三(六) 4 | 摘要 | `sections` 中的 `abstract_zh`、`abstract_en` |
| 三(六) 5 | 目录 | `sections` 中的 `toc` |
| 三(六) 6 | 正文 | `sections` 中的 `body` |
| 三(六) 7 | 参考文献 | `sections` 中的 `bibliography` |
| 三(六) 8 | 致谢 | `sections` 中的 `acknowledgments` |

## 决策记录

### 页面和内容的排版决定

- **摘要、关键词。** 规范第三部分在描述摘要标签时带冒号，学校 Word 示例的独立标题为「摘要」「Abstract」。按本阶段任务使用这两个标题。标签保留模板的「关键词：」和 `Keywords:`。英文内容前加一个半角空格，中文内容直接接在全角冒号后。关键词整段用正文的宋体和 Times New Roman，分别给标签套黑体或 Times New Roman 粗体。
- **目录页码。** 学校模板为目录另设一节并从 I 重启。按用户确认的规则为目录单独分节，续中英文摘要的大写罗马页码。正文用阿拉伯数字从 1 开始，参考文献和致谢仅另起页并续编。摘要、Abstract、参考文献和致谢沿用学校模板的一级目录位置。
- **页眉线。** 模板 `Header` 的下边框是 0.75 磅单线，与文字相距 1 磅、自动色。本包保留。左端题名和正文右端页码用同一段的右对齐制表位定位。页脚罗马页码居中，无首行缩进。
- **表格单元格。** 按示例将文字水平居中，取消示例单元格里的固定首行偏移。垂直居中便于短文字与同一行的多行文字对齐。按阶段 4 要求，表内文字用单倍行距。表注沿用示例的两格首行缩进和两端对齐，字号五号。
- **图片段。** 使用单倍行距和零首行缩进，使图片可撑开段高并按版心居中。
- **图片宽度回写。** 在 `wp:docPr` 的 `descr` 中记录 `md2word:fig:…`，图片原描述保留在 `title`。用 WPS 12.1.0.29690 的后台接口调整并保存后，实测标签仍在，因此沿用该属性。同步时保留一缇以内的尺寸偏差，避免保存时的舍入改变未调整的宽度。
- **图表与题注同页。** 图段「与下段同页」，后接图题。表题「与下段同页」，后接表格。表格样式禁止单行断页，论文生成步骤让末行之前的表内段落保持「与下段同页」，使整张表一起换页。标题、多行题注和公式段各自保持同页。
- **公式。** 公式段左缩进两字符，编号用版心右端的右对齐制表位。无编号的原生公式显式设为左对齐，避免 Word 将独占公式自动居中。两种排法均在 Word 导出的 PDF 中核对。
- **Word 目录。** 保留 Word 的内置目录级别样式，更新后清除 Word 自动加到目录段落的直接格式，再分页并刷新页码。保存的目录可点击跳转。
- **题名与编号。** Pandoc 的独立 `Title` 沿用同级独立标题的黑体小二、居中、前后 12 磅。纸质封面由学校提供。一级标题编号是静态文字，按用户确认的分隔符输出 `表2.1`、`图2-1`、`（2-1）`。
- **参考文献。** 采用国标的顺序编码和著录规则。条目按学校论文要求首行两格并在编号后使用一个半角空格，左对齐取自学校模板示例。Pandoc 3.14 试跑得到的连续引文是 `[2–4]`，条目编号后带制表符。论文生成步骤读取 profile，将连续引文改为半角短横线、将条目编号后的制表符统一为一个半角空格，并设置上标字号。

### 学校模板样式逐项差异

测试沿 `docDefaults → basedOn → 样式` 读取定义，对照每个同名样式，也对照能确定用途的中文样式。模板示例中直接设置格式的段落另见下方。表里西文字体包含 Word 的 `ascii` 和 `hAnsi` 两个字段，字号、间距、制表位位置以磅计。

| 模板样式 → 本包样式 | 测得的差异 | 原因 |
| --- | --- | --- |
| `Heading 1` → `Heading 1` | 中文宋体 → 黑体，22 → 18，粗体 → 常规，两端对齐 → 居中，首行 2 格 → 0。段前 17 → 12，段后 16.5 → 12，行距约 2.408 → 1.25，段前分页由关到开 | 学校示例章标题实际使用「一级标题」。按规范三(三)1和一第 4 条重设 Pandoc 的同名入口 |
| `一级标题` → `Heading 1` | 西文黑体 → Times New Roman。段前分页、与下段同页、段中不分页由关到开 | 规范一第 5 条规定西文字体，三(三)1规定章标题换页。模板通过直接格式或分节换页，本包把分页和保留标题的设置写入样式 |
| `二级标题` → `Heading 2`、`三级标题` → `Heading 3` | 与下段同页、段中不分页由关到开 | 标题和其后的正文开头保持在一起，多行标题保持完整 |
| `一级标题` → `摘要标题` | 西文黑体 → Times New Roman。与下段同页、段中不分页由关到开 | 规范一第 5 条规定西文字体。摘要标题和正文开头一起排版 |
| `Abstract` → `Abstract 标题` | 与下段同页、段中不分页由关到开 | 保留英文摘要标题的字号和粗体，标题与正文开头同页 |
| `Abstract` → `Abstract`（同名） | 中文位字体 Times New Roman → 宋体，18 → 12，粗体 → 常规，居中 → 两端对齐，首行 0 格 → 2 格。段前后各 12 → 0，大纲一级 → 正文级 | 模板用这个样式排英文摘要标题。Pandoc 将同名样式用于摘要正文，本包按正文要求设置 |
| `text` → `Abstract`（同用途） | 中文位字体 Times New Roman → 宋体 | 本包的一套摘要正文样式供中英文共用，汉字用宋体，西文仍用 Times New Roman |
| `关键词` → `关键词` | 中文黑体 → 宋体，西文黑体 → Times New Roman | 段落样式给内容提供默认字体，黑体标签由独立的行内样式实现 |
| `关键词` → `关键词标签` | 西文黑体 → Times New Roman | 规范一第 5 条。中文标签保留黑体 |
| `TOC Heading` → `TOC Heading` | 中文等线 Light → 黑体，西文等线 Light → Times New Roman，16 → 18，蓝色 → 黑色，左对齐 → 居中，段后 0 → 12，行距约 1.079 → 1.25 | 规范三(二)、一第 4–5 条，标题黑色与示例的直接格式一致 |
| `目录 1–3` → `TOC 1–3` | 西文黑体 → Times New Roman，行距约 1.079 → 1.25，右制表位 453 → 453.6 | 规范一第 4–5 条，按配置的 A4 和左右页边距计算版心右端。保留示例的点引导线、段后 5 磅、分级左缩进和各级字号 |
| `表名` → `Table Caption` | 首行固定 24 磅 → 0 格。与下段同页、段中不分页由关到开 | 表题按版心居中，与下方表格保持一起，多行表题保持完整 |
| `Normal Table` → `Table` | 样式未定义字号 → 10.5，段落默认左 → 居中 | 示例的单元格用直接格式设为宋体五号、居中。本包把字体、字号与水平对齐写入样式 |
| `一级标题` → `参考文献标题`、`致谢标题` | 西文黑体 → Times New Roman。段前分页、与下段同页、段中不分页由关到开 | 规范一第 5 条、三(四)和三(五)。把模板以直接格式设置的分页改在样式中定义 |
| `Header` → `Header` | 9 → 10.5，居中 → 左对齐，首行 2 格 → 0，右制表位 415.3 → 453.6 | 规范三(一)、三(二)、三(三)6。左端题目顶格，右端页码靠版心右边界 |
| `Footer` → `Footer` | 9 → 10.5，左对齐 → 居中，首行 2 格 → 0，去掉 415.3 磅的右制表位 | 规范三(一)、三(二)。摘要和目录页脚仅用一个居中的五号页码 |

同名的 `Normal` 和 `Hyperlink` 在核对字段上相同。`样式2` 与 `Keywords 标签` 的行内字体、字号和粗体相同，关键词段落由 `roles.keywords` 控制。学校模板的图段、图题、表格内容、表注、公式、公式编号、引文和参考文献条目实际使用 `Normal` 加直接格式。新样式的取值见规范对照表及上面的图表和参考文献决定。Pandoc 正文变体 `Body Text`、`First Paragraph`、`Compact` 和文档题名 `Title` 在学校模板中没有对应命名样式。
