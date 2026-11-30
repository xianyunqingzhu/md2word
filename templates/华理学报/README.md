# 华理学报

生成《华东理工大学学报（自然科学版）》单栏投稿稿。格式以 `source/` 的书写模板文字说明和实测 Word 格式为准。 [书写模板](source/书写模板+-+华理学报版式要求.docx)

```powershell
uv run md2word new '.\学报稿' --template 华理学报
uv run md2word build '.\学报稿'
uv run md2word make-reference 'templates/华理学报'
```

在 `meta.yaml` 填中英文题名、作者、单位及分类标志。通讯作者的 `*` 写在 `author` 里的姓名之后，保留原作者顺序和标点。`corresponding` 用来备存通讯信息。图、表都填写 `en` 题注。引言用 `# 引言`，工具排成未编号的「引言：」起始段。 [profile.yaml](profile.yaml)

参考文献沿用华理毕业论文包的 GB/T 7714-2015 顺序编码 CSL，超过 3 人时列前 3 位。中文条目用 `language = {zh}` 得到「等」，英文条目用 `language = {en}` 得到 `et al`。源文件于 2026-11-28 从 Zotero 样式库下载，许可为 CC BY-SA 3.0。 [Zotero 样式库](https://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric)

## 规范条款 → profile 字段

| 书写模板要求 | 对应字段或操作 |
| --- | --- |
| 页面实测 A4 单栏，左 1021 缇，上、右、下 1134 缇 | `page` |
| DOI、中文题名、作者及通讯标记、括号内中文单位 | `metadata_defaults`、`front_matter`、`roles.doi_*`、`roles.title`、`roles.author_line`、`roles.corresponding_mark`、`roles.affiliation_line` |
| 中文摘要、关键词、中图分类号和文献标志码 | `front_matter`、`roles.abstract_*`、`roles.keywords*`、`roles.classification_*` |
| 中文部分 1.5 倍行距、引言不编号、章节顺序编号 | `defaults.paragraph.line_spacing`、`numbering`、`roles.introduction`、`roles.heading_*` |
| 二、三级标题示例，三级标题同段接正文 | `roles.heading_2`、`roles.heading_3.run_in`、`roles.heading_3_inline` |
| 英文题名、作者拼音、英文单位、Abstract、Key words，依次置于正文之后 | `back_matter`、`roles.title_en`、`roles.author_line_en`、`roles.affiliation_line_en`、英文摘要和关键词角色 |
| 「参考文献：」与顺序编码著录 | `back_matter`、`roles.bibliography_title`、`roles.bibliography_entry`、`bibliography` |
| 备注 1，图、表双语题注，表格三线无竖线 | `caption`、`numbering.scope`、`roles.*_caption*`、`table`、`figure` |
| 备注 1–3，素材、图表内容、符号、图文摘要 | 作者自查项 |

## 决策记录

1. 按 Word 页面设置保留 A4 单栏和实测页边距。示例页眉是供期刊编辑使用的占位文字，投稿稿页眉页脚留空。英文题名和作者行用段落居中实现模板意图，西文字体用模板的 Times New Roman。
2. 中文部分行距按模板正文说明设为 1.5 倍。示例中的文献条目有单倍行距，本包按文字要求设为 1.5 倍。模板按行定义的段前后间距换为文件内的对应磅数，保留题名、摘要和章节的间距差别。
3. 中文和英文题注各占一行，分别采用 `图1`、`Figure 1`、`表1`、`Table 1`。公式用 `(1)` 全文顺排。三线表顶线和底线均为 1.5 磅，表头下线为 0.5 磅；表格按版心分配列宽。图片段用单倍行距，以便图片撑开段高。
4. 同段三级标题与正文以一个全角空格分隔。中文关键词内容沿用示例的仿宋字形，采用当前 Windows 字体名「仿宋」。文末参考文献条目保留 9 磅字号和两字符悬挂缩进。
5. 英文摘要、关键词和后续文献标题设置为与下段同页。这样短稿的整段英文信息可以随文献一起换页。原 CSL 的默认语言为中文，Pandoc 完成著录后按英文条目语种修正省略词，包内 CSL 保持上游内容。

### 作者自查项

- 中文题名不超过 20 字。英文题名首字母大写，拼音作者姓用全大写。通讯作者的星号位置由作者填写。
- 中文摘要约 200 字，英文摘要约 250–300 词。核对摘要重点、缩写首次展开和中英文关键词，关键词为 5 个且内容顺序一致。
- 按备注 1 提供所需的彩色或矢量图和源文件。图表内文用英文，按正文出现位置放置，表头选择适合的变量。
- 按备注 2 核实变量、符号、缩写、大小写、斜体及矩阵和矢量的黑斜体，按备注 3 提供图文摘要及简短的英文说明。
- 核实参考文献的必要性和期刊关于引用近期文章的要求。

### 命名样式对照

以下数值按 Word 样式继承读取。投稿模板大量使用正文样式叠加直接格式，题名、作者、题注及中英文摘要等按示例段落和文字要求设置独立样式。

| 模板样式 → 本包样式 | 样式实际值 → 配置值 | 决策依据 |
| --- | --- | --- |
| `Normal` → `Normal` | first_line_chars：0 → 2；line_spacing：1.0 → 1.5 | 将论文规范或学报的实际正文格式写入 Pandoc 的正文入口，保留可继承的基准。 |
| `Normal Table` → `Table` | font_east_asia：未设置 → 宋体；font_latin：未设置 → Times New Roman；font_hansi：未设置 → Times New Roman；alignment：left → center；line_spacing：1.0 → 1.5 | 把三线表样例实际单元格的字号、居中和换行规则写进表格样式。 |
| `Header` → `Header` | size_pt：9.0 → 10.5；alignment：center → left；line_spacing：1.0 → 1.5；right_tab_pt：415.3 → 487.55 | 按实际所需的页眉规则设置字体、对齐与制表位，按当前页边距计算版心。 |
| `Footer` → `Footer` | size_pt：9.0 → 10.5；alignment：left → center；line_spacing：1.0 → 1.5；right_tab：none → 未设置；right_tab_pt：415.3 → 未设置 | 沿用工具的页脚基础样式，所用模板以配置决定页码位置。 |
