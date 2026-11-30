# 华理文献翻译

适用《华东理工大学本科生毕业论文格式规范》第一部分、第二部分（二）及装订顺序。`source/` 包含规范原件和用 Word 转换的附件 2。 [规范原件](source/附件1：华东理工大学本科生毕业论文格式规范.docx) · [附件 2](source/附件2：开题报告和文献翻译格式模板.docx)

```powershell
uv run md2word new '.\文献翻译' --template 华理文献翻译
uv run md2word build '.\文献翻译'
uv run md2word make-reference 'templates/华理文献翻译'
```

每篇用一个按两位序号命名的 Markdown 文件，开头填写 `title`、`author-info` 和 `source`。`source` 对应 `refs.bib` 的 key。工具按同一 CSL 生成「本文译自：」后的著录。文稿 `meta.yaml` 的题名用作输出文件名，留空时取首篇译文题名。 [profile.yaml](profile.yaml)

CSL 沿用华理毕业论文包的 GB/T 7714-2015 顺序编码样式，源文件于 2026-11-28 下载，许可为 CC BY-SA 3.0。 [Zotero 样式库](https://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric)

## 规范条款 → profile 字段

| 条款 | 要求 | 对应字段或操作 |
| --- | --- | --- |
| 一 1–3 | 学校封面、A4 双面打印、通用页边距 | `binding.external_front_matter`、`page` |
| 一 4–5 | 标准字间距、1.25 倍行距，西文 Times New Roman，中文默认宋体 | `defaults`、`fonts`、各 `roles` |
| 二(二)1 | 黑体小二粗体居中，前 12 磅。原文作者信息黑体四号居中，后 12 磅 | `subdocuments.title_role`、`subdocuments.author_role`、`roles.title`、`roles.translation_author` |
| 二(二)2 | 正文小四，其他格式随外文原文灵活调整 | `roles.body`、`roles.heading_*`、`numbering`、`table`、`figure` |
| 二(二)3 | 文末左对齐，另行输出小四「本文译自：」及标准著录 | `subdocuments.source_role`、`roles.translation_source`、`bibliography.csl` |
| 二(二)4 | 译文另起编页，同一文稿中多篇连续；单篇题名附文献翻译后缀 | `sections` 的 `body` 条目、`roles.header` |
| 二(三)1–4 | 封面、开题报告、译文、A4 外文原文依序装订 | `binding` 记录外部封面和原文。作者负责合并纸本。 |

## 决策记录

1. 附件 2 的 `Title` 西文使用主题字体。按规范一第 5 条统一为 Times New Roman，保留中文黑体小二粗体和段前 12 磅。
2. 每篇独立分节，首篇页码 1，后续续编。保留附件 2 的页眉线，页眉采用该篇题名和自动 PAGE 域。译文分节负责换页，篇内一级标题随正文连续排，题名与原文作者在同一页。
3. 规范允许随外文原文灵活调整。字间距、正文、图表公式、引文按同校论文正文取值。各篇章与图表公式的章序从头计算，整份稿件的标签保持唯一。
4. 「本文译自」按 `source` 生成完整的 GB/T 7714-2015 著录内容。出处自成一行。正文另有 Markdown 引文时，参考文献统一列在整份译文末尾，出处字段不占用正文引文编号。

### 命名样式对照

以下数值按 Word 样式继承读取。模板通过直接格式设置的页眉、出处行与作者段细节按上面的记录处理。

| 模板样式 → 本包样式 | 样式实际值 → 配置值 | 决策依据 |
| --- | --- | --- |
| `标题2` → `Heading 2` | keep_with_next：False → True；keep_lines：False → True | 按实际二级标题和西文字体要求设值，标题与下文同页。 |
| `标题3` → `Heading 3` | keep_with_next：False → True；keep_lines：False → True | 按实际三级标题排版要求和正文接续方式设值。 |
| `Title` → `Title` | font_latin：等线 Light → Times New Roman；font_hansi：等线 Light → Times New Roman；keep_with_next：False → True；keep_lines：False → True；outline_level：1 → 未设置 | 按题名文字要求与示例段距设值，并把标题和其后信息留在同一页。 |
| `Normal Table` → `Table` | size_pt：未设置 → 10.5；alignment：left → center | 把三线表样例实际单元格的字号、居中和换行规则写进表格样式。 |
| `Header` → `Header` | size_pt：9.0 → 10.5；alignment：center → left；first_line_chars：2.0 → 0；right_tab_pt：415.3 → 453.6 | 按实际所需的页眉规则设置字体、对齐与制表位，按当前页边距计算版心。 |
| `Footer` → `Footer` | size_pt：9.0 → 10.5；alignment：left → center；first_line_chars：2.0 → 0；right_tab：none → 未设置；right_tab_pt：415.3 → 未设置 | 沿用工具的页脚基础样式，所用模板以配置决定页码位置。 |
| `班级` → `原文作者信息` | first_line_chars：2.0 → 0；keep_with_next：False → True；keep_lines：False → True | 按规范中的原文作者信息要求设居中，作者和下文保持同页。 |
