# Markdown 写作规范（md2word）

写内容的 agent 和人都按本规范写。格式由工具负责，**这里只管怎么写，不要在 Markdown 里做任何排版**（不调字号、不手写编号、不加空行凑间距、不写 HTML）。

## 1. 文稿目录

```
论文/
├─ meta.yaml          题目、作者、模板包名
├─ 00-摘要.md         中英文摘要和关键词
├─ 01-绪论.md         每章一个文件，文件名按两位序号排序
├─ 02-xxx.md
├─ 99-致谢.md
├─ refs.bib           参考文献
└─ img/               图片（png/jpg，文件名只用英文、数字和连字符）
```

```yaml
# meta.yaml
template: 华理毕业论文        # 模板包名
title: 基于深度学习的锂电池寿命预测研究   # 用于页眉
title-en: Research on ...
author: 张三
```

## 2. 摘要（00-摘要.md）

```markdown
::: abstract
中文摘要正文，300 字左右，不超过 500 字。
:::

::: keywords
锂电池，寿命预测，深度学习
:::

::: abstract-en
English abstract text.
:::

::: keywords-en
lithium battery, life prediction, deep learning
:::
```

关键词 3–5 个。中文用全角逗号"，"，英文用半角逗号加空格", "，末尾都不加标点。"摘要""关键词："等标题文字由工具生成，不要写。

## 3. 标题

```markdown
# 绪论
## 研究背景
### 国内研究现状
```

- 每章文件以一个 `#` 开头。最多三级，不要用 `####`。
- **不写编号**。"1""1.1""1.1.1"由工具生成。
- 致谢写成 `# 致谢 {.unnumbered}`。参考文献一章由工具自动生成，不要写。

## 4. 正文

- 段落之间空一行。不要用空格或全角空格缩进，首行缩进由工具处理。
- 可以用 `**加粗**`、`*斜体*`、列表。不要用 `<br>`、HTML、分割线 `---`。
- 中英文、数字之间不必加空格，按正常中文书写。

## 5. 图

```markdown
![锂电池容量衰减曲线](img/capacity-fade.png){#fig:capacity}

![网络结构](img/net.png){#fig:net width=60%}
```

- 图单独成段，方括号里写图名（不写"图1-1"），花括号里写标签。
- 标签格式 `fig:英文短名`，全文唯一。
- `width` 可省略，默认是版心宽度的 80%。

## 6. 表

```markdown
: 不同模型的预测误差 {#tbl:error}

| 模型 | RMSE | MAE |
|------|------|-----|
| LSTM | 0.021 | 0.015 |
| GRU  | 0.024 | 0.017 |

::: table-note
备注：数据来自 NASA 电池数据集。
:::
```

- 表题写在表**上方**，以 `: ` 开头，后跟标签 `{#tbl:英文短名}`。
- 表格一律用管道表，第一行为表头。三线表样式由工具处理。
- 备注可选，写在表下方的 `table-note` 块里。

### 双语题注

要求双语题注的包，在图或表的标签后加 `en="English caption"`。只写名称，图表编号由工具生成。

```markdown
![中文图名](img/a.png){#fig:a en="English figure caption"}

: 中文表名 {#tbl:x en="English table caption"}
```

## 7. 公式

```markdown
行内公式 $R^2$ 写在句子里。

$$
Q_t = Q_0 \exp(-k t)
$$ {#eq:decay}
```

- 需要编号的独立公式用 `$$ … $$`，紧跟 `{#eq:英文短名}`，编号"（2-1）"由工具生成。
- 不加标签的独立公式不编号。
- 只写 LaTeX 数学，不要用 `\begin{equation}`、`\label`、`\tag`。

## 8. 引用

一律用方括号形式：

| 写法 | 输出示例 |
|---|---|
| `如[@fig:capacity]所示` | 如图2-1所示 |
| `见[@tbl:error]` | 见表3.1 |
| `由[@eq:decay]可得` | 由式（2-1）可得 |
| `详见[@sec:method]` | 详见3.2节（需在标题后加 `{#sec:method}`） |
| `已有研究[@zhang2020]` | 已有研究^[1]^ |
| `[@zhang2020; @li2021; @wang2022]` | ^[1-3]^ |

- 文献 key 必须在 refs.bib 中存在。文献编号、上标、文末列表都由工具生成，**不要手写 [1]**。
- refs.bib 从知网、Zotero、Google Scholar 导出 BibTeX 即可。中文文献需要有 `language = {zh}` 字段（导出时没有就补上）。

## 9. 写完自查

运行 `md2word build <文稿目录>`，打开 `build/检查报告.md`。"内容问题"一栏需要你修 Markdown，"工具问题"一栏交给维护工具的人。

### 多篇译文

每篇译文用一个按两位序号命名的 Markdown 文件。在文件最开头写以下字段，`source` 值对应 `refs.bib` 中的文献 key，摘录出处由工具生成。

```yaml
---
title: 译文题名
author-info: 原文作者及单位
source: example2026
---
```
