# md2word

把按规范写的 Markdown 一条命令生成符合学校或单位格式要求的 Word 文档，并自动检查格式。自带华理毕业论文、华理开题报告、华理文献翻译和华理学报四个模板包，可以作为 Codex skill（`$md2word`）在其他项目里调用。

实测：一篇 70 页的课程设计报告（7 个实验，50 张图、39 张表、68 个编号公式），从原 Word 稿转回 Markdown、整理、生成到检查，半小时完成，人工验收清单全部通过。

> **作者建议：用低推理强度运行 agent。** 套模板生成 Word 是照流程执行的机械活，高推理强度只会让 agent 多读多想、变慢。支持 `[profiles.<name>]` 的 Codex 可在 `%USERPROFILE%\.codex\config.toml` 中加入：
>
> ```toml
> [profiles.md2word]
> model_reasoning_effort = "low"
> ```
>
> 如果 `codex --help` 的 `--profile` 显示 `CONFIG_PROFILE_V2`，把 `model_reasoning_effort = "low"` 单独写入 `%USERPROFILE%\.codex\md2word.config.toml`。
>
> 写文档时用 `codex --profile md2word` 启动。接入新模板或修改工具时再用默认强度。

## 为什么不让 Codex 直接改 Word

让 Codex 对着 .docx 改排版，它要逐段读写 Word 的 XML。文档一长，问题就来了：改了这一处，那一处的样式被带乱；每次改的方式不一样，同类段落格式不统一；目录页码、图表编号要靠它手动对；改到后面上下文装不下，只能分段改，越改越乱。最后还得你自己一页一页对照规范检查。

md2word 把"写内容"和"排格式"拆开：

| | Codex 直接改 Word | md2word |
|---|---|---|
| Codex 处理的对象 | Word XML，体积大、难读 | 纯文本 Markdown，一章一个文件 |
| 格式从哪来 | 每次由模型临场决定 | 模板包的 `profile.yaml`，逐条对应学校规范 |
| 两次生成是否一样 | 不一定 | 完全一样（依赖由 uv 锁定版本） |
| 图表公式编号、交叉引用 | 手动维护，增删一张图就要全文重排 | 按模板设置按章或全文编号，引用自动更新 |
| 目录页码 | 常常不对 | Microsoft Word 后台更新后保存 |
| 参考文献 | 手写 [1]，顺序容易错 | BibTeX + GB/T 7714-2015 自动生成 |
| 怎么知道排对了 | 人工逐页对照 | 自动检查报告：每段每项的实际值与应为值 |
| 改了什么 | 看不出 | Markdown 可以直接 `git diff` |
| 别人在 Word 里改过 | 只能继续在 Word 里改 | `from-docx` 转回 Markdown，改完重新生成 |

一句话：Codex 只负责写对 Markdown，格式由确定的程序生成，再由程序检查。

## 它能做什么

- 多级标题自动编号（1 / 1.1 / 1.1.1），编号和标题之间是半角空格。
- 三线表，表格不跨页断开。
- 图、表和公式可按章或全文编号。学报支持双语题注。公式用 Word 原生格式，可双击编辑，编号靠右。
- 交叉引用、参考文献（GB/T 7714-2015 顺序编码制）、右上角上标引文。
- 毕业论文的摘要和目录用罗马数字页码，正文从阿拉伯数字 1 开始。多篇译文分别换节，页码连续。
- Word 保存更新后的目录和页码。打开 WPS 可按人工验收清单核对。
- 生成后自动检查：字体、字号、行距、段前段后、缩进、分页、页码、编号连续性、目录页码与 PDF 实际页码是否一致。
- `from-docx`：把别人改过的 Word 只取内容转回 Markdown，题注、引用还原成规范写法。
- `sync-sizes`：在 Word 或 WPS 里拖动调好图片大小后，把宽度写回 Markdown，下次生成不会丢。

## 环境要求

- Windows 10/11，**Microsoft Word**（用来更新目录页码和导出 PDF；没有 Word 时会用 LibreOffice 导出 PDF，但目录页码不保证正确）。成稿可以用 WPS 查看和编辑。
- [uv](https://docs.astral.sh/uv/)、[Pandoc 3.x](https://pandoc.org/)（已验证 3.14）、Git。

```powershell
winget install --id astral-sh.uv
winget install --id JohnMacFarlane.Pandoc --version 3.14
```

安装后重新打开终端。

## 安装

```powershell
git clone https://github.com/xianyunqingzhu/md2word.git
cd md2word
uv sync
uv run md2word templates
uv run md2word build tests/fixtures/demo-thesis   # 试排自带示例
```

下文用 `<md2word目录>` 指代克隆的位置，例如 `D:\tools\md2word`。

### 安装为 Codex skill（推荐）

把仓库里的 `skill/md2word/` 复制到 `%USERPROFILE%\.codex\skills\md2word\`，再把其中 `SKILL.md` 里的 `<md2word目录>` 替换成你的实际路径：

```powershell
Copy-Item -Recurse .\skill\md2word "$env:USERPROFILE\.codex\skills\md2word"
notepad "$env:USERPROFILE\.codex\skills\md2word\SKILL.md"
```

新开一个 Codex 会话，输入 `$md2word` 就能调用。

## 使用

### 在其他项目里让 Codex 写一篇论文

在那个项目里打开 Codex，对它说：

> 用 $md2word 和华理毕业论文模板在 `论文/` 新建文稿，按写作规范根据我提供的资料撰写。写完生成 Word，修复能处理的内容问题，然后告诉我成稿和检查报告的路径。

没有安装 skill 时，把 [prompts/复用到其他项目.md](prompts/复用到其他项目.md) 里的片段贴进那个项目的 `AGENTS.md`，效果一样。

### 已有 Word 稿要修改

> 用 md2word 把 `原稿.docx` 转到 `转写文稿/`，核对 from-docx 报告，按写作规范整理写法并保留原意，再按我的修改意见编辑，最后生成 Word。

### 手动运行命令

在任意目录运行，命令前缀为 `uv run --project '<md2word目录>' md2word`：

| 命令 | 作用 |
|---|---|
| `templates` | 列出可用模板包 |
| `new <目录> --template 华理毕业论文` | 按包新建文稿骨架，例如把包名换成 `华理学报` |
| `build <目录> [--verbose]` | 生成 `<目录>/build/<题目>.docx`、PDF、页面截图和 `检查报告.md` |
| `from-docx <docx> --out <目录> [--verbose]` | Word 转回规范 Markdown |
| `sync-sizes <docx> <目录> [--dry-run] [--verbose]` | 把 Word 中调整过的图片宽度写回 Markdown |
| `lint <目录> [--verbose]` | 只检查 Markdown 写法 |
| `check <docx> --template <包名> [--crossref <编号记录>]` | 检查 DOCX、已有的配套 PDF 及可选的编号记录 |
| `convert-doc <doc>` | 用 Word 把 .doc 转成 .docx |
| `make-reference <模板包目录>` | 按 `profile.yaml` 生成 `reference.docx` |

`build` 的退出码：`0` 全部通过，`1` 有工具问题，`2` 只有内容问题（修 Markdown 即可），`3` 运行出错。

这四个命令默认只打印一行结论。按报告中的「内容问题」逐条修改。`build` 和 `from-docx` 将详细用时写入产物目录的 `耗时.json`。

### 文稿长什么样

```
论文/
├─ meta.yaml        题目、作者、模板包名
├─ 00-摘要.md       中英文摘要和关键词
├─ 01-绪论.md       每章一个文件
├─ 99-致谢.md
├─ refs.bib         参考文献（从知网、Zotero 导出）
└─ img/
```

```markdown
# 绪论

## 研究背景

如[@fig:capacity]所示，容量随循环次数衰减[@zhang2020; @li2021]。

![锂电池容量衰减曲线](img/capacity-fade.png){#fig:capacity}

$$
Q_t = Q_0 \exp(-k t)
$$ {#eq:decay}
```

完整规则见 [docs/markdown写作规范.md](docs/markdown写作规范.md)。生成后用 WPS 打开，按 [docs/人工验收清单.md](docs/人工验收清单.md) 看一遍。

## 模板包

| 包名 | 用途 |
|---|---|
| `华理毕业论文` | 本科生毕业论文，从摘要到致谢。封面、任务书和声明由学校提供。[说明与规范对照表](templates/华理毕业论文/README.md) |
| `华理开题报告` | 中文摘要、学生信息和五个固定章节。[说明与规范对照表](templates/华理开题报告/README.md) |
| `华理文献翻译` | 多篇分节、连续编页、自动著录出处。[说明与规范对照表](templates/华理文献翻译/README.md) |
| `华理学报` | 单栏投稿稿、双语题注、全文编号和文后英文信息。[说明与规范对照表](templates/华理学报/README.md) |

模板包里的 `profile.yaml` 把学校规范逐条写成数据，每个取值都注明出自规范哪一条。`reference.docx` 由它生成，不要手改。

各模板包的 `source/` 提供核对样式用的学校资料。新接入的原始材料请放入本地 `templates/样例/`。国标 GB/T 7714-2015 可查阅 [国家标准全文公开系统](https://openstd.samr.gov.cn/)。

### 接入新模板

1. 把新模板和格式要求放进工具项目的 `templates/样例/<中文包名>/`。
2. 对 Codex 说「用 `$md2word` 接入新模板」。工具项目内自动读取规范、生成模板包并运行样式和正反例测试。
3. 用生成的示例 Word 核对有代表性的页面。 [接入流程](docs/方案设计.md#5-模板包与-profileyaml)

## 工作原理

```
Markdown ─ pandoc + Lua 过滤器（编号、交叉引用）+ citeproc（参考文献）+ reference.docx ─▶
         ─ python-docx 后处理（分节页码、三线表、题注、公式编号、引文上标）─▶
         ─ Microsoft Word 后台更新目录和域，导出 PDF ─▶
         ─ 检查器对照 profile.yaml 逐段逐项核对，并用 PDF 核对实际页码 ─▶ 检查报告.md
```

设计细节见 [docs/方案设计.md](docs/方案设计.md)。`prompts/01~08` 是用 Codex 从零搭建本工具的分阶段提示词，可以用来复现或扩展。

## 许可

代码采用 MIT 许可。模板包的 GB/T 7714-2015 顺序编码 CSL 原样保存并保留 CC BY-SA 3.0 声明。学校格式规范的权利归华东理工大学所有。 [代码许可证](LICENSE) · [Zotero 样式库](https://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric)
