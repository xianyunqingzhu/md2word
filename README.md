# md2word

把按规范写的 Markdown 一条命令生成符合学校或单位格式要求的 Word 文档，并自动检查格式。自带华东理工大学本科毕业论文模板包 `ecust-thesis`，可以作为 Codex skill（`$md2word`）在任何项目里调用。

实测：一篇 70 页的课程设计报告（7 个实验，50 张图、39 张表、68 个编号公式），从原 Word 稿转回 Markdown、整理、生成到检查，半小时完成，人工验收清单全部通过。

## 为什么不让 Codex 直接改 Word

让 Codex 对着 .docx 改排版，它要逐段读写 Word 的 XML。文档一长，问题就来了：改了这一处，那一处的样式被带乱；每次改的方式不一样，同类段落格式不统一；目录页码、图表编号要靠它手动对；改到后面上下文装不下，只能分段改，越改越乱。最后还得你自己一页一页对照规范检查。

md2word 把"写内容"和"排格式"拆开：

| | Codex 直接改 Word | md2word |
|---|---|---|
| Codex 处理的对象 | Word XML，体积大、难读 | 纯文本 Markdown，一章一个文件 |
| 格式从哪来 | 每次由模型临场决定 | 模板包的 `profile.yaml`，逐条对应学校规范 |
| 两次生成的排版是否一致 | 不一定 | 同一文稿、模板和运行环境下，版式与编号一致（依赖由 uv 锁定版本） |
| 图表公式编号、交叉引用 | 手动维护，增删一张图就要全文重排 | 按章自动编号，引用自动更新 |
| 目录页码 | 常常不对 | Microsoft Word 后台更新后保存 |
| 参考文献 | 手写 [1]，顺序容易错 | BibTeX + GB/T 7714-2015 自动生成 |
| 怎么知道排对了 | 人工逐页对照 | 自动检查报告：每段每项的实际值与应为值 |
| 改了什么 | 看不出 | Markdown 可以直接 `git diff` |
| 别人在 Word 里改过 | 只能继续在 Word 里改 | `from-docx` 转回 Markdown，改完重新生成 |

一句话：Codex 只负责写对 Markdown，格式由确定的程序生成，再由程序检查。

## 它能做什么

- 多级标题自动编号（1 / 1.1 / 1.1.1），编号和标题之间是半角空格。
- 三线表，表格不跨页断开。
- 图表题注按章编号（图2-1、表2.1），公式按章编号并右对齐（2-1），公式是 Word 原生公式，可以双击编辑。
- 交叉引用、参考文献（GB/T 7714-2015 顺序编码制）、右上角上标引文。
- 摘要和目录用罗马数字页码，正文从阿拉伯数字 1 开始，页眉是论文题目和页码。
- 目录由 Word 更新页码后保存，WPS 打开就是对的。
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
uv run md2word build tests/fixtures/demo-thesis   # 试排自带示例
```

下文用 `<md2word目录>` 指代克隆的位置，例如 `D:\tools\md2word`。

### 安装为 Codex skill（推荐）

把仓库里的 `skill/md2word/` 复制到 `%USERPROFILE%\.codex\skills\md2word\`，再把其中 `SKILL.md` 里的 `<md2word目录>` 替换成你的实际路径：

```powershell
$Md2WordSkillDirectory = Join-Path $env:USERPROFILE '.codex\skills\md2word'
New-Item -ItemType Directory -Path $Md2WordSkillDirectory -Force | Out-Null
Copy-Item -LiteralPath '.\skill\md2word\SKILL.md' -Destination (Join-Path $Md2WordSkillDirectory 'SKILL.md')
notepad (Join-Path $Md2WordSkillDirectory 'SKILL.md')
```

新开一个 Codex 会话，输入 `$md2word` 就能调用。

## 使用

### 在其他项目里让 Codex 写一篇论文

在那个项目里打开 Codex，对它说：

> 用 $md2word 和 ecust-thesis 模板在 `论文/` 新建文稿，按写作规范根据我提供的资料撰写。写完生成 Word，修复能处理的内容问题，然后告诉我成稿和检查报告的路径。

没有安装 skill 时，把 [prompts/复用到其他项目.md](prompts/复用到其他项目.md) 里的片段贴进那个项目的 `AGENTS.md`，效果一样。

### 已有 Word 稿要修改

> 用 md2word 把 `原稿.docx` 转到 `转写文稿/`，核对 from-docx 报告，按写作规范整理写法并保留原意，再按我的修改意见编辑，最后生成 Word。

### 手动运行命令

在任意目录运行，命令前缀为 `uv run --project '<md2word目录>' md2word`：

| 命令 | 作用 |
|---|---|
| `templates` | 列出可用模板包 |
| `new <目录> --template ecust-thesis` | 新建空白文稿骨架 |
| `build <目录>` | 生成 Word、PDF、页面截图和 `检查报告.md` 到 `<目录>/build/`。用 LibreOffice 时只导出 PDF |
| `from-docx <docx> --out <目录>` | Word 转回规范 Markdown |
| `sync-sizes <docx> <目录> [--dry-run]` | 把 Word 中调整过的图片宽度写回 Markdown |
| `lint <目录>` | 只检查 Markdown 写法 |
| `check <docx> --template <包名或模板目录> [--crossref <crossref.json>]` | 单独检查 DOCX，可用编号记录核对引用 |
| `make-reference <模板包目录>` | 按 `profile.yaml` 生成 `reference.docx` |
| `convert-doc <doc>` | 用 Word 在原文件旁生成同名 `.docx` |

`build` 的退出码：`0` 全部通过，`1` 有工具问题，`2` 只有内容问题（修 Markdown 即可），`3` 运行出错。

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
| `ecust-thesis` | 华东理工大学本科生毕业论文（摘要至致谢，不含学校统一印制的封面、任务书和声明）。[说明与规范对照表](templates/ecust-thesis/README.md) |

模板包里的 `profile.yaml` 把学校规范逐条写成数据，每个取值都注明出自规范哪一条。`reference.docx` 由它生成，不要手改。

学校原始文件（《华东理工大学本科生毕业论文格式规范》《论文格式模板》）没有放进仓库，可以从华东理工大学教务处主页的"下载中心"获取。GB/T 7714-2015 全文可在[国家标准全文公开系统](https://openstd.samr.gov.cn/)查阅。

### 接入新模板

1. 把新模板和格式要求放进 `templates/样例/<名称>/`（该目录不入库）。
2. 在本仓库打开 Codex，对它说：

   > 按 docs/方案设计.md 第 5 节"接入新模板的流程"，为 `templates/样例/<名称>/` 新建模板包 `<包名>`，参照 prompts/03-模板包.md 的要求和验收标准执行，profile.yaml 写好后先发给我确认。

3. 确认 profile.yaml 后，Codex 生成 reference.docx 并用示例文稿试排。

## 工作原理

```
Markdown ─ pandoc + Lua 过滤器（编号、交叉引用）+ citeproc（参考文献）+ reference.docx ─▶
         ─ python-docx 后处理（分节页码、三线表、题注、公式编号、引文上标）─▶
         ─ Microsoft Word 后台更新目录和域，导出 PDF ─▶
         ─ 检查器对照 profile.yaml 逐段逐项核对，并用 PDF 核对实际页码 ─▶ 检查报告.md
```

设计细节见 [docs/方案设计.md](docs/方案设计.md)。`prompts/01~08` 是用 Codex 从零搭建本工具的分阶段提示词，可以用来复现或扩展。

## 许可

代码采用 [MIT](LICENSE) 许可。`templates/ecust-thesis/gb-t-7714-2015-numeric.csl` 来自 [Zotero 样式库](https://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric)，原样保存，采用 CC BY-SA 3.0 许可，保留其原始声明。模板包依据华东理工大学公开发布的格式规范整理，规范本身的权利归学校所有。
