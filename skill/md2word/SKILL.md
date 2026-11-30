---
name: md2word
description: 把规范 Markdown 文稿生成为符合学校/单位模板的 Word 文档；也用于 Word 转回 Markdown
---

# md2word

安装时把 `<md2word目录>` 替换为本仓库的实际路径。

工具项目在 `<md2word目录>`。动笔前先读 `<md2word目录>\docs\markdown写作规范.md`，在目标项目内按该规范维护 Markdown 文稿和素材。

从当前项目根目录运行以下 PowerShell 命令，按任务选择子命令。`uv --project` 使用工具项目的 Python 环境，相对文件路径从当前项目计算。

```powershell
$Md2WordProject = '<md2word目录>'
uv run --project $Md2WordProject md2word templates
uv run --project $Md2WordProject md2word new '.\论文' --template 华理毕业论文
uv run --project $Md2WordProject md2word build '.\论文'
uv run --project $Md2WordProject md2word from-docx '.\原稿.docx' --out '.\转写文稿'
uv run --project $Md2WordProject md2word sync-sizes '.\论文\build\论文题目.docx' '.\论文' --dry-run
```

- `new` 和 `from-docx` 接受新目录或空目录。转写后先看 `from-docx报告.md`，核对需人工确认的项目。用其他模板时在 `meta.yaml` 中填写实际包名。
- 同步图片宽度时换成实际的 DOCX 路径。预览确认后去掉 `--dry-run` 才会写回 Markdown。
- `build` 的结果在文稿目录下的 `build/`。退出码 `0` 表示通过，`1` 表示有工具问题，`2` 表示仅有内容问题，`3` 表示运行出错。
- 打开 `build/检查报告.md`。内容问题用已有资料直接修正文稿写法后重建。资料缺失时列明缺项。工具问题把位置、实际值和应为值记录给用户，由 md2word 项目维护。

## 模板包

| 包名 | 用途 |
| --- | --- |
| `华理毕业论文` | 本科生毕业论文，含中英文摘要、目录、正文、参考文献和致谢。 |
| `华理开题报告` | 中文摘要、学生信息和五个固定章节。 |
| `华理文献翻译` | 多篇独立分节、连续页码和自动著录出处。 |
| `华理学报` | 单栏投稿稿，含双语题注、全文编号及文后英文信息。 |

## 接入新模板

用户在任何项目说「用 `$md2word` 接入新模板」时，让用户先把规范原文和模板文件放进工具项目的 `templates/样例/<中文包名>/`。材料齐备后，在工具项目中按 `docs/方案设计.md` 第 5 节执行，参照 `prompts/03-模板包.md` 的样式验收标准。

1. 从只读原件提取规范和实际样式，`.doc` 用 `md2word convert-doc` 转换临时副本。把模板及转换件放入 `templates/<中文包名>/source/`。
2. 写有逐项来源和 `description` 的 `profile.yaml`，补齐 CSL。README 记录规范与字段对照、格式取舍和与学校模板的实测差异。
3. 用 `uv run --project $Md2WordProject md2word make-reference <模板包目录>` 生成 `reference.docx`。连续生成两次，验收一致性、配置格式和原模板差异。
4. 为新包写正常和故意缺项的示例，用 `build` 试排，并运行项目 pytest 和毕业论文基线比较。检查报告的工具问题为 0，故意缺项能报出对应内容问题。
5. 查看 Word 导出页面。材料齐备后全程自动完成，最后交付正常示例的 Word、检查报告和格式决策。
