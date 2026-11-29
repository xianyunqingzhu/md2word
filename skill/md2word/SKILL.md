---
name: md2word
description: 把规范 Markdown 文稿生成为符合学校/单位模板的 Word 文档；也用于 Word 转回 Markdown
---

# md2word

安装时把 <md2word目录> 替换为本仓库的实际路径。

工具项目在 `<md2word目录>`。动笔前先读 `<md2word目录>\docs\markdown写作规范.md`，在目标项目内按该规范维护 Markdown 文稿和素材。

从当前项目根目录运行以下 PowerShell 命令，按任务选择子命令。`uv --project` 使用工具项目的 Python 环境，相对文件路径从当前项目计算。

```powershell
$Md2WordProject = '<md2word目录>'
uv run --project $Md2WordProject md2word templates
uv run --project $Md2WordProject md2word new '.\论文' --template ecust-thesis
uv run --project $Md2WordProject md2word build '.\论文'
uv run --project $Md2WordProject md2word from-docx '.\原稿.docx' --out '.\转写文稿'
uv run --project $Md2WordProject md2word sync-sizes '.\论文\build\论文题目.docx' '.\论文' --dry-run
```

- `new` 和 `from-docx` 接受新目录或空目录。转写后先看 `from-docx报告.md`，核对需人工确认的项目。用其他模板时在 `meta.yaml` 中填写实际包名。
- 同步图片宽度时换成实际的 DOCX 路径。预览确认后去掉 `--dry-run` 才会写回 Markdown。
- `build` 的结果在文稿目录下的 `build/`。退出码 `0` 表示通过，`1` 表示有工具问题，`2` 表示仅有内容问题，`3` 表示运行出错。
- 打开 `build/检查报告.md`。内容问题用已有资料直接修正文稿写法后重建。资料缺失时列明缺项。工具问题把位置、实际值和应为值记录给用户，由 md2word 项目维护。
