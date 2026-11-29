# AGENTS.md — md2word 项目

本项目是一个把规范 Markdown 生成为符合学校/单位格式要求的 Word 文档的工具。开工前先读 `docs/方案设计.md`，其中的决定已和用户确认，**不要擅自改架构**；确有必要时，先向用户说明理由。

## 环境

- Windows 11，已安装 Microsoft Word（用户日常使用 WPS 查看）。
- Python 依赖用 **uv** 管理：`uv add <包>`、`uv run ...`。不要用 pip 全局安装，也不要用 conda。
- pandoc 3.x，用 `winget install --id JohnMacFarlane.Pandoc` 安装，版本号记在 README。
- 项目路径含 `@` 和中文。所有路径用 `pathlib` 处理，调用子进程时用参数列表，不要拼接 shell 字符串。

## 规则

1. **profile.yaml 是唯一格式源头。** 代码中不硬编码字体、字号、间距、编号格式。
2. **reference.docx 由 `md2word make-reference` 生成**，不要手工编辑它。
3. **不要修改** `templates/样例/` 下的任何文件，也不要修改用户的 Markdown 内容（文稿目录里的 .md 文件）。唯一的例外是 `sync-sizes` 改写图片的 `width` 属性。
4. .doc 转 .docx 必须用 Word COM，不要用 LibreOffice。
5. 每完成一个阶段：运行 `uv run pytest`。从阶段 5 起，还要对 `tests/fixtures/demo-thesis` 运行 `md2word build`，检查报告中工具问题必须为 0。然后 git commit，提交信息写明阶段号。
6. 检查报告中的工具问题由你修代码，最多自动循环 3 轮；3 轮后仍未解决的，停下并向用户报告原因和你的判断。内容问题只报告，不改用户文字。
7. 遇到规范没写清、两份样例互相矛盾的地方，按"规范原文 > 模板文件"处理，并记录到模板包 README 的"决策记录"一节，不要停下来问，除非影响很大。
8. 用中文写注释、报告和提交信息。

## 写作规范

为本项目准备示例或测试文稿时，必须遵守 `docs/markdown写作规范.md`。
