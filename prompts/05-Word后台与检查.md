阶段 5：Word 后台更新域、导出 PDF，以及格式检查

## A. word_com.py

1. 用 Word COM 打开 `_stage2.docx`（`Visible=False`，`DisplayAlerts=0`）。先 `Fields.Update()`，再对每个目录执行 `TablesOfContents(i).Update()`，然后再执行一次 `Fields.Update()`（目录页数变化会影响后面的页码）。最后另存为 `build/<meta.title>.docx`，并导出 PDF（`ExportAsFixedFormat`，`ExportFormat=17`）。
2. 更新后，把 TOC 域和 PAGE 域从 dirty 状态改回正常，否则 WPS 打开时会提示更新。目录要保存为已更新的结果。
3. Word 进程用 try/finally 退出。超时 120 秒后强制结束本次启动的进程（记录 PID，不要误杀用户自己开着的 Word）。
4. 没有 Word 时退回 LibreOffice（`soffice --headless --convert-to pdf`），只导出 PDF，在报告中注明"目录页码未经 Word 更新，未验证"。
5. 用 PyMuPDF（`uv add pymupdf`）把 PDF 渲染成 `build/pages/page-001.png` 等，分辨率 110dpi。

## B. 格式检查 check/

`md2word check <docx> --template <模板包> [--crossref build/crossref.json]`，`build` 结束时自动调用。

1. **实际格式解析**：对每个段落和 run，按照 docDefaults → 段落样式（沿 basedOn 链）→ 字符样式 → 直接格式的顺序，解析出实际的中文字体、西文字体、字号、加粗、对齐、首行缩进、左缩进、段前、段后、行距、段前分页、与下段同页。单独写成一个模块，并写单元测试。
2. **角色识别**：根据段落样式名，以及 crossref.json 中的位置信息，判断每个段落的角色（正文、标题、图题……）。认不出角色的非空段落报"未知段落"。
3. **逐项比对**：每个角色对照 profile 中的每个属性。字号允许 ±0.1 磅误差，间距允许 ±0.5 磅。
4. **结构检查**：节数和顺序；每节的页码格式、起始值、页眉页脚内容；页面边距；一级标题、参考文献、致谢都在新页开始；目录存在且包含 1–3 级；三线表边框和 cantSplit；公式编号右对齐；引文为上标。
5. **编号检查**：图、表、公式编号按章连续、没有重复；交叉引用的编号与目标一致；参考文献编号顺序与正文首次引用顺序一致。
6. **PDF 检查**：用 PyMuPDF 读取 PDF，检查目录中每个标题的页码与该标题在 PDF 中实际所在的页码是否一致；每张表的首尾是否在同一页；有没有空白页。
7. **内容问题**（来自 lint 和 crossref.json errors）：未定义的引用、缺失的 bib key、没有标签的图表、摘要字数超过 500、关键词不是 3–5 个、图片 dpi 低于 150。
8. 按 docs/方案设计.md 第 6 节输出 `build/检查报告.md`。退出码按第 4 节规定。

## C. 自修循环

对 demo-thesis 运行完整 build。如果检查报告有工具问题，修代码后重跑，最多 3 轮。同时**亲自看** pages/ 下的截图，至少看：摘要页、目录页、每章第一页、带公式的页、长表格所在页、参考文献页。看到问题就算作工具问题，即使检查器没有报出来，这时也要补上相应的检查项。

## 验收标准

- demo-thesis：检查报告中工具问题为 0，退出码为 0。PDF 目录页码与实际页码一致。截图中没有明显问题。
- demo-thesis-bad：退出码为 2，报告准确列出 5 类内容问题，没有误报工具问题。
- 故意破坏测试：写一个 pytest，把生成的 docx 中某个正文段落的字号改成 11 磅、某个表格加上竖线，检查器必须报出这两处，并给出正确的位置和实际值。
- 运行结束后没有残留的 WINWORD.EXE。
- 汇报中附上 3 张截图的路径（目录页、带公式的页、长表格页）。git 提交"阶段5：Word 后台与检查"。
