# 模板、字体与导出准备

## 模板准备

- 使用真实 `.pptx` 模板，必须包含母版与版式；不要传纯背景图片或 PDF。
- 推荐版式命名：Title / Section / Title and Content / Two Content / Picture with Caption / Table / Blank。脚本按名称分桶，也接受中文“标题/正文/两栏/图片/表格”。
- 目标版式应至少含一个标题占位符和一个正文/对象占位符；完全没有占位符的模板会被判定失败，而不是用浮空文本框伪装继承。
- `mode=adapt` 时另放起始底稿 `.pptx`；文件名建议包含 `starting`/`source_deck`/`original`，避免与模板混淆。

## 字体

- `template` 命令从 `ppt/theme/theme*.xml` 读取 `majorFont/minorFont` 的 latin 与 ea 字体。
- 构建时 latin 与 ea 都显式写入 run；主题字体缺失时按 `doctor.json` 的字体清单选择替代，并记录在 `change_records.json`。
- 字号阶梯：封面 38/32、章节 32/28、页标题 28/24、正文 16/14、二级 14/13、图注 12/11、脚注 10/10。
- 所有文本框写入 `<a:noAutofit/>`；溢出通过精简/拆页/分栏解决，不通过压字号解决。

## 图表

- 优先从 PDF 真实页面按 `page + bbox` 裁切，默认 220 dpi；也可直接提供图片路径。
- 放置使用 contain 等比缩放，审计时图片畸变 >2% 判失败。
- 图注必须包含论文图号与来源；正文引用与图注图号不一致时，Agent 应改 `deck_plan.json`。
- 表格数据写入 `table.headers/rows`，由 python-pptx 生成原生可编辑表格，不用截图。

## 导出

优先级：

1. `soffice --headless --convert-to pdf`
2. Windows PowerPoint COM（PowerShell）
3. 无真实渲染器：不生成假 PDF，`result.json` 标记 `partial` 与 limitation

PNG 优先 `pdftoppm -r 110`；缺失时用 PyMuPDF 渲染。审计检查：页数一致、PDF 文本保留率 ≥0.85、PNG 数量一致、字体嵌入状态、空白页与几何问题。

## 本地自检

```bash
python3 scripts/check_submission.py .
```

该脚本检查：仅文本文件、≤50 文件、单文件 ≤500KB、总计 ≤2MB、无软链接、UTF-8、SKILL.md frontmatter、Python 语法、疑似凭证。
