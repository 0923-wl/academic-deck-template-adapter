---
name: academic-deck-template-adapter
description: Use when a paper or study material must be turned into an editable academic presentation that truly inherits a supplied PowerPoint template, with page-level evidence mapping, speaker notes, faithful PDF/PNG rendering, and auditable result.json.
---

# 学术 PPT 模板与格式适配（academic-deck-template-adapter）

把「论文/研究材料 + 指定模板（可选起始底稿）」稳定转化为**可编辑、真实继承母版、证据可追溯、导出可复核**的学术汇报。核心原则：**确定性脚本做重活，Agent 只做内容判断**。

## 0. 红线

1. 一切事实以 `/input/case.json`、`/input/task.md` 和实际文件为准；不得根据文件名、领域标签或记忆补造数据。
2. 正文必须写入模板的真实 Layout/Placeholder；禁止全部用空白版式 + 浮空文本框硬拼。
3. 正文 <14pt、脚注 <10pt 即失败；溢出只能精简、拆页或分栏，不得压到不可读。
4. 图件必须等比 contain 放置；图注中的图号必须与正文引用一致。
5. 每页内容页必须有 `evidence`（来源文件、页码、逐字引文或图/表定位）；覆盖不到的内容写入 `uncertainty`。
6. 首次生成可打开的 pptx 后**立即**运行 `finalize` 落盘 `result.json`，再迭代；不得空手超时。
7. 不得编造平台分数、软件状态或科学数值；失败、缺失、降级必须写入 `change_records` 和 `result.json`。

## 1. 输入 / 输出

- 输入目录：`/input`，至少含 `case.json`、`task.md`；另有 PDF/图片/模板 `.pptx`/可选起始底稿。
- 工作目录：`/app/work`，中间态：`workspace_report.json`、`source_index.json`、`source_text.txt`、`template_contract.json`、`deck_plan.json`、`audit_report.json`、`change_records.json`。
- 输出目录：`/app/output`，最终件：`presentation.pptx`、`presentation.pdf`、`previews/page-*.png`、`result.json`、`evidence_map.json`、`audit_report.json`。
- 脚本目录记为 `$SKILL/scripts`；容器内 `$SKILL=/skills/weekly-skill`。

依赖：`python>=3.9`、`python-pptx`、`Pillow`；PDF 解析优先 `PyMuPDF`，退路 `pdftotext`；渲染优先 `soffice`，退路 Windows PowerPoint COM；`pdftoppm`、`pdffonts`、`fc-list` 为可选增强。缺失项会被记录为限制，不应假称已验证。

```bash
python3 -m pip install python-pptx pillow pymupdf
```

## 2. 七阶段闭环

### 阶段 0：体检

```bash
python3 $SKILL/scripts/ppt_adapt.py doctor --input /input --work /app/work --output /app/output
python3 $SKILL/scripts/ppt_adapt.py inspect --input /input --work /app/work --output /app/output
```

读 `workspace_report.json`：确认 `case_id`、页数/时长/受众/语言、`output_contract`、真实输入文件、可用工具与字体。**不得假设标签等于内容。**

### 阶段 1：源文件解析

```bash
python3 $SKILL/scripts/ppt_adapt.py source --input /input --work /app/work --output /app/output
```

产出 `source_index.json`（逐页文本字符数、章节/图题候选、嵌入图像页码与 bbox）与 `source_text.txt`（带 `=== PAGE n ===` 锚点）。Agent 应通读 `source_text.txt`，必要时查看生成的 `source_pages/*.png`，确认图题、坐标轴、单位和限制条件。

### 阶段 2：模板剖析

```bash
python3 $SKILL/scripts/ppt_adapt.py template --input /input --work /app/work --output /app/output
```

产出 `template_contract.json`：母版/Layout 键（如 `m0l1`）、占位符类型/idx/几何、主题色与字体、起始底稿页结构。Agent 据此选择版式，不允许凭名字猜测。

### 阶段 3：规划（Agent 填写内容）

```bash
python3 $SKILL/scripts/ppt_adapt.py plan --input /input --work /app/work --output /app/output
```

脚本生成或刷新 `work/deck_plan.json` 脚手架。Agent 必须逐页补全：

- `title`：短标题；`claim`：一句可独立成立的主张（不是原文段落）。
- `bullets`：2–5 条，每条 ≤ 40 汉字或 25 英文词；有图表时减到 2–4 条。
- `notes`：讲稿 + 过渡句；结论/限制必须讲清。
- `evidence`：`{source, page, quote, figure_or_table}`，`quote` 必须能在该页逐字命中（忽略空白差异）；数值必须来自原文。
- `figures`：优先 `{source, page, bbox}`（从 PDF 真实裁切），也可 `{path}`；`caption` 写图号与来源。
- `table`：`{headers, rows, caption}` 用原生可编辑表格承载。
- `layout`：可留空自动选择，或填模板契约中的 `mXlY`。
- `seconds`：与总时长约束一致。

页类型序列建议：封面 → 背景/问题 → 方法 → 结果（含图表）→ 讨论/限制 → 结论。页数以 `case.json`/`task.md` 的硬约束为准。

编辑后自检：

```bash
python3 $SKILL/scripts/ppt_adapt.py plan --input /input --work /app/work --output /app/output --validate-only
```

### 阶段 4：构建与早存盘

```bash
python3 $SKILL/scripts/ppt_adapt.py build --input /input --work /app/work --output /app/output
python3 $SKILL/scripts/ppt_adapt.py finalize --input /input --work /app/work --output /app/output
```

构建器：以模板包为基座建稿；按 `layout` 建页并填占位符；禁用 AutoFit；按字体阶梯设置中英文字体与主题色；图件按容器等比 contain；表格用原生 table；写入原生 notes；必要时添加统一页脚与真实 `slidenum` 域。`mode=adapt` 时从起始底稿迁移文本/图片/表格/备注。缺占位符时降级到最近可用版式并记入 `change_records`，**不得静默丢弃内容**。

`finalize` 在导出前写出首版 `result.json`（`status=partial`，列明尚未完成的渲染检查），确保超时也有诚实产物。

### 阶段 5：渲染与体检

```bash
python3 $SKILL/scripts/ppt_adapt.py render --input /input --work /app/work --output /app/output
python3 $SKILL/scripts/ppt_adapt.py audit --input /input --work /app/work --output /app/output
```

`render` 用 LibreOffice/PowerPoint 导出 PDF 与逐页 PNG；`audit` 检查：

- 页数三方一致（pptx/pdf/png）与无空白页；
- `slide → layout → master → theme` 继承链、占位符使用率、无 AutoFit；
- 文本越界/重叠、图字重叠、图片畸变、标题/页脚/页码跨页漂移；
- 证据逐字锚点、数字溯源、notes、时长；
- PDF 文本保留率、嵌入字体、导出告警。

报告写入 `audit_report.json`，并更新 `result.json`。只修 `fail/warn` 指向的页，最多 2 轮；修改 `deck_plan.json` 后重跑阶段 4–5。不得通过降低字号到下限以下消除溢出。

### 阶段 6：独立复核

```bash
python3 $SKILL/scripts/ppt_adapt.py verify --input /input --work /app/work --output /app/output
```

从输入重新计算来源哈希、证据引文与模板部件哈希，重新打开最终 pptx 复核版式关系、几何、notes 与导出件，写 `independent_audit.json`。只有 `verify` 无关键失败，`result.json` 才更新为 `status=complete`。

## 3. 决策树

| 情形 | 处理 |
|-|-|
| 有起始底稿且任务要求改编/统一模板 | `mode=adapt`，保留起始页数与可编辑对象，迁移到目标模板 |
| 只有论文/材料与模板 | `mode=build`，按约束重建封面到结论 |
| 模板缺理想版式 | 选同类可用版式并记录降级；仍缺正文占位符则报错，不静默硬拼 |
| 多图并排 | 优先 two-content/picture 版式；否则在正文区做 2 列网格，全部 contain |
| PDF 内嵌图不可用 | 按 `page+bbox` 从真实页面渲染裁切；无 bbox 则留占位并写 uncertainty |
| 无导出器 | 产出 pptx + 诚实 partial，明确 `export_fidelity` 未验证 |

## 4. 字号阶梯与排版

| 角色 | 默认 | 下限 |
|-|-|-|
| 封面标题 | 38pt | 32pt |
| 章节标题 | 32pt | 28pt |
| 页标题 | 28pt | 24pt |
| 正文 | 16pt | 14pt |
| 二级正文 | 14pt | 13pt |
| 图注 | 12pt | 11pt |
| 脚注/来源 | 10pt | 10pt |

行距 1.22；正文区左右内边距 0.10in；同版式内标题/页脚/页码位置漂移 ≤ 2px@110dpi。主题色不足时用高对比度中性色，正文对比度 ≥ 4.5:1。

## 5. 异常处理表

| 异常 | 识别 | 处置 |
|-|-|-|
| 缺版式 | 契约中无匹配 Layout | 降级到最近非空白版式，记 `layout_fallback` |
| 缺占位符 | 目标页无 title/body/pic | 换版式；仍缺则构建失败并说明，不加浮空文本框冒充继承 |
| 文本溢出 | `audit_report.geometry.text_overflow` | 精简/拆页/分栏；字号不得低于下限 |
| 缺字体 | `fc-list` 未命中主题字体 | 选择可用替代，latin+ea 均显式设置，记录映射 |
| 图表源失效 | 路径不存在或 bbox 越界 | 记 `figure_missing`；不得用无关图片替代 |
| 导出失败 | 渲染器缺失或退出非 0 | 保留 pptx，部分结果 + limitations，不谎称通过 |
| 证据锚点未命中 | 引文逐字核验失败 | 修正引文/页码；扫描件改为目视转录并标 uncertainty |
| 起始底稿脏格式 | 空页/乱序/残留旧版式 | 只迁移有内容页，记 `adapt_skipped_empty` |

## 6. 完成标准

- `presentation.pptx` 可打开、可编辑、页序覆盖封面→结论；六要素齐全。
- `audit_report.json` 无关键 fail；`independent_audit.json` 无关键 fail。
- `result.json` 含 `case_id`、全部 `output_contract` 字段、`status`、`slides`、`evidence_map`、`sources`、`uncertainty`、`change_records`、`artifacts`、`metrics`。
- PDF 页数 == pptx 页数 == PNG 数；无空白页、无图片丢失、无未声明占位符。
- 他人可用 `deck_plan.json + template_contract.json + source_index.json + change_records.json` 独立复跑并逐页核对。

## 7. 最小调用示例（合成示意，不是正式案例答案）

见 `examples/minimal_example.md`。示意输入为一份 4 页合成 PDF、一份含 Title/Two Content/Title and Content 版式的模板、一个 `case.json`；示意输出为 5 页 pptx/PDF/PNG 与 `result.json`。示例文件仅说明接口，不含任何正式测试答案。
