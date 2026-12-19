# SUBMISSION

## 好任务：解决什么真实问题，为什么值得做

把论文或研究材料做成指定模板的学术汇报，难点不是“换配色”，而是同时满足四件事：**内容来自真实论文、页面真正继承模板母版与版式、图表不失真、导出件可被他人逐页复核**。常见失败是把原文整段塞进默认模板、用空白版式加浮空文本框冒充模板、靠 AutoFit 把正文压到不可读、图表被拉伸、只修前几页、导出 PDF 后字体或图片丢失。

本题的价值在于把这些返工点变成可执行、可复核、可独立重跑的确定性流程，让 Agent 把有限预算花在“读懂论文、写准主张、选对图、配好讲稿”上，而不是手工修 OOXML。

## 好作品：方案怎么用，关键流程、输入输出与适用条件

交付一个自包含 Skill：`SKILL.md` + 单一 CLI `scripts/ppt_adapt.py` + 规则/接口文档 + 合成最小示例。命令链为：

```text
doctor → inspect → source → template → plan → build → finalize → render → audit → verify
```

1. **doctor/inspect**：读取真实 `case.json`、`task.md` 与输入文件，识别 `case_id`、`output_contract`、页数/时长/受众、模板与起始底稿，记录工具与字体。
2. **source**：用 PyMuPDF/pdftotext 逐页提取文本、图题候选与嵌入图像 bbox；生成带页码锚点的 `source_text.txt` 与逐页预览。
3. **template**：解析真实 OOXML 母版、版式、占位符几何、主题色与主题字体，输出 `template_contract.json`；有起始底稿时清点文本、图片、表格和备注。
4. **plan**：从真实材料生成 `deck_plan.json` 脚手架；Agent 补全每页 `claim/bullets/notes/evidence/figures/table/layout/seconds`。`--validate-only` 检查版式键、证据、图源定位。
5. **build**：按模板真实版式建页并写入占位符，禁用 AutoFit，设置中英文字体与主题色，图件按容器等比 contain，表格用原生可编辑表格，写入原生讲稿备注，并添加统一页脚与真实 `slidenum` 域。缺占位符时降级并记入 `change_records.json`，不静默硬拼。
6. **finalize**：首次生成可打开 pptx 后立即写 `result.json`，状态诚实标为 `partial`，确保超时也有产物。
7. **render/audit/verify**：真实导出 PDF/PNG，检查页数三方一致、继承链、占位符使用率、AutoFit、文本越界、图字重叠、图片畸变、标题漂移、逐字证据、数字溯源、讲稿、字体嵌入与 PDF 文本保留率；`verify` 重新打开文件、重算来源哈希与模板母版/版式/主题部件哈希，并重新执行关键检查。

**输入**：`/input/case.json`、`/input/task.md`、PDF/图片、目标 `.pptx` 模板、可选起始底稿。**输出**：`/app/output/presentation.pptx`、PDF、PNG、`result.json`、`evidence_map.json`、`audit_report.json`、`independent_audit.json`。**适用**：论文/材料 → 指定模板的学术汇报，或起始底稿迁移到目标模板。**不适用**：论文正文写作、单表手工抽取、无模板即兴创作。

## 基于公开提交作品的改进

我们阅读了同题公开仓库中的多种实现，包括确定性五阶段流水线、prepare/pages/build/review 工作流、自动规划与布局守卫、主题 token 与定向回归测试等。保留其有效做法，并做了以下重写式改进：

- 把多脚本调用收敛为单一 CLI，减少 Agent 调用次数，适配 64 请求 / 900 秒预算。
- 新增独立复核 `verify`：重新计算来源哈希、模板部件哈希并重开最终 PPTX 检查，避免“构建时通过、交付后被改”的假闭环。
- 证据检查从“有字符串”升级为“逐字引文命中 + 页面可见数字可溯源”，并区分扫描件无文本层的警告。
- 导出检查量化 PDF 文本保留率、图片畸变、图字重叠、同版式标题漂移与占位符复用率。
- `output_contract` 支持映射、列表、schema 三种形态；无法推断的键进入 `missing_information` 并降级为 partial，绝不臆造。
- 首次构建即早存盘；所有降级、失败、缺字体、缺渲染器都写入 `change_records` 与 `result.json`。

本作品未复制上述仓库代码，也不包含任何正式测试答案、白板或分数。

## 好效果：有无对比，效果如何

**公平对照由平台提供，本作品不虚构基准分数。** 本地仅用合成夹具做工程自检：4 页合成 PDF、11 版式默认模板、5 页约束、含 9 个 `output_contract` 键（其中 1 个故意不可推断）。结果：

| 检查项 | 合成夹具结果 |
|-|-|
| 幻灯片页数 | 5（与约束一致） |
| 模板版式继承 | 5/5 通过 |
| 图片畸变 | 0% |
| PDF 文本保留率 | 1.000 |
| PDF/PNG 页数 | 5/5 |
| 审计 fail / warn | 0 / 11（warn 来自脚手架占位文字与未填数字，Agent 填写后应减少） |
| 独立复核 fail | 0 |
| 契约字段 | 8/9 自动填入，`custom_unknown` 明确进入 `missing_information` |
| 状态 | 因不可推断字段保持 `partial`，未谎称 complete |

这组数字只证明接口、构建、渲染与审计链路可运行，不代表平台正式案例结果。正式质量以 Harbor 对 3 个固定案例、加载/不加载 Skill 的对照评测为准。

**已知边界**：文本适配是几何估算，不能替代桌面 PowerPoint 的最终视觉判断；扫描 PDF 无文本层时证据引文记为目视转录警告；动画、SmartArt、复杂公式与第三方嵌入对象不在自动保证范围内；无真实渲染器时不生成假 PDF，状态保持 partial。

**提交包合规**：仅 UTF-8 文本文件，无二进制、无软链接、无凭证；可用 `scripts/check_submission.py .` 自检。
