# JSON 接口说明

## deck_plan.json

`plan` 命令生成脚手架；Agent 必须编辑本文件后再 `build`。字段名允许 `evidence` 或 `evidence_refs`，`notes` 或 `speaker_notes`。

```json
{
  "case_id": "string|null",
  "mode": "build|adapt",
  "slide_count": 8,
  "duration_seconds": 480,
  "audience": "lab meeting",
  "language": "zh-CN",
  "footer": "optional exact footer text",
  "uncertainty": [],
  "change_records": [],
  "pages": [
    {
      "index": 1,
      "kind": "cover|section|background|method|results|figure|table|discussion|conclusion",
      "title": "封面标题",
      "claim": "一页一句的核心主张",
      "bullets": ["要点 1", "要点 2"],
      "notes": "讲稿与过渡；结论/限制必须说出",
      "evidence": [
        {
          "source": "paper.pdf",
          "page": 2,
          "quote": "原文逐字引文，忽略空白差异必须命中",
          "figure_or_table": "Fig. 2 / Table 1 / blank"
        }
      ],
      "figures": [
        {
          "source": "paper.pdf",
          "page": 4,
          "bbox": [80, 220, 510, 520],
          "caption": "Fig. 3. 原文图题；来源：paper.pdf p.4",
          "path": "optional-direct-image-path.png"
        }
      ],
      "table": {"headers": ["a", "b"], "rows": [["1", "2"]], "caption": "Table 1. ..."},
      "layout": "m0l1",
      "seconds": 60,
      "uncertainty": ""
    }
  ]
}
```

约束：

- `bbox` 可为 PDF 点坐标，或 0–1 归一化坐标；脚本自动识别并按真实页面裁切。
- `layout` 必须来自 `template_contract.json` 的 `layouts[].key`；留空时自动选择。
- 有 `table` 时优先用原生表格；`figures` 与 `table` 同时存在时以表格为主。
- `quote` 必须来自该页真实文本；无文本层时改为 `uncertainty`，不要编造引文。
- 封面/章节页可无 `evidence`，其余内容页必须有。

## template_contract.json

由 `template` 命令生成，包含：

- `slide_width_in` / `slide_height_in`
- `masters[]`、`layouts[]`（`key`、`name`、`bucket`、占位符 `idx/type/name/left/top/width/height`）
- `theme_colors`、`theme_fonts`
- `starting_deck`（若存在）：每页文本、图片数、表格数、备注
- `content_region`

## result.json

由 `finalize` 生成，并在 `audit` / `verify` 后更新。固定字段：

- `case_id`、`status`（`complete|partial|failed`）、`generated_at`、`mode`
- `output_contract_fields`：从 `case.json` 识别出的契约键
- `slides`：每页标题、claim、bullets、notes、layout、evidence、figures、table、seconds
- `sources`：输入相对路径、大小、SHA-256
- `evidence_map`、`uncertainty`、`change_records`、`artifacts`
- `metrics`：slide_count、placeholder_reuse_rate、pdf_text_retention、max_image_distortion_pct 等
- `audit`、`missing_information`

`case.json` 的 `output_contract` 中每个键都会镜像到根：能推断的填真实产物相对路径或值；不能推断的填 `null` 并写入 `missing_information`，同时把状态降级为 `partial`。

## audit_report.json / independent_audit.json

每条检查包含 `id`、`severity`、`passed`、`detail`，可含 `slide`。`total_fail` / `total_warn` 用于完成判定。`verify` 的输出还会检查输入文件版本与模板母版/版式/主题部件哈希。
