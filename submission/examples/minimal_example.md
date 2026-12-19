# 最小调用示例（合成示意，不是正式案例答案）

以下示例只说明接口。输入为一篇 4 页合成 PDF、一份带标题/正文/两栏版式的模板，以及一个 5 页约束。任何输出文字都是占位示意，不代表正式案例材料或答案。

## 输入

```text
demo_in/
  case.json
  task.md
  paper.pdf
  template.pptx
```

`case.json` 示意：

```json
{
  "case_id": "demo-synthetic",
  "slide_count": 5,
  "time_minutes": 5,
  "output_contract": {
    "case_id": "case_id",
    "presentation": "presentation.pptx",
    "pdf": "pdf",
    "previews": "previews",
    "result": "result.json",
    "status": "status"
  }
}
```

## 命令

```bash
S=/skills/weekly-skill/scripts/ppt_adapt.py
I=demo_in
W=demo_work
O=demo_out

python3 "$S" doctor   --input "$I" --work "$W" --output "$O"
python3 "$S" inspect  --input "$I" --work "$W" --output "$O"
python3 "$S" source   --input "$I" --work "$W" --output "$O"
python3 "$S" template --input "$I" --work "$W" --output "$O"
python3 "$S" plan     --input "$I" --work "$W" --output "$O"
# 编辑 demo_work/deck_plan.json：补 claim/bullets/notes/evidence/figures
python3 "$S" plan     --input "$I" --work "$W" --output "$O" --validate-only
python3 "$S" build    --input "$I" --work "$W" --output "$O"
python3 "$S" finalize --input "$I" --work "$W" --output "$O"
python3 "$S" render   --input "$I" --work "$W" --output "$O"
python3 "$S" audit    --input "$I" --work "$W" --output "$O"
python3 "$S" verify   --input "$I" --work "$W" --output "$O"
```

## 单页编辑示意

```json
{
  "index": 3,
  "kind": "results",
  "title": "模板继承在合成样本上完全保留",
  "claim": "5 页均指向模板真实版式，未使用空白版式硬拼。",
  "bullets": ["占位符复用率 0.64", "图片畸变 0%"],
  "notes": "先说明继承链，再解释图片按容器等比放入。",
  "evidence": [
    {
      "source": "paper.pdf",
      "page": 4,
      "quote": "The result is 100% layout inheritance and zero image distortion in this synthetic fixture.",
      "figure_or_table": ""
    }
  ],
  "figures": [],
  "table": null,
  "layout": "m0l1",
  "seconds": 60,
  "uncertainty": ""
}
```

## 示意输出

```text
demo_out/
  presentation.pptx
  presentation.pdf
  previews/page-01.png ...
  result.json
  evidence_map.json
  audit_report.json
  independent_audit.json
```

`result.json` 的 `status` 只有在渲染审计与独立复核均无关键失败、且所有可推断契约字段都填好时才为 `complete`；否则为 `partial`，并在 `uncertainty` / `missing_information` 中说明原因。
