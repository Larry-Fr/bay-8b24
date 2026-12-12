# 输出契约与接口规范（FORMAT）

`/app/output/result.json` 必须包含 `case_id`、`case.json` 中 `output_contract`（或 `result_schema` / `expected_output` / `contract`）声明的全部顶层字段，以及运行状态、来源、不确定性与变更记录。

---

## 一、`slide_spec.json` 输入契约（模型唯一维护文件）

```jsonc
{
  "deck_title": "演示稿总标题",
  "audience": "组会 / 学术答辩 / 评审",
  "time_minutes": 12,
  "main_line": "问题→方法→关键证据→结果→限制与结论",
  "slides": [
    {
      "index": 1,
      "layout_index": 0,
      "role": "title",
      "title": "主标题",
      "subtitle": "副标题或作者单位",
      "claim": "本页一句话核心主张",
      "bullets": ["要点1（≤22字）", "要点2"],
      "figures": [
        {
          "path": "/app/work/extracted_media/fig1.png",
          "paper_ref": "Fig. 1",
          "caption": "Fig. 1 关键对比结果",
          "placement": "side",
          "kind": "experimental_result"
        }
      ],
      "notes": "80–150字演讲备注：点明过渡、图内焦点与可能的追问回应。",
      "evidence": {
        "source": "Section 3.2",
        "figure_refs": ["Fig. 1"],
        "table_refs": [],
        "page_numbers": [4],
        "verbatim_anchor": "逐字摘自源材料的定位句子"
      }
    }
  ],
  "uncertainty": [
    { "item": "对照组 p 值", "reason": "原文未报告", "impact": "正文已诚实标注未报告" }
  ]
}
```

---

## 二、`output_contract` 六种形态自动兼容规则

`audit_delivery.py` 自动从 `case.json` 解析 `output_contract` 并兼容以下 6 种写法：

```jsonc
["case_id", "status", "custom_flag"]
{ "fields": ["deck_title", "slides", "evidence_map"] }
{ "fields": [{"name": "deck"}, {"name": "slides"}] }
{ "fields": {"slides": "array", "rendering": "object"} }
{ "type": "object", "required": ["case_id"], "properties": {"slide_count": {}} }
{ "deck_title": "", "slide_count": 0 }
```

- 凡可从 `slide_spec.json`、`slides.pptx`、`build_meta.json` 派生的字段均机械填充（同义字段 `deck_title` / `slides` / `slide_count` / `pptx_path` / `pdf_preview` / `png_previews` 自动映射）；JSON Schema 只取 `required` 与 `properties` 下的键，不会把 `type` 等元信息写进结果；
- 确实无法派生的扩展字段统一置 `null` 并在 `_contract_note` 中说明，严禁模型为凑字段伪造值。

---

## 三、`result.json` 与状态机语义

- `status` 仅取三值：`success`（0 `[ERROR]` 且渲染可用且无未核实缺图）| `partial`（0 `[ERROR]`，但存在渲染不可用/缺图/字体回退/未报告项）| `failed`（存在致命 `[ERROR]` 或无法打开 `.pptx`）。
- 顶层固定包含：`case_id`、`status`、`status_detail`、`deck`、`deliverables`（`pptx`、`pdf_preview`、`png_previews`、`evidence_map`、`adaptation_report`）、`template`、`rendering`、`sources`、`uncertainty`、`change_records`、`limits`。

---

## 四、最小合法示例（⚠️ 虚构示意，非官方隐藏案例）

**最小输入（`/app/work/slide_spec.json` 节选）**：
```json
{
  "deck_title": "自适应催化反应动力学研究",
  "audience": "学术组会",
  "time_minutes": 10,
  "main_line": "问题→方法→关键证据→结论",
  "slides": [
    {
      "index": 1, "layout_index": 0, "role": "title",
      "title": "自适应催化反应动力学研究", "subtitle": "研究组汇报",
      "claim": "提出原位表征策略定位催化活性位点演化。",
      "bullets": [], "figures": [],
      "notes": "开场点题：说明传统表征难以捕捉瞬态活性位点，引出本文原位方法。",
      "evidence": { "source": "Abstract", "figure_refs": [], "table_refs": [], "page_numbers": [1], "verbatim_anchor": "We propose an in-situ strategy to track active sites." }
    },
    {
      "index": 2, "layout_index": 1, "role": "content",
      "title": "催化转化率对比结果",
      "claim": "方案 M 在 350 K 下转化率达 84.2%（基线 B 为 68.0%，提升 +16.2 个百分点）。",
      "bullets": ["350 K 转化率 84.2% vs 基线 68.0%", "连续运行 24 h 选择性保持 95.1%"],
      "figures": [{ "path": "/app/work/extracted_media/fig1.png", "paper_ref": "Fig. 1", "caption": "Fig. 1 350 K 转化率对比", "placement": "side", "kind": "experimental_result" }],
      "notes": "指 Fig. 1 右侧曲线说明 24 h 稳定性；若被问及 400 K 数据，说明原文未报告。",
      "evidence": { "source": "Section 3.1", "figure_refs": ["Fig. 1"], "table_refs": [], "page_numbers": [3], "verbatim_anchor": "Conversion reaches 84.2% at 350 K compared to 68.0% for baseline B." }
    }
  ],
  "uncertainty": []
}
```

**典型调用**：
```bash
python3 "$SKILL_DIR/scripts/adapt_deck.py" --spec /app/work/slide_spec.json --template /input/template.pptx --out-dir /app/output
python3 "$SKILL_DIR/scripts/audit_delivery.py" --spec /app/work/slide_spec.json --pptx /app/output/slides.pptx --build-meta /app/output/build_meta.json --env-profile /app/work/env_profile.json --case-json /input/case.json --out-dir /app/output
```

**示意输出（`/app/output/result.json` 节选，⚠️ 虚构示例）**：
```json
{
  "case_id": "demo-template-001",
  "status": "success",
  "status_detail": "已完成真模板适配、批量一致性检查与渲染导出（0 ERROR）。",
  "deck": { "title": "自适应催化反应动力学研究", "slide_count_actual": 2 },
  "deliverables": {
    "pptx": "slides.pptx", "pdf_preview": "preview/preview.pdf",
    "png_previews": ["preview/slide-01.png", "preview/slide-02.png"],
    "evidence_map": "evidence_map.json", "adaptation_report": "adaptation_report.json"
  }
}
```
