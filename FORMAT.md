# 输出契约与证据映射规范（FORMAT）

`/app/output/result.json` 必须包含 `case_id`、核心交付字段以及 `/input/case.json` 中 `output_contract`（或 `result_schema` / `expected_output` / `contract`）声明的全部顶层字段。

---

## 一、`output_contract` 六种形态自动兼容

`template_tool.py` 自动识别以下 6 种契约写法并校验全部顶层键存在：
1. 列表形态：`["case_id", "status", "deck_title"]`
2. `fields` 字符串列表：`{"fields": ["deck_title", "slides", "evidence_map"]}`
3. `fields` 对象列表：`{"fields": [{"name": "deck"}, {"name": "slides"}]}`
4. `fields` 类型字典：`{"fields": {"slides": "array", "rendering": "object"}}`
5. JSON Schema：`{"type": "object", "required": ["case_id"], "properties": {"slide_count": {"type": "integer"}}}`
6. 平面模板字典：`{"deck_title": "", "slide_count": 0}`

> 若某个声明字段在当前输入下确实无法获取，填写 `null` 并在 `uncertainty` 说明原因，严禁伪造数据。

---

## 二、`result.json` 核心结构与状态语义

- **`status` 枚举**：
  - `success`：可编辑 `slides.pptx` 有效、继承目标模板母版、图表无畸变，且完成真实 `PDF/PNG` 渲染（三方页数一致且磁盘文件存在）；
  - `partial`：已交付可编辑 `slides.pptx`，但存在无渲染环境、扫描件受限、缺图或未报告指标等局限（必须如实写入 `uncertainty` 与 `limits`）；
  - `failed`：无法生成有效 `.pptx` 或存在未解决的致命错误。
- **`evidence_map` 四要素**：每页对应源材料的主体/对照组、原始数值与单位、适用条件/限定词、原文精确位置（章节/页码/图或表编号/逐字锚点）。

---

## 三、最小调用示例与示意输出（⚠️ 虚构示例，非官方隐藏案例）

**调用命令**：
```bash
# 1. 零依赖探底
python3 "$SKILL_DIR/scripts/template_tool.py" inspect --input /input --work /app/work
# 2. 按需复用 pdf-skill 命令提取论文原图（纯 PDF 场景）
pdfimages -png /input/paper.pdf /app/work/fig
# 3. 直接用 python-pptx 以目标模板为底本生成 /app/output/slides.pptx 并写出 /app/output/result.json
# 4. 确定性渲染与模板适配分级审计
python3 "$SKILL_DIR/scripts/template_tool.py" audit --input /input --output /app/output --work /app/work
```

**示意输出（`/app/output/result.json` 节选，⚠️ 虚构示例）**：
```json
{
  "case_id": "demo-template-001",
  "status": "success",
  "deck": {
    "title": "自适应催化反应动力学研究",
    "audience": "学术组会",
    "time_minutes": 10,
    "slide_count": 6,
    "pptx_path": "/app/output/slides.pptx"
  },
  "template": {
    "source_template": "target_template.pptx",
    "master_inherited": true,
    "layouts_used": ["Title Slide", "Title and Content"],
    "font_notes": "保留主题结构，东亚字体绑定 Noto Sans CJK SC，西文绑定 DejaVu Sans"
  },
  "evidence_map": [
    {
      "slide": 2,
      "claim": "方案 M 在 350 K 下转化率达 84.2%（基线 B 为 68.0%，提升 +16.2 个百分点）。",
      "source_loc": "Section 3.1, p.3, Fig. 1",
      "verbatim_anchor": "Conversion reaches 84.2% at 350 K compared to 68.0% for baseline B."
    }
  ],
  "rendering": {
    "renderer": "libreoffice + pdftoppm",
    "pdf_path": "/app/output/preview/preview.pdf",
    "png_paths": ["/app/output/preview/slide-01.png", "/app/output/preview/slide-02.png"],
    "page_counts": {"pptx": 6, "pdf": 6, "png": 6}
  },
  "change_records": [
    {"slide": 2, "change": "迁入目标模板 Title and Content 版式，右半区等比插入 Fig. 1", "reason": "消除旧 4:3 模板与字号不一致"}
  ],
  "sources": ["paper.pdf", "target_template.pptx"],
  "uncertainty": [
    {"item": "400 K 转化率", "reason": "原文未报告", "impact": "页面明确标注未报告"}
  ],
  "limits": []
}
```
