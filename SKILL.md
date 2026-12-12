---
name: academic-ppt-template-adapter
description: >-
  Adapt an existing academic slide deck or research paper into an editable,
  template-faithful academic presentation (.pptx) with genuine master/layout/
  placeholder inheritance, aspect-ratio-safe figures, batch consistency, page-level
  evidence mapping, speaker notes, and rendered PDF/PNG verification. Trigger on
  "学术PPT模板适配", "迁到新模板", "套模板", "版式约束", "批量一致性",
  "academic slide template adaptation", or when /input/case.json with template.pptx
  or starting_deck.pptx is present.
---

# academic-ppt-template-adapter — 学术 PPT 模板与格式适配

把现有演示稿或科研论文**真实套入指定学术模板**，产出结构清晰、版式一致、图表不畸变、证据可逐页溯源的可编辑 `.pptx` 与导出渲染件（中间产物放 `/app/work`，最终交付放 `/app/output`）。
优先级：**实际 `/input/case.json` 与原件材料 > 本 Skill > 任何假设**；`case.json` 声明的 `output_contract` 顶层字段必须全部出现在 `result.json`。

## 核心铁律与预算定额

- **预算红线**：`64` 次请求 / `900` 秒。`240s` 前完成环境透视与 `slide_spec.json`；`540s` 前完成首次适配与渲染；`780s` 冻结内容留足校验交付（自动修复上限 **1~2 轮**）。
- **单一来源**：模型只维护紧凑的 `/app/work/slide_spec.json`；`slides.pptx`、`result.json`、`evidence_map.json`、`adaptation_report.json` 全部由脚本机械生成，严禁手写 `result.json` 或伪造指标。
- **细节按需读取**：执行 Step 2 前读取 `FORMAT.md` 与 `references/adaptation-rules.md`。

---

## Step 1 — 透视模板、旧稿、字体与源材料

```bash
SKILL_DIR="$(dirname "$(readlink -f /skills/weekly-skill/SKILL.md 2>/dev/null || echo /skills/weekly-skill/SKILL.md)")"
python3 "$SKILL_DIR/scripts/inspect_env.py" --case-json /input/case.json --out-dir /app/work
```

1. **交付要求**：一次性输出 `/app/work/env_profile.json`（目标模板全部母版/版式/占位符坐标、主题字体色、`fc-match` 系统字体回退表、旧稿全册文本与导出图 `/app/work/extracted_media/`、论文 `Fig.`/`Table` 清单）及 `/app/work/paper_text.txt`。
2. **事实边界**：PDF 提取遵循“双栏不加 `-layout`”防拼行错位并保留外部真实页数；无 `template.pptx` 时如实记录，严禁假设版式名或占位符存在。
3. **异常处理**：`ocr_recommended=true`（扫描件或近空白页）时调用环境 OCR 或标 `partial`；缺路径时按 `case.json` 动态递归探测，仍缺失则如实记入 `uncertainty`。

## Step 2 — 设计 `slide_spec.json`（主线重组 + 版式与证据映射）

1. **交付要求**：读取 `FORMAT.md` 与 `references/adaptation-rules.md`。按“问题→方法→关键证据→结果→限制与结论”组织全册（或全量迁移旧稿每一页，**严禁只改封面与前三页**）。每页指定真实 `layout_index`、1 句核心 `claim`、精简要点（不超版心）、80–150 字讲稿 `notes`、图件 `placement` 与 `evidence`（`verbatim_anchor` + `figure_refs`/`table_refs`/`page_numbers`）。
2. **事实边界**：严禁整段粘贴论文；严禁把字号压到 `<14pt` 硬塞溢出；严禁引用源材料不存在的图号或把示意图当实验数据；原文未报告的数值或对照组指标一律标 `未报告`，禁止脑补。
3. **异常处理**：目标模板缺所需版式/占位符时，按 `references/adaptation-rules.md` 选最相近版式；受 `max_slides` 限制省略的次要内容写入 `uncertainty`。

## Step 3 — 真模板套用、等比插图与渲染导出

```bash
python3 "$SKILL_DIR/scripts/adapt_deck.py" \
  --spec /app/work/slide_spec.json --template <env_profile 探测路径或省略> \
  --max-slides <case.json 上限或省略> --out-dir /app/output
```

1. **交付要求**：以目标 `template.pptx` 为底本清样板页后逐页填入真实占位符，保留母版主题与页脚；图片按容器**锁定纵横比等比缩放**并避让正文；统一中英文字体（`a:latin` + `a:ea`）与全册页码/标题位一致；自动经 `soffice` + `pdftoppm` 导出 `preview/preview.pdf` 与 `preview/slide-*.png`。
2. **事实边界**：不得新建空白演示覆盖原模板母版；不得拉伸图片或覆盖模板已有页脚；缺图片文件时不造假图，保留记录。
3. **异常处理**：无 `soffice` 时仍交付可编辑 `slides.pptx` 并在 `build_meta.json` 诚实标记 `render_available=false`。

## Step 4 — 分级硬审计、语义复核与机械绑定交付

```bash
python3 "$SKILL_DIR/scripts/audit_delivery.py" \
  --spec /app/work/slide_spec.json --pptx /app/output/slides.pptx \
  --build-meta /app/output/build_meta.json --env-profile /app/work/env_profile.json \
  --case-json /input/case.json --out-dir /app/output
```

1. **交付要求**：脚本机械生成 `result.json`（自动绑定 `output_contract`）、`evidence_map.json` 与 `adaptation_report.json`。若返回 `rc=1`（存在 `[ERROR]`），按报告定向修改 `slide_spec.json` 并重跑 Step 3~4（最多 2 轮）。随后做 1 轮聚焦式语义复核（主体对象、对照组、比较方向、限定词守恒）并抽检渲染 PNG。
2. **事实边界**：仅致命硬伤阻断；软告警 `WARN` 写入报告但不死循环返工；无法从产物派生的契约字段由脚本置 `null` 并写 `_contract_note`。
3. **异常处理**：达 2 轮上限或接近 `780s` 仍存未消除问题时，保留当前最佳可编辑产物、`status=partial` 如实写入 `limits` 与 `uncertainty` 后立即交付。
