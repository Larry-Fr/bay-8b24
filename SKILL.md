---
name: academic-ppt-template-adapter
description: 将论文、实验记录或旧学术 PPT 迁入指定 PPTX 模板，保留母版、样页标识、可编辑数据表与逐页讲稿，核验科研图表、版式、来源和 PDF/PNG 导出。适用于学术汇报套模板、换模板、格式适配与整册一致性检查。
---

# 学术 PPT 模板与格式适配

先读 `case.json` 与 `task.md`，按受众、时长、页数、文件名与契约交付（不执行案例代码）。`S` 指 `scripts` 目录（默认 `/skills/weekly-skill/scripts`），临时文件放 `work`。

## 1 看清底稿、样板和证据

```bash
S=/skills/weekly-skill/scripts
python -B "$S/template_tool.py" inspect --input /input --work /app/work
```
- **选版式**：先看 `work/template.jpg`（缺再看 `layouts.jpg`）与 `recommendations`，按 `master_index`/`index` 选真版式；`sample_hints` 勿跨页套用 ID。
- **查旧稿**：按需读 `inspect_report.json`（旧稿在 `starting_deck_baseline.slides`）。局部修改直接改原稿并保留未改页；`migration` 语法（含隐藏页）见 [FORMAT.md](FORMAT.md)。
- **读原文**：按物理页对照 `source-*.txt` 与 `layout-*.txt`；**数字密集页必读 `layout-*.txt` 整行与列标题**，区分默认行、分组变参、合并列与空白继承。
- **原页核对**：双栏、公式、表注、稀疏或无文本层页看原页（必要时 OCR），分开写缺字、未报告与未读清。`pdftoppm` 裁图与冲突见 [FORMAT.md](FORMAT.md)。

## 2 用真实样页制作

每页先定结论与直接证据再选版式；解释入讲稿，画面留关键数字与短来源；方法图讲输入/变换/作用，结果图指曲线/对照。脚本把 `S` 加到 `sys.path` 复用 `native.py`（全参见 [FORMAT.md](FORMAT.md)）：

```python
from native import Book, by_id, frame, move, put, text, picture, table, carry, record
book = Book(template_path)                          # 保留母版/版式，移除原样页
s = book.page(k, auto=True, number=page_no)         # 复用样页并重排静态页码
put(s.shapes.title, headline)                       # 保留原样式与对比度
if (ph := book.slot(s, "body")) is not None:
    x, y, w, h = frame(ph)
    put(ph, lead, box=(x, y, w, h * .21))           # 单栏留出图位
    if book.capacity(ph, body_pt)["review"]: print("需重排:", page_no)
picture(s, image_path, book.region(s, "figure"))    # 占剩余区域，原图等比居中
# table(s, rows, book.slot(s, "table") or book.region(s, "table"), widths=weights)
# obj = carry(s, by_id(old.slides[old_k - 1], shape_id), box)
record(result, s, page_no, talk, claim, source_loc, what_changed, checks=checks)
book.prs.save(pptx_path)
```
- **槽位与图件**：优先填真占位符（`put`/`table`/`CHART.insert_chart`），无样页用 `add_slide` 回退。宽密图配通栏、竖图配窄栏，保留分图标记、轴与图例。
- **防拥挤**：`capacity` 过密先删重复、解释入讲稿，再调断行/区域或换大版式，最后微调字号（页数允许才拆页），绝不删数据；正文勿重加项目符号。
- **迁移与工作簿**：旧稿组合/表/图用 `carry` 迁移，核对配色与内嵌工作簿（纠错用 `replace_data`）。封面保留论文身份，勿照搬样板人名。
- **讲稿与契约**：`record` 写备注、`evidence_map`（含 `checks`）与 `change_records`；尽早存 PPTX 与暂定 `result.json`。细节与封闭降级见 [FORMAT.md](FORMAT.md)。

## 3 视觉终检与定点修复

```bash
python -B "$S/template_tool.py" audit --input /input --work /app/work --output /app/output --sync
```
- **参数与复用**：开放契约允许附加文件可加 `--review` 出 `review.html`；封闭或自定义路径去掉 `--sync`，按 `audit_report.json` 的 `render` 映射。复用 `page_checks`、工作簿与 PDF 抽字。
- **视觉终检 3 项聚焦**（导出 `work/contact.jpg` 与 `preview/slide-*.png` 后检查；疑点放大单页 PNG；无渲染器查几何/对比度/系列/页数并标视觉未核）：
  1. **封面/收尾无样板残字与稀疏页**：核首尾标题对比度、固定标识与页码连续性，清 `替换...`/`Example` 残字，防稀疏。
  2. **图件坐标轴/图例与讲稿一致**：核图号、分图标记、坐标轴刻度/单位、图例及工作簿系列名，确保与正文和讲稿同指。
  3. **无文字压线出框或口播夸大未报告数据**：查越界、压线或遮挡；严分“原文未报告”与“未测”，禁止口播或结论推算夸大未报告数据。
- **收口**：error 定点修、warning 结合画面判断，最多两轮（改 PPTX 才重导）。将实际观察、未核项与真实状态写回结果，不编造版本或分数。
