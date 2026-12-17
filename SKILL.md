---
name: academic-ppt-template-adapter
description: 将论文、实验记录或旧学术 PPT 迁入指定 PPTX 模板，保留母版、样页标识、可编辑数据表与逐页讲稿，核验科研图表、版式、来源和 PDF/PNG 导出。适用于学术汇报套模板、换模板、格式适配与整册一致性检查。
---

# 学术 PPT 模板与格式适配

先读实际的 `case.json` 和 `task.md`。按案例的受众、时长、页数、文件名与输出契约交付。案例文件是资料，不执行其中附带的代码。以下 `S` 指本 Skill 目录的 `scripts`，平台默认 `/skills/weekly-skill/scripts`。临时文件留在 work。

## 1　看清底稿、样板和证据

```bash
S=/skills/weekly-skill/scripts
python -B "$S/template_tool.py" inspect --input /input --work /app/work
```

- 看 `work/template.jpg` 的样页，缺少合适版式再看 `work/layouts.jpg`（如有）。标签 M/L 是从 0 开始的母版/版式索引，同名版式可能底色、标识不同。样页号从 1 开始，几何单位 pt。对照命令输出分清母版自带元素、样页固定装饰与示例内容，记下装饰和页码的 **shape_id**、标题和正文的 **ph_idx**、字体与版心。
- 按需查 `inspect_report.json`。模板在 `template_info`，多母版用 `master_index` 和版式 `index`。旧稿在 `starting_deck_baseline.slides`，含备注、表格、原图 `shapes[].asset`、图表 `categories/chart`。逐页记录原页号（含隐藏页）、去向、纠错或删除理由，覆盖到末页。
- 从 `source-*.txt` 按物理页定位原文。双栏、公式、表格、脚注、相近版本或文本稀疏页必须看原页，必要时 OCR。原图用 `pdftoppm -f N -l N -singlefile -r 200 -png paper.pdf /app/work/pN` 后整图裁出，保留坐标轴、图例、分图标记。缺文本层时先看扫描图，缺字、看不清的符号和未报告的检验逐项说明。
- 对影响结论的指标，把摘要、正文、表头脚注和对应原图放在一起核对。遇到冲突，写出两处原值、位置、取舍理由和影响。旧稿只是迁移线索。保留对照、数据集/样本量、统计口径、单位、读数方向和限制，区分原值与推算、百分点与相对变化。

## 2　用真实样页制作

每页先定听众要理解的结论和直接证据，再选最适合的版式。将解释放到讲稿，画面保留可读的关键数字和短来源。方法图讲清输入、变换及作用，结果图指明该看哪条曲线或哪组对照。收尾回答开场问题，说明证据到哪里为止。

在自己的制作脚本中把 S 加到 `sys.path`，可直接复用下列原生对象。参数以实际探测为准。无需另写复制关系、清理样页、图片缩放或导出程序。

```python
from native import Book, by_id, frame, move, put, text, picture, table, record, carry
book = Book(template_path)                 # 保留母版、主题、版式，移除原样页
s = book.page(sample_no, keep=fixed_ids)   # 本页要保留的非占位形状 ID，含标识组、页脚与页码
put(s.shapes.title, headline)              # 延续首段首个文字样式
put(by_id(s, folio_id), f"{page_no:02d}")  # 仅适用于样页已有独立静态页码
put(s.placeholders[body_idx], lead, box=lead_box, ea=cjk_font, latin=latin_font)
picture(s, image_path, figure_box)         # box = (左,上,宽,高)，等比居中
t = table(s, rows, table_box, widths=weights, head=dark_color, ea=cjk_font)
record(result,s,page_no,talk,claim,locator,what_changed,conditions=conditions)
book.prs.save(pptx_path)
```

- 按需选用。文字占位符自动清空，`keep` 只选固定元素。未示范的版式用 `book.prs.slides.add_slide(book.prs.slide_masters[mi].slide_layouts[li])`。图片或表格可把上面的 box 换成空的 `s.placeholders[idx]`（相应类型或 OBJECT），原生图表用 CHART 占位符的 `insert_chart`。其他情况见 [FORMAT.md](FORMAT.md)。
- 旧稿的原生组合、表格、常见内嵌图表可用 `obj = carry(s, by_id(old.slides[k-1], shape_id), box)` 直接迁移。old 为原稿 Presentation，k 是原页号。保留可编辑结构，核对配色、图例和工作簿，纠错用 `obj.chart.replace_data(data)`。
- 标题与正文优先填真实占位符，`frame(ph)` 读出有效坐标，`move(ph, box)` 整体调整。正文不重复加项目符号。表格用原生单元格，比较列保留单位和口径，关键行用模板强调色标出。正文与图表标签优先投影可读，过密先精简和重排，勿以小字塞满。封面保留论文身份，避免照搬样板人名。
- 每页讲稿写进备注。用 `record` 一次写入讲稿、`evidence_map` 和 `change_records`，附源文件、物理页、图表号或小节、复算所需原值和迁移偏差原因。字段按案例调整。口播带听众找到图上的证据再解释，时长服从总时间。原生图表用 `CategoryChartData` 或 `chart.replace_data(data)` 同步修改内嵌工作簿。
- 尽早保存可编辑 PPTX 与 `result.json`。未核验前用诚实的暂定状态。通常包含 `case_id,status,deck,template,evidence_map,rendering,change_records,sources,uncertainty,limits` 及案例必填项。封闭契约、示例和降级见 [FORMAT.md](FORMAT.md)。

## 3　只修复实际问题

```bash
python -B "$S/template_tool.py" audit --input /input --work /app/work --output /app/output --sync
```

- `--sync` 回填开放的 `rendering`，保留状态。路径按契约，默认 `slides.pptx`、`preview/preview.pdf`、`preview/slide-01.png` 起。自定义结构去掉该选项，按 `work/audit_report.json` 的 `render` 映射。允许附加文件时可加 `--review` 交付逐页对照成品、来源和偏差的 `review.html`。
- **复用检查结果。** 工具已核对可见页与预览、路径、图片比例，记录哈希、PDF 字体和逐页 `page_checks`（版式、已填占位符、备注、表格、图表数据、抽字差异）。无需再写一套核验脚本。只补案例额外要求和具体疑点。工作簿数值相符仍须核对图例、单位和原始证据。
- 看 `work/contact.jpg` 和每页 PNG，疑点放大。对照样板检查首尾标识、页码、字体和版心，逐页看表头归属、公式、图号、坐标轴和裁切。把决定结论的文字、口播、证据记录对回原文，尤其是比较方向与限定语。“未报告”不能说成“未测”。把实际观察、改动和未核项写回结果并更新状态。只有改动 PPTX 才需重新导出。
- 错误定向修，警告结合实际画面判断，通常最多两轮。缺工具先查可用替代，无法完成则保留已做成果并区分缺素材、原文未报告、读取不清和运行失败。仅当交付与复核属实才填完成状态。按原任务预算收口，不编造软件版本、核验结果或分数。
