# 调用与输出

适用于可由 python-pptx 打开的 .pptx。运行环境建议 Python 3.10+、python-pptx 1.0.x、Pillow、LibreOffice、Poppler（pdftoppm、pdftotext）。PDF 文本按可用性回退到 PyMuPDF、pypdf 或 pdfplumber。检查字体可用 fc-list、fc-match 和导出后的 pdffonts，无法确认的替代只记录待核。脚本使用部分 python-pptx 内部接口，升级后先以样板试跑。离线运行，无外部服务。

## 最小示例

输入目录含 task.md、论文 paper.pdf、院系模板 dept.pptx 和以下示意 case.json。

```json
{"case_id":"demo","target_template":"dept.pptx","max_slides":4,"output_contract":{"fields":["case_id","deck","sources","status","uncertainty","change_records","evidence_map","rendering"]}}
```

设 S 指向包内 scripts，I、W、O 分别是输入、工作、输出目录。运行 `python -B "$S/template_tool.py" inspect --input "$I" --work "$W"`。按 SKILL.md 选样页制作，写入 O 下的 PPTX 和 result.json，再运行 `python -B "$S/template_tool.py" audit --input "$I" --work "$W" --output "$O" --sync`。下例仅演示一页待核结果，数字与内容虚构。

```json
{
  "case_id": "demo", "status": "partial",
  "deck": {"pptx_path": "slides.pptx", "slide_count": 1},
  "template": {"source": "dept.pptx", "font_notes": "沿用模板，导出字体待查"},
  "sources": ["paper.pdf", "dept.pptx"],
  "evidence_map": [{"slide": 1, "claim": "同一工况下 A 的通量高 2 L/(m²·h)", "source_loc": "paper.pdf p.3 表 1 第 2、3 行", "conditions": "20 ℃，A=12，B=10 L/(m²·h)，差值为计算值"}],
  "change_records": [{"slide": 1, "change": "将原表两行转为可编辑比较表，沿用内容版式"}],
  "rendering": {}, "uncertainty": ["缺原始误差记录，无法比较波动"],
  "limits": ["本示例尚未导出"]
}
```

## 契约与路径

- 案例优先。支持 output_contract、result_schema、expected_output、contract 中的顶层键列表、fields 字符串或带 name 对象列表、fields 字典、平面示例和 JSON Schema 的 required。properties 中未要求的键可选。嵌套类型、条件分支和字段含义需按原契约核对。封闭结构只填获准字段，将交付说明嵌入准许的对象或文档。
- 常规开放结果保留 `case_id`、`status`、`deck`、`template`、`sources`、`evidence_map`、`rendering`、`change_records`、`uncertainty` 及案例必填项；未完成时给出 `limits`。成功用 `success`，部分完成用 `partial`，无法交付主文件用 `failed`，案例枚举优先。缺工具时保留已做成果，如实区分缺素材、原文未报告、读取不清与运行失败；缺少非必要数据且已按要求处理时，无需因原文未报告一项就判定整册失败。没有证据的数值按契约用 `null` 或明确未报告。
- 路径位于输出根下，支持相对路径或 /app/output/ 前缀。优先读 case.output_paths 的 pptx、pdf、png_pattern（如 proof/p%02d.png）或 png_paths，否则取 deck.pptx_path、rendering.pdf_path、rendering.png_paths（默认 `slides.pptx`、`preview/preview.pdf`、`preview/slide-01.png` 起）。其他命名自行映射。result.json 位于输出根。预览序列只含可见页。
- `--sync` 只合并到开放的 rendering，包含 pdf_path、png_paths、page_counts、page_checks、输入与成品哈希。page_checks 按实际幻灯片序号和 PDF 页映射，text_check 的 missing 是未提取到的文字片段，可能源于换行或字形。pdf_fonts 是读到的字体资源名，无法确认时为 null，不保证所有字形已嵌入。导出失败不能把旧图当作本轮成功。
- `--review` 可选，放在 audit 末尾。按 slide 编号把实际 PNG、PDF 页与 evidence_map 的 claim、source_loc、conditions、calculation 和 change_records 的 change、reason 排在一起。与预览目录和 result.json 一起交付。字段自定义或禁止额外文件时省略。变更证据后须同步更新该页。
- 图表检查对常见单工作表、按列存储的分类图比对系列名、类别和数值。chart_values 中 matched 表示缓存与引用的单元格一致，mismatch 要回查源表，review 需人工核查。源数据本身的正误、单位和显示格式仍以原文及导出为准。
- 同一案例复用工作目录前注意旧图。导出在独立缓存内完成后逐文件替换，失败时检查最后成功版本。重新生成后仅交付实际引用的版本。

## 选槽与证据核对

- 原文定位、裁图与 `layout-*.txt` 阅读：从 `source-*.txt` 按物理页定位，数字密集页先读对应 `layout-*.txt` 整行与列标题，区分默认行、分组变参和空白继承。合并列给出的数值/代价须保留原数与单位，不得自行拆分子列或以相近时长替代。原图用 `pdftoppm -f N -l N -singlefile -r 200 -png paper.pdf /app/work/pN` 后整图裁出，保留坐标轴、图例与分图标记；缺文本层先看扫描图，无法看图时尝试本地 OCR，未读清则标待核，缺字、未报告与无读取能力分开记录。
- 多源交叉核对与指标口径：影响结论的指标须将摘要、正文、表头脚注与对应原图放在一起核对；遇冲突写出两处原值、位置、取舍理由与影响。旧稿仅作迁移线索，保留对照、数据集/样本量、统计口径、单位、读数方向和限制，严格区分原值与推算、百分点与相对变化。
- 模板探测与旧稿迁移：`inspect_report.json` 中 `template_info` 提供母版 `master_index` 与版式 `index`（`M/L` 从 0 计，同名版式可能底色/标识不同；样页号从 1 计，几何单位 pt）。旧稿在 `starting_deck_baseline.slides`（含备注、表格、原图 `shapes[].asset`、图表 `categories/chart`）。迁移记录使用 `migration:[{old:原页号, new:目标页号或null, reason:处置及依据}]`，必须覆盖含隐藏页在内的全部旧稿页面。
- `book.page(k,auto=True)` 只尝试复制可识别的边缘装饰、页脚、徽标及重复标识。旧文、正文图和模板示例需核对。静态纯数字页码自动重排，复杂页码、动态域或重排后的文本请复核。显式 keep（包括空列表）替换推断。原有母版和版式图形通过关系继承。
- `slot` 返回合适的空占位符或 None。用 `frame` 读 pt 坐标。专用与通用槽都能放表，只有 CHART 支持直接 insert_chart。图占满单栏时先缩短正文框，region 只估算剩余矩形，满页会提示改版。它不解析旋转、母版遮挡或文字实际换行。capacity 估算中英文宽度，不改内容。
- audit 识别 evidence_map 条目本身或条目下 `checks=[dict(file=pdf_name, page=physical_page, ref=table_id, row=row_label, column=col_label, value=reading, unit=unit)]`（每个来源单列，使用原文标签；`page` 为从 1 开始的物理页）。列位置、正负号、页内文字和原生数据只作软提示。可选 `series`、`category` 限定原生图表；`target` 默认查画面，`notes` 查讲稿，`both` 查两处。讲稿独有或摘要冲突的值分别列出，记录冲突与取舍。推算值注明 `kind="derived"` 和 `calculation`，仍须核算。多层表头、OCR、百分比缩放和换单位需回看来源。
- 自定义 source_loc 仍可用，缺少结构化锚点时脚本无法逐项核对。migration 可用 old、new、reason 记录纠错、合并、保留或移除。封闭契约服从实际字段。证据匹配不代表语义、图例或讲稿已经正确。口播带听众找到图上证据再解释，时长服从总时间；核对标题、图例、工作簿系列名、月份和分母是否指向同一对象。

## 特殊版式

- `carry` 选择旧稿顶层对象，组合按整体等比缩放，传四项坐标。表格和图表也可以传匹配的空占位符。图表仅支持独立内嵌 xlsx 且无额外依赖的常规对象。复杂图表、图表组、外链或其他嵌入对象请根据原始数据重建。旧稿链接不复制，颜色可能跟随目标主题改变。
- `template.jpg` 标注前 9 张可见样页及母版/版式索引。可见样页不超过 9 张时，另在临时副本中试排至多 12 个未示范版式，生成 `layouts.jpg`。方括号是占位符 idx，空版式的完整索引查 inspect_report.json 的 template_info.layouts。只有试排页含这些示意标注。
- `picture(s, path, s.placeholders[idx])` 接受空 PICTURE 或 OBJECT，`table(s, rows, s.placeholders[idx])` 接受空 TABLE 或 OBJECT。对象会接替原槽位并保留 idx，原占位符引用随即失效。文字占位符用 put。普通矩形容器传四项坐标。CHART 用 `s.placeholders[idx].insert_chart(chart_type, data).chart`，data 为 python-pptx 的图表数据对象。
- `Book.page(k, keep=[...])` 复制第 k 张样页的背景、文字占位符及选中装饰，保留其版式关系。可重复调用，keep 填当前样页顶层 shape_id，非占位符默认不复制。组内坐标在组坐标系。保留的静态页码要用 put 更新，样板超链接被移除。不要选含外链、图表、音视频或嵌入对象的组。没有样页或结构过于复杂，直接用真实版式建页（`book.prs.slides.add_slide(book.prs.slide_masters[mi].slide_layouts[li])`），再按需复建固定标识与内容。
- `put(shape,words,size=18,color='143454',ea='微软雅黑',latin='Arial')` 继承首个文本样式，颜色为 6 位 RGB。多样式和公式按需用原生 runs。表格设置列权重、分行和重点色，比较列保留单位和口径，关键行用模板强调色标出，长行需重排。无合适占位符用 `text(slide,box,words,**style)`。图片占位符的 insert_picture 默认裁切，科研图优先使用 picture 保全图，必要时保留未裁原图和分图定位。
- 无目标模板时说明缺失并按案例降级，禁止声称已继承。inspect 读取形状、文本、表格、可解析的内嵌位图和常见图表，不保证还原外链、组合图、动画和批注。主题字体可能被段落、脚本和本机字体回退覆盖。版式名称、几何、主题相符仍不能证明样板图形或字体逐像素相同。

## native.py 接口速查

- `Book(template)`：打开模板并移除原样页（`self.samples` 存原样页、`self.review` 存提示）。
- `book.page(sample, keep=None, auto=False, number=None)`：按 1-based 样页建页；`auto=True` 复制边缘固定装饰并重排静态页码；显式 `keep=[...]`（含 `[]`）替换自动推断。
- `book.slot(slide, role)` / `book.region(slide, role='figure')`：`role` 支持 `title`、`subtitle`、`body`、`figure`、`table`、`chart`；无空占位符时 `slot` 返回 `None` 并记 `book.review`，`region` 计算剩余可用矩形 `(x, y, w, h)`。
- `book.capacity(shape, size=24)`：按中英文字符宽度估算换行，返回 `{review, lines, max_lines}`，不修改文本框。
- `by_id(slide, shape_id)` / `frame(shape)` / `move(shape, box)`：按 ID 取形状、读取 pt 四元坐标、整体移动/缩放至 `(x, y, w, h)`。
- `put(shape, text, size=None, color=None, bold=None, latin=None, ea=None, box=None, align=None)` 与 `text(slide, box, words, **style)`：保留首段/首 run 样式替换文字（亦可用于表格单元格），或新建无边距自动换行文本框。
- `picture(slide, source, box)`：等比居中放入整图（不裁切），支持空 `PICTURE`/`OBJECT` 占位符或四项坐标。
- `table(slide, grid, box, widths=None, head='183B57', ink='142A3B', tint='EDF3F6', size=16, ea=None, latin=None)`：构建可编辑原生表格并返回 `Table`。
- `carry(slide, source, box)`：迁移旧稿顶层组合、表格或独立内嵌图表（重映射形状 ID 与工作簿）。
- `record(result, slide, number, talk, claim, source, change, **details)`：同步写入 `slide.notes_slide`、`result['evidence_map']` 与 `result['change_records']`。
