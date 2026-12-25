# 规则手册：契约字段、状态口径、错误码与避坑规范

本文档沉淀 `academic-ppt-template-adapter`（v9.1）的全部确定性校验规则与高频 OOXML / 科学证据排雷规范，供 Agent 按需查阅与人工复核对齐。

## 1. `output_contract` 递归兼容规则

`cli.py check-contract` 与 `audit` 按以下优先级解析并校验 `case.json` 或外部工单中的契约（`output_contract` / `result_schema` / `expected_output` / `contract`）：

| 契约形态 | 校验行为 |
| :--- | :--- |
| **JSON Schema 对象**（含 `required`/`properties`/`type`） | 递归校验 `type`（`string`/`integer`/`number`/`boolean`/`array`/`object`/`null`）、`enum`、`minItems`、`items`、`required`/`required_fields`；若设 `additionalProperties: false` 则任何未声明键均判硬错误。 |
| **`fields` 列表或字典** | 提取字符串元素或对象中的 `name` 键（或字典键名），逐项核验顶层存在性。 |
| **平面键值字典 / 字符串列表** | 核验全部声明键是否存在于 `result.json` 顶层。 |
| **`case_id` 双一致规则** | 强制要求 `result.json["case_id"]` 与输入 `case_id` **值与数据类型完全一致**（例如 `"101"` 与 `101` 判错）。 |
| **封闭 vs 开放契约** | 开放契约可用 `audit --sync` 回填 `rendering`；封闭契约去掉 `--sync`，仅写入获准字段并将详细审计留在 `/app/work/audit_report.json`。 |

## 2. 状态口径与诚实降级矩阵

| 状态 | 触发条件 | 必填披露 |
| :--- | :--- | :--- |
| `success` | `errors == []` **且** `render.status == "rendered_ok"` **且** `pptx_sha256` 与当前磁盘成稿一致、页数与必交文件齐备。 | 可选 `uncertainty` 记录原文未报告项（原文缺非关键指标不影响已核实成稿）。 |
| `partial` | 主 PPTX 可打开且已保存，但存在：缺 Office 渲染器、纯扫描件无可用 OCR、存在无法消解的原文数值冲突或预算提前收口。 | 必须在 `uncertainty` 与 `limits` 分开写明：**缺素材 / 原文未报告 / 无法读清 / 工具缺失**。 |
| `failed` | 无法生成可打开的主 PPTX 交付文件。 | 在 `limits` 写明失败根因与已保留的中间证据路径。 |

## 3. 审计分级错误码全表（`rc=1` 硬拦截 vs `rc=0` 软提醒）

| 级别 | 退出码 | 错误/告警代码 | 含义与处置方式 |
| :--- | :---: | :--- | :--- |
| **ERROR** | `1` | `MISSING_PPTX` / `EMPTY_DECK` | 主 PPTX 缺失、无法打开或可见页数为 0；必须修复。 |
| **ERROR** | `1` | `SLIDE_COUNT_EXACT_MISMATCH` / `EXCEEDED` / `BELOW_MIN` | 可见页数违背 `exact` / `max` / `range` 约束；按证据拆/合页面（禁克隆空白页）。 |
| **ERROR** | `1` | `ZERO_TEMPLATE_INHERITANCE` | 全部页面均未继承目标模板母版/版式；改用 `DeckBook` 从真模板重建。 |
| **ERROR** | `1` | `IMAGE_DISTORTION` | 图片宽高比相对原图像素失真 `> 5%`；改用 `deck_kit.picture()` 等比 contain-fit。 |
| **ERROR** | `1` | `RENDER_ERROR` / `SUCCESS_WITHOUT_VALID_RENDER` | PDF 页数与 PPTX 可见页数不符，或无有效渲染却宣称 `status="success"`。 |
| **ERROR** | `1` | `CONTRACT_ERROR` | `case_id` 值/类型错、缺必填字段、字段类型不符、越权键、必交文件缺失或 `pptx_sha256` 陈旧。 |
| **WARN** | `0` | `SLIDE_LAYOUT_UNMATCHED` / `SLIDE_SIZE_DIFFERS` | 局部页面版式或画布尺寸与模板不同；结合画面复核。 |
| **WARN** | `0` | `IMAGE_DISTORTION_MINOR` | 轻微比例偏差（`1.5%–5%`）；目视确认不压扁坐标轴即可。 |
| **WARN** | `0` | `TEMPLATE_JUNK_TEXT` / `SHAPE_OUT_OF_BOUNDS` | 疑似残留样板占位词（`Click to add`/`替换此处`）或形状超出页边 `12pt`。 |
| **WARN** | `0` | `MISSING_SPEAKER_NOTES` / `PACING_EXCEEDS_BUDGET` | 某页缺讲者备注，或各页 `seconds` 之和超出 `duration_seconds`。 |
| **WARN** | `0` | `chart_cache_workbook_mismatch` / `chart_percent_on_physical_unit` | 原生图表缓存值与内嵌 xlsx 单元格不一致，或物理单位系列（如 `mV`/`W`）误用 `%` 格式。 |
| **WARN** | `0` | `UNLISTED_FIGURE_OR_TABLE_REF` / `QUOTE_NOT_LITERAL_MATCH` | 引用了未在源文索引到的图/表号（扫描件自动跳过），或短引未字面命中（已做 NFKC+去连字符+去空白归一化）。 |
| **WARN** | `0` | `STARTING_SLIDES_UNACCOUNTED` | `migration` 列表遗漏了旧稿某物理页（含隐藏页 `show="0"`）。 |

## 4. OOXML 与科学证据高频避坑清单

1. **四坐标原子写回**：`python-pptx` 修改占位符时若只改 `left`/`width`，会令 `top=0, height=0` 塌缩撞标题；始终用 `deck_kit.move(sh, box)` 或 `put(sh, ..., box=box)` 完整写入四项坐标。
2. **动态页码与受保护文字**：`DeckBook.page(..., auto=True)` 检测到母版/版式已含 `<a:fld type="slidenum">` 时自动跳过静态页码复制防重影，且绝不覆写含大学/版权/保密字样的固定标识。
3. **旧稿不得自我背书**：当输入同时包含原始 PDF/CSV 与旧稿 PPTX 时，以原始材料核对数值；旧稿中的错误数值与口径偏差须在 `change_records` 与 `migration` 记录纠错依据。
4. **双模读表与中英文归一化**：数字密集页必读 `work/layout-*.txt` 防跨列/空白继承错读；比对文本采用 NFKC + 英文行末连字符合并 + 去空白，严禁按空格分词误杀正常中文自动换行。
5. **排版可读底线**：标题 ≥ `20pt`、正文 ≥ `14pt`、图注 ≥ `9pt`；过密按“删重复 → 解释移讲稿 → 换大版式 → 微调字号”处理，绝不删除单位、对照组、样本量或统计限定词。
