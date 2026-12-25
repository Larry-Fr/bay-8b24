# 接口规范、最小示例与降级边界

## 运行环境与依赖

- **核心探底与契约校验**（`ooxml_inspect.py`、`source_intake.py`、`cli.py`）：100% Python 3.10+ 标准库可独立运行。
- **原生创作与渲染校验**（`deck_kit.py`、`audit_render.py`）：复用平台预装 `python-pptx`、`Pillow`、`lxml`，PDF 抽字/裁图/栅格按可用性自动回退 `pdftotext`/`pdftoppm`、`PyMuPDF (fitz)`、`pypdf`；PPTX→PDF 按 `--renderer-cmd` / `PGDECK_RENDERER_CMD` → `environment/resources.yaml` → 隔离配置 `soffice`/`libreoffice` 顺序发现。完全离线运行，不访问外网。

## 最小调用示例（纯虚构合成示意，非官方案例）

假设输入目录 `/tmp/demo_in` 含 `task.md`、`paper.txt`、模板 `dept.potx` 与如下 `case.json`：

```json
{
  "case_id": "synthetic-demo-01",
  "target_template": "dept.potx",
  "exact_slides": 2,
  "duration_seconds": 90,
  "output_contract": {
    "type": "object",
    "required": ["case_id", "status", "deck", "sources", "evidence_map", "change_records", "rendering", "uncertainty"],
    "properties": {
      "case_id": {"type": "string"},
      "status": {"type": "string", "enum": ["success", "partial", "failed"]},
      "deck": {"type": "object"},
      "evidence_map": {"type": "array", "minItems": 1}
    }
  }
}
```

1. 探底：`python3 -B "$S/cli.py" inspect --input /tmp/demo_in --work /tmp/demo_work`
2. 创作：在 `/tmp/demo_work/build.py` 中导入 `deck_kit` 打开 `inspect_report.json` 中的 `template_info.normalized_path`，建 2 页并写入 `/tmp/demo_out/slides.pptx` 与暂定 `result.json`。
3. 终检：`python3 -B "$S/cli.py" audit --input /tmp/demo_in --work /tmp/demo_work --output /tmp/demo_out --sync`

最小 `result.json` 示意（数字与内容为虚构演示）：

```json
{
  "case_id": "synthetic-demo-01",
  "status": "partial",
  "deck": {"pptx_path": "slides.pptx", "slide_count": 2},
  "template": {"source": "dept.potx", "routing": "new"},
  "sources": ["paper.txt", "dept.potx"],
  "evidence_map": [
    {"slide": 1, "claim": "合成基准演示：传感器 B 漂移较 A 低 2.0 mV", "source_loc": "paper.txt L12", "conditions": "25 °C, n=6", "kind": "measured", "seconds": 45}
  ],
  "change_records": [{"slide": 1, "change": "按目标模板 Title+Content 版式新建并绑定双字体"}],
  "rendering": {},
  "uncertainty": ["原文未报告长期稳定性 (>72h)"],
  "limits": ["示例尚未在无 LibreOffice 环境下导出 PDF"]
}
```

## 契约兼容与状态口径

- **异构 `output_contract` 递归支持**：自动识别 JSON Schema（`type`、`required`/`required_fields`、`properties`、`items`、`minItems`、`enum`、`additionalProperties: false`）、`fields` 字符串/对象列表、`fields` 字典及平面键值示例，并严格校验 `case_id` 值与数据类型双一致。
- **封闭契约保护**：当契约设 `additionalProperties: false` 或限定字段集时，去掉 `--sync`，仅在 `result.json` 写入获准字段，将审计细节保留在 `/app/work/audit_report.json`。
- **路径解析**：优先读 `case.constraints.output_paths` 的 `pptx`/`pdf`，其次读 `result.json` 的 `deck.pptx_path`/`rendering.pdf_path`，默认 `slides.pptx`、`preview/preview.pdf`、`preview/slide-01.png` 起。
- **诚实降级**：`success` 仅在无硬错误且真渲染页数与 PPTX 哈希一致时使用；缺渲染器、纯扫描无 OCR 或存在未解原文冲突时，保留可用成品并诚实标 `partial`（主 PPTX 无法生成标 `failed`），在 `uncertainty` 与 `limits` 写明影响与恢复条件。

## `deck_kit.py` 接口速查

| 接口 | 用途与安全保障 |
| :--- | :--- |
| `DeckBook(tpl, mode="new"\|"inplace", work_dir=None)` | 自动转换 `.potx/.potm`；探测主题深浅极性 `dark_mode`；`new` 清样页保母版，`inplace` 原位编辑。 |
| `book.page(sample_no=1, auto=True, keep=None, number=None)` | 继承样页真版式与边缘固定装饰，静态纯数字页码按 `number` 重排；若母版已有动态 `slidenum` 域则自动避让不重影，绝不覆盖受保护文本。 |
| `book.add(master_idx=0, layout_idx=0)` | 直接按 `inspect` 得到的 0-based `master_index`/`layout_index` 建页。 |
| `book.slot(slide, role)` / `book.region(slide, role)` | 返回空占位符（`title`/`subtitle`/`body`/`figure`/`table`/`chart`）或避开标题与已占对象的安全 `(x,y,w,h)` 磅坐标。 |
| `frame(sh)` / `move(sh, box)` / `put(sh, words, ...)` | 始终完整读写四项坐标防 `top=0, height=0` 塌缩；保留首段样式；支持 `latin`/`ea` 双字体与去重项目符号。 |
| `book.capacity(sh, pt=16)` | 估算 CJK+Latin 折行行数是否超盒高，返回 `{lines, max_lines, review, box_pt}`。 |
| `picture(slide, src, target, alt="")` | 等比居中 contain-fit 放入占位符或 `(x,y,w,h)` 框，零拉伸零裁切，写入 `descr` 替代文本。 |
| `table(slide, grid, target, widths=None, dark_mode=False, ...)` | 构建原生可编辑 `<a:tbl>`，按深浅模板自动匹配高对比度表头与条纹配色。 |
| `chart(slide, kind, categories, series, target, title=None)` | 构建原生可编辑 `<c:chartSpace>` 与内嵌工作簿（支持柱/条/折线/饼图）。 |
| `carry(slide, src_shape, box)` | 迁移旧稿原生表、图片或组合图形并重映射 `shape_id`。 |
| `record(result, slide, number, talk, claim, source_loc, change, ...)` | 一次同步写入讲者备注（含过渡与秒数）、`evidence_map` 与 `change_records`。 |
| `book.clean_empty_placeholders()` | 保存前清除未使用的空文本占位符，避免成品残留“单击此处添加文本”。 |
