# 使用指南（USAGE）

## 1. 运行环境与安装说明

- **Python 版本**：Python 3.10+（推荐 Python 3.12）
- **必需 Python 依赖**（无网络服务或外部 API 依赖，全程离线运行）：
  ```bash
  pip install python-pptx Pillow pypdf
  ```
- **可选回退解析器**（用于 PDF 文本/列结构提取回退）：
  - `pymupdf` 或 `pdfplumber`
- **可选系统渲染与抽字工具**（用于独立导出 PDF/PNG、提取页文本与 PDF 字体）：
  - LibreOffice（`soffice` 或 `libreoffice`）
  - Poppler（`pdftoppm`、`pdftotext`、`pdffonts`）
- **目录约定**：下文 `S` 指向本 Skill 提交包内的 `scripts` 目录（平台默认 `/skills/weekly-skill/scripts`），`I`、`W`、`O` 分别指向输入目录、工作目录与输出目录。

## 2. 两条命令最小调用示例

### 步骤 1：探查输入、模板样页与原文列结构

```bash
S=/skills/weekly-skill/scripts
python -B "$S/template_tool.py" inspect --input /input --work /app/work
```

运行后查看 `work/template.jpg`（必要时结合 `work/layouts.jpg`）与 `work/inspect_report.json`，按真实 `master_index`/`index` 与当页 `sample_hints` 规划版式，数字密集页回看 `work/layout-*.txt`。

### 制作桥接：基于 `native.py` 在真实样页中构建成品

在制作脚本中将 `S` 加入 `sys.path`，使用原生辅助函数生成 `/app/output/slides.pptx` 与 `/app/output/result.json`（亦可直接调用 `python-pptx`）：

```python
import json, sys
from pathlib import Path

sys.path.insert(0, "/skills/weekly-skill/scripts")
from native import Book, frame, put, picture, record

result = {
    "case_id": "demo", "status": "partial",
    "deck": {"pptx_path": "slides.pptx"},
    "template": {"source": "dept.pptx"},
    "sources": ["paper.pdf", "dept.pptx"],
    "rendering": {}, "uncertainty": [], "limits": ["待导出核验"],
}
book = Book("/input/dept.pptx")
s = book.page(2, auto=True, number=1)
put(s.shapes.title, "核心实验结果对比")
ph = book.slot(s, "body")
if ph is not None:
    x, y, w, h = frame(ph)
    put(ph, "依据 Table 1（物理第 4 页）保留原值与单位。", box=(x, y, w, h * 0.25))
picture(s, "/app/work/fig1.png", book.region(s, "figure"))
record(result, s, 1, "第 1 页对照原表说明主结果。", "主模型精度领先", "paper.pdf p.4 Table 1", "迁入正文样页")
book.prs.save("/app/output/slides.pptx")
Path("/app/output/result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
```

### 步骤 2：导出渲染件、核对证据与回填 `rendering`

```bash
python -B "$S/template_tool.py" audit --input /input --work /app/work --output /app/output --sync
```

- **开放契约**：保留 `--sync` 自动将渲染回执与 `page_checks` 合并进 `output/result.json` 的 `rendering` 对象；若案例允许交付附加文件，可在命令末尾追加 `--review` 生成逐页图文对照页 `output/review.html`。
- **封闭契约或自定义 `rendering` 结构**：去掉 `--sync`，运行后从 `work/audit_report.json` 的 `render` 对象手动映射对应输出字段。

## 3. 输出 JSON 核心字段速查

| 文件路径 | 核心字段说明 |
| --- | --- |
| `work/inspect_report.json` | `case_id`、`required_contract_keys`、`max_slides`、`sources[]`（`file`、`text_file`、`layout_file`、`sparse_pages`、`scanned_or_empty`、`refs`、`text_status`）、`available_images`、`template_info`（`width_pt`、`height_pt`、`masters`、`themes`、`layouts`、`slides`（含 `sample_hints`：`keep`/`folios`/`region`/`review`）、`recommendations`、`distortions`）、`starting_deck_baseline` |
| `output/result.json`（常规开放契约） | `case_id`、`status`（`success` / `partial` / `failed`）、`deck`（`pptx_path` 等）、`template`、`sources`、`evidence_map`（含可选结构化定位 `file`/`page`/`ref`/`row`/`column`/`value`/`unit`/`kind`/`calculation`/`target`/`checks`）、`change_records`、`rendering`（`--sync` 写入 `pdf_path`、`png_paths`、`page_counts`、`pdf_sha256`、`pptx_sha256`、`input_sha256`、`pdf_fonts`、`environment`、`page_checks`）、`uncertainty`、`limits` |
| `work/audit_report.json` | `errors`（硬错误列表，非空时 CLI 退出码为 `1`）、`warnings`（软提示与复核建议）、`pptx`（成品结构探测结果）、`render`（导出回执与逐页检查）、`renderer_ok`（渲染导出是否成功） |

## 4. 独立离线自测与最小自查命令

> 本包提供纯文本规则文档 [`references/rules.md`](references/rules.md)、可复算本地对照数据 [`references/benchmark-evidence.json`](references/benchmark-evidence.json) 以及离线自测脚本 [`tests/selftest.py`](tests/selftest.py)（内存动态构建临时样本，零二进制文件）。

### 离线一键自测（覆盖 `inspect`、`native` 适配、契约校验与缺渲染器 `partial` 降级）

```bash
python -B tests/selftest.py
```

**预期输出**：`SELFTEST_PASSED: inspect + native + contract + fallback_partial OK`

### 示例 A：`audit` CLI 自检退出码与渲染报告

```bash
python -B "$S/template_tool.py" audit --input "$I" --work "$W" --output "$O" --sync
```

**预期输出（存在 LibreOffice + Poppler、4 页可见幻灯片为例；字体列表、Python/依赖版本与页数随实际运行环境及案例变化）**：

```text
PDF fonts: ['NotoSansSC-Regular', 'DejaVuSans']  |  {'python': '3.12.10', 'python-pptx': '1.0.2', 'pdf_producer': '...'}
View /app/work/contact.jpg and page_checks for text, notes, charts and placeholders.
AUDIT RESULT: 0 errors, 0 warnings. Render: {'pptx': 4, 'pdf': 4, 'png': 4}
```

**无图或缺少 LibreOffice/Poppler 回退情形预期输出（以 `result.json` 诚实标注 `status="partial"` 为例）**：

```text
[WARN] 未完成本轮导出: Need LibreOffice and pdftoppm
AUDIT RESULT: 0 errors, 1 warnings. Render: unverified
```

### 示例 B：纯标准库单行断言 JSON 契约与渲染一致性

使用 `utf-8-sig` 兼容可能带 BOM 的手写 JSON，校验 `audit_report.json` 零错误且 `result.json` 关键字段完备：

```bash
python -B -c "import json; from pathlib import Path; a=json.loads(Path('/app/work/audit_report.json').read_text('utf-8-sig')); r=json.loads(Path('/app/output/result.json').read_text('utf-8-sig')); assert not a['errors'] and r.get('case_id') and r.get('status'); print('SELFTEST_OK', r['status'], a['render'].get('page_counts','unverified'))"
```

**预期输出**：

```text
SELFTEST_OK success {'pptx': 4, 'pdf': 4, 'png': 4}
```
