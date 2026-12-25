# 使用指南与快速上手（`academic-ppt-template-adapter` v9.1）

本文档面向独立复现者、评审员与 Agent 集成环境，说明本 Skill 的离线运行依赖、标准三步命令、自带离线自测与可复算对照基准，以及常见故障恢复方式。

## 1. 环境与依赖

- **Python 版本**：Python 3.10+（推荐 3.11 / 3.12），建议运行时加 `-B` 避免生成 `__pycache__`。
- **零依赖纯标准库层**：`scripts/ooxml_inspect.py`、`scripts/source_intake.py`、`scripts/cli.py` 核心逻辑仅依赖标准库，离线即可完成 `.pptx`/`.potx`/`.potm` 母版解析、工单读取、CSV 统计与契约校验。
- **创作与渲染依赖**（优先复用沙盒预装包，不强制联网安装）：
  - 创作层：`python-pptx`（1.0.x）、`Pillow`、`lxml`；
  - PDF 文本与裁图：按可用性自动降级 `pdftotext`/`pdftoppm`（Poppler）→ `PyMuPDF (pymupdf/fitz)` → `pypdf`；
  - PPTX→PDF 导出：按 `--renderer-cmd` / `PGDECK_RENDERER_CMD` → `environment/resources.yaml` → 隔离配置 `soffice`/`libreoffice` 顺序发现。

## 2. 标准三步工作流

设 `S` 指向本 Skill 包内的 `scripts` 目录（平台默认 `/skills/weekly-skill/scripts`）：

```bash
S=/skills/weekly-skill/scripts

# 第 1 步：探底工单、模板(.pptx/.potx/.potm)、起始稿与原始 PDF/CSV
python3 -B "$S/cli.py" inspect --input /input --work /app/work

# 可选：对矢量或组合图按归一化坐标 (x0,y0,x1,y1) 高分辨率裁图
python3 -B "$S/cli.py" crop-pdf --pdf /input/paper.pdf --page 4 --bbox 0.08,0.12,0.92,0.52 --dpi 220 --out /app/work/fig2.png

# 第 2 步：在 /app/work/build.py 中导入 deck_kit.py 编写原生 PPTX 与 result.json
# （完整接口与最小示例见 FORMAT.md）

# 第 3 步：独立重开 1..N 页审计、原子渲染 PDF/PNG、生成 contact.jpg 并校验契约
python3 -B "$S/cli.py" audit --input /input --work /app/work --output /app/output --sync

# 封闭契约（additionalProperties: false）去掉 --sync 并单独跑契约终审：
python3 -B "$S/cli.py" check-contract --input /input --output /app/output slides.pptx preview/preview.pdf
```

## 3. 自带离线自测与可复算基线对照

本包自带零外部数据依赖的离线验证与基线对照脚本 `tests/selftest.py`，在任意装有 `python-pptx` 与 `Pillow` 的离线环境可直接一键复跑：

```bash
# 运行 10 项工程回归 + 合成基线 vs v9.1 可复算对照（默认仅输出摘要，不改包内文件）
python3 -B tests/selftest.py

# 如需将实测对照指标刷新输出到自定义路径：
python3 -B tests/selftest.py --write-evidence /tmp/benchmark-evidence.json
```

> 说明：`tests/selftest.py` 与 `references/benchmark-evidence.json` 使用合成模板与合成数据，用于证明工程机制（模板继承、四坐标防塌缩、图像防拉伸、契约与硬伤拦截）可独立复跑，**绝不冒充平台官方隐藏考题或官方评分**。

## 4. 常见异常与恢复速查

| 现象 | 原因与处理 |
| :--- | :--- |
| `renderer_unavailable` | 未检测到 `soffice` 或自定义渲染器；读取 `environment/resources.yaml` 传入 `--renderer-cmd "<cmd> {in} {out}"`，确实不可用时保留可用 PPTX 并将 `status` 诚实置为 `partial`。 |
| `ZERO_TEMPLATE_INHERITANCE` | 未从目标模板建页；改用 `DeckBook(inspect_report["template_info"]["normalized_path"])` 重建。 |
| `SLIDE_COUNT_EXACT_MISMATCH` | 可见页数未满足精确页数要求；按证据合理拆/合页面，严禁克隆空白页。 |
| `Stale rendering metadata` | 改过 PPTX 后未重新渲染导致 `pptx_sha256` 失配；重跑 `cli.py audit --sync`。 |
| `CONTRACT_ERROR`（越权键/类型错） | 封闭契约禁止多余键或类型不匹配；去掉 `--sync`，按 `references/rules.md` 对齐字段类型后重跑 `check-contract`。 |
| 纯扫描 PDF（`scanned: true`） | 自动跳过图表白名单硬拦截防误杀；结合原页视觉或可用 OCR 核对，未读清项写入 `uncertainty`。 |

## 5. 目录分工与维护说明

- `SKILL.md`：Agent 主控指令与 64 请求 / 900 秒预算纪律；
- `FORMAT.md`：最小示意样例、`deck_kit.py` 接口速查与路径规则；
- `references/rules.md`：契约解析、状态口径、`ERROR/WARN` 错误码全表与版式/证据规范；
- `references/benchmark-evidence.json`：由 `tests/selftest.py` 离线实跑生成的可复算对照记录；
- `tests/selftest.py`：离线自测与合成对照脚本（纯文本，零外部依赖）。
