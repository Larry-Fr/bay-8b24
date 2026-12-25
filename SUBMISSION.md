# 学术 PPT 模板与格式适配（`ppt-710fbc72`）— 参赛 Skill 说明（v9）

## 一、好任务

学术汇报模板适配的真实难点并非“让大模型总结论文”，而是在给定真实机构母版（`.pptx`/`.potx`/`.potm`）、起始旧稿、固定页数与总时长、复杂异构 `output_contract` 约束下，稳定交付**真正继承母版与版式、表格/图表原生可编辑、每页主张与原文物理页/图号精确对应、且经真渲染逐页复核**的演示文稿。

无 Skill 基础 Agent 在该任务上的高频失误包括：
1. **伪套模板与后半册退化**：从空白主题重画或仅修前 3 页，第 `4..N` 页丢失母版/版式/页脚与深浅底对比度；调整占位符宽度时未同步写回 `top`/`height` 导致文字塌缩撞标题。
2. **证据错位与旧稿自证**：PDF 表格跨列/空白继承读错、将错误旧稿数字当作事实来源、英文连字符断词或中文折行导致抽字核验失准、纯扫描件缺文本层时硬编指标。
3. **契约与渲染脱节**：忽略外部工单的精确页数/总秒数/嵌套 JSON Schema 字段类型，或在渲染器缺失/旧 PDF 未刷新时仍谎报 `status="success"`。

## 二、好作品

本作品 `academic-ppt-template-adapter`（v9）采用**低认知负荷外骨骼 + 全链路确定性 OOXML 工具链**架构，共 **9 个纯 UTF-8 文本文件**（总计 **103.5 KB / 2048 KB**，`SKILL.md` **66 行**，5 个 Python 模块均 **≤390 行**，无二进制、无硬编码密钥、无脆弱私有中间 DSL）：

- `SKILL.md`（66 行）：触发边界、64 请求 / 900 秒四阶段预算纪律、三步执行流与视觉/语义三项必看清单。
- `FORMAT.md`（76 行）：离线依赖说明、明确标注为虚构的最小完整示例、`output_contract` 递归规则与 `deck_kit.py` 接口速查。
- `scripts/ooxml_inspect.py`（359 行，纯标准库）：`.potx`/`.potm` 无损转工作 `.pptx`、按 `<p:sldIdLst>` 真页序与隐藏页（`show="0"`）读取、母版/版式/主题规范化指纹、深浅极性与动态 `slidenum` 域探测、嵌入式图表工作簿直读，以及 `new` / `inplace` / `migrate_rebuild` 自动路由。
- `scripts/source_intake.py`（390 行，纯标准库核心）：统一解析 `case.json`、`task.md`、外部工单与 `environment/resources.yaml`（脱敏提取渲染器命令模板）；PDF 线性 + 保列（`-layout`）双模提取与物理页标、`\f` 过滤防扫描件误杀、中英文图表号（`图 1/表 1`、`Fig. 1/Table S1`）索引、CSV 全量真实行数统计与 `crop-pdf` 精准裁图。
- `scripts/deck_kit.py`（370 行）：封装全部 `python-pptx` 高频坑——四坐标原子修改（根治 `top=0, height=0`）、真实样页装饰/静态页码安全复用（避让动态页码域与受保护文字）、等比无裁切 `picture`（自动写 `descr` alt 文本）、深浅底自适应对比度原生 `table`、带内嵌工作簿原生 `chart`、`carry` 旧稿对象迁移、CJK+Latin 盒容估算 `capacity`、一键 `record`（讲稿+证据+变更）与空占位符自动清理。
- `scripts/audit_render.py`（339 行）& `scripts/cli.py`（356 行）：独立重开 PPTX 对第 `1..N` 页同等严格审计；自动发现渲染器并原子导出 PDF/PNG 与 `contact.jpg`，校验 `pptx_sha256`/`pdf_sha256` 防陈旧预览；递归校验 JSON Schema 与异构契约，严格实行“致命硬伤才 `rc=1`，软提醒 `rc=0`”。

**适用边界与降级**：支持 `.pptx`/`.potx`/`.potm` 模板与 PDF/MD/TXT/CSV/XLSX 源材料，完全离线运行；环境缺 Office 渲染器或遇到无文本层纯扫描件且无可用 OCR 时，保留真实可编辑产物并将 `status` 诚实置为 `partial`，在 `uncertainty` 与 `limits` 如实说明。

## 三、好效果（本地真实样本与对抗验证）

> 声明：以下均为本地离线实测与自动化回归结果（非官方隐藏案例，不虚构任何平台分数，未实测平台无 Skill 基础 Agent 分差）。

| 本地验证类别 | 实测样本与条件 | 观测结果 |
| :--- | :--- | :--- |
| **合规红线体检** | `check_submission.py` 扫描 `candidates/v9/submission/` | **PASS：0 FAIL、0 WARN**（9 文件、~103.5 KB、`SKILL.md` 66 行、5 脚本全部 AST 合法且 ≤390 行） |
| **模板与工单探底** | `.potx` 转换、外部 `slide-workorder.json`、`resources.yaml` 脱敏、55 行 CSV、`\f\f` 纯扫描 PDF | 100% 准确识别 `exact=5`/`300s`/`row_count=55`/`scanned=true` 与 `new`/`inplace`/`migrate_rebuild` 三态路由，密钥零泄漏 |
| **原生创作防坑** | 四坐标修改、等比插图、深浅底原生表、内嵌工作簿原生图、`carry` 迁移 | `top`/`height` 零塌缩、图像失真 `<0.1%`、重开 PPTX 原生表与图表工作簿完整可读 |
| **对抗负例与防误杀** | 精确页数违约、零母版继承、图像拉伸 4:1、陈旧 `pptx_sha256`、封闭 Schema 越权键、`case_id` 类型错 vs 中文折行、英文断词连字符、图表单位 `%` 软告警 | **6/6 硬伤返回 `rc=1` 拦截**；中文折行与软提示全部 `rc=0` 零误杀 |
| **本地真实档案端到端** | 本地真实英文学术 PDF+模板（`a1`）、中文多报告+旧稿迁模板（`b1`）、真实扫描件（`d1`）、含原生图表与 CSV 材料旧稿（`f1`） | 4 类真实案例全链路跑通 `inspect → crop-pdf / DeckBook → audit --sync`（8/8 自动化测试通过） |
