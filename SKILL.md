---
name: academic-ppt-template-adapter
description: 面向学术 PPT 模板与格式适配的轻量化工作流：将现有旧演示稿或科研论文真实套入目标母版/版式/占位符，保证字体层级、图表等比不畸变、全册批量一致、页级证据溯源与可复核 PDF/PNG 导出。适用于“学术PPT模板适配”“迁到新模板”“套模板”“版式约束”“批量一致性”及含 /input/case.json 与 template.pptx 的任务。
---

# 学术 PPT 模板与格式适配（轻量化外骨骼工作流）

## 前置约定与禁止行为
- 执行前先读同目录 `FORMAT.md`；临时文件放 `/app/work`，最终交付放 `/app/output/`（优先遵循 `/input/case.json` 指定路径）。
- **禁止行为**：禁止新建空白 `Presentation()` 伪套模板或只改封面与前三页；禁止同时强设图片宽高导致拉伸变形；禁止靠把正文字号压到 `<14pt` 硬塞溢出；禁止在真实 BODY 占位符里重复手加 `"• "`；禁止脑补原文未报告数值或跳过渲染校验谎报 `success`。

## 步骤 1：零依赖探底与 PDF 分流复用
- **交付要求**：运行 `python3 <skill_dir>/scripts/template_tool.py inspect --input /input --work /app/work`，一次性获取 `case_id`、受众/时长/页数上限、`output_contract` 必填键、目标模板全部母版/版式/占位符几何坐标、缺失字体、旧稿逐页内容（含表格与嵌入媒体）以及源论文页数与中英文 `Fig./Table/图/表` 编号。
- **事实边界（复用 `pdf-skill` 分流原则）**：真实读取源 PDF，按需直接调用沙盒预装工具——正文/表格用 `pdftotext`（双栏勿加 `-layout`）或 `pdfplumber`；论文原图用 `pdfimages -png paper.pdf /app/work/fig` 抽取；矢量图或公式用 `pdftoppm -png -r 150` 渲染指定页后按需裁图；扫描件（`scanned_or_empty=true`）调用 OCR 或诚实标 `partial`。
- **异常处理**：模板名不含 `template` 时以 `inspect_report.json` 的 `all_pptx` 为准；原文未报告指标或缺失图件立即登记至 `uncertainty`，绝不猜数。

## 步骤 2：直接 `python-pptx` 真模板适配与批量一致
- **交付要求**：
  - 以目标 `template.pptx` 为底本（清除样板页的 `sldIdLst` 与对应关系，100% 保留母版、全部版式、主题色与页脚）逐页调用真实 `slide_layouts` 建页；若存在 `starting_deck.pptx` 则全册逐页迁入，无旧稿则按“问题→方法→关键证据→结果→局限/结论”组织主线。
  - 优先写入真实标题/正文/两栏/图片占位符；修改占位符几何时先读出 `left/top/width/height` 四项再整体写回防清零塌缩；按需用 `add_table` 呈现数据表；图片按容器锁定纵横比等比缩放（单传 `width` 或按像素比算 `width/height`）；中英文混排同时设置 `a:latin` 与 `a:ea` 字体；每页写 80–150 字演讲备注、统一页脚/页码与全册标题位置，并同步产出 `/app/output/slides.pptx` 与 `/app/output/result.json`（含页级 `evidence_map` 四要素与 `change_records`）。
- **事实边界**：每条定量结论保留原始数值、原单位、对照组与限定条件；图表编号 100% 对应源材料，区分实验数据与示意图。
- **异常处理**：模板缺目标版式/占位符时选用最相近版式或安全版心容器并记入 `change_records`；正文超长时精简要点或移入讲稿，不压字号。

## 步骤 3：确定性渲染与模板适配分级审计（≤2 轮）
- **交付要求**：运行 `python3 <skill_dir>/scripts/template_tool.py audit --input /input --output /app/output --work /app/work`。
- **事实边界**：脚本自动调用 `soffice` + `pdftoppm` 导出标准预览 `preview/preview.pdf` 与 `preview/slide-01.png`，硬校验 `.pptx` 有效性、页数上限、**真母版继承**、**图片纵横比误差 ≤5%**、`case_id` 与全部 `output_contract` 顶层键齐全，以及 `status=="success"` 时三方页数一致与预览文件存在。
- **异常处理**：仅退出码非 0（致命 `[ERROR]`）时定向修复并重跑，**最多 2 轮**；`[WARN]`（偏密、缺备注、缺字体、标题位波动等）仅作软提示不硬拦；2 轮后仍受限或无渲染工具时诚实标 `status: "partial"` 并将原因写入 `uncertainty` 与 `limits` 立刻落盘。

## 步骤 4：聚焦语义复核与预算收口
- **交付要求**：交付前快速核对 4 类高发错位：① 主体与对照组归属；② 比较方向（升/降、相对/绝对差值）；③ 限定词强度（相关性/样本条件/局限性）；④ 图号、数值与渲染页是否与 `result.json` 自洽。
- **事实边界**：尽早保存可用版本，单案控制在 ≤45 次请求、≤600 秒内收口交付。
