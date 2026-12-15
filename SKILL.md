---
name: academic-ppt-template-adapter
description: 将科研旧稿或论文迁入指定 PPT 模板，处理真实母版、版式、占位符、图表比例、全册一致性、证据映射与 PDF/PNG 导出。适用于套模板、学术汇报换版和批量格式适配。
---

# 学术 PPT 模板与格式适配

1. 读 /input/task.md、case.json 和实际材料。以题目指定的受众、时间、页数、文件名和契约为准。设 S 为本 SKILL.md 所在目录，执行
   `python3 "$S/scripts/template_tool.py" inspect --input /input --work /app/work`。
   先读 /app/work/author.json。layouts 每行依次为母版索引、版式索引、名称、占位符类型。核对模板与旧稿，逐页记录保留、合并或重排的去向。按需从 inspect_report.json 读取具体坐标、字体与关系。全文核对原稿和论文的冲突，写入 uncertainty。
2. 让听众看清研究问题、方法、对照、结果与局限。每页标题表达能由该页证据支持的主张。结果保留对象、条件、原单位和比较方向，区分百分比与百分点。先找会改变结论的关键对照、失败条件和机制证据，为它们留出版面，再压缩重复实验。原图缺失或标签不清时用原文数据重建可编辑表格并标来源，不猜数字。讲稿解释推理，流程日志和缺字段说明留在结果文件。
   PDF 正文用 pdftotext 或 pdfplumber，原图用 pdfimages，矢量图和公式用 pdftoppm 定页渲染后裁取并保留轴、单位和图例。扫描件需 OCR 复核或说明限制。
3. 直接用 python-pptx 打开目标模板，清掉样板页，保留母版与主题。按 master_index、layout_index 逐页建页，优先填真实占位符，等比放图，原生制表。按版式统一标题、主题色、正文字级、间距和页码。长文提炼或移入备注，缺版式用近似版式或安全版心并记原因。按需查 FORMAT.md 示例。
4. 尽早保存可编辑稿和诚实的 partial 结果至 /app/output。逐页记录主张、来源定位、旧页去向、图表编号与修改理由。执行
   `python3 "$S/scripts/template_tool.py" audit --input /input --output /app/output --work /app/work`。
   读 audit_report.json，核对预览逐页的遮挡、断行、字体替换、图例、数值、页序。对照原文复查限定词、显著性和证据定位。优先修复具体出错页，改稿后重导。警告需判断，不能据此自动删内容。
5. 按本次真实导出填写路径和页数，更新 result.json。完整交付且复核通过才报 success；缺失或无法核实写 partial、uncertainty 与 limits，无有效稿报 failed。仅改 JSON 后可用 audit --reuse-preview 核验同一稿件的导出。预算为 64 次模型请求、900 秒，每次响应含推理不超过 16384 tokens。
