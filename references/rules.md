# 学术 PPT 模板适配与核验规则（`references/rules.md`）

本文档沉淀 `academic-ppt-template-adapter` 的可复用规则，供制作与自查时按需查阅。

---

## 一、模板母版与版式适配规则
1. **真继承原则**：始终基于目标模板文件构建（`Book(template_path)` + `book.page(sample_no, auto=True, number=page_no)`），严禁新建默认空白 `Presentation()` 伪套模板或仅改前 3 页。
2. **样页与槽位边界**：`sample_hints` 的 `keep` / `folios` / `region` / `review` 仅对当前样页有效，禁止跨样页复用形状 ID；优先填真实空占位符（`book.slot(s, "body" | "table" | "picture")`），修改坐标时用 `frame(ph)` 读出有效四元组后经 `move(ph, box)` 整体写回，防止 `python-pptx` 清零塌缩。
3. **图表与旧稿对象**：原图经 `picture(s, path, box)` 锁定纵横比等比居中，保留坐标轴、图例与分图标记；旧稿原生表格、组合图形与内嵌图表优先用 `carry(...)` 迁移，纠错时同步 `chart.replace_data(data)` 更新内嵌工作簿。
4. **字体与可读性**：中英文混排同时绑定 `a:latin` 与 `a:ea`；正文字号保持投影可读，遇溢出先精简重复措辞并将解释移入演讲备注，严禁缩字塞满或删除原始数据消告警。

---

## 二、输出契约与诚实降级规则
1. **契约兼容**：兼容开放对象契约、列表契约、`fields` 列表/字典与标准 JSON Schema（`required` / `properties`）；封闭契约禁止使用 `--sync` 往顶层注入额外键。
2. **状态机语义**：
   - `success`：可编辑 `.pptx` 通过 `audit`（0 errors）、真实继承母版、图件零畸变，且完成独立 `PDF/PNG` 渲染（三方页数一致且磁盘文件存在）；
   - `partial`：已交付可编辑 `.pptx`，但存在缺 LibreOffice/Poppler、无图环境、扫描件无文本层或原文未报告指标等局限，须在 `uncertainty` 与 `limits` 写明；
   - `failed`：无法产出有效 `.pptx` 或存在未解决硬错误。
3. **严分三类缺失**：明确区分“原文未报告（not reported）”、“实验未测（not tested）”与“当前环境无读取/视觉能力（unverified）”，禁止相互混用或脑补数据。

---

## 三、科研证据锚点与视觉终检规则
1. **数字与表头核对**：数字密集页先读 `work/layout-*.txt` 整行与列标题，防止跨列串行；比较指标必须保留对照组、样本量、原始数值与单位，区分绝对百分点与相对变化。
2. **结构化锚点**：在开放契约下为关键数据点提供 `checks=[{file, page, ref, row, column, value, unit}]`，推算值另标 `kind="derived"` 与 `calculation`。
3. **视觉终检 3 项必查**（基于 `work/contact.jpg` 与 `preview/slide-*.png`；无图环境标明视觉未核）：
   - 封面与收尾无样板残字（如 `替换...`、`Example`）及稀疏空洞页，页码与固定装饰连续；
   - 每张图件的坐标轴、图例、分图标记及工作簿系列名与正文/讲稿指向同一对象；
   - 无文字/图片压线出框或重叠遮挡，且口播不夸大未报告或有条件限制的数据。
