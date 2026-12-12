# 学术 PPT 模板与格式适配（`academic-ppt-template-adapter`）

## 一、好任务（解决什么真实问题）
- **真实痛点**：科研人员把旧汇报稿或论文内容迁入指定学术模板（实验室/会议/答辩母版）时，并非简单换个配色。不同模板的母版版心、占位符数量、中英文字体、图表比例限制各不相同；人工逐页调整极耗时，且极易出现标题错位、正文溢出、图件拉伸、页脚丢失与导出 PDF 换行崩版。
- **基础 Agent 的常见短板**：无 Skill 的大模型常直接新建默认空白页“假装套模板”，或仅改封面与前 3 页；不探测占位符宽度就整段搬运论文，靠缩小字号硬塞或放任图-文重叠；插图同时强设宽高导致坐标轴变形；对缺失版式、缺失字体、原文未报告数值常编造交差，且无法自动绑定 `output_contract`。
- **核心交付目标**：构建一套“真母版/占位符继承 + 批量一致性 + 图表等比缩放 + 分级渲染硬审计 + 机械契约绑定”的轻量化外骨骼 Skill，输出可编辑 `.pptx`、渲染 `PDF/PNG` 预览、逐页证据映射与完整变更审计日志。

## 二、好作品（方案、流程与适用边界）
- **核心设计思路**：遵循“轻量化外骨骼 + 单一来源 + 双保险校验”架构。模型只负责主线提炼与版式映射并写出紧凑的 `slide_spec.json`；环境透视、真模板构建、等比插图、批量一致性与 `result.json` 契约绑定全部由确定性脚本机械完成。
- **文件分工**：
  - `SKILL.md`：触发条件、预算红线与提示词三段式（交付要求 / 事实边界 / 异常处理）4 步核心流水线。
  - `FORMAT.md`：`slide_spec.json` 契约、`output_contract` 四种形态兼容口径、`result.json` 状态机及最小合法调用示例。
  - `references/adaptation-rules.md`：版式角色映射、缺占位符回退阶梯、字号阶梯（正文 ≥ 14pt）与异常分流表。
  - `scripts/inspect_env.py`：透视目标模板母版/版式/占位符坐标与主题字体色、抽取旧稿文本与嵌入图片、`fc-match` 字体替换探测、论文 PDF 提取（双栏不加 `-layout`）与 `Fig.`/`Table` 编号建表。
  - `scripts/adapt_deck.py`：以目标模板原件为底本清样板页后逐页填入真实占位符、锁死等比插图与 `a:latin`/`a:ea` 字体、统一页脚页码与演讲者备注，并调用 `soffice` + `pdftoppm` 导出预览。
  - `scripts/audit_delivery.py`：执行分级硬审计（`ERROR` 拦硬伤、`WARN` 软告警防检查过度），并机械生成 `result.json`、`evidence_map.json` 与 `adaptation_report.json`。
- **依赖与运行方式**：仅依赖 Python 3 + `python-pptx`、`Pillow`、`pypdf`（以及沙盒预装的 `libreoffice`、`poppler-utils`、`fontconfig`）。无 `soffice` 时自动优雅降级为交付可编辑 `.pptx` 并标记 `status=partial`。
- **适用范围与限制**：支持“旧稿迁新模板”“论文材料套模板”“无模板规范回退”三类场景；遇到扫描件无文本层、缺图或原文未报告对照组数值时，诚实标 `partial` / `未报告` 写入 `uncertainty`，绝不伪造。

## 三、好效果（本地同输入对照证据）
- **对照方法**：使用同一套本地测试夹具（含 2 组正例 `case_migrate_pos` / `case_from_paper_pos` + 1 组 5 连雷综合反例 `case_adversarial_neg`，**⚠️ 均为本地测试样例，非官方隐藏考题**），由独立执行的“无 Skill 基线”与“加载本 Skill”在同输入下对比产物质量与可核验性（本地 Windows 环境无 `soffice`，均以无渲染降级口径实测）。
- **实测对比（本地 3 案例汇总）**：
  - **模板母版真继承率与批量一致性**：两组在 3 个案例上均实现 `100%` 母版继承与 `0.0 pt` 标题坐标极差；本 Skill 额外产出 `adaptation_report.json` 逐页继承与字体替换审计记录（基线组 `0/3`）。
  - **讲解逻辑覆盖率（`notes_slide`）**：基线组 `0.0%`（0/15 页无讲稿） → 本 Skill `100.0%`（14/14 页完整讲稿）。
  - **页级证据溯源与逐字锚点**：基线组 `0/3` 案例产出 `evidence_map.json` → 本 Skill `3/3` 案例全部产出 `evidence_map.json`，且 `14/14` 页 `verbatim_anchor` 经归一化回查原文 `100% verified`。
  - **反例拦截与诚实降级**：`audit_delivery.py` 在构造的坏产物单测中准确拦截 `MISSING_FIGURE`、`UNKNOWN_FIG_REF`、`IMAGE_DISTORTION`、`TINY_FONT`、`TEXT_IMAGE_OVERLAP` 并返回 `rc=1`；在 5 连雷反例中面对缺失字体、缺失图片与未报告对照组 p 值，100% 诚实标 `partial` 与 `未报告` 写入 `uncertainty`（0 幻觉补写），工具调用 37 次（远低于官方 64 次预算上限的 70%）。
- **版本迭代记录**：
  - `v1`：完成核心 4 步流水线与 3 个微工具脚本，通过 `check_submission.py` 轻量化瘦身门禁与本地全链路单测。
  - `v2`（依据独立评审实测反馈，只改 2 处）：① 左文右图页正文占位符因只改 `left/width` 被 `python-pptx` 清零为 `top=0, height=0`、全宽图与同页多图重叠 → 改为先读继承几何再整体写回，多图均分区域；② 渲染文本比对按空格分词导致中文正常折行被误判 `RENDER_TEXT_LOSS` → 改为去空白后 8 字符滑窗比对，同时补齐列表/JSON Schema 契约与同义字段派生、断行连字符与中文字间空格的锚点匹配。新增 16 项回归用例：v1 仅 4/16 通过，v2 16/16 通过；原 3 个 A/B 案例同输入重放 0 ERROR 无退化，且因版面塌缩产生的假溢出告警全部消失。
