# 学术 PPT 模板与格式适配规则手册

本手册供 Step 2 设计 `slide_spec.json` 与 Step 3/4 排查问题时按需查阅。

---

## 一、版式角色映射与缺占位符回退阶梯

根据 `env_profile.json` 中的 `layouts[]` 匹配最合适的 `layout_index`：

| 页面角色（`role`） | 首选版式特征 | 缺省安全回退 |
| :--- | :--- | :--- |
| `title`（封面） | 含 `CENTER_TITLE` + `SUBTITLE`（通常 `layout_index=0`） | 取首个含 `TITLE` 占位符版式，居中副标题 |
| `section`（过渡节） | 名称含 `Section` / `节标题` | 回退 `title` 版式并保留简洁副标题 |
| `content`（单栏/图文） | 含 `TITLE` + `BODY/OBJECT`（通常 `layout_index=1`） | 缺 `BODY` 时在标题下方安全版心创建文本框并记 `warn` |
| `two_col`（两栏对比） | 含 2 个 `BODY/OBJECT` 占位符 | 回退 `content` 版式（左文右图或分段列表） |
| `blank`（纯图/大表） | 名称含 `Blank` / `Title Only` | 取占位符最少的内容版式 |

---

## 二、字号与间距阶梯（防压缩不可读）

- **封面主标题**：28–40 pt（继承模板优先）；**内容页标题**：22–28 pt。
- **核心主张（`claim`）**：16–18 pt 加粗，置于正文首段或紧邻标题下方。
- **正文要点（`bullets`）**：**最低不低于 14 pt**（硬审计 `< 12 pt` 报 `[ERROR]`，`12–13.9 pt` 报 `[WARN]`）。每页要点建议 ≤ 4 条、每条 ≤ 25 字；超长内容必须精简或移入演讲者备注 `notes`，禁止靠缩小字号硬塞。
- **图注（`caption`）**：11–13 pt，紧贴图片下方，不压占页脚区（底部保留至少 36 pt 安全区）。

---

## 三、中英文字体安全搭配与 `fc-match` 日志

1. `adapt_deck.py` 会同时写入西文字体（`a:latin`）与东亚中文字体（`a:ea`），防止中英文混排时出现方框、字距突变或 PDF 导出高度漂移。
2. 优先沿用模板主题字体；若 `env_profile.json` 显示 `fc-match` 发生替换（如缺失商业字体 `Microsoft YaHei` / `Calibri`），自动记录到 `adaptation_report.json` 的 `font_substitutions` 并选用环境可用组合（Linux 沙盒常见：`Noto Sans CJK SC` / `WenQuanYi Zen Hei` + `DejaVu Sans` / `Liberation Sans`）。

---

## 四、异常处理与降级分流表

| 异常场景 | 判定级别 | 处理策略与状态 |
| :--- | :---: | :--- |
| 无 `template.pptx` 文件（仅规范文本） | `WARN` | 启用内置 16:9 标准学术母版，按规范设色设字，诚实记 `template_mode=fallback_blank` |
| 目标模板缺双栏/图片占位符 | `WARN` | 降级至 `Title and Content` 或安全版心容器，记录 `placeholder_fallback` |
| 文本框估算溢出或渲染丢字 | `ERROR/WARN` | 精简要点、拆分页面或将细节移入 `notes` 后重跑（最多 2 轮） |
| 图片路径缺失或无法读取 | `ERROR/partial` | 绝不伪造替代图；若 2 轮内无法补齐，标 `status=partial` 并写入 `uncertainty` |
| 源材料未报告某对照组数值/p值 | 事实边界 | 正文与 `uncertainty` 明确标注 `未报告`，禁止推断补全 |
| 无 `soffice` / `pdftoppm` 环境 | `WARN` | 交付可编辑 `slides.pptx`，标 `render_available=false`、`status=partial` |
| 接近 `780s` 或修复超 2 轮 | 预算保护 | 保留当前最佳可编辑产物，诚实写入 `limits` 后立即收尾交付 |
