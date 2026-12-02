# 刘衡慧_C6A_拿来说明

> 这个仪表盘是我自己写的还是「拿来的」？——代码自己写，思路坦率借鉴，依赖全部列出。

## 1. 依赖 / 工具清单

| 名称 | 用途 | 许可/性质 | 是否必须有 |
|---|---|---|---|
| Python 3.13.18（本机） | 运行扫描、Excel、摘要脚本 | 标准运行时 | 是（仅重跑数据时需要） |
| openpyxl 3.1.5 | 生成 `.xlsx`、条件填色、冻结窗格 | MIT | 是（仅 Excel） |
| Edge（无头模式） | 截取网站运行截图 | 本机浏览器 | 否（只用于交付截图） |
| 豆包 Agent（本地电脑模式） | 代码实现、排版、截图与文档撰写的主力 | 字节跳动 | 是（AI 协作主体，见 AI日志） |
| 原生 HTML/CSS/JS | 仪表盘前端 | 浏览器内置 | 是 |

**没有使用的**：Tailwind CDN、Chart.js、React/Vue、Streamlit、Flask、pandas。原因是评审环境可能断网/无 Node，单文件零依赖最稳；图表全部用 CSS 条形 + SVG 手绘，不引第三方。

## 2. 代码归属

| 文件 | 来源 | 说明 |
|---|---|---|
| `scripts/scan_submissions.py` | 自写 | 扫描、抽取、校验、统计、洞察生成，约 500 行 |
| `scripts/build_excel.py` | 自写 | 7 Sheet Excel，约 350 行 |
| `scripts/make_digest.py` | 自写 | Markdown 日报，约 100 行 |
| `index.html` | 自写 | 单文件仪表盘，约 900 行（含 CSS） |
| `dashboard-data.js` | 脚本生成 | `window.DASHBOARD_DATA = {...}`，每次扫描重写 |

## 3. 借鉴了什么

| 借鉴对象 | 借鉴内容 | 我怎么处理的 |
|---|---|---|
| `挑战材料/挑战_C6A…/CHALLENGE.md` 的「数据模型参考」 | 提交记录 / 挑战要求两个 JSON Schema 的字段设计 | 字段名沿用（`student` / `challenge` / `files` / `status` / `completeness` / `missing`），额外加 `source_type`、`submitted_at_approx`、`file_hits` 三个字段 |
| C4A 挑战的评审维度 | 「缺 AI 日志 = 红旗」的判定 | 在记录里直接落成 `has_ai_log` 布尔字段，并用于待补清单排序 |
| 前几个交付目录（C4A/C4B/C5A）的文档结构 | 方案设计/教学说明/AAR/AI日志/拿来说明 的写法 | 结构沿用，内容按本项目重写 |
| `nielsen` 的可视化常识 | 状态用色（绿/黄/红/灰）、单一主指标 | 直接体现在配色与 KPI 卡上，无版权问题 |

## 4. 数据来源

- **真实本地数据**：桌面上的 9 个交付目录（`刘衡慧_C4A_交付`、`刘衡慧_C4B_交付`、`C2A_C9_交付`、`C3C_刘衡慧_赵艺涵_交付` 等），文件一切按原样读取，不复制、不改名。
- **挑战定义**：`桌面/挑战材料/挑战_C6A…` 等 19 个资料包中的 `CHALLENGE.md`，由脚本自动抽取交付物清单。
- **不计分类数据**：`C4A_work/真实样本` 下的两个课程参考技能包（skill-explainer、wechat-doc-mapper）、`C4A_work/_verify_extract/.../tests/fixtures` 下的 5 个自测样本（韩梅梅/李雷/王五/赵六/张三）。这些**在页面上单独标色、默认不计入完成率**。
- **没有编造任何一条提交记录。**

## 5. 隐私与边界

- 页面里的「在资源管理器中打开」链接是本地 `file://` 路径，帖子只在自己电脑上打开时才有效，外传后失效。
- Excel/JSON 里出现的绝对路径仅限本机（`C:\Users\…\Desktop`），拿去公开展示前建议把 `scan_root` 换成相对说明。
