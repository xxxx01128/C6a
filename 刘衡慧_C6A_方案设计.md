# 刘衡慧_C6A_方案设计

> 挑战：C6A 提交数据仪表盘（challenge id `ch-20260717031528-w43gy7`）
> 截止：2026-12-31　｜　本文写于 2026-12-02

## 1. 目标拆解

C6A 的题面要的是「一个能管所有人作业的系统」。落到可交付、可验证的四层：

| 层 | 要求 | 本项目的落点 |
|---|---|---|
| L1 数据 | 散落提交 → 结构化 JSON/CSV | `scan_submissions.py` 扫描 + 校验，产出 `submissions.json / .csv` |
| L2 报表 | Excel 五表 + 自动生成 | `build_excel.py` 生成 `刘衡慧_C6A_report.xlsx`（7 个 Sheet） |
| L3 网站 | 可浏览、可筛选、可下钻的本地站 | `index.html` 单文件仪表盘，零依赖、双击即开 |
| L4 自动化 | 自动扫描、校验、摘要、可扩展 | 一条命令全量刷新 + 校验引擎 + 每日摘要脚本 + 配置化挑战库 |

## 2. 架构

```
桌面提交目录（…/Desktop/*_Cxx_*）
        │
        ├─① 挑战定义抽取  extract_challenges()
        │     └─ 挑战材料/*/CHALLENGE.md → 交付物表/文件名片段 → challenges.json
        │
        ├─② 扫描与归组      scan()
        │     ├─ 命名规范目录：姓名_C编号（自动识别）
        │     ├─ 规范外目录：OVERRIDES 显式登记（可审计，不靠猜）
        │     └─ 参考包/测试夹具：EXTRA_ROOTS 单独扫，打来源标签
        │
        ├─③ 必交件校验      match_required()
        │     └─ 别名表 ALIASES 把文件名映射回交付项 → missing / completeness
        │
        ├─④ 统计与洞察      summarize()
        │     └─ KPI / 分学生 / 分挑战 / 缺件聚合 / 来源构成 / 4 条带数字依据的洞察
        │
        ├─⑤ 产物分发
        │     ├─ submissions.json（+ csv）→ 数据层
        │     ├─ dashboard-data.js → 前端以 <script> 注入（file:// 无 CORS 问题）
        │     └─ report.xlsx → 离线报表
        └─⑥ 摘要           make_digest.py → 可直接发群的 Markdown 日报
```

**为什么是「一条流水线」而不是三个独立脚本**：数据口径只能有一处定义。JSON 是唯一事实源，Excel 和网站都从它派生——改口径只改一处，两边不会打架。

## 3. 技术选型

| 选择 | 备选 | 理由 |
|---|---|---|
| 纯 HTML + 原生 JS + 手写 CSS | React / Tailwind CDN / Streamlit | 评审要在**离线、没网、没 Node** 的机器上双击打开；CDN 一断全白。单文件 0 依赖最稳 |
| `dashboard-data.js`（`window.DASHBOARD_DATA=…`） | `fetch('data.json')` | `file://` 下 fetch 被 CORS 拦；`<script>` 注入不受限 |
| Python + openpyxl | pandas / xlsxwriter | 只需要写表 + 条件格式，openpyxl 够用且本机已有 |
| 文件系统 mtime 近似提交时间 | 平台 API | 本机拿不到平台提交时间；与其编造，不如标注“近似” |
| 扫描根 + 覆盖表（配置化） | 全部硬编码 | 换机器/加学生只改配置，不动逻辑（可复用性） |

## 4. 数据模型

一条记录（`submissions.json` 中的 `records[i]`）：

```json
{
  "record_id": "刘衡慧__C4A",
  "student": "刘衡慧",
  "challenge": "C4A",
  "source_type": "同学提交",
  "path": "刘衡慧_C4A_交付",
  "submitted_at": "2026-12-01T23:34:34+08:00",
  "submitted_at_approx": true,
  "file_count": 40,
  "files": [{"filename": "刘衡慧_C4A_方案设计.md", "category": "方案设计", "present": true}],
  "file_hits": {"方案设计": "刘衡慧_C4A_方案设计.md", "AI日志": "刘衡慧_C4A_AI日志.md"},
  "required_total": 6,
  "required_present": 6,
  "completeness": 1.0,
  "status": "complete",
  "missing": [],
  "has_ai_log": true
}
```

挑战定义（`challenges.json`）：

```json
{
  "id": "C6A",
  "title": "提交数据仪表盘",
  "required": [{"label": "方案设计", "required": true, "raw": "方案设计.md"}, "…"],
  "manifest_source": "CHALLENGE.md 正文文件名片段",
  "manifest_missing": false
}
```

## 5. 三个口径决策（本项目的核心判断）

1. **来源口径**：`source_type` 分四类，只有「同学提交 / 联合提交」进完成率。课程参考包（skill-explainer、wechat-doc-mapper）和 C4A 的自测夹具（韩梅梅/李雷/王五/赵六）都真实存在于磁盘上，若混算，记录数从 9 变 15、完成率虚高约 67%。
2. **时间口径**：拿不到平台提交时间，用提交单位内文件的最新 mtime，字段名直接叫 `submitted_at_approx` 并在页面标注。**宁可标注近似，也不伪造精确。**
3. **必交件口径**：优先从 `CHALLENGE.md` 的 required_deliverables 表抽；抽不到的用正文里的 `姓名_Cxx_xxx` 片段抽；两者都抽不到的挑战标 `manifest_missing`，只判「交没交」不判「交全没交全」。

## 6. 完成级别自评

| 级别 | 状态 | 证据 |
|---|---|---|
| L1 数据收集与结构化 | ✅ | `submissions.json`（15 条记录，含 files/status/missing）、`submissions.csv`、`challenges.json` |
| L2 Excel 报表 | ✅ | `刘衡慧_C6A_report.xlsx`：说明/总览/按学生/按挑战/时间线/缺失项/数据来源，条件格式标红 |
| L3 本地网站 | ✅ | `index.html`：KPI、矩阵、缺件条形、来源环形、待补清单、搜索/筛选/排序、抽屉下钻、文件直达 |
| L4 自动化 | ✅（部分） | 一键全量刷新、校验引擎、每日 Markdown 摘要、挑战/学生配置化；**未做**：实时监听文件变化、C4A 自动打分嵌入（见 AAR 的改进项） |

## 7. 已知边界

- 班级群文件不在本机，20 人口径无法本地核验。页面把「挑战库 19 项 / 已出现提交 9 项 / 10 项零提交」直接量化展示，作为缺口清单而不是藏起来。
- 必交件靠「别名 + 文件名」匹配，不是语义理解：把 `demo.mp4` 换成 `demo截图.png` 也能判到，但若命名完全跑偏会误判缺件。别名表集中在 `ALIASES`，可人工扩充。
