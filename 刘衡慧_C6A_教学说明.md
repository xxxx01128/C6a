# 刘衡慧_C6A_教学说明

> 怎么装、怎么跑、怎么更新数据、怎么加人加挑战。全流程一条命令，不需要 Node、不需要联网。

## 0. 你会拿到什么

```
刘衡慧_C6A_交付/
├─ 刘衡慧_C6A_方案设计.md        架构 / 选型 / 数据模型 / 口径决策
├─ 刘衡慧_C6A_教学说明.md        本文
├─ 刘衡慧_C6A_AAR.md            复盘
├─ 刘衡慧_C6A_AI日志.md          AI 使用全过程（评审必看）
├─ 刘衡慧_C6A_拿来说明.md        依赖/工具/参考
├─ 刘衡慧_C6A_report.xlsx        Excel 报表（7 个 Sheet）
├─ 刘衡慧_C6A_data/              结构化数据 + 每日摘要
│   ├─ challenges.json           挑战定义库（19 项，从 CHALLENGE.md 自动抽）
│   ├─ submissions.json          提交记录（唯一事实源）
│   ├─ submissions.csv           扁平表
│   ├─ summary.json              KPI / 分组 / 洞察
│   └─ 每日摘要_2026-12-02.md    可直接发群的日报
├─ 刘衡慧_C6A_dashboard/
│   ├─ index.html                仪表盘（双击即开）
│   ├─ dashboard-data.js         数据注入脚本（由扫描自动生成）
│   └─ scripts/
│       ├─ scan_submissions.py   扫描 + 校验 + 统计（L1/L4）
│       ├─ build_excel.py        Excel 生成（L2）
│       └─ make_digest.py        每日摘要（L4）
└─ 刘衡慧_C6A_screenshots/       运行截图
```

## 1. 环境要求

- Windows / macOS / Linux 均可；**Python 3.9+**（本机 3.13.18）
- 只有生成 Excel 需要 `openpyxl`：`pip install openpyxl`（本机已是 3.1.5）
- 网站不需要任何依赖，任何现代浏览器直接打开

## 2. 三步跑起来

```powershell
cd 刘衡慧_C6A_交付\刘衡慧_C6A_dashboard\scripts

# ① 扫描桌面提交目录 → 生成 JSON/CSV/summary + 注入网站数据
python scan_submissions.py

# ② 生成 Excel 报表
python build_excel.py

# ③ 生成可直接发群的每日摘要
python make_digest.py
```

然后**双击** `刘衡慧_C6A_dashboard/index.html` 即可。无服务、无端口、无 CORS 问题。

只想看看数据对不对、不写文件：

```powershell
python scan_submissions.py --check
```

## 3. 数据怎么更新

- **换一台机器/换一个根目录**：`python scan_submissions.py --root "D:\提交归档"`
- **新增一个同学**：把他的交付目录按 `姓名_C编号_交付` 命名放进根目录即可，下次扫描自动出现。命名不规范就加到 `scan_submissions.py` 的 `OVERRIDES`（一行，写清学生和编号）。
- **新增一个挑战**：把挑战资料包放进 `根目录/挑战材料/`，保持 `挑战_C编号 标题_xxxxxx_完整资料` 的目录名，扫描会从 `CHALLENGE.md` 自动抽交付物清单；抽不到就在 `ALIASES` 里补别名。
- 每次 `scan_submissions.py` 都会重写 `dashboard-data.js`，**刷新网页即最新**，不用改 HTML。

## 4. 网站怎么用

| 想要 | 怎么做 |
|---|---|
| 看某人某挑战的明细 | 点矩阵里那一格，右侧抽屉展开：必交件逐项 ✅/❌、文件清单、路径、直达链接 |
| 只看同学提交 vs 含测试样本 | 右上角两个按钮切换（口径可见，混算会让完成率虚高） |
| 快速定位缺件 | 「待补清单」按性价比排序：缺 AI 日志的排最前 |
| 找某个文件 | 搜索框支持学生/挑战/文件名/路径 |
| 排序 | 表格上方「按时间 / 按完整度 / 按挑战」 |
| 分享某个视图 | URL 加 hash：`index.html#challenge=C6A`、`#student=刘衡慧`、`#scope=all` |

## 5. 截图笔记（截图里能看到什么）

| 图 | 说明 |
|---|---|
| `01-总览.png` | 首页全貌：KPI 条、四条洞察、19×2 矩阵、缺件条形、来源环形、待补清单 |
| `02-学生详情.png` | 点学生后的抽屉：该生全部提交与状态 |
| `03-挑战详情.png` | 点某一格后的抽屉：必交件逐项核对 + 文件直达 |
| `04-含参考样本.png` | 切到「含参考包/测试样本」口径，来源构成与完成率随之变化 |

## 6. 常见问题

- **页面空白**：确认 `dashboard-data.js` 与 `index.html` 在同一目录；用浏览器打开（不要用记事本）。
- **Excel 打不开/乱码**：用 Excel 或 WPS 打开；CSV 是 UTF-8-BOM，Excel 双击不乱码。
- **缺件判定不对**：90% 是命名不含交付项关键词。打开 `scan_submissions.py` 的 `ALIASES` 加一个别名，重跑即可。
- **时间列看着不对**：那是文件 mtime 近似值，不是平台提交时间——页面和 Excel 都标注了「近似」。
