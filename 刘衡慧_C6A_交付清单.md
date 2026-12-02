# 刘衡慧_C6A_交付清单

> C6A 提交数据仪表盘 · 全部交付物一览（每一项都能打开验证）

## 一、按题面要求核对

| 题面要求的交付物 | 对应文件/目录 | 状态 |
|---|---|---|
| `姓名_C6A_方案设计.md` | `刘衡慧_C6A_方案设计.md` | ✅ 架构 / 选型 / 数据模型 / 三个口径决策 |
| `姓名_C6A_data/` | `刘衡慧_C6A_data/` | ✅ `challenges.json`、`submissions.json`、`submissions.csv`、`summary.json`、每日摘要 |
| `姓名_C6A_dashboard/` | `刘衡慧_C6A_dashboard/` | ✅ `index.html` + `dashboard-data.js` + `scripts/` 三个脚本 |
| `姓名_C6A_report.xlsx` | `刘衡慧_C6A_report.xlsx` | ✅ 7 Sheet：说明/总览/按学生/按挑战/时间线/缺失项/数据来源 |
| `姓名_C6A_screenshots/` | `刘衡慧_C6A_screenshots/` | ✅ 4 张：总览、学生详情、挑战详情、全量来源口径 |
| `姓名_C6A_教学说明.md` | `刘衡慧_C6A_教学说明.md` | ✅ 安装 / 运行 / 更新数据 / 加人加挑战 / FAQ |
| `姓名_C6A_AAR.md` | `刘衡慧_C6A_AAR.md` | ✅ 含 3 条失败经验 + 5 项可执行改进 |
| `姓名_C6A_AI日志.md`（必须） | `刘衡慧_C6A_AI日志.md` | ✅ 9 轮真实迭代记录，含被打回的版本 |
| `姓名_C6A_拿来说明.md` | `刘衡慧_C6A_拿来说明.md` | ✅ 依赖清单 / 代码归属 / 借鉴来源 / 数据来源 |

## 二、怎么最快验证（60 秒）

1. 双击 `刘衡慧_C6A_dashboard/index.html` → 看到 KPI、19×2 矩阵、缺件条形、来源环形、待补清单。
2. 点矩阵任意一格 → 右侧抽屉列出该挑战必交件逐项 ✅/❌ 与实际文件。
3. 点右上角「含参考包/测试样本」→ 来源构成从 9 条变 15 条，完成率随之变化（口径可见）。
4. 打开 `刘衡慧_C6A_report.xlsx` → 「总览」矩阵带色块，「缺失项」整表红底。
5. 命令行重跑一条：`python 刘衡慧_C6A_dashboard/scripts/scan_submissions.py` → 数据全量刷新。

## 三、关键数字

- 挑战定义库 19 项（全部由 `CHALLENGE.md` 自动抽取，0 项人工补录）
- 提交记录 15 条（同学提交 9 / 参考包 2 / 测试夹具 4），默认完成率只算前 9 条
- 完整提交 7 条，平均完整度 93%，AI 日志覆盖 100%
- 扫描文件 480 个；全流程 3 条命令 < 5 秒

## 四、目录结构

```
刘衡慧_C6A_交付/
├─ 刘衡慧_C6A_方案设计.md
├─ 刘衡慧_C6A_教学说明.md
├─ 刘衡慧_C6A_AAR.md
├─ 刘衡慧_C6A_AI日志.md
├─ 刘衡慧_C6A_拿来说明.md
├─ 刘衡慧_C6A_交付清单.md          ← 本文件
├─ 刘衡慧_C6A_report.xlsx
├─ 刘衡慧_C6A_data/
│   ├─ challenges.json  submissions.json  submissions.csv  summary.json
│   └─ 每日摘要_2026-12-02.md
├─ 刘衡慧_C6A_dashboard/
│   ├─ index.html  dashboard-data.js
│   └─ scripts/scan_submissions.py  build_excel.py  make_digest.py
└─ 刘衡慧_C6A_screenshots/
    ├─ 01-总览.png  02-学生详情.png  03-挑战详情.png  04-含参考样本.png
```



