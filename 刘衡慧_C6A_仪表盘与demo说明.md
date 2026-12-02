# 刘衡慧_C6A_仪表盘（含可交互 demo）说明

本目录即 C6A 要求的「本地网站 / 仪表盘」交付物，同时充当**可交互 demo**：双击 `index.html` 即可在本机浏览器打开，无需服务器、无需联网、无需安装依赖（数据已内联在 `dashboard-data.js` 中）。

## 文件构成

| 文件 | 作用 |
|---|---|
| `index.html` | 仪表盘主页面（KPI、19×2 挑战矩阵、缺件条形图、来源环形图、待补清单、搜索/筛选/排序、抽屉下钻、文件直达） |
| `dashboard-data.js` | 与 `刘衡慧_C6A_data/submissions.json` 同源的前端数据快照 |
| `scripts/scan_submissions.py` | 扫描交付目录、做交付项匹配与完整性校验，产出 `submissions.json` |
| `scripts/build_excel.py` | 由 `submissions.json` 生成 `刘衡慧_C6A_report.xlsx`（与网站数字同源） |
| `scripts/make_digest.py` | 生成每日摘要 Markdown |

## demo 演示路径（约 60 秒）

1. 打开 `index.html`，看顶部 KPI：15 条记录 / 9 条本机可核验提交 / 7 条完整 / 平均完整度 93%。
2. 点「来源口径」开关：切到「全部来源」与「同学提交」，观察完成率与平均完整度的变化——这是本项目的核心诚实性设计。
3. 在 19×2 矩阵里点任一挑战，右侧抽屉下钻到该挑战的文件命中明细与缺失项。
4. 用搜索框搜「C4」，再用排序切「完整度升序」，看缺件条形与待补清单联动。
5. 点文件名可直接打开本地对应交付文件。

## 口径声明

- 数据来源分两类：**同学提交**（9 条，计入统计）与**参考包/测试夹具**（6 条，默认排除，页面上以独立颜色标注）。
- `submitted_at` 由文件 mtime 近似得到（`submitted_at_approx: true`），只用于看趋势，不作精确提交时间。
- 截图见 `刘衡慧_C6A_screenshots/`，Excel 见 `刘衡慧_C6A_report.xlsx`。
