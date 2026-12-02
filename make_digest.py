#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
C6A —— 每日/每周提交状态摘要（Level 4 通知系统）

读取 ../刘衡慧_C6A_data/submissions.json，生成可直接发群的 Markdown 摘要：
    python make_digest.py            # 输出到 ../刘衡慧_C6A_data/每日摘要_<日期>.md
    python make_digest.py --print    # 只打印到控制台
"""
from __future__ import annotations

import argparse
import json
from datetime import datetime, timezone, timedelta
from pathlib import Path

DELIVERY = Path(__file__).resolve().parents[2]
DATA = DELIVERY / "刘衡慧_C6A_data" / "submissions.json"
TZ = timezone(timedelta(hours=8))
REAL = ("同学提交", "联合提交")
LABEL = {"complete": "✅ 完整", "partial": "⚠️ 部分", "missing": "❌ 缺失", "submitted": "📄 已提交"}


def build(payload):
    recs = payload["records"]
    real = [r for r in recs if r["source_type"] in REAL]
    s = payload["summary"]
    now = datetime.now(TZ)
    lines = [
        f"# 提交状态摘要 · {now:%Y-%m-%d}",
        "",
        f"> 自动生成于 {now:%Y-%m-%d %H:%M}　｜　扫描根 `{payload['meta']['scan_root']}`",
        "",
        "## 一屏结论",
        "",
        f"- 学生 {s['kpis']['students']} 人｜挑战定义 {s['kpis']['challenges_in_library']} 项｜已出现提交 {s['kpis']['challenges_submitted']} 项（覆盖 {s['kpis']['coverage']*100:.0f}%）",
        f"- 完整提交 {s['kpis']['complete']} 条｜平均完整度 {s['kpis']['avg_completeness']*100:.0f}%｜AI 日志覆盖 {s['kpis']['ai_log_rate']*100:.0f}%",
        "",
        "## 待补清单（按性价比排序）",
        "",
        "| 优先 | 学生 | 挑战 | 缺什么 | 补齐后 |",
        "|---|---|---|---|---|",
    ]
    todo = [r for r in real if r["missing"]]
    todo.sort(key=lambda r: ("AI日志" not in r["missing"], len(r["missing"])))
    for r in todo[:12]:
        pri = "🔴 高" if "AI日志" in r["missing"] else "🟡 中"
        miss = "、".join(r["missing"][:4]) + (f" 等 {len(r['missing'])} 件" if len(r["missing"]) > 4 else "")
        lines.append(f"| {pri} | {r['student']} | {r['challenge']} | {miss} | {(r['completeness'] or 0)*100:.0f}% → 100% |")
    if not todo:
        lines.append("| — | — | — | 当前无缺件 | — |")

    gaps = [c for c in payload["challenges"] if not any(r["challenge"] == c["id"] for r in real)]
    lines += ["", f"## 零提交挑战（{len(gaps)} 项）", "",
              "、".join(f"{c['id']} {c['title']}" for c in gaps) or "无", ""]

    lines += ["## 全班状态", "", "| 学生 | 提交 | 完整 | 平均完整度 | 缺 AI 日志 |", "|---|---|---|---|---|"]
    for b in s["by_student"]:
        lines.append(f"| {b['student']} | {b['records']} | {b['complete']} | {b['avg_completeness']*100:.0f}% | {b['ai_log_missing']} 条 |")
    lines += ["", "---", "口径：完成率只算同学提交/联合提交；提交时间为文件 mtime 近似。"]
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--print", action="store_true")
    args = ap.parse_args()
    payload = json.loads(DATA.read_text(encoding="utf-8"))
    md = build(payload)
    if args.print:
        print(md)
        return
    out = DELIVERY / "刘衡慧_C6A_data" / f"每日摘要_{datetime.now(TZ):%Y-%m-%d}.md"
    out.write_text(md, encoding="utf-8")
    print(f"[digest] -> {out}")


if __name__ == "__main__":
    main()
