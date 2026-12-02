#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
C6A —— Excel 报表生成器（Level 2）

读取 ../刘衡慧_C6A_data/submissions.json，输出 刘衡慧_C6A_report.xlsx：
    说明 / 总览 / 按学生 / 按挑战 / 时间线 / 缺失项 / 数据来源

约定：所有数字都从 JSON 算出来，不手填；颜色规则与网站一致
    ✅ 完整=绿 / ⚠️ 部分=黄 / ❌ 未交全=红 / — 无记录=灰
"""
from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

DELIVERY_DIR = Path(__file__).resolve().parents[2]
DATA = DELIVERY_DIR / "刘衡慧_C6A_data" / "submissions.json"
OUT = DELIVERY_DIR / "刘衡慧_C6A_report.xlsx"

NAVY = "1F2A44"
INK = "333333"
GREEN = PatternFill("solid", fgColor="D8F3DC")
YELLOW = PatternFill("solid", fgColor="FFF3BF")
RED = PatternFill("solid", fgColor="FFD8D8")
GRAY = PatternFill("solid", fgColor="EDEFF3")
BLUE = PatternFill("solid", fgColor="E7EDFB")
HEAD = PatternFill("solid", fgColor=NAVY)
WHITE_BOLD = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9DCE3"), right=Side(style="thin", color="D9DCE3"),
              top=Side(style="thin", color="D9DCE3"), bottom=Side(style="thin", color="D9DCE3"))

STATUS_LABEL = {"complete": "✅ 完整", "partial": "⚠️ 部分", "missing": "❌ 缺失", "submitted": "📄 已提交"}
STATUS_FILL = {"complete": GREEN, "partial": YELLOW, "missing": RED, "submitted": BLUE}


def style_header(ws, row=1, ncol=8):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center" if c > 1 else "left", vertical="center")
        cell.border = THIN


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def title(ws, text, sub=""):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=15, color=NAVY)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(size=9, color="7A7F8C")
    ws.sheet_view.showGridLines = False


def main():
    payload = json.loads(DATA.read_text(encoding="utf-8"))
    records = payload["records"]
    challenges = {c["id"]: c for c in payload["challenges"]}
    summary = payload["summary"]
    kpi = summary["kpis"]
    cids = summary["challenge_ids"]
    students = summary["students"]
    real = [r for r in records if r["source_type"] in ("同学提交", "联合提交")]
    others = [r for r in records if r["source_type"] not in ("同学提交", "联合提交")]

    wb = Workbook()

    # ---------------- 说明 ----------------
    ws = wb.active
    ws.title = "说明"
    title(ws, "Elite 20 提交数据仪表盘 · Excel 报表",
          f"生成时间 {summary['generated_at']}　｜　扫描根 {summary['scan_root']}　｜　由 build_excel.py 自动生成，请勿手改")
    rows = [
        ("数据口径", ""),
        ("① 来源口径", "只有「同学提交 / 联合提交」计入完成率；「课程参考包 / 测试夹具」只展示、不计分。"),
        ("② 时间口径", "提交时间 = 该提交单位内文件的最新修改时间（mtime），是近似值，不是平台提交时间。"),
        ("③ 必交件口径", "来自 挑战材料/*/CHALLENGE.md 的交付物清单；文档无清单的挑战只判「是否提交」。"),
        ("", ""),
        ("工作表", ""),
        ("总览", "学生 × 挑战 状态矩阵 + 完成率统计"),
        ("按学生", "每条提交的明细（状态/完整度/必交件/文件数/缺件/路径）"),
        ("按挑战", "每个挑战的提交人数、平均完整度、缺件汇总"),
        ("时间线", "按提交时间倒序的全部记录"),
        ("缺失项", "所有未交全的条目，红底标注缺什么"),
        ("数据来源", "四类来源的记录数与不计分记录清单（口径可见）"),
        ("", ""),
        ("环境", "Python 3.13 + openpyxl 3.1.5；数据由 scan_submissions.py 生成，Excel 由本脚本生成"),
    ]
    r = 4
    for k, v in rows:
        ws.cell(row=r, column=1, value=k).font = Font(bold=bool(k and not v == ""), color=NAVY if k else INK)
        ws.cell(row=r, column=2, value=v).font = Font(size=10, color=INK)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 22 if v else 12
        r += 1
    widths(ws, {"A": 16, "B": 30, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 16})

    # ---------------- 总览 ----------------
    ws = wb.create_sheet("总览")
    title(ws, "总览：学生 × 挑战 矩阵", f"共 {kpi['students']} 名学生、{kpi['challenges_in_library']} 个挑战定义、{kpi['records_real']} 条同学提交")
    kpis = [
        ("学生数", kpi["students"]), ("挑战定义数", kpi["challenges_in_library"]),
        ("已提交挑战", kpi["challenges_submitted"]), ("提交记录", kpi["records_real"]),
        ("完整提交", kpi["complete"]), ("平均完整度", kpi["avg_completeness"]),
        ("AI日志覆盖率", kpi["ai_log_rate"]), ("挑战覆盖率", kpi["coverage"]),
    ]
    for i, (k, v) in enumerate(kpis):
        col = 1 + (i % 4) * 2
        row = 4 + (i // 4) * 2
        c1 = ws.cell(row=row, column=col, value=k)
        c1.font = Font(size=9, color="7A7F8C")
        c2 = ws.cell(row=row, column=col + 1, value=round(v, 2) if isinstance(v, float) else v)
        c2.font = Font(size=14, bold=True, color=NAVY)
        if k in ("平均完整度", "AI日志覆盖率", "挑战覆盖率"):
            c2.number_format = "0%"

    head_row = 9
    ws.cell(row=head_row, column=1, value="学生 / 挑战")
    for j, cid in enumerate(cids, start=2):
        c = ws.cell(row=head_row, column=j, value=cid)
        c.alignment = Alignment(horizontal="center")
    ws.cell(row=head_row, column=len(cids) + 2, value="完整率")
    ws.cell(row=head_row, column=len(cids) + 3, value="AI日志")
    style_header(ws, head_row, len(cids) + 3)

    rec_map = {(r["student"], r["challenge"]): r for r in real}
    for i, s in enumerate(students, start=1):
        ws.cell(row=head_row + i, column=1, value=s).font = Font(bold=True, color=NK if False else INK)
        complete = checked = 0
        log_ok = 0
        for j, cid in enumerate(cids, start=2):
            rec = rec_map.get((s, cid))
            cell = ws.cell(row=head_row + i, column=j)
            if not rec:
                cell.value = "—"
                cell.fill = GRAY
                cell.font = Font(size=10, color="9AA0AC")
            else:
                cell.value = STATUS_LABEL[rec["status"]]
                cell.fill = STATUS_FILL[rec["status"]]
                cell.font = Font(size=9, color=INK)
                if rec["required_total"]:
                    checked += 1
                    complete += rec["status"] == "complete"
                log_ok += rec["has_ai_log"]
            cell.alignment = Alignment(horizontal="center")
            cell.border = THIN
        ws.cell(row=head_row + i, column=len(cids) + 2,
                value=f"{complete}/{checked}" if checked else "—").alignment = Alignment(horizontal="center")
        ws.cell(row=head_row + i, column=len(cids) + 3,
                value="✅" if log_ok else "❌").alignment = Alignment(horizontal="center")
        ws.row_dimensions[head_row + i].height = 24

    foot = head_row + len(students) + 2
    ws.cell(row=foot, column=1, value="图例").font = Font(bold=True, color=NAVY)
    for i, (st, txt) in enumerate([("complete", "✅ 完整（必交件齐全）"), ("partial", "⚠️ 部分（有提交但缺件）"),
                                   ("missing", "❌ 缺失（目录为空）")]):
        c = ws.cell(row=foot + i + 1, column=1, value=txt)
        c.fill = STATUS_FILL[st]
        c.font = Font(size=10)
    ws.cell(row=foot + 4, column=1, value="— 表示该学生没有这个挑战的提交记录").font = Font(size=9, color="7A7F8C")
    ws.freeze_panes = ws.cell(row=head_row + 1, column=2)
    widths(ws, {"A": 20, **{get_column_letter(i): 11 for i in range(2, len(cids) + 4)}})

    # ---------------- 按学生 ----------------
    ws = wb.create_sheet("按学生")
    title(ws, "按学生：每条提交的明细")
    header = ["学生", "挑战", "挑战名称", "状态", "完整度", "必交件", "文件数", "提交时间(近似)", "缺失交付项", "路径"]
    ws.append([])  # 占位，row 2 空
    ws.append(header)
    style_header(ws, 3, len(header))
    row = 4
    for s in students:
        rs = sorted([r for r in real if r["student"] == s],
                    key=lambda r: (int(re.sub(r"[^0-9].*$", "", r["challenge"][1:])), r["challenge"]))
        for rec in rs:
            ws.cell(row=row, column=1, value=s).font = Font(bold=True)
            ws.cell(row=row, column=2, value=rec["challenge"])
            ws.cell(row=row, column=3, value=challenges[rec["challenge"]]["title"])
            st = ws.cell(row=row, column=4, value=STATUS_LABEL[rec["status"]])
            st.fill = STATUS_FILL[rec["status"]]
            st.alignment = Alignment(horizontal="center")
            c = ws.cell(row=row, column=5, value=rec["completeness"])
            c.number_format = "0%"
            c.alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=6, value=f"{rec['required_present']}/{rec['required_total']}").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=7, value=rec["file_count"]).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=8, value=(rec["submitted_at"] or "").replace("T", " ")[:19])
            ws.cell(row=row, column=9, value=" / ".join(rec["missing"]) or "—")
            ws.cell(row=row, column=10, value=rec["path"])
            if rec["missing"]:
                ws.cell(row=row, column=9).fill = YELLOW
            for cc in range(1, len(header) + 1):
                ws.cell(row=row, column=cc).border = THIN
            row += 1
    widths(ws, {"A": 16, "B": 8, "C": 26, "D": 12, "E": 9, "F": 9, "G": 8, "H": 20, "I": 34, "J": 40})
    ws.freeze_panes = "A4"

    # ---------------- 按挑战 ----------------
    ws = wb.create_sheet("按挑战")
    title(ws, "按挑战：提交人数与缺件汇总")
    header = ["挑战", "标题", "必交件数", "提交人数", "提交者", "平均完整度", "缺件合计", "缺件清单", "定义来源"]
    ws.append([])
    ws.append(header)
    style_header(ws, 3, len(header))
    row = 4
    for b in summary["by_challenge"]:
        cid = b["challenge"]
        submitters = [r["student"] for r in real if r["challenge"] == cid]
        ws.cell(row=row, column=1, value=cid).font = Font(bold=True)
        ws.cell(row=row, column=2, value=b["title"])
        ws.cell(row=row, column=3, value=b["required_total"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=4, value=b["submitters"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=5, value="、".join(submitters) or "—")
        c = ws.cell(row=row, column=6, value=b["avg_completeness"] if b["avg_completeness"] is not None else "—")
        if isinstance(b["avg_completeness"], float):
            c.number_format = "0%"
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=7, value=b["missing_count"] or "—").alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=8, value=" / ".join(b["missing_labels"]) or "—")
        ws.cell(row=row, column=9, value=challenges[cid]["manifest_source"])
        if b["submitters"] == 0:
            for cc in range(1, len(header) + 1):
                ws.cell(row=row, column=cc).fill = GRAY
        if b["missing_count"]:
            ws.cell(row=row, column=7).fill = YELLOW
        for cc in range(1, len(header) + 1):
            ws.cell(row=row, column=cc).border = THIN
        row += 1
    widths(ws, {"A": 8, "B": 30, "C": 10, "D": 10, "E": 18, "F": 11, "G": 10, "H": 44, "I": 26})
    ws.freeze_panes = "A4"

    # ---------------- 时间线 ----------------
    ws = wb.create_sheet("时间线")
    title(ws, "时间线：按提交时间倒序（时间为 mtime 近似值）")
    header = ["提交时间(近似)", "学生", "挑战", "状态", "完整度", "文件数", "来源类型", "路径"]
    ws.append([])
    ws.append(header)
    style_header(ws, 3, len(header))
    row = 4
    for rec in sorted(records, key=lambda r: r["submitted_at"] or "", reverse=True):
        ws.cell(row=row, column=1, value=(rec["submitted_at"] or "").replace("T", " ")[:19])
        ws.cell(row=row, column=2, value=rec["student"])
        ws.cell(row=row, column=3, value=rec["challenge"]).font = Font(bold=True)
        st = ws.cell(row=row, column=4, value=STATUS_LABEL[rec["status"]])
        st.fill = STATUS_FILL[rec["status"]]
        st.alignment = Alignment(horizontal="center")
        c = ws.cell(row=row, column=5, value=rec["completeness"])
        if isinstance(rec["completeness"], float):
            c.number_format = "0%"
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=6, value=rec["file_count"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=7, value=rec["source_type"])
        ws.cell(row=row, column=8, value=rec["path"])
        if rec["source_type"] not in ("同学提交", "联合提交"):
            for cc in range(1, len(header) + 1):
                ws.cell(row=row, column=cc).font = Font(color="8C8C8C", size=9)
        for cc in range(1, len(header) + 1):
            ws.cell(row=row, column=cc).border = THIN
        row += 1
    widths(ws, {"A": 20, "B": 16, "C": 8, "D": 12, "E": 10, "F": 8, "G": 12, "H": 52})
    ws.freeze_panes = "A4"

    # ---------------- 缺失项 ----------------
    ws = wb.create_sheet("缺失项")
    title(ws, "缺失项：所有未交全的条目（红底=缺 AI 日志，这是最致命的必交件）")
    header = ["学生", "挑战", "缺失交付项", "必交件进度", "完整度", "含AI日志缺失", "路径", "补件建议"]
    ws.append([])
    ws.append(header)
    style_header(ws, 3, len(header))
    row = 4
    for rec in sorted([r for r in real if r["missing"]], key=lambda r: -len(r["missing"])):
        ws.cell(row=row, column=1, value=rec["student"])
        ws.cell(row=row, column=2, value=rec["challenge"]).font = Font(bold=True)
        ws.cell(row=row, column=3, value="、".join(rec["missing"]))
        ws.cell(row=row, column=4, value=f"{rec['required_present']}/{rec['required_total']}").alignment = Alignment(horizontal="center")
        c = ws.cell(row=row, column=5, value=rec["completeness"])
        c.number_format = "0%"
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=6, value="是" if "AI日志" in rec["missing"] else "").alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=7, value=rec["path"])
        ws.cell(row=row, column=8, value=("先补 AI 日志（无此项无法评审）；再补 " + "、".join(m for m in rec["missing"] if m != "AI日志"))
                if "AI日志" in rec["missing"] else "补齐 " + "、".join(rec["missing"]))
        for cc in range(1, len(header) + 1):
            ws.cell(row=row, column=cc).fill = RED
            ws.cell(row=row, column=cc).border = THIN
            ws.cell(row=row, column=cc).font = Font(size=10, color=INK)
        row += 1
    widths(ws, {"A": 16, "B": 8, "C": 36, "D": 12, "E": 10, "F": 12, "G": 44, "H": 56})
    ws.freeze_panes = "A4"

    # ---------------- 数据来源 ----------------
    ws = wb.create_sheet("数据来源")
    title(ws, "数据来源构成：为什么不能把「参考包/测试夹具」算成同学提交")
    header = ["来源类型", "记录数", "是否计入完成率", "说明"]
    ws.append([])
    ws.append(header)
    style_header(ws, 3, len(header))
    explain = {
        "同学提交": ("计入", "个人独立提交的交付目录"),
        "联合提交": ("计入", "两人联合提交，按一个提交单位计"),
        "课程参考包": ("不计入", "课程提供的参考技能包，不是同学作业"),
        "测试夹具": ("不计入", "C4A 评审技能的自测样本（韩梅梅/李雷/王五/赵六等）"),
    }
    row = 4
    for k, v in summary["by_source"].items():
        ws.cell(row=row, column=1, value=k).font = Font(bold=True)
        ws.cell(row=row, column=2, value=v).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=3, value=explain.get(k, ("—", ""))[0]).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=4, value=explain.get(k, ("", ""))[1])
        fill = GREEN if k in ("同学提交", "联合提交") else GRAY
        for cc in range(1, 5):
            ws.cell(row=row, column=cc).fill = fill
            ws.cell(row=row, column=cc).border = THIN
        row += 1
    row += 1
    ws.cell(row=row, column=1, value="不计分记录清单").font = Font(bold=True, size=11, color=NAVY)
    row += 1
    for rec in others:
        ws.cell(row=row, column=1, value=rec["source_type"])
        ws.cell(row=row, column=2, value=rec["challenge"])
        ws.cell(row=row, column=3, value=rec["student"])
        ws.cell(row=row, column=4, value=rec["path"])
        for cc in range(1, 5):
            ws.cell(row=row, column=cc).font = Font(size=9, color="7A7F8C")
        row += 1
    widths(ws, {"A": 16, "B": 10, "C": 16, "D": 70})

    # 打印友好：横向、按页宽缩放、表头重复，评审直接打印也不会断成几截
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_options.horizontalCentered = True
    wb.save(OUT)
    print(f"[excel] -> {OUT}")


if __name__ == "__main__":
    main()
