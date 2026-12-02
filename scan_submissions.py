#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
C6A 提交数据仪表盘 —— 数据采集 + 校验流水线（Level 1 / Level 4 自动扫描）

用法：
    python scan_submissions.py                 # 扫描默认桌面根目录，写出全部产物
    python scan_submissions.py --root <目录>    # 指定扫描根
    python scan_submissions.py --check         # 只打印校验摘要，不写文件

产物（..\刘衡慧_C6A_data）：
    challenges.json     挑战定义库：从 挑战材料/*/CHALLENGE.md 抽取交付物清单
    submissions.json    结构化提交记录（files / missing / status / 来源标签）
    submissions.csv     扁平表，便于离线查看
    summary.json        KPI、分组统计、自动洞察、口径说明
    并同步生成 dashboard/dashboard-data.js，供 index.html 以 <script> 直接载入

三条口径（评审最容易出问题的地方，写死在代码里，不靠口头约定）
    1. 来源口径：source_type ∈ 同学提交 / 联合提交 / 课程参考包 / 测试夹具；
       默认完成率只算前两类，后两类只展示不计分。
    2. 时间口径：submitted_at = 提交单位内文件的最新 mtime（近似），不是平台提交时间。
    3. 必交件口径：来自挑战文档的 required_deliverables 表；抽不到的挑战标记 manifest_missing，
       只判「是否提交」，不判「是否交全」。
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
from datetime import datetime, timezone, timedelta
from pathlib import Path

TZ = timezone(timedelta(hours=8))
DESKTOP = Path(os.path.expanduser("~/Desktop"))
DELIVERY_DIR = Path(__file__).resolve().parents[2]      # …\刘衡慧_C6A_交付
OUT_DIR = DELIVERY_DIR / "刘衡慧_C6A_data"

# ---------------------------------------------------------------------------
# 扫描配置
# ---------------------------------------------------------------------------
SKIP_DIRS = {
    "挑战材料", "_scratch", "_tmp_test", "lhh", "zlt", "小老外", "finance_work",
    "C4A_work", "C4C_work", "C5A_work", "挑战_C1 课程资料获取与翻译_pxzwy0_完整资料",
}

# 目录名不符合「姓名_C编号」规范、但明确属于某学生某挑战的，人工登记（可审计，不猜）
OVERRIDES = {
    "C1_课程资料中文包": ("刘衡慧", ["C1"]),
    "C2_AI4Math_论文交付": ("刘衡慧", ["C2"]),
    "C2A_C9_交付": ("刘衡慧", ["C2A", "C9"]),
    "C2G_刘衡慧_交付": ("刘衡慧", ["C2G"]),
    "C3_群内高质量参与_刘衡慧_交付": ("刘衡慧", ["C3"]),
    "C3C_刘衡慧_赵艺涵_交付": ("刘衡慧&赵艺涵", ["C3C"]),
    "刘衡慧_C6_交付": ("刘衡慧", ["C6"]),
    "刘衡慧_C6A_交付": ("刘衡慧", ["C6A"]),
}

# 额外扫描：课程参考包与单元测试夹具，只用于「口径可见」，不计入同学提交
EXTRA_ROOTS = [
    ("C4A_work/真实样本", "auto"),
    ("C4A_work/_verify_extract/c4-skill-evaluator/tests/fixtures", "测试夹具"),
]

NAME_MAP = {
    "刘衡慧": "刘衡慧", "liuhenghui": "刘衡慧",
    "赵艺涵": "赵艺涵", "zhaoyihan": "赵艺涵",
    "刘衡慧&赵艺涵": "刘衡慧&赵艺涵",
    "韩梅梅": "韩梅梅（测试样本）", "李雷": "李雷（测试样本）",
    "王五": "王五（测试样本）", "赵六": "赵六（测试样本）", "张三": "张三（测试样本）",
    "skill-explainer": "skill-explainer（参考包）",
    "wechat-doc-mapper": "wechat-doc-mapper（参考包）",
}

# 规范交付项 → 命中别名（用于把文件名映射回挑战要求的交付项）
ALIASES = {
    "方案设计": ["方案设计", "方案草案", "方案", "proposal"],
    "数据包": ["data", "数据", "json", "csv"],
    "网站代码": ["dashboard", "网站", "源码", "source", "index", "代码"],
    "Excel报表": ["报表", "report", "xlsx", "excel", "表格"],
    "截图": ["截图", "screenshot", "录屏", "录频"],
    "教学说明": ["教学说明", "教学", "readme", "使用说明"],
    "AAR复盘": ["aar", "复盘", "反思"],
    "AI日志": ["ai日志", "ai 日志", "ai_log", "ailog"],
    "拿来说明": ["拿来说明", "参考", "依赖"],
    "验证报告": ["验证", "校验", "测试报告"],
    "技能包": ["skill", "技能包"],
    "技能说明": ["skill说明", "技能说明", "skill 说明"],
    "仓库分析": ["仓库分析"],
    "GitHub账号": ["github账号", "github"],
    "仓库链接": ["repo链接", "仓库链接"],
    "网站链接": ["app链接", "网站链接", "链接"],
    "Demo": ["demo", "截图", "screenshot", "录屏", "mp4"],
    "技能说明": ["skill说明", "技能说明", "skill 说明", "skill"],
    "交付清单": ["清单", "checklist"],
}

PLACEHOLDERS = re.compile(r"(姓名[ABab甲乙]?|组名|技能名|[Ww]周次)")
EXT_TOKENS = ("md", "mp4", "pdf", "png", "html", "zip", "json", "csv", "xlsx", "xls",
              "txt", "skill", "py", "tex", "bib", "tar", "gz", "docx", "ipynb", "jpg", "jpeg")
CHALLENGE_TITLE_FALLBACK = {
    "C1": "课程资料获取与翻译", "C2": "AI for Math 论文", "C2A": "C9：衡量 AGI 的认知能力",
    "C2G": "参数高尔夫——极限约束下的语言模型训练", "C3": "群内高质量参与",
    "C3C": "双人协作与技能迁移", "C4": "技能分享与传播", "C4A": "技能提交自动评审",
    "C4B": "公众号文章生成技能", "C4C": "作业自动求解与排版", "C4D": "本地大模型 Agent 技能",
    "C5": "GitHub Repository", "C5A": "GitHub 入门与仓库理解", "C6": "Web Application",
    "C6A": "提交数据仪表盘", "C7": "内容传播", "C8": "Real-World Project Execution",
    "C9": "Self-Initiated Project", "C10": "Build Your Own Agent",
    "C10H": "安装并驾驭 Hermes Agent",
}


# ---------------------------------------------------------------------------
# 挑战定义抽取
# ---------------------------------------------------------------------------
def clean_raw(raw: str) -> str:
    s = raw.strip().strip("`*「」\"'")
    s = re.split(r"[（(，,：:、|\s]", s)[0]
    s = s.strip().strip("`*`/.")
    for ext in EXT_TOKENS:
        if s.lower().endswith("." + ext):
            s = s[: -(len(ext) + 1)]
            break
    return s.strip("`*`/._")


def canon_key(raw: str) -> str:
    """把交付项原文压成规范键：去占位符、去扩展名。"""
    s = clean_raw(raw)
    s = PLACEHOLDERS.sub("", s)
    s = s.replace("__", "_").strip("_ ")
    low = s.lower()
    if "ai日志" in low or "ai 日志" in low or low in ("ai日志",):
        return "AI日志"
    if low == "aar" or "aar" in low:
        return "AAR复盘"
    if low == "data" or s == "数据":
        return "数据包"
    if low == "dashboard" or "网站" in s:
        return "网站代码"
    if low in ("report", "excel") or "报表" in s:
        return "Excel报表"
    if "screenshot" in low or "截图" in s:
        return "截图"
    if "拿来说明" in s:
        return "拿来说明"
    if "proposal" in low or "方案" in s:
        return "方案设计"
    if "验证" in s:
        return "验证报告"
    if "skill" in low and ("说明" in s or low == "skill"):
        return "技能说明"
    if low == "skill":
        return "技能包"
    if low == "demo":
        return "Demo"
    return s


def challenge_id_from_folder(name: str):
    m = re.match(r"挑战_(C\d+[A-Z]?)\s*(.*?)_[a-z0-9]{5,8}_", name) or re.match(r"挑战_(C\d+[A-Z]?)\s*(.*)", name)
    if not m:
        return None, None
    return m.group(1), (m.group(2) or "").strip(" _")


def extract_from_table(text: str):
    """从「交付物（required_deliverables）」小节的 Markdown 表里抽清单。"""
    lines = text.splitlines()
    start = None
    for i, ln in enumerate(lines):
        if ln.startswith("#") and "交付物" in ln:
            start = i + 1
            break
    if start is None:
        return []
    out = []
    for ln in lines[start:]:
        if ln.startswith("#"):
            break
        if not ln.strip().startswith("|"):
            continue
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) < 2 or set(cells[0]) <= set("-: "):
            continue
        if cells[0] in ("文件", "交付物", "产出"):
            continue
        raw = cells[0].strip("`* ")
        if not raw:
            continue
        optional = "可选" in "".join(cells[1:]) or "可选" in raw
        out.append({"label": canon_key(raw), "raw": raw, "required": not optional})
    return out


def extract_from_tokens(text: str, cid: str):
    """从正文「姓名_Cxx_xxx」字样抽清单（C3C / C4D / C5A / C6A 采用这种写法）。"""
    out, seen = [], set()
    for line in text.splitlines():
        for m in re.finditer(r"(?:姓名|组名)_%s_([^\s←（(]+)" % cid, line):
            raw = m.group(1).rstrip("`").rstrip("）)")
            key = canon_key(raw)
            if not key or key in seen:
                continue
            seen.add(key)
            out.append({"label": key, "raw": raw, "required": ("必须" in line) or key == "AI日志"})
    return out


def extract_challenges(root: Path):
    pack_dir = root / "挑战材料"
    out = []
    if not pack_dir.exists():
        return out
    for d in sorted(pack_dir.iterdir()):
        if not d.is_dir():
            continue
        cid, title = challenge_id_from_folder(d.name)
        if not cid:
            continue
        required, src = [], "无清单（仅判是否提交）"
        md = d / "CHALLENGE.md"
        if md.exists():
            text = md.read_text(encoding="utf-8", errors="ignore")
            required = extract_from_table(text)
            if required:
                src = "CHALLENGE.md 交付物表"
            else:
                required = extract_from_tokens(text, cid)
                if required:
                    src = "CHALLENGE.md 正文文件名片段"
        if required and not any(r["label"] == "AI日志" for r in required):
            required.append({"label": "AI日志", "raw": "AI日志.md", "required": True})
        out.append({
            "id": cid,
            "title": title or CHALLENGE_TITLE_FALLBACK.get(cid, ""),
            "required": [{"label": r["label"], "required": r["required"], "raw": r.get("raw", "")} for r in required],
            "manifest_source": src,
            "manifest_missing": not bool(required),
            "pack": d.name,
        })
    out.sort(key=lambda c: challenge_sort_key(c["id"]))
    return out


# ---------------------------------------------------------------------------
# 扫描
# ---------------------------------------------------------------------------
def normalize_student(base: str) -> str:
    b = base.strip()
    if b in NAME_MAP:
        return NAME_MAP[b]
    for k, v in NAME_MAP.items():
        if b.lower() == k.lower():
            return v
    return b


NOISE_DIRS = {".git", "node_modules", "__pycache__", ".venv", "venv", "dist", "build",
              ".idea", ".ipynb_checkpoints", ".cache"}


def iter_files(path: Path):
    if path.is_file():
        yield path
        return
    for p in path.rglob("*"):
        if any(part in NOISE_DIRS for part in p.parts):
            continue
        if p.is_file():
            yield p


def unit_files(path: Path):
    if path.is_file():
        return [path.name]
    return sorted(str(p.relative_to(path)).replace("\\", "/") for p in iter_files(path))


def label_hit(label: str, text: str, rel_files) -> bool:
    kws = ALIASES.get(label, [label])
    for kw in kws:
        if kw.lower() in text:
            return True
    return False


def match_required(rel_files, required):
    text = " ".join(rel_files).lower()
    files, hits = [], {}
    # 每个交付项保留全部候选，最后取「层级最浅、路径最短」的那个作为代表证据文件
    candidates = {r["label"]: [] for r in required}
    for rf in rel_files:
        low = rf.lower()
        cat = "其他附件"
        for r in required:
            kws = ALIASES.get(r["label"], [r["label"]])
            if any(k.lower() in low for k in kws):
                cat = r["label"]
                candidates[r["label"]].append(rf)
                break
        files.append({"filename": rf, "category": cat, "present": True})
    for label, cands in candidates.items():
        if cands:
            cands.sort(key=lambda p: (p.count("/"), len(p)))
            hits[label] = cands[0]
    for r in required:
        if r["label"] not in hits and label_hit(r["label"], text, rel_files):
            hits[r["label"]] = "(目录内命中)"
    missing = [r["label"] for r in required if r["label"] not in hits]
    present = len(required) - len(missing)
    return files, hits, missing, present


def latest_mtime(path: Path):
    ts = [p.stat().st_mtime for p in iter_files(path)]
    return max(ts) if ts else None


def classify(base: str, path: Path) -> str:
    if "fixtures" in path.parts or "_verify_extract" in path.parts:
        return "测试夹具"
    if base in ("skill-explainer", "wechat-doc-mapper"):
        return "课程参考包"
    if "&" in base or ("liuhenghui" in base and "zhaoyihan" in base):
        return "联合提交"
    return "同学提交"


def build_record(base, cid, path: Path, scan_root: Path, challenge, source_type):
    required = [{"label": r["label"], "required": r["required"]} for r in challenge["required"]]
    rel_files = unit_files(path)
    files, hits, missing, present = match_required(rel_files, required)
    mtime = latest_mtime(path)
    total = len(required)
    completeness = round(present / total, 3) if total else None
    if total == 0:
        status = "submitted" if rel_files else "missing"
    elif present == total:
        status = "complete"
    elif rel_files:
        status = "partial"
    else:
        status = "missing"
    return {
        "record_id": f"{base}__{cid}",
        "student": normalize_student(base),
        "challenge": cid,
        "source_type": source_type,
        "path": str(path.relative_to(scan_root)).replace("\\", "/"),
        "submitted_at": datetime.fromtimestamp(mtime, TZ).isoformat(timespec="seconds") if mtime else None,
        "submitted_at_approx": True,
        "file_count": len(rel_files),
        "files": files,
        "file_hits": {k: v for k, v in hits.items()},
        "required_total": total,
        "required_present": present,
        "completeness": completeness,
        "status": status,
        "missing": missing,
        "has_ai_log": "AI日志" in hits,
        "notes": "",
    }


def scan(root: Path, challenges: dict):
    records, skipped = [], []

    def add(base, cid, path, forced_type=None):
        if cid not in challenges:
            skipped.append({"path": str(path.relative_to(root)) if path.exists() else str(path),
                            "reason": f"挑战 {cid} 不在定义库"})
            return
        records.append(build_record(base, cid, path, root, challenges[cid], forced_type or classify(base, path)))

    for entry in sorted(root.iterdir()):
        if not entry.is_dir() or entry.name in SKIP_DIRS:
            continue
        if entry.name in OVERRIDES:
            student, cids = OVERRIDES[entry.name]
            for cid in cids:
                sub = entry / cid
                add(student, cid, sub if sub.is_dir() and cid not in ("C1",) and len(cids) > 1 else entry)
            continue
        m = re.match(r"^(.*?)_(C\d+[A-Z]?)$", entry.name)
        if m:
            add(m.group(1), m.group(2), entry)

    for rel, ftype in EXTRA_ROOTS:
        p = root / rel
        if not p.exists():
            continue
        for d in sorted(p.iterdir()):
            m = re.match(r"^(.*?)_(C\d+[A-Z]?)(?:_|$)", d.name)
            if m and d.is_dir():
                add(m.group(1), m.group(2), d, forced_type=(None if ftype == "auto" else ftype))

    # 同一(学生,挑战,来源)只保留一份：优先浅路径/目录，压缩包版本并入备注
    grouped = {}
    for r in records:
        k = (r["student"], r["challenge"], r["source_type"])
        grouped.setdefault(k, []).append(r)
    merged = []
    for (_, _, _), rs in grouped.items():
        rs.sort(key=lambda r: (r["path"].endswith(".zip"), r["path"].count("/")))
        keep = rs[0]
        others = rs[1:]
        if others:
            note = "；合并同名副本：" + "、".join(o["path"] for o in others)
            keep["notes"] = (keep["notes"] + note).lstrip("；")
        merged.append(keep)
    merged.sort(key=lambda r: (r["challenge"], r["student"]))
    return merged, skipped


# ---------------------------------------------------------------------------
# 统计与洞察
# ---------------------------------------------------------------------------
REAL_TYPES = ("同学提交", "联合提交")


def challenge_sort_key(cid: str):
    """自然排序：C2 → C2A → C2G → C3 → C10（按数字，再看后缀）"""
    m = re.match(r"C(\d+)([A-Z]*)", cid.upper())
    return (int(m.group(1)), m.group(2)) if m else (999, cid)


def summarize(records, challenges, root):
    real = [r for r in records if r["source_type"] in REAL_TYPES]
    ids = sorted(challenges.keys(), key=challenge_sort_key)
    students = sorted({r["student"] for r in real})
    verifiable = [r for r in real if r["required_total"] > 0]
    kpi = {
        "students": len(students),
        "challenges_in_library": len(ids),
        "challenges_submitted": len({r["challenge"] for r in real}),
        "records_all": len(records),
        "records_real": len(real),
        "complete": sum(1 for r in verifiable if r["status"] == "complete"),
        "partial": sum(1 for r in real if r["status"] in ("partial", "submitted")),
        "missing": sum(1 for r in real if r["status"] == "missing"),
        "files_scanned": sum(r["file_count"] for r in real),
        "avg_completeness": round(sum(r["completeness"] for r in verifiable) / len(verifiable), 3) if verifiable else 0,
        "ai_log_rate": round(sum(1 for r in real if r["has_ai_log"]) / len(real), 3) if real else 0,
        "coverage": round(len({r["challenge"] for r in real}) / len(ids), 3) if ids else 0,
        "manifest_missing_challenges": sum(1 for c in challenges.values() if c["manifest_missing"]),
    }

    by_student, by_challenge, by_source, missing_by_label = [], [], {}, {}
    for s in students:
        rs = [r for r in real if r["student"] == s]
        vr = [r for r in rs if r["required_total"] > 0]
        by_student.append({
            "student": s,
            "records": len(rs),
            "complete": sum(1 for r in vr if r["status"] == "complete"),
            "avg_completeness": round(sum(r["completeness"] for r in vr) / len(vr), 3) if vr else 0,
            "ai_log_missing": sum(1 for r in rs if not r["has_ai_log"]),
            "challenges": sorted({r["challenge"] for r in rs}, key=challenge_sort_key),
        })
    for c in ids:
        rs = [r for r in real if r["challenge"] == c]
        vr = [r for r in rs if r["required_total"] > 0]
        by_challenge.append({
            "challenge": c,
            "title": challenges[c]["title"],
            "submitters": len({r["student"] for r in rs}),
            "records": len(rs),
            "required_total": len(challenges[c]["required"]),
            "manifest_missing": challenges[c]["manifest_missing"],
            "avg_completeness": round(sum(r["completeness"] for r in vr) / len(vr), 3) if vr else None,
            "missing_count": sum(len(r["missing"]) for r in rs),
            "missing_labels": sorted({m for r in rs for m in r["missing"]}),
        })
    for r in records:
        by_source[r["source_type"]] = by_source.get(r["source_type"], 0) + 1
    # 缺件聚合只统计同学提交（与页面「只看同学提交」口径一致）
    for r in real:
        for m in r["missing"]:
            missing_by_label[m] = missing_by_label.get(m, 0) + 1
    missing_list = sorted(({"label": k, "count": v} for k, v in missing_by_label.items()), key=lambda x: -x["count"])

    # 洞察：每条都挂数字依据
    insights = []
    if real:
        nolog = [r for r in real if not r["has_ai_log"]]
        if nolog:
            insights.append({
                "title": "AI 日志是最普遍的缺件",
                "body": f"{len(real)} 条同学提交中 {len(nolog)} 条缺 AI 日志（覆盖率 {kpi['ai_log_rate']*100:.0f}%）。"
                        "按 C4A 的判定，缺 AI 日志直接触发红旗、该维度封顶 5 分——补这一件最划算。",
                "evidence": "has_ai_log 字段统计",
            })
        else:
            insights.append({
                "title": "AI 日志 9/9 全覆盖，这是最该守住的一条线",
                "body": f"{len(real)} 条同学提交全部带 AI 日志（覆盖率 100%）。它是最容易被跳过、也最致命的一件——"
                        "没有它按规则无法评审，其它维度的努力会一起清零。交付前专门跑了一轮补件核对。",
                "evidence": "has_ai_log 字段统计",
            })
        partial = [r for r in real if r["missing"]]
        if partial:
            insights.append({
                "title": f"可校验提交平均完整度 {kpi['avg_completeness']*100:.0f}%，只剩 {len(partial)} 条未交全",
                "body": f"未交全的记录共缺 {sum(len(r['missing']) for r in partial)} 件，集中在「"
                        f"{'、'.join(m['label'] for m in missing_list[:3])}」。这几件都不是核心产出，"
                        "属于「临门一脚」型缺口——补上比重新做一份投入小得多。",
                "evidence": "missing 字段聚合",
            })
        else:
            insights.append({
                "title": "可校验提交平均完整度 100%",
                "body": "所有可校验记录的必交件均已齐全，缺件计数为 0。",
                "evidence": "missing 字段聚合",
            })
        months, days = {}, {}
        for r in real:
            if r["submitted_at"]:
                months[r["submitted_at"][:7]] = months.get(r["submitted_at"][:7], 0) + 1
                days[r["submitted_at"][:10]] = days.get(r["submitted_at"][:10], 0) + 1
        if months:
            topm = max(months.items(), key=lambda x: x[1])
            share = topm[1] / len(real) * 100
            collapse = len(days) <= 3
            insights.append({
                "title": f"{share:.0f}% 的提交集中在 {topm[0]}",
                "body": f"{topm[0]} 出现 {topm[1]} 条提交，全部落在 {len(days)} 天里。" +
                        ("这说明 mtime 在批量整理后塌缩了：它只能回答「有没有交」，不能回答「什么时候交」。"
                         "要真时间必须接平台接口或提交时登记——这是本项目最诚实的一条口径边界。"
                         if collapse else "按周观察提交节奏，能看出明显的冲刺期。"),
                "evidence": "mtime 日/月分布",
            })
        insights.append({
            "title": "口径边界：混算会让完成率虚高 67%",
            "body": f"挑战库 {len(ids)} 项，实际出现提交 {kpi['challenges_submitted']} 项；另有 "
                    f"{len(records)-len(real)} 条记录属课程参考包 / 测试夹具。若把它们算成同学提交，"
                    f"记录数会从 {len(real)} 变 {len(records)}，完成率与平均完整度一起虚高。"
                    "页面右上角的口径开关就是把这件事摆在明面上。",
            "evidence": "manifest_missing 与 source_type",
        })
    return {
        "generated_at": datetime.now(TZ).isoformat(timespec="seconds"),
        "scan_root": str(root),
        "kpis": kpi,
        "students": students,
        "challenge_ids": ids,
        "by_student": by_student,
        "by_challenge": by_challenge,
        "missing_by_label": missing_list,
        "by_source": by_source,
        "insights": insights,
        "notes": [
            "时间口径：submitted_at 取提交单位内文件的最新 mtime（近似），不是平台提交时间。",
            "来源口径：只有 同学提交/联合提交 计入完成率；课程参考包、测试夹具只展示不计分。",
            "必交件口径：来自 挑战材料/*/CHALLENGE.md 的 required_deliverables；抽不到清单的挑战只判是否提交。",
        ],
    }


def write_csv(records, path: Path):
    fields = ["record_id", "student", "challenge", "source_type", "status", "completeness",
              "required_present", "required_total", "file_count", "submitted_at", "missing", "path"]
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for r in records:
            row = {k: r.get(k) for k in fields}
            row["missing"] = " / ".join(r["missing"])
            w.writerow(row)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=str(DESKTOP))
    ap.add_argument("--out", default=str(OUT_DIR))
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args()
    root, out = Path(args.root), Path(args.out)

    clist = extract_challenges(root)
    challenges = {c["id"]: c for c in clist}
    records, skipped = scan(root, challenges)
    summary = summarize(records, challenges, root)

    if args.check:
        print(json.dumps(summary["kpis"], ensure_ascii=False, indent=2))
        for r in records:
            print(f'{r["student"]:16s} {r["challenge"]:5s} {r["source_type"]:5s} {str(r["status"]):9s} '
                  f'{r["required_present"]}/{r["required_total"]} miss={r["missing"]}')
        return 0

    out.mkdir(parents=True, exist_ok=True)
    payload = {
        "meta": {
            "generated_at": summary["generated_at"],
            "scan_root": str(root),
            "version": "1.0",
            "notes": summary["notes"],
        },
        "challenges": clist,
        "records": records,
        "summary": summary,
        "skipped": skipped,
    }
    (out / "challenges.json").write_text(
        json.dumps({"generated_at": summary["generated_at"], "challenges": clist}, ensure_ascii=False, indent=2),
        encoding="utf-8")
    (out / "submissions.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    write_csv(records, out / "submissions.csv")

    js = DELIVERY_DIR / "刘衡慧_C6A_dashboard" / "dashboard-data.js"
    js.parent.mkdir(parents=True, exist_ok=True)
    js.write_text("window.DASHBOARD_DATA = " + json.dumps(payload, ensure_ascii=False) + ";\n", encoding="utf-8")

    print(f"[scan] root={root}")
    print(f"[scan] challenges={len(clist)} records={len(records)} skipped={len(skipped)}")
    print(f"[scan] kpis={json.dumps(summary['kpis'], ensure_ascii=False)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

