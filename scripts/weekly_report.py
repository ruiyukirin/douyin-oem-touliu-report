#!/usr/bin/env python3
# Author: Kirin
"""抖音本地推 OEM 投流日报 - 周报生成器（专业运营分析版）。

基于 history/metrics_history.json（日级指标）+ archive/<date>/ 三类 xlsx
（客资中心/视频分析/计划级），按抖音本地推负责人视角输出 12 章业务分析
报告：预算执行、核心指标速览、周对比、周内节奏、TOP/谷底日、工作日 vs
周末、素材 TOP、客资质量、异常趋势、下周行动、逐日明细。

用法：
  python scripts\\weekly_report.py --week-end 2026-08-25
"""
from __future__ import annotations
__author__ = "Kirin"


import argparse
import json
import os
import re
import sys
import warnings
from collections import Counter
from datetime import datetime, timedelta

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("[weekly_report] python-docx 未安装，请先: pip install python-docx")
    sys.exit(2)


PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ARCHIVE_ROOT = os.path.join(PROJECT_ROOT, "archive")
HISTORY_DIR = os.path.join(PROJECT_ROOT, "history")


# --------------------------------------------------------------------------- #
# 版式常量
# --------------------------------------------------------------------------- #
RED = "C0392B"
ZEBRA = "F5F6FA"
ALERT = "FDEAEA"
BLUE = "2A5C8A"
LIGHT_BLUE = "EBF5FB"
INK = "1A1A1A"
GRAY = "95A5A6"
LGRAY = "999999"


def _rgb(hex_color):
    return RGBColor.from_string(hex_color)


# --------------------------------------------------------------------------- #
# 版式工具
# --------------------------------------------------------------------------- #
def set_run(run, text=None, name="微软雅黑", size=None, bold=None, color=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)
    rfonts.set(qn("w:eastAsia"), name)
    if text is not None:
        run.text = text
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = _rgb(color)


def add_para(doc, text, size=10.5, bold=False, color=INK, align=None, space_after=4, style=None):
    p = doc.add_paragraph(style=style)
    run = p.add_run(text)
    set_run(run, size=size, bold=bold, color=color)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    return p


def shade_cell(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcpr.append(shd)
    shd.set(qn("w:fill"), fill)


def shade_paragraph(p, fill):
    ppr = p._p.get_or_add_pPr()
    shd = ppr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        ppr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_border(cell, edge, color, size="12", val="single"):
    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcpr.append(borders)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), val)
    el.set(qn("w:sz"), size)
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), color)
    borders.append(el)


def cell_text(cell, text, size=10, bold=False, color=None, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(str(text))
    set_run(run, size=size, bold=bold, color=color)
    if align is not None:
        p.alignment = align
    return cell


def add_table(doc, rows, cols):
    t = doc.add_table(rows=rows, cols=cols)
    t.style = "Table Grid"
    return t


def fill_header(row, headers):
    for i, h in enumerate(headers):
        c = row.cells[i]
        cell_text(c, h, size=10, bold=True, color="FFFFFF", align=WD_ALIGN_PARAGRAPH.CENTER)
        shade_cell(c, RED)


def fill_data_cell(cell, text, fill=None, align=WD_ALIGN_PARAGRAPH.CENTER, bold=False, color=None):
    cell_text(cell, text, size=9.5, align=align, bold=bold, color=color)
    if fill:
        shade_cell(cell, fill)


# --------------------------------------------------------------------------- #
# 文本工具
# --------------------------------------------------------------------------- #
def as_int_or_num(v, digits=2):
    if v is None:
        return "—"
    if abs(v - round(v)) < 1e-9:
        return f"{int(round(v)):,}"
    return f"{v:,.{digits}f}"


def as_pct(v, digits=1):
    if v is None:
        return "—"
    return f"{v*100:.{digits}f}%"


def money(v, digits=2):
    if v is None:
        return "—"
    return f"¥{v:,.{digits}f}"


def cpl(v):
    if v is None or v <= 0:
        return "∞"
    return f"¥{v:,.2f}"


def safe_num(v, default=0.0):
    if v is None or v == "":
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def md(d):
    if d and len(d) >= 10:
        return d[5:7] + "/" + d[8:10]
    return str(d) if d else "—"


# --------------------------------------------------------------------------- #
# 数据加载层
# --------------------------------------------------------------------------- #
def load_history(history_path):
    if not os.path.exists(history_path):
        raise SystemExit(f"[weekly_report] history 不存在：{history_path}")
    try:
        with open(history_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        raise SystemExit(f"[weekly_report] history 解析失败：{e}")


def date_range(week_end):
    end_dt = datetime.strptime(week_end, "%Y-%m-%d")
    start_dt = end_dt - timedelta(days=6)
    prev_end_dt = start_dt - timedelta(days=1)
    prev_start_dt = prev_end_dt - timedelta(days=6)
    return (
        [d.strftime("%Y-%m-%d") for d in (start_dt + timedelta(days=i) for i in range(7))],
        [d.strftime("%Y-%m-%d") for d in (prev_start_dt + timedelta(days=i) for i in range(7))],
        start_dt.strftime("%Y-%m-%d"),
        end_dt.strftime("%Y-%m-%d"),
        prev_start_dt.strftime("%Y-%m-%d"),
        prev_end_dt.strftime("%Y-%m-%d"),
    )


def load_xlsx(path):
    if not os.path.exists(path):
        return None
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 2:
            return []
        header = rows[0]
        out = []
        for r in rows[1:]:
            if not r or all(c is None or str(c).strip() == "" for c in r):
                continue
            rec = {}
            for i in range(min(len(header), len(r))):
                key = str(header[i]).strip() if header[i] is not None else f"col{i}"
                rec[key] = r[i]
            out.append(rec)
        return out
    except Exception as e:
        warnings.warn(f"[weekly_report] 读取 {os.path.basename(path)} 失败：{e}")
        return None


def load_week_xlsx(dates):
    sources = {
        "leads": "客资中心",
        "video": "视频分析",
        "plan": "计划级投放明细",
    }
    result = {k: [] for k in sources}
    missing = {k: [] for k in sources}
    totally_missing = set()
    for kind, file_label in sources.items():
        per_kind_count = 0
        for d in dates:
            path = os.path.join(ARCHIVE_ROOT, d, f"{file_label}_{d}.xlsx")
            rows = load_xlsx(path)
            if rows is None:
                missing[kind].append(d)
            else:
                per_kind_count += len(rows)
                for r in rows:
                    r["_date"] = d
                result[kind].extend(rows)
        if per_kind_count == 0:
            totally_missing.add(kind)
            warnings.warn(f"[weekly_report] {file_label} 本周 7 天全缺，相关章节将标注「该源缺失」")
    return {**result, **{f"missing_{k}": missing[k] for k in sources}, "totally_missing": totally_missing}


# --------------------------------------------------------------------------- #
# 日级指标计算
# --------------------------------------------------------------------------- #
SUM_KEYS = ("消耗", "展示", "点击", "播放量", "进入私信", "私信咨询",
            "私信留资", "线索留资", "转化数", "客资新增", "客资有效",
            "客资无效", "系统高意向")


def compute_week(history, dates):
    week = {k: 0.0 for k in SUM_KEYS}
    daily = []
    for d in dates:
        day = history[d]
        rec = {k: safe_num(day.get(k)) for k in SUM_KEYS}
        rec["日期"] = d
        rec["星期"] = day.get("星期", "")
        rec["点击率"] = safe_num(day.get("点击率"))
        rec["有效率"] = safe_num(day.get("有效率"))
        rec["平均千次展示费用"] = safe_num(day.get("平均千次展示费用"))
        rec["转化成本"] = safe_num(day.get("转化成本"))
        rec["线索留资成本"] = safe_num(day.get("线索留资成本"))
        rec["CPL"] = (rec["消耗"] / rec["线索留资"]) if rec["线索留资"] > 0 else 0
        daily.append(rec)
        for k in SUM_KEYS:
            week[k] += rec[k]

    n = len(dates)
    avg = {f"{k}_日均": (week[k] / n if n else 0.0) for k in SUM_KEYS}
    avg["点击率_日均"] = (sum(d["点击率"] for d in daily if d["点击率"]) / n if n else 0.0)
    avg["有效率_日均"] = (sum(d["有效率"] for d in daily if d["有效率"]) / n if n else 0.0)
    avg["CPM_日均"] = week["消耗"] / (week["展示"] / 1000.0) if week["展示"] > 0 else 0.0
    avg["转化成本_日均"] = week["消耗"] / week["转化数"] if week["转化数"] > 0 else 0.0
    avg["CPL_日均"] = week["消耗"] / week["线索留资"] if week["线索留资"] > 0 else 0.0
    avg["线索留资成本_日均"] = week["消耗"] / week["线索留资"] if week["线索留资"] > 0 else 0.0
    avg["私信留资率_日均"] = week["私信留资"] / week["私信咨询"] if week["私信咨询"] > 0 else 0.0
    return {"合计": week, "日均": avg, "逐日": daily}


def fmt_change(cur, prev):
    if prev == 0:
        if cur == 0:
            return 0.0, "+0.00%", "平稳"
        return None, "新", "新"
    change = (cur - prev) / prev
    sign = "+" if change >= 0 else ""
    pct = f"{sign}{change * 100:.2f}%"
    if abs(change) < 0.02:
        word = "平稳"
    elif change > 0.10:
        word = "明显上升"
    elif change > 0:
        word = "小幅上升"
    elif change > -0.10:
        word = "小幅下降"
    else:
        word = "明显下降"
    return change, pct, word


def compute_workday_weekend(daily):
    weekday_map = {"周一": 0, "周二": 1, "周三": 2, "周四": 3, "周五": 4, "周六": 5, "周日": 6}
    workdays = [d for d in daily if weekday_map.get(d["星期"], -1) < 5]
    weekends = [d for d in daily if weekday_map.get(d["星期"], -1) >= 5]

    def _avg(rows, key):
        vals = [r[key] for r in rows if r.get(key) is not None]
        return sum(vals) / len(vals) if vals else 0

    return {
        "工作日": {
            "天数": len(workdays),
            "消耗_日均": _avg(workdays, "消耗"),
            "展示_日均": _avg(workdays, "展示"),
            "点击_日均": _avg(workdays, "点击"),
            "线索留资_日均": _avg(workdays, "线索留资"),
            "转化数_日均": _avg(workdays, "转化数"),
            "有效率_日均": _avg(workdays, "有效率"),
            "CPL_日均": _avg(workdays, "消耗") / _avg(workdays, "线索留资") if _avg(workdays, "线索留资") > 0 else 0,
        },
        "周末": {
            "天数": len(weekends),
            "消耗_日均": _avg(weekends, "消耗"),
            "展示_日均": _avg(weekends, "展示"),
            "点击_日均": _avg(weekends, "点击"),
            "线索留资_日均": _avg(weekends, "线索留资"),
            "转化数_日均": _avg(weekends, "转化数"),
            "有效率_日均": _avg(weekends, "有效率"),
            "CPL_日均": _avg(weekends, "消耗") / _avg(weekends, "线索留资") if _avg(weekends, "线索留资") > 0 else 0,
        },
    }


def compute_top_bottom(daily):
    if not daily:
        return {"best": None, "worst": None}

    def _score(r):
        leads = r.get("线索留资") or 0
        cv_cost = r.get("转化成本") or 999
        eff = r.get("有效率") or 0
        return leads * 10 + eff * 50 - cv_cost * 0.5

    scored = [(r, _score(r)) for r in daily]
    scored.sort(key=lambda x: x[1], reverse=True)
    return {"best": scored[0][0], "worst": scored[-1][0] if len(scored) > 1 else None}


def weekly_rhythm(daily):
    if not daily:
        return "本周数据不足，无法分析节奏。"

    cost_series = [(r["日期"], r.get("消耗", 0) or 0, r.get("线索留资", 0) or 0) for r in daily]
    max_cost = max(cost_series, key=lambda x: x[1])
    min_cost = min(cost_series, key=lambda x: x[1])
    max_leads = max(cost_series, key=lambda x: x[2])
    min_leads = min(cost_series, key=lambda x: x[2])

    n = len(daily)
    if n >= 5:
        early = daily[:n // 2]
        late = daily[n // 2:]
        early_leads = sum(r.get("线索留资", 0) or 0 for r in early) / len(early)
        late_leads = sum(r.get("线索留资", 0) or 0 for r in late) / len(late)
        if late_leads > early_leads * 1.15:
            trend = "「前低后高」"
        elif late_leads < early_leads * 0.85:
            trend = "「前高后低」"
        else:
            trend = "「整体平稳」"
    else:
        trend = "「数据不足」"

    return (
        f"【周内节奏】{trend}。消耗峰值 {md(max_cost[0])}（¥{max_cost[1]:.0f}）、"
        f"低谷 {md(min_cost[0])}（¥{min_cost[1]:.0f}）；"
        f"线索峰值 {md(max_leads[0])}（{int(max_leads[2])} 条）、"
        f"低谷 {md(min_leads[0])}（{int(min_leads[2])} 条）。"
        f"建议下周参照峰值日的人群定向 / 素材组合；低谷日检查是否限流或预算紧张。"
    )


def compute_top_materials(video_rows, top_n=5):
    if not video_rows:
        return []
    parsed = []
    for r in video_rows:
        cost = safe_num(r.get("消耗(元)"))
        if cost <= 0:
            continue
        parsed.append({
            "_date": r.get("_date", ""),
            "素材ID": r.get("素材ID", ""),
            "视频标题": str(r.get("视频标题", "")).strip(),
            "消耗": cost,
            "展示": safe_num(r.get("展示次数")),
            "点击": safe_num(r.get("点击次数")),
            "点击率": safe_num(r.get("点击率")),
            "转化数": safe_num(r.get("转化数")),
            "转化成本": safe_num(r.get("转化成本(元)")),
            "转化率": safe_num(r.get("转化率")),
            "播放数": safe_num(r.get("播放数")),
            "5秒播放率": safe_num(r.get("5秒播放率%")),
            "完播率": safe_num(r.get("完播率%")),
        })
    parsed.sort(key=lambda x: x["消耗"], reverse=True)
    total_cost = sum(p["消耗"] for p in parsed)
    total_conv = sum(p["转化数"] for p in parsed)
    for p in parsed[:top_n]:
        cs = p["消耗"] / total_cost if total_cost else 0
        cn = p["转化数"] / total_conv if total_conv else 0
        if cs > 0 and cn >= 0 and abs(cs - cn) > 0.20 and cs > cn:
            p["钱效错配"] = True
        else:
            p["钱效错配"] = False
    return parsed[:top_n]


def compute_lead_buckets(leads_rows):
    if not leads_rows:
        return {}
    buckets = {"明确需求": [], "考虑中": [], "已加微信": [], "渠道代理": [], "无效": [], "其他": []}
    for l in leads_rows:
        stage = str(l.get("线索阶段", "") or "").strip()
        rec = str(l.get("最新跟进记录", "") or "")
        if stage == "无效":
            buckets["无效"].append(l)
        elif stage == "已加微信":
            buckets["已加微信"].append(l)
        elif any(k in rec for k in ("代理商", "经销")):
            buckets["渠道代理"].append(l)
        elif any(k in rec for k in ("考虑中", "嫌贵", "再想想", "待定")):
            buckets["考虑中"].append(l)
        elif stage == "有意向":
            buckets["明确需求"].append(l)
        else:
            buckets["其他"].append(l)
    total = sum(len(v) for v in buckets.values()) or 1
    out = {}
    for k, v in buckets.items():
        out[k] = {"数量": len(v), "占比": len(v) / total, "线索": v[:3]}
    return out


def compute_top_keywords(leads_rows, top_n=5):
    if not leads_rows:
        return []
    cnt = Counter()
    for r in leads_rows:
        kw = str(r.get("搜索关键词", "") or "").strip()
        if kw:
            for k in re.split(r"[,,;\\s/、]+", kw):
                k = k.strip()
                if k:
                    cnt[k] += 1
    return cnt.most_common(top_n)


def compute_p0_candidates(leads_rows, top_n=5):
    if not leads_rows:
        return []
    strong = re.compile(r"\\d+\\s*(份|个|套|件|盒|箱)|定制|开发票|发票|已转交|已提交|代理|经销|加微|到厂|样品|加微信")
    cands = []
    for r in leads_rows:
        stage = str(r.get("线索阶段", "") or "").strip()
        if stage == "无效":
            continue
        rec = str(r.get("最新跟进记录", "") or "")
        intent = str(r.get("智能意向", "") or "").strip()
        if intent or strong.search(rec):
            cands.append({
                "姓名": str(r.get("姓名", "") or "").strip() or "未命名",
                "手机号": str(r.get("手机号", "") or "").strip(),
                "归属地": str(r.get("手机号归属地", "") or r.get("所在城市", "") or "").strip(),
                "阶段": stage or "—",
                "意向": intent or "—",
                "跟进摘要": rec[:60],
                "时间": str(r.get("线索创建时间", "") or "")[:16],
                "_date": r.get("_date", ""),
            })
    def _score(c):
        return (1 if c["意向"] != "—" else 0) * 100 + len(c["跟进摘要"])
    cands.sort(key=_score, reverse=True)
    return cands[:top_n]


def compute_top_plans(plan_rows, top_n=3):
    if not plan_rows:
        return []
    parsed = []
    for r in plan_rows:
        cost = safe_num(r.get("消耗(元)"))
        if cost <= 0:
            continue
        uid = str(r.get("单元ID", "") or "").strip()
        name = str(r.get("单元名称", "") or "").strip()
        if not uid and not name:
            continue
        parsed.append({
            "_date": r.get("_date", ""),
            "单元ID": uid,
            "单元名称": name or "(无名称)",
            "消耗": cost,
            "展示": safe_num(r.get("展示次数")),
            "点击": safe_num(r.get("点击次数")),
            "点击率": safe_num(r.get("点击率")),
            "线索留资": safe_num(r.get("线索留资数")),
            "转化数": safe_num(r.get("转化数(计费时间)")),
            "转化成本": safe_num(r.get("转化成本(元)(计费时间)")),
        })
    parsed.sort(key=lambda x: x["消耗"], reverse=True)
    return parsed[:top_n]


def detect_anomalies(curr, prev, cfg):
    th = cfg.get("thresholds", {}) or {}
    cost_healthy = th.get("cost_healthy", 30)
    eff_target = th.get("effective_rate_target", 0.6)
    out = []

    avg_eff = curr["日均"]["有效率_日均"]
    if avg_eff and avg_eff < eff_target:
        gap = eff_target - avg_eff
        if gap > 0.15:
            level, label = "P0", f"差距 {gap*100:.1f}pp"
        elif gap > 0.05:
            level, label = "P1", f"差距 {gap*100:.1f}pp"
        else:
            level, label = "OBSERVE", "轻度不足"
        out.append({
            "type": "客资质量",
            "level": level,
            "message": (
                f"本周有效率均值 {avg_eff*100:.1f}%，低于目标 {eff_target*100:.0f}%；"
                f"客资端 {curr['合计']['客资新增']:.0f} 条中无效 {curr['合计']['客资无效']:.0f} 条，"
                "建议结合跟进记录归类、定向收紧与否定词加固。"
            ),
            "_gap": gap,
        })

    avg_cv_cost = curr["日均"]["转化成本_日均"]
    if avg_cv_cost and avg_cv_cost > cost_healthy:
        prev_cost = prev["日均"]["转化成本_日均"]
        if prev_cost > cost_healthy:
            level, suffix = "P0", "已连续 2 周高于健康线"
        else:
            level, suffix = "P1", "首次突破健康线"
        out.append({
            "type": "成本",
            "level": level,
            "message": (
                f"本周转化成本均值 {money(avg_cv_cost)} / 转化 {curr['合计']['转化数']:.0f} 个；"
                f"{suffix}（{money(cost_healthy)}），建议结合出价与定向复核，避免下周延续。"
            ),
            "_was_consecutive": prev_cost > cost_healthy,
        })

    avg_cost = curr["日均"]["消耗_日均"]
    prev_cost_avg = prev["日均"]["消耗_日均"]
    if prev_cost_avg > 0:
        chg = (avg_cost - prev_cost_avg) / prev_cost_avg
        if chg <= -0.30:
            out.append({
                "type": "量级",
                "level": "P1",
                "message": (
                    f"本周日均消耗 {money(avg_cost)}，较上周下降 {chg*100:.1f}%；"
                    "若非主动暂停计划，需排查预算 / 限流 / 素材暂停原因。"
                ),
            })
        elif chg >= 0.50:
            out.append({
                "type": "量级",
                "level": "OBSERVE",
                "message": (
                    f"本周日均消耗 {money(avg_cost)}，较上周上升 {chg*100:.1f}%；"
                    "若计划配额上调属正常，若为出价/预算改动需观察转化成本变化。"
                ),
            })
    return out


def compute_anomaly_trend(anomalies, prev_week_state):
    prev_keys = prev_week_state or set()
    for an in anomalies:
        k = (an["type"], an["level"])
        if k in prev_keys:
            an["trend"] = "连续 2 周"
        else:
            an["trend"] = "新发"
    return anomalies


def business_conclusion(curr, prev, materials=None, leads_buckets=None):
    c = curr["合计"]
    a = curr["日均"]
    cost_chg, cost_pct, _ = fmt_change(a["消耗_日均"], prev["日均"]["消耗_日均"])
    leads_chg, leads_pct, _ = fmt_change(a["客资新增_日均"], prev["日均"]["客资新增_日均"])
    eff = a["有效率_日均"] * 100 if a["有效率_日均"] else 0
    cv = a["转化成本_日均"]
    cpl_v = a["CPL_日均"]

    if cost_chg is None:
        qual = "「新口径建立期」"
    elif abs(cost_chg) < 0.05 and abs(leads_chg) < 0.05:
        qual = "「平稳运营」"
    elif cost_chg > 0.10 and leads_chg > 0.10:
        qual = "「量价齐升」"
    elif cost_chg > 0.05 and leads_chg < -0.05:
        qual = "「量价齐跌」"
    elif cost_chg > 0.05 and eff >= 0.7:
        qual = "「质量修复中」"
    elif cost_chg < -0.05 and leads_chg > 0.05:
        qual = "「量升价稳」"
    else:
        qual = "「结构性调整」"

    biz_note = ""
    if leads_buckets:
        valid = leads_buckets.get("明确需求", {}).get("数量", 0) + leads_buckets.get("已加微信", {}).get("数量", 0)
        invalid = leads_buckets.get("无效", {}).get("数量", 0)
        total = sum(b.get("数量", 0) for b in leads_buckets.values())
        if total > 0:
            invalid_pct = invalid / total * 100
            if invalid_pct > 30:
                biz_note = f"客资端无效线索占比 {invalid_pct:.0f}%，定向精度需收紧否定词或扩量决策。"
            elif invalid_pct < 15:
                biz_note = f"客资有效率表现健康（无效占比 {invalid_pct:.0f}%），人群定向总体精准。"

    material_note = ""
    if materials:
        mm = [m for m in materials if m.get("钱效错配")]
        if mm:
            material_note = f"素材端 TOP 中 {len(mm)} 条「钱效错配」（烧钱多、转化少），建议下周调出价或暂停。"

    return (
        f"【本周定性】{qual}。\n"
        f"【核心数字】日均消耗 {money(a['消耗_日均'])}（{cost_pct}）、日均线索 {a['客资新增_日均']:.1f} 条（{leads_pct}）、"
        f"CPL {cpl(cpl_v)}、转化成本 {money(cv)}、有效率 {eff:.1f}%。"
        f"{biz_note}{material_note}"
    )


# --------------------------------------------------------------------------- #
# 文档生成（12 章）
# --------------------------------------------------------------------------- #
def build_weekly_docx(curr, prev, xlsx_data, anomalies, workday_weekend, top_bottom,
                    materials, leads_buckets, top_keywords, p0_candidates, top_plans,
                    start, end, prev_start, prev_end,
                    out_path, cfg):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = "微软雅黑"
    normal.font.size = Pt(10.5)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), "微软雅黑")
    rfonts.set(qn("w:hAnsi"), "微软雅黑")
    rfonts.set(qn("w:eastAsia"), "微软雅黑")

    end_md = md(end)
    start_md = md(start)
    prev_start_md = md(prev_start)
    prev_end_md = md(prev_end)

    add_para(doc, f"OEM 投流周报（{start_md} ~ {end_md}）", size=18, bold=True, color=INK, space_after=4)
    company = cfg.get("company", "<YOUR_COMPANY_NAME>")
    subtitle = cfg.get("report_subtitle") or f"{company} · 抖音本地推 · 深度运营分析版"
    add_para(doc, subtitle, size=10, color=GRAY, space_after=2)
    p_cycle = add_para(
        doc,
        f"数据周期：本周 {start_md} ~ {end_md}  vs  上周 {prev_start_md} ~ {prev_end_md}",
        size=10, bold=True, color="FFFFFF", space_after=2,
    )
    shade_paragraph(p_cycle, RED)
    add_para(doc, f"制作人：{cfg.get('report_meta', {}).get('制作人', 'T·NET')}", size=10, color=LGRAY, space_after=1)
    add_para(doc, "状态：草稿 · 待人工复核后发布", size=10, bold=True, color=RED, space_after=4)

    src_note = []
    if "leads" not in xlsx_data["totally_missing"]:
        src_note.append(f"客资 {len(xlsx_data['leads'])} 条")
    else:
        src_note.append("客资：该源缺失")
    if "video" not in xlsx_data["totally_missing"]:
        src_note.append(f"素材 {len(materials)} 条 TOP")
    else:
        src_note.append("素材：该源缺失")
    if "plan" not in xlsx_data["totally_missing"]:
        src_note.append(f"计划 {len(xlsx_data['plan'])} 条")
    else:
        src_note.append("计划：该源缺失")
    add_para(doc, f"数据范围（7 天）：{' / '.join(src_note)}", size=9, color=GRAY, space_after=8)

    # 一、本周定性
    add_para(doc, "一、本周定性（业务解释版）", size=14, bold=True, color=BLUE, space_after=4)
    conclusion_text = business_conclusion(curr, prev, materials, leads_buckets)
    for line in conclusion_text.split("\n"):
        add_para(doc, line, size=11, color=INK, space_after=2)
    add_para(doc, "", size=4, space_after=4)

    # 二、预算执行
    add_para(doc, "二、预算执行", size=14, bold=True, color=BLUE, space_after=4)
    total_cost = curr["合计"]["消耗"]
    daily_cost = curr["日均"]["消耗_日均"]
    active_days = sum(1 for d in curr["逐日"] if d.get("消耗", 0) > 0)
    add_para(
        doc,
        f"本周累计消耗 {money(total_cost)}；日均 {money(daily_cost)}；连续投放 {active_days}/7 天；周累计环比 vs 上周 {fmt_change(curr['日均']['消耗_日均'], prev['日均']['消耗_日均'])[1]}。",
        size=11, space_after=4,
    )
    if daily_cost < prev["日均"]["消耗_日均"] * 0.7:
        add_para(doc, "⚠ 本周日均消耗较上周明显下滑（≥30%），需排查预算 / 限流 / 素材暂停。", size=10, color=RED, space_after=2)
    elif daily_cost > prev["日均"]["消耗_日均"] * 1.3:
        add_para(doc, "⚠ 本周日均消耗较上周明显上升（≥30%），关注转化成本变化。", size=10, color=RED, space_after=2)
    add_para(doc, "", size=4, space_after=4)

    # 三、核心指标速览
    th = cfg.get("thresholds", {}) or {}
    cost_healthy = th.get("cost_healthy", 30)
    eff_target = th.get("effective_rate_target", 0.6)

    add_para(doc, "三、核心指标速览", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, "表1-本周核心 8 项指标 + 环比 + 健康线对照", size=10, bold=True, color=INK, space_after=2)
    headers_core = ["指标", "本周合计/日均", "上周日均", "环比", "健康线", "判定"]
    core_rows = [
        ("消耗", money(curr["合计"]["消耗"]), money(prev["日均"]["消耗_日均"] * 7), fmt_change(curr["日均"]["消耗_日均"], prev["日均"]["消耗_日均"])[1], "/", "—"),
        ("线索留资", f"{curr['合计']['线索留资']:.0f} 条", f"{prev['日均']['线索留资_日均']:.1f} 条", fmt_change(curr["日均"]["线索留资_日均"], prev["日均"]["线索留资_日均"])[1], "/", "—"),
        ("转化数", f"{curr['合计']['转化数']:.0f} 个", f"{prev['日均']['转化数_日均']:.1f} 个", fmt_change(curr["日均"]["转化数_日均"], prev["日均"]["转化数_日均"])[1], "/", "—"),
        ("CPL（线索成本）", cpl(curr["日均"]["CPL_日均"]), cpl(prev["日均"]["CPL_日均"]), fmt_change(curr["日均"]["CPL_日均"], prev["日均"]["CPL_日均"])[1], "< ¥30", "⚠ 超线" if curr["日均"]["CPL_日均"] > 30 else "正常"),
        ("转化成本", money(curr["日均"]["转化成本_日均"]), money(prev["日均"]["转化成本_日均"]), fmt_change(curr["日均"]["转化成本_日均"], prev["日均"]["转化成本_日均"])[1], f"< {money(cost_healthy)}", "⚠ 超线" if curr["日均"]["转化成本_日均"] > cost_healthy else "正常"),
        ("有效率", as_pct(curr["日均"]["有效率_日均"], 1), as_pct(prev["日均"]["有效率_日均"], 1), "/", f"> {eff_target*100:.0f}%", "达标" if curr["日均"]["有效率_日均"] >= eff_target else "⚠ 不足"),
        ("客资新增", f"{curr['合计']['客资新增']:.0f} 条", f"{prev['日均']['客资新增_日均']:.1f} 条", fmt_change(curr["日均"]["客资新增_日均"], prev["日均"]["客资新增_日均"])[1], "/", "—"),
        ("客资有效", f"{curr['合计']['客资有效']:.0f} 条", f"{prev['日均']['客资有效_日均']:.1f} 条", fmt_change(curr["日均"]["客资有效_日均"], prev["日均"]["客资有效_日均"])[1], "/", "—"),
    ]
    t_core = add_table(doc, 1 + len(core_rows), len(headers_core))
    fill_header(t_core.rows[0], headers_core)
    for ri, (label, cur_v, prev_v, change_pct, healthy, verdict) in enumerate(core_rows, start=1):
        row = t_core.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        fill_data_cell(cells[0], label, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT, bold=True)
        fill_data_cell(cells[1], cur_v, fill=bg)
        fill_data_cell(cells[2], prev_v, fill=bg)
        is_worse = ("⚠" in verdict) or ("下降" in change_pct and label in ("线索留资", "转化数", "客资新增", "客资有效", "有效率")) or \
                   ("上升" in change_pct and label in ("CPL（线索成本）", "转化成本", "消耗"))
        if is_worse:
            fill_data_cell(cells[3], change_pct, fill=ALERT, color=RED, bold=True)
            fill_data_cell(cells[4], healthy, fill=ALERT)
            fill_data_cell(cells[5], verdict, fill=ALERT, color=RED, bold=True)
        else:
            fill_data_cell(cells[3], change_pct, fill=bg)
            fill_data_cell(cells[4], healthy, fill=bg)
            fill_data_cell(cells[5], verdict, fill=bg, bold=(verdict != "—"))
    add_para(doc, "", size=4, space_after=4)

    # 四、本周 vs 上周
    add_para(doc, "四、本周 vs 上周（核心指标对比）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, "表2-关键指标周对比（周合计 / 7 = 日均）", size=10, bold=True, color=INK, space_after=2)
    headers_cmp = ["指标", "本周日均", "上周日均", "变化", "趋势判定"]
    cmp_rows = [
        ("消耗", curr["日均"]["消耗_日均"], prev["日均"]["消耗_日均"], "money"),
        ("线索留资", curr["日均"]["线索留资_日均"], prev["日均"]["线索留资_日均"], "int"),
        ("转化数", curr["日均"]["转化数_日均"], prev["日均"]["转化数_日均"], "int"),
        ("客资新增", curr["日均"]["客资新增_日均"], prev["日均"]["客资新增_日均"], "int"),
        ("CPL", curr["日均"]["CPL_日均"], prev["日均"]["CPL_日均"], "money"),
        ("有效率", curr["日均"]["有效率_日均"], prev["日均"]["有效率_日均"], "pct"),
    ]
    t_cmp = add_table(doc, 1 + len(cmp_rows), len(headers_cmp))
    fill_header(t_cmp.rows[0], headers_cmp)
    for ri, (label, cur_v, prev_v, mode) in enumerate(cmp_rows, start=1):
        row = t_cmp.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        fill_data_cell(cells[0], label, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT, bold=True)
        if mode == "pct":
            fill_data_cell(cells[1], as_pct(cur_v, 1), fill=bg)
            fill_data_cell(cells[2], as_pct(prev_v, 1), fill=bg)
        elif mode == "money":
            fill_data_cell(cells[1], money(cur_v, 2), fill=bg)
            fill_data_cell(cells[2], money(prev_v, 2), fill=bg)
        else:
            fill_data_cell(cells[1], as_int_or_num(cur_v), fill=bg)
            fill_data_cell(cells[2], as_int_or_num(prev_v), fill=bg)
        _, pct, word = fmt_change(cur_v, prev_v)
        is_worse = (
            (label in ("CPL", "消耗") and cur_v > prev_v) or
            (label in ("线索留资", "转化数", "客资新增") and cur_v < prev_v) or
            (label == "有效率" and cur_v < prev_v)
        )
        if is_worse:
            fill_data_cell(cells[3], pct, fill=ALERT, color=RED, bold=True)
            fill_data_cell(cells[4], word, fill=ALERT, color=RED, bold=True)
        else:
            fill_data_cell(cells[3], pct, fill=bg)
            fill_data_cell(cells[4], word, fill=bg)
    add_para(doc, "", size=4, space_after=4)

    # 五、周内节奏
    add_para(doc, "五、周内节奏（含业务解释）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, weekly_rhythm(curr["逐日"]), size=11, space_after=6)

    # 六、TOP/谷底日
    add_para(doc, "六、本周 TOP 日 & 谷底日（含归因）", size=14, bold=True, color=BLUE, space_after=4)
    best = top_bottom["best"]
    worst = top_bottom["worst"]
    if best and worst and best["日期"] != worst["日期"]:
        headers_tb = ["排名", "日期", "星期", "消耗", "线索留资", "转化数", "CPL", "有效率"]
        t_tb = add_table(doc, 3, len(headers_tb))
        fill_header(t_tb.rows[0], headers_tb)
        for ri, (label, row_data) in enumerate([("本周最佳", best), ("本周谷底", worst)], start=1):
            row = t_tb.rows[ri]
            cells = row.cells
            bg = LIGHT_BLUE if ri == 1 else ALERT
            fill_data_cell(cells[0], label, fill=bg, bold=True, color=BLUE if ri == 1 else RED)
            fill_data_cell(cells[1], md(row_data["日期"]), fill=bg)
            fill_data_cell(cells[2], row_data["星期"], fill=bg)
            fill_data_cell(cells[3], money(row_data["消耗"], 0), fill=bg)
            fill_data_cell(cells[4], as_int_or_num(row_data["线索留资"]), fill=bg)
            fill_data_cell(cells[5], as_int_or_num(row_data["转化数"]), fill=bg)
            fill_data_cell(cells[6], cpl(row_data["CPL"]), fill=bg)
            fill_data_cell(cells[7], as_pct(row_data["有效率"], 1), fill=bg)
        weekday_name = best["星期"]
        is_weekend = weekday_name in ("周六", "周日")
        note = (
            f"【最佳日归因】{md(best['日期'])}（{best['星期']}）消耗 {money(best['消耗'])}, "
            f"线索 {int(best['线索留资'])} 条, 转化 {int(best['转化数'])} 个, CPL {cpl(best['CPL'])}, 有效率 {best['有效率']*100:.1f}%；"
            f"推测：{'周末人群精准度更高' if is_weekend else '工作日定向命中率高'}，下周复用其人群 + 素材组合。"
        )
        add_para(doc, note, size=10, space_after=4)
        note2 = (
            f"【谷底日归因】{md(worst['日期'])}（{worst['星期']}）消耗 {money(worst['消耗'])}, "
            f"线索 {int(worst['线索留资'])} 条, CPL {cpl(worst['CPL'])}, 有效率 {worst['有效率']*100:.1f}%；"
            "排查限流 / 预算紧张 / 计划暂停等可能原因。"
        )
        add_para(doc, note2, size=10, space_after=8)
    else:
        add_para(doc, "本周数据点不足或无显著差异，跳过 TOP / 谷底识别。", size=10, space_after=4)

    # 七、工作日 vs 周末
    add_para(doc, "七、工作日 vs 周末（节奏差异）", size=14, bold=True, color=BLUE, space_after=4)
    wd = workday_weekend["工作日"]
    we = workday_weekend["周末"]
    headers_we = ["指标", f"工作日日均({wd['天数']}天)", f"周末日均({we['天数']}天)", "变化", "判定"]
    we_rows = [
        ("消耗", wd["消耗_日均"], we["消耗_日均"], "money"),
        ("展示", wd["展示_日均"], we["展示_日均"], "int"),
        ("线索留资", wd["线索留资_日均"], we["线索留资_日均"], "int"),
        ("转化数", wd["转化数_日均"], we["转化数_日均"], "int"),
        ("有效率", wd["有效率_日均"], we["有效率_日均"], "pct"),
        ("CPL", wd["CPL_日均"], we["CPL_日均"], "money"),
    ]
    t_we = add_table(doc, 1 + len(we_rows), len(headers_we))
    fill_header(t_we.rows[0], headers_we)
    for ri, (label, cur_v, prev_v, mode) in enumerate(we_rows, start=1):
        row = t_we.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        fill_data_cell(cells[0], label, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT, bold=True)
        if mode == "pct":
            fill_data_cell(cells[1], as_pct(cur_v, 1), fill=bg)
            fill_data_cell(cells[2], as_pct(prev_v, 1), fill=bg)
        elif mode == "money":
            fill_data_cell(cells[1], money(cur_v, 2), fill=bg)
            fill_data_cell(cells[2], money(prev_v, 2), fill=bg)
        else:
            fill_data_cell(cells[1], as_int_or_num(cur_v), fill=bg)
            fill_data_cell(cells[2], as_int_or_num(prev_v), fill=bg)
        _, pct, word = fmt_change(cur_v, prev_v)
        is_worse = (
            (label in ("消耗", "CPL") and cur_v > prev_v) or
            (label in ("线索留资", "转化数", "有效率") and cur_v < prev_v)
        )
        if is_worse:
            fill_data_cell(cells[3], pct, fill=ALERT, color=RED, bold=True)
            fill_data_cell(cells[4], word, fill=ALERT, color=RED, bold=True)
        else:
            fill_data_cell(cells[3], pct, fill=bg)
            fill_data_cell(cells[4], word, fill=bg)
    add_para(doc, "", size=4, space_after=4)

    # 八、素材表现 TOP 5
    add_para(doc, "八、素材表现 TOP 5", size=14, bold=True, color=BLUE, space_after=4)
    if "video" in xlsx_data["totally_missing"]:
        add_para(doc, "【该源缺失】archive/视频分析数据全周缺失，跳过本节。", size=10, color=GRAY, space_after=4)
    elif not materials:
        add_para(doc, "本周无素材数据。", size=10, space_after=4)
    else:
        headers_m = ["排名", "日期", "素材标题（前30字）", "消耗", "转化", "CPL", "5秒率", "完播率", "错配"]
        t_m = add_table(doc, 1 + len(materials), len(headers_m))
        fill_header(t_m.rows[0], headers_m)
        for ri, m in enumerate(materials, start=1):
            row = t_m.rows[ri]
            cells = row.cells
            bg = ZEBRA if ri % 2 == 1 else None
            title_short = (m["视频标题"][:30] + "…") if len(m["视频标题"]) > 30 else m["视频标题"]
            fill_data_cell(cells[0], f"TOP{ri}", fill=bg, bold=True)
            fill_data_cell(cells[1], md(m["_date"]), fill=bg)
            fill_data_cell(cells[2], title_short, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
            fill_data_cell(cells[3], money(m["消耗"], 0), fill=bg)
            fill_data_cell(cells[4], as_int_or_num(m["转化数"]), fill=bg)
            fill_data_cell(cells[5], cpl(m["转化成本"]), fill=bg)
            fill_data_cell(cells[6], as_pct(m["5秒播放率"], 1), fill=bg)
            fill_data_cell(cells[7], as_pct(m["完播率"], 1), fill=bg)
            fill_data_cell(cells[8], "⚠" if m["钱效错配"] else "—", fill=(ALERT if m["钱效错配"] else bg), color=RED if m["钱效错配"] else None, bold=m["钱效错配"])
        add_para(doc, "说明：「错配」= 消耗占比 > 转化占比 + 差距 > 20pp，提示「烧钱多、转化少」。", size=9, color=GRAY, space_after=4)

    # 九、客资质量
    add_para(doc, "九、客资质量分析", size=14, bold=True, color=BLUE, space_after=4)
    if "leads" in xlsx_data["totally_missing"]:
        add_para(doc, "【该源缺失】archive/客资中心数据全周缺失，跳过本节。", size=10, color=GRAY, space_after=4)
    elif not leads_buckets:
        add_para(doc, "本周无客资数据。", size=10, space_after=4)
    else:
        total_leads = sum(b["数量"] for b in leads_buckets.values())
        headers_lb = ["意向分桶", "数量", "占比", "代表线索"]
        t_lb = add_table(doc, 1 + len([k for k, v in leads_buckets.items() if v["数量"] > 0]), len(headers_lb))
        fill_header(t_lb.rows[0], headers_lb)
        ri = 1
        for bname in ["明确需求", "考虑中", "已加微信", "渠道代理", "无效", "其他"]:
            b = leads_buckets.get(bname)
            if not b or b["数量"] == 0:
                continue
            row = t_lb.rows[ri]
            cells = row.cells
            bg = ALERT if bname == "无效" else (ZEBRA if ri % 2 == 1 else None)
            fill_data_cell(cells[0], bname, fill=bg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
            fill_data_cell(cells[1], f"{b['数量']} 条", fill=bg)
            fill_data_cell(cells[2], as_pct(b["占比"], 1), fill=bg)
            reps = " · ".join(((l.get("姓名") or "未命名") + (f"({l.get('手机号归属地','') or l.get('所在城市','') or ''})") for l in b["线索"][:2]))
            fill_data_cell(cells[3], reps or "—", fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
            ri += 1
        add_para(doc, f"本周新增客资 {total_leads} 条，业务高意向（明确需求 + 已加微信）合计 {leads_buckets.get('明确需求', {}).get('数量', 0) + leads_buckets.get('已加微信', {}).get('数量', 0)} 条。", size=10, space_after=4)

        if p0_candidates:
            add_para(doc, "P0 线索（次日优先回访）", size=11, bold=True, color=BLUE, space_after=2)
            headers_p0 = ["时间", "姓名", "归属地", "阶段", "跟进摘要"]
            t_p0 = add_table(doc, 1 + len(p0_candidates), len(headers_p0))
            fill_header(t_p0.rows[0], headers_p0)
            for ri, c in enumerate(p0_candidates, start=1):
                row = t_p0.rows[ri]
                cells = row.cells
                bg = ALERT if ri == 1 else (ZEBRA if ri % 2 == 1 else None)
                time_short = (c["时间"] or "")[5:16] if c["时间"] else "—"
                fill_data_cell(cells[0], time_short, fill=bg)
                fill_data_cell(cells[1], c["姓名"] or "未命名", fill=bg)
                fill_data_cell(cells[2], c["归属地"] or "—", fill=bg)
                fill_data_cell(cells[3], c["阶段"], fill=bg)
                fill_data_cell(cells[4], c["跟进摘要"] or "—", fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
            add_para(doc, "建议：明日 10 点前集中回访 P0 线索，确认规格 / 交期。", size=10, color=RED, space_after=6)

        if top_keywords:
            add_para(doc, "客户搜索关键词 TOP", size=11, bold=True, color=BLUE, space_after=2)
            headers_kw = ["关键词", "出现次数"]
            t_kw = add_table(doc, 1 + len(top_keywords), len(headers_kw))
            fill_header(t_kw.rows[0], headers_kw)
            for ri, (kw, cnt) in enumerate(top_keywords, start=1):
                row = t_kw.rows[ri]
                cells = row.cells
                bg = ZEBRA if ri % 2 == 1 else None
                fill_data_cell(cells[0], kw, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
                fill_data_cell(cells[1], f"{cnt} 次", fill=bg)
            add_para(doc, "建议：根据高频关键词优化定向词包 / 计划命名 / 标题钩子。", size=9, color=GRAY, space_after=4)

    # 十、本周异常
    add_para(doc, "十、本周异常（带连续趋势）", size=14, bold=True, color=BLUE, space_after=4)
    if not anomalies:
        add_para(doc, "• 本周未检测到显著异常，继续保持当前投放节奏。", size=10, color=INK, space_after=4)
    else:
        headers_an = ["级别", "类型", "诊断", "趋势"]
        t_an = add_table(doc, 1 + len(anomalies), len(headers_an))
        fill_header(t_an.rows[0], headers_an)
        for ri, an in enumerate(anomalies, start=1):
            row = t_an.rows[ri]
            cells = row.cells
            level = an["level"]
            bg = ALERT if level == "P0" else (LIGHT_BLUE if level == "P1" else ZEBRA if ri % 2 == 1 else None)
            fill_data_cell(cells[0], level, fill=bg, bold=True, color=RED if level == "P0" else INK)
            fill_data_cell(cells[1], an["type"], fill=bg, bold=True)
            fill_data_cell(cells[2], an["message"], fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
            trend_label = an.get("trend", "—")
            trend_color = RED if "连续" in trend_label else INK
            fill_data_cell(cells[3], trend_label, fill=bg, bold=True, color=trend_color)
    add_para(doc, "", size=4, space_after=4)

    # 十一、下周行动
    add_para(doc, "十一、下周行动（量化 + 时限）", size=14, bold=True, color=BLUE, space_after=4)
    actions = []
    p0_count = 0
    for an in anomalies:
        level = an["level"]
        if level == "P0":
            p0_count += 1
            actions.append({
                "level": "P0",
                "action": an["message"].split("，")[0] + "，立即跟进。",
                "deadline": "24-48 小时内",
                "reason": f"{an['type']} 异常；{an.get('trend', '新发')}。",
            })
        elif level == "P1":
            actions.append({
                "level": "P1",
                "action": an["message"].split("，")[0] + "，需关注。",
                "deadline": "本周内",
                "reason": f"{an['type']} 异常；{an.get('trend', '新发')}。",
            })
    mm = [m for m in materials if m.get("钱效错配")]
    if mm:
        actions.append({
            "level": "P0",
            "action": f"素材端 {len(mm)} 条「钱效错配」需立即调价或暂停（TOP1={mm[0]['视频标题'][:20]}…）。",
            "deadline": "今日 EOD 前",
            "reason": "消耗占比 > 转化占比 + 差距 > 20pp。",
        })
    if top_plans:
        top1 = top_plans[0]
        actions.append({
            "level": "P2",
            "action": f"TOP 计划「{top1['单元名称']}」消耗 {money(top1['消耗'], 0)} 占比最高，下周复核是否过度集中。",
            "deadline": "下周内",
            "reason": "预算集中度过高，结构风险。",
        })
    if we and we.get("线索留资_日均", 0) > 0 and wd.get("线索留资_日均", 0) > 0:
        weekend_leads = we["线索留资_日均"]
        workday_leads = wd["线索留资_日均"]
        if weekend_leads > workday_leads * 1.2:
            actions.append({
                "level": "P2",
                "action": f"周末线索日均 {weekend_leads:.1f} 显著高于工作日 {workday_leads:.1f}，可考虑周末提预算。",
                "deadline": "下周内",
                "reason": "周末人群精准度更高。",
            })
    if not actions:
        actions.append({"level": "P2", "action": "保持当前节奏，下周复盘成功模式。", "deadline": "下周日", "reason": "本周无显著异常。"})
    actions.append({"level": "P2", "action": "持续维护否定词库，重点屏蔽「零售/个人自用/试吃/便宜」等低质词。", "deadline": "持续", "reason": "基础运营。"})
    actions.append({"level": "P2", "action": "周中复盘一次素材播放率与完播率，淘汰 5秒率 < 10% 的低质素材。", "deadline": "本周三", "reason": "素材质量是转化漏斗起点。"})

    headers_act = ["级别", "行动 + 业务理由", "时限"]
    t_act = add_table(doc, 1 + len(actions), len(headers_act))
    fill_header(t_act.rows[0], headers_act)
    for ri, a in enumerate(actions, start=1):
        row = t_act.rows[ri]
        cells = row.cells
        bg = ALERT if a["level"] == "P0" else (LIGHT_BLUE if a["level"] == "P1" else (ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[0], a["level"], fill=bg, bold=True, color=RED if a["level"] == "P0" else INK)
        _act = a["action"] + (chr(10) + "理由：" + a["reason"] if a["reason"] else "")
        fill_data_cell(cells[1], _act, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(cells[2], a["deadline"], fill=bg, bold=True)
    add_para(doc, "", size=4, space_after=4)

    # 十二、附录
    add_para(doc, "十二、附录：本周逐日明细（8 列）", size=14, bold=True, color=BLUE, space_after=4)
    headers_day = ["日期", "星期", "消耗", "点击", "点击率", "线索留资", "转化数", "有效率"]
    t_day = add_table(doc, 1 + len(curr["逐日"]), len(headers_day))
    fill_header(t_day.rows[0], headers_day)
    for ri, d in enumerate(curr["逐日"], start=1):
        row = t_day.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        fill_data_cell(cells[0], md(d["日期"]), fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(cells[1], d["星期"], fill=bg)
        fill_data_cell(cells[2], money(d["消耗"], 0), fill=bg)
        fill_data_cell(cells[3], as_int_or_num(d["点击"]), fill=bg)
        fill_data_cell(cells[4], as_pct(d["点击率"], 2), fill=bg)
        fill_data_cell(cells[5], as_int_or_num(d["线索留资"]), fill=bg)
        fill_data_cell(cells[6], as_int_or_num(d["转化数"]), fill=bg)
        fill_data_cell(cells[7], as_pct(d["有效率"], 1), fill=bg)

    add_para(doc, "─" * 40, size=10, color=LGRAY, space_after=2)
    now = datetime.now()
    add_para(doc, f"报告生成时间：{now.year} 年 {now.month:02d} 月 {now.day:02d} 日 {now.hour:02d}:{now.minute:02d}", size=10, color=LGRAY, space_after=1)
    add_para(doc, f"数据周期：{start_md} ~ {end_md}（共 7 天）vs 上周 {prev_start_md} ~ {prev_end_md}（共 7 天）", size=10, color=LGRAY, space_after=1)
    add_para(doc, "数据来源：history/metrics_history.json（日级）+ archive/<date>/ 三类 xlsx（客资/素材/计划级）", size=10, color=LGRAY, space_after=1)
    add_para(doc, "（内容由AI生成，仅供参考；负责人复核后再对外发布）", size=10, color=LGRAY, space_after=0)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    doc.save(out_path)


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def main():
    print("[Kirin] OEM 投流周报 v1.1 负责人版")
    ap = argparse.ArgumentParser(description="OEM 投流周报（业务分析版）")
    ap.add_argument("--week-end", required=True, help="上周日 YYYY-MM-DD")
    ap.add_argument("--config", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    cfg_path = args.config or os.path.join(PROJECT_ROOT, "config.json")
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    history_file = cfg.get("history_file", "metrics_history.json")
    history_path = os.path.join(HISTORY_DIR, history_file)
    history = load_history(history_path)

    dates, prev_dates, start, end, prev_start, prev_end = date_range(args.week_end)
    missing_dates = [d for d in dates if d not in history]
    if missing_dates:
        raise SystemExit(f"[weekly_report] history 缺失日期：{', '.join(missing_dates)}")
    missing_prev = [d for d in prev_dates if d not in history]
    if missing_prev:
        raise SystemExit(f"[weekly_report] history 缺失上周日期：{', '.join(missing_prev)}")

    curr = compute_week(history, dates)
    prev = compute_week(history, prev_dates)

    xlsx_data = load_week_xlsx(dates)
    if len(xlsx_data["totally_missing"]) == 3:
        raise SystemExit("[weekly_report] archive/ 本周 3 类源全缺，无法生成业务分析报告")

    materials = compute_top_materials(xlsx_data["video"], top_n=5)
    leads_buckets = compute_lead_buckets(xlsx_data["leads"]) if "leads" not in xlsx_data["totally_missing"] else {}
    top_keywords = compute_top_keywords(xlsx_data["leads"], top_n=5) if "leads" not in xlsx_data["totally_missing"] else []
    p0_candidates = compute_p0_candidates(xlsx_data["leads"], top_n=5) if "leads" not in xlsx_data["totally_missing"] else []
    top_plans = compute_top_plans(xlsx_data["plan"], top_n=3) if "plan" not in xlsx_data["totally_missing"] else []

    workday_weekend = compute_workday_weekend(curr["逐日"])
    top_bottom = compute_top_bottom(curr["逐日"])
    anomalies = detect_anomalies(curr, prev, cfg)
    prev_anomaly_keys = set()
    prev_cv = prev["日均"]["转化成本_日均"]
    cost_healthy = cfg.get("thresholds", {}).get("cost_healthy", 30)
    if prev_cv > cost_healthy:
        prev_anomaly_keys.add(("成本", "P0"))
    if prev["日均"]["有效率_日均"] < cfg.get("thresholds", {}).get("effective_rate_target", 0.6):
        prev_anomaly_keys.add(("客资质量", "P0"))
        prev_anomaly_keys.add(("客资质量", "P1"))
        prev_anomaly_keys.add(("客资质量", "OBSERVE"))
    anomalies = compute_anomaly_trend(anomalies, prev_anomaly_keys)

    out_path = args.out or os.path.join(PROJECT_ROOT, "报告", f"OEM投流周报_{start}_to_{end}.docx")
    build_weekly_docx(curr, prev, xlsx_data, anomalies, workday_weekend, top_bottom,
                    materials, leads_buckets, top_keywords, p0_candidates, top_plans,
                    start, end, prev_start, prev_end, out_path, cfg)
    print(f"[weekly_report] 完成 -> {out_path}")
    print(f"  本周：{start} ~ {end}（{len(dates)} 天）消耗 {curr['合计']['消耗']:.2f} / 线索 {curr['合计']['线索留资']:.0f} / 转化 {curr['合计']['转化数']:.0f}")
    print(f"  上周：{prev_start} ~ {prev_end}（对照）")
    print(f"  素材 TOP：{len(materials)} 条 / 客资：{len(xlsx_data['leads'])} 条 / 计划 TOP：{len(top_plans)} 条")
    print(f"  异常：{len(anomalies)} 条")
    if xlsx_data["totally_missing"]:
        print(f"  ⚠ 缺失源：{', '.join(xlsx_data['totally_missing'])}")


if __name__ == "__main__":
    main()