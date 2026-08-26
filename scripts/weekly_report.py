#!/usr/bin/env python3
# Author: Kirin
"""抖音本地推 OEM 投流日报 - 周报生成器。

基于 history/metrics_history.json 已累积的日级指标快照，聚合最近 7 天的
合计 / 日均 / 逐日趋势，并跟上周对比生成周报 docx。不依赖浏览器，
30 秒内即可完成。数据缺失时直接报错（不静默兜底）。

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


# --------------------------------------------------------------------------- #
# 版式常量（与日报一致）
# --------------------------------------------------------------------------- #
RED = "C0392B"
ZEBRA = "F5F6FA"
ALERT = "FDEAEA"
BLUE = "2A5C8A"
LIGHT_BLUE = "EBF5FB"
INK = "1A1A1A"
GRAY = "95A5A6"
LGRAY = "999999"


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color)


# --------------------------------------------------------------------------- #
# 版式工具（拷自 build_report.py，保持日报视觉一致）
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
# 数据加载与校验
# --------------------------------------------------------------------------- #
def load_history(history_path: str) -> dict:
    """读取 history json，按日期索引。"""
    if not os.path.exists(history_path):
        raise SystemExit(f"[weekly_report] history 不存在：{history_path}")
    try:
        with open(history_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        raise SystemExit(f"[weekly_report] history 解析失败：{e}")


def validate_week(history: dict, dates: list) -> None:
    """校验 7 天数据齐全，缺任一天直接报错。"""
    missing = [d for d in dates if d not in history]
    if missing:
        raise SystemExit(f"[weekly_report] history 缺失日期：{', '.join(missing)}")


def date_range(week_end: str) -> tuple:
    """从上周日 (week_end) 算 [start, end] 7 天 + 上周对比 [prev_start, prev_end]。"""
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


# --------------------------------------------------------------------------- #
# 指标计算
# --------------------------------------------------------------------------- #
SUM_KEYS = ("消耗", "展示", "点击", "播放量", "进入私信", "私信咨询",
            "私信留资", "线索留资", "转化数", "客资新增", "客资有效",
            "客资无效", "系统高意向")


def _safe_num(v, default=0.0):
    if v is None or v == "":
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def compute_week(history: dict, dates: list) -> dict:
    """聚合 7 天的合计 / 日均 / 逐日指标。"""
    week = {k: 0.0 for k in SUM_KEYS}
    daily = []
    for d in dates:
        day = history[d]
        rec = {k: _safe_num(day.get(k)) for k in SUM_KEYS}
        rec["日期"] = d
        rec["星期"] = day.get("星期", "")
        rec["点击率"] = _safe_num(day.get("点击率"))
        rec["有效率"] = _safe_num(day.get("有效率"))
        rec["平均千次展示费用"] = _safe_num(day.get("平均千次展示费用"))
        rec["转化成本"] = _safe_num(day.get("转化成本"))
        rec["线索留资成本"] = _safe_num(day.get("线索留资成本"))
        daily.append(rec)
        for k in SUM_KEYS:
            week[k] += rec[k]

    # 日均
    n = len(dates)
    avg = {f"{k}_日均": (week[k] / n if n else 0.0) for k in SUM_KEYS}
    avg["点击率_日均"] = (
        sum(d["点击率"] for d in daily if d["点击率"]) / n
        if n and any(d["点击率"] for d in daily) else 0.0
    )
    avg["有效率_日均"] = (
        sum(d["有效率"] for d in daily if d["有效率"]) / n
        if n and any(d["有效率"] for d in daily) else 0.0
    )
    avg["CPM_日均"] = (
        week["消耗"] / (week["展示"] / 1000.0)
        if week["展示"] > 0 else 0.0
    )
    avg["转化成本_日均"] = (
        week["消耗"] / week["转化数"]
        if week["转化数"] > 0 else 0.0
    )
    avg["线索留资成本_日均"] = (
        week["消耗"] / week["线索留资"]
        if week["线索留资"] > 0 else 0.0
    )
    avg["私信留资率_日均"] = (
        week["私信留资"] / week["私信咨询"]
        if week["私信咨询"] > 0 else 0.0
    )
    return {"合计": week, "日均": avg, "逐日": daily}


def fmt_change(cur, prev):
    """百分比变化，含趋势词。"""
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


def weekly_conclusion(curr: dict, prev: dict) -> str:
    """本周走势定性 + 关键数字。"""
    c = curr["合计"]
    a = curr["日均"]
    cost = c["消耗"]
    leads = c["客资新增"]
    valid = c["客资有效"]
    invalid = c["客资无效"]
    cv = c["转化数"]

    # 跟上周对比的核心 4 指标
    cost_chg, cost_pct, cost_word = fmt_change(a["消耗_日均"], prev["日均"]["消耗_日均"])
    leads_chg, leads_pct, leads_word = fmt_change(a["客资新增_日均"], prev["日均"]["客资新增_日均"])
    eff = a["有效率_日均"] * 100 if a["有效率_日均"] else 0
    cv_cost = a["转化成本_日均"]

    # 定性档位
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

    valid_rate = a["有效率_日均"] * 100 if a["有效率_日均"] else 0
    return (
        f"【本周定性】{qual}：7 天合计消耗 {cost:.2f} 元、线索留资 {c['线索留资']:.0f} 条、"
        f"转化 {cv:.0f} 个（转化成本 {cv_cost:.2f} 元）；客资端 {leads:.0f} 条、有效 {valid:.0f} 条、"
        f"有效率 {valid_rate:.1f}%。"
        f" / 【核心数字】本周日均消耗 {a['消耗_日均']:.2f} 元（{cost_pct} / {cost_word}）、"
        f"线索 {a['客资新增_日均']:.1f} 条/日（{leads_pct} / {leads_word}）、"
        f"有效率 {a['有效率_日均']*100:.1f}% / 转化成本 {a['转化成本_日均']:.2f} 元 / CPM {a['CPM_日均']:.2f} 元。"
    )


def detect_anomalies(curr: dict, prev: dict, cfg: dict) -> list:
    """基于规则的异常检测（P0/P1/OBSERVE）。"""
    th = cfg.get("thresholds", {}) or {}
    cost_healthy = th.get("cost_healthy", 30)
    eff_target = th.get("effective_rate_target", 0.6)
    out = []

    avg_eff = curr["日均"]["有效率_日均"]
    if avg_eff and avg_eff < eff_target:
        gap = eff_target - avg_eff
        if gap > 0.15:
            level = "P0"
        elif gap > 0.05:
            level = "P1"
        else:
            level = "OBSERVE"
        out.append({
            "type": "客资质量",
            "level": level,
            "message": (
                f"本周有效率均值 {avg_eff*100:.1f}%，低于目标 {eff_target*100:.0f}%；"
                f"客资端 {curr['合计']['客资新增']:.0f} 条中无效 {curr['合计']['客资无效']:.0f} 条，"
                "建议结合跟进记录归类、定向收紧与否定词加固。"
            ),
        })

    avg_cv_cost = curr["日均"]["转化成本_日均"]
    if avg_cv_cost and avg_cv_cost > cost_healthy:
        # 检查上周同指标
        prev_cost = prev["日均"]["转化成本_日均"]
        if prev_cost > cost_healthy:
            level = "P0"
            suffix = "已连续 2 周高于健康线"
        else:
            level = "P1"
            suffix = "首次突破健康线"
        out.append({
            "type": "成本",
            "level": level,
            "message": (
                f"本周转化成本均值 {avg_cv_cost:.2f} 元 / 转化 {curr['合计']['转化数']:.0f} 个；"
                f"{suffix}（{cost_healthy:.2f} 元），建议结合出价与定向复核，"
                "避免下周延续。"
            ),
        })

    # 量级异常
    avg_cost = curr["日均"]["消耗_日均"]
    prev_cost_avg = prev["日均"]["消耗_日均"]
    if prev_cost_avg > 0:
        chg = (avg_cost - prev_cost_avg) / prev_cost_avg
        if chg <= -0.30:
            out.append({
                "type": "量级",
                "level": "P1",
                "message": (
                    f"本周日均消耗 {avg_cost:.2f} 元，较上周下降 {chg*100:.1f}%；"
                    "若非主动暂停计划，需排查预算 / 限流 / 素材暂停原因。"
                ),
            })
        elif chg >= 0.50:
            out.append({
                "type": "量级",
                "level": "OBSERVE",
                "message": (
                    f"本周日均消耗 {avg_cost:.2f} 元，较上周上升 {chg*100:.1f}%；"
                    "若计划配额上调属正常，若为出价/预算改动需观察转化成本变化。"
                ),
            })

    return out


def compute_workday_weekend(daily):
    """工作日（周一-周五）vs 周末（周六-周日）的日均对比。"""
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
            "转化成本_日均": _avg(workdays, "消耗") / _avg(workdays, "转化数") if _avg(workdays, "转化数") > 0 else 0,
        },
        "周末": {
            "天数": len(weekends),
            "消耗_日均": _avg(weekends, "消耗"),
            "展示_日均": _avg(weekends, "展示"),
            "点击_日均": _avg(weekends, "点击"),
            "线索留资_日均": _avg(weekends, "线索留资"),
            "转化数_日均": _avg(weekends, "转化数"),
            "有效率_日均": _avg(weekends, "有效率"),
            "转化成本_日均": _avg(weekends, "消耗") / _avg(weekends, "转化数") if _avg(weekends, "转化数") > 0 else 0,
        },
    }


def compute_top_bottom(daily):
    """识别本周最高效/最低效日（综合线索留资、转化成本、有效率）。"""
    if not daily:
        return {"best": None, "worst": None}

    def _score(r):
        leads = r.get("线索留资") or 0
        cv_cost = r.get("转化成本") or 999
        eff = r.get("有效率") or 0
        return leads * 10 + eff * 50 - cv_cost * 0.5

    scored = [(r, _score(r)) for r in daily]
    scored.sort(key=lambda x: x[1], reverse=True)
    best = scored[0][0]
    worst = scored[-1][0] if len(scored) > 1 else None
    return {"best": best, "worst": worst}


def weekly_rhythm(daily):
    """周内节奏速览文字。"""
    if not daily:
        return "本周数据不足，无法分析节奏。"

    cost_series = [(r["日期"], r.get("消耗", 0) or 0, r.get("线索留资", 0) or 0) for r in daily]
    max_cost = max(cost_series, key=lambda x: x[1])
    min_cost = min(cost_series, key=lambda x: x[1])
    max_leads = max(cost_series, key=lambda x: x[2])
    min_leads = min(cost_series, key=lambda x: x[2])

    def _md(d):
        return d[5:7] + "/" + d[8:10]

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
        f"【周内节奏】{trend}。消耗峰值 {_md(max_cost[0])}（¥{max_cost[1]:.0f}）、"
        f"低谷 {_md(min_cost[0])}（¥{min_cost[1]:.0f}）；"
        f"线索峰值 {_md(max_leads[0])}（{int(max_leads[2])} 条）、"
        f"低谷 {_md(min_leads[0])}（{int(min_leads[2])} 条）。"
        f"建议下周参照峰值日的人群定向 / 素材组合；低谷日检查是否限流或预算紧张。"
    )


# --------------------------------------------------------------------------- #
# 文档生成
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


def build_weekly_docx(curr: dict, prev: dict, anomalies: list,
                    workday_weekend: dict,
                    top_bottom: dict,
                    start: str, end: str, prev_start: str, prev_end: str,
                    out_path: str, cfg: dict) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.0)

    # 全局字体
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

    # ---- 标题区 ----
    end_md = end[5:7] + "/" + end[8:10]
    start_md = start[5:7] + "/" + start[8:10]
    add_para(doc, f"OEM 投流周报（{start_md} ~ {end_md}）", size=16, bold=True, color=INK, space_after=2)
    company = cfg.get("company", "<YOUR_COMPANY_NAME>")
    subtitle = cfg.get("report_subtitle", f"{company} · 抖音本地推 · 深度分析版")
    add_para(doc, subtitle, size=10, color=GRAY, space_after=2)
    p_cycle = add_para(doc, f"数据周期：本周（{start_md} ~ {end_md}）  vs  上周（{prev_start[5:7]}/{prev_start[8:10]} ~ {prev_end[5:7]}/{prev_end[8:10]}）",
                       size=10, bold=True, color="FFFFFF", space_after=2)
    shade_paragraph(p_cycle, RED)
    add_para(doc, f"制作人：{cfg.get('report_meta', {}).get('制作人', 'T·NET')}",
             size=10, color=LGRAY, space_after=2)
    add_para(doc, "状态：草稿 · 待人工复核后发布", size=10, bold=True, color=RED, space_after=8)

    # ---- 核心结论 ----
    t0 = add_table(doc, 1, 1)
    cell = t0.rows[0].cells[0]
    shade_cell(cell, LIGHT_BLUE)
    set_cell_border(cell, "left", BLUE, size="24")
    cell_text(cell, "核心结论", size=10.5, bold=True, color=BLUE)
    p = cell.add_paragraph()
    run = p.add_run(weekly_conclusion(curr, prev))
    set_run(run, size=10)
    doc.add_paragraph()

    # ---- 周内节奏速览 ----
    add_para(doc, "一、本周节奏速览", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, weekly_rhythm(curr["逐日"]), size=11, space_after=6)

    # ---- 工作日 vs 周末 ----
    add_para(doc, "二、工作日 vs 周末（日均对比）", size=14, bold=True, color=BLUE, space_after=4)
    wd = workday_weekend["工作日"]
    we = workday_weekend["周末"]
    add_para(doc, f"表1-本周工作日 {wd['天数']} 天 vs 周末 {we['天数']} 天的日均指标",
             size=10, bold=True, color=INK, space_after=2)
    headers_we = ["指标", f"工作日日均({wd['天数']}天)", f"周末日均({we['天数']}天)", "变化", "判定"]
    we_rows = [
        ("消耗", wd["消耗_日均"], we["消耗_日均"], "money"),
        ("展示", wd["展示_日均"], we["展示_日均"], "int"),
        ("线索留资", wd["线索留资_日均"], we["线索留资_日均"], "int"),
        ("转化数", wd["转化数_日均"], we["转化数_日均"], "int"),
        ("有效率", wd["有效率_日均"], we["有效率_日均"], "pct"),
        ("转化成本", wd["转化成本_日均"], we["转化成本_日均"], "money"),
    ]
    t_we = add_table(doc, 1 + len(we_rows), len(headers_we))
    fill_header(t_we.rows[0], headers_we)
    for ri, (label, cur_v, prev_v, mode) in enumerate(we_rows, start=1):
        row = t_we.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        fill_data_cell(cells[0], label, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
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
            (label in ("消耗", "转化成本") and cur_v > prev_v) or
            (label in ("线索留资", "转化数", "有效率") and cur_v < prev_v)
        )
        if is_worse:
            fill_data_cell(cells[3], pct, fill=ALERT, color=RED, bold=True)
            fill_data_cell(cells[4], word, fill=ALERT, color=RED, bold=True)
        else:
            fill_data_cell(cells[3], pct, fill=bg)
            fill_data_cell(cells[4], word, fill=bg)
    add_para(doc, "", size=4, space_after=4)

    # ---- TOP & 谷底日 ----
    add_para(doc, "三、本周 TOP 日 & 谷底日（综合评分）", size=14, bold=True, color=BLUE, space_after=4)
    best = top_bottom["best"]
    worst = top_bottom["worst"]
    if best and worst and best["日期"] != worst["日期"]:
        add_para(doc, "表2-本周综合评分最高 / 最低日（线索 + 有效率 - 转化成本）",
                 size=10, bold=True, color=INK, space_after=2)
        headers_tb = ["排名", "日期", "星期", "消耗", "线索留资", "转化数", "转化成本", "有效率"]
        t_tb = add_table(doc, 3, len(headers_tb))
        fill_header(t_tb.rows[0], headers_tb)
        for ri, (label, row_data) in enumerate([("本周最佳", best), ("本周谷底", worst)], start=1):
            row = t_tb.rows[ri]
            cells = row.cells
            bg = LIGHT_BLUE if ri == 1 else ALERT
            fill_data_cell(cells[0], label, fill=bg, bold=True, color=BLUE if ri == 1 else RED)
            md = row_data["日期"][5:7] + "/" + row_data["日期"][8:10]
            fill_data_cell(cells[1], md, fill=bg)
            fill_data_cell(cells[2], row_data["星期"], fill=bg)
            fill_data_cell(cells[3], money(row_data["消耗"], 0), fill=bg)
            fill_data_cell(cells[4], as_int_or_num(row_data["线索留资"]), fill=bg)
            fill_data_cell(cells[5], as_int_or_num(row_data["转化数"]), fill=bg)
            fill_data_cell(cells[6], money(row_data["转化成本"], 2), fill=bg)
            fill_data_cell(cells[7], as_pct(row_data["有效率"], 1), fill=bg)
        note_text = (
            f"本周最佳日 {best['日期'][5:7]}/{best['日期'][8:10]}（{best['星期']}）：消耗 ¥{best['消耗']:.0f}、"
            f"线索 {int(best['线索留资'])} 条、转化 {int(best['转化数'])} 个、转化成本 ¥{best['转化成本']:.2f}、有效率 {best['有效率']*100:.1f}%；"
            f"谷底日 {worst['日期'][5:7]}/{worst['日期'][8:10]}（{worst['星期']}）：消耗 ¥{worst['消耗']:.0f}、"
            f"线索 {int(worst['线索留资'])} 条、转化 {int(worst['转化数'])} 个、转化成本 ¥{worst['转化成本']:.2f}、有效率 {worst['有效率']*100:.1f}%。"
            "下周建议复用最佳日的人群定向 + 素材组合，排查谷底日的限流 / 预算 / 素材暂停原因。"
        )
        add_para(doc, note_text, size=10, space_after=8)
    else:
        add_para(doc, "• 本周数据点不足或无显著差异，跳过 TOP / 谷底识别。", size=10, space_after=2)
        add_para(doc, "", size=4, space_after=4)

    # ---- 表3：本周 7 天逐日 ----
    add_para(doc, "四、本周逐日（按日期升序）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, f"表3-本周 {len(curr['逐日'])} 天逐日指标（来源：history 日级快照）",
             size=10, bold=True, color=INK, space_after=2)
    headers1 = ["日期", "星期", "消耗", "点击", "点击率", "线索留资", "转化", "有效率"]
    t1 = add_table(doc, 1 + len(curr["逐日"]), len(headers1))
    fill_header(t1.rows[0], headers1)
    for ri, d in enumerate(curr["逐日"], start=1):
        row = t1.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        md = d["日期"][5:7] + "/" + d["日期"][8:10]
        fill_data_cell(cells[0], md, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(cells[1], d["星期"], fill=bg)
        fill_data_cell(cells[2], money(d["消耗"], 0), fill=bg)
        fill_data_cell(cells[3], as_int_or_num(d["点击"]), fill=bg)
        fill_data_cell(cells[4], as_pct(d["点击率"], 2), fill=bg)
        fill_data_cell(cells[5], as_int_or_num(d["线索留资"]), fill=bg)
        fill_data_cell(cells[6], as_int_or_num(d["转化数"]), fill=bg)
        fill_data_cell(cells[7], as_pct(d["有效率"], 1), fill=bg)

    add_para(doc, "", size=4, space_after=4)

    # ---- 表5：周对比 ----
    add_para(doc, "五、本周 vs 上周（周对比）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, "表5-关键指标日均对比（日均 = 周合计 / 7）",
             size=10, bold=True, color=INK, space_after=2)
    headers2 = ["指标", "本周日均", "上周日均", "变化", "趋势判定"]
    cmp_rows = [
        ("消耗", curr["日均"]["消耗_日均"], prev["日均"]["消耗_日均"], "money"),
        ("展示", curr["日均"]["展示_日均"], prev["日均"]["展示_日均"], "int"),
        ("点击", curr["日均"]["点击_日均"], prev["日均"]["点击_日均"], "int"),
        ("线索留资", curr["日均"]["线索留资_日均"], prev["日均"]["线索留资_日均"], "int"),
        ("转化数", curr["日均"]["转化数_日均"], prev["日均"]["转化数_日均"], "int"),
        ("客资新增", curr["日均"]["客资新增_日均"], prev["日均"]["客资新增_日均"], "int"),
        ("有效率", curr["日均"]["有效率_日均"], prev["日均"]["有效率_日均"], "pct"),
        ("转化成本", curr["日均"]["转化成本_日均"], prev["日均"]["转化成本_日均"], "money"),
        ("CPM", curr["日均"]["CPM_日均"], prev["日均"]["CPM_日均"], "money"),
    ]
    t2 = add_table(doc, 1 + len(cmp_rows), len(headers2))
    fill_header(t2.rows[0], headers2)
    for ri, (label, cur_v, prev_v, mode) in enumerate(cmp_rows, start=1):
        row = t2.rows[ri]
        cells = row.cells
        bg = ZEBRA if ri % 2 == 1 else None
        fill_data_cell(cells[0], label, fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)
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
        # 退步用红字、加深
        if (cur_v > prev_v and label in ("消耗", "转化成本", "CPM")) or \
           (cur_v < prev_v and label in ("线索留资", "转化数", "客资新增", "有效率")):
            fill_data_cell(cells[3], pct, fill=ALERT, color=RED, bold=True)
            fill_data_cell(cells[4], word, fill=ALERT, color=RED, bold=True)
        else:
            fill_data_cell(cells[3], pct, fill=bg)
            fill_data_cell(cells[4], word, fill=bg)
    add_para(doc, "", size=4, space_after=4)

    # ---- 表4：本周异常 ----
    add_para(doc, "六、本周异常（基于规则）", size=14, bold=True, color=BLUE, space_after=4)
    if not anomalies:
        add_para(doc, "• 本周未检测到显著风险点，可继续保持当前节奏。",
                 size=10, color=INK, space_after=2)
    else:
        add_para(doc, f"表4-本周异常汇总（共 {len(anomalies)} 条）",
                 size=10, bold=True, color=INK, space_after=2)
        headers3 = ["级别", "类型", "诊断"]
        t3 = add_table(doc, 1 + len(anomalies), len(headers3))
        fill_header(t3.rows[0], headers3)
        for ri, an in enumerate(anomalies, start=1):
            row = t3.rows[ri]
            cells = row.cells
            bg = ALERT if an["level"] == "P0" else (LIGHT_BLUE if an["level"] == "P1" else None)
            fill_data_cell(cells[0], an["level"], fill=bg, bold=True, color=RED if an["level"] == "P0" else INK)
            fill_data_cell(cells[1], an["type"], fill=bg)
            fill_data_cell(cells[2], an["message"], fill=bg, align=WD_ALIGN_PARAGRAPH.LEFT)

    add_para(doc, "", size=4, space_after=4)

    # ---- 行动建议 ----
    add_para(doc, "七、下周建议", size=14, bold=True, color=BLUE, space_after=4)
    actions = []
    if anomalies:
        for an in anomalies:
            tag = an["level"] if an["level"] in ("P0", "P1") else "P2"
            if tag == "P0":
                actions.append(f"【P0】{an['message']}（时限：下周一生效）")
            elif tag == "P1":
                actions.append(f"【P1】{an['message']}（时限：48 小时内）")
            else:
                actions.append(f"【P2】{an['message']}（观察）")
    # 基础建议
    avg_eff = curr["日均"]["有效率_日均"]
    if avg_eff and avg_eff < 0.7:
        actions.append("【P2】客资无效偏高：持续完善定向与否定词（零售/个人自用），目标有效率 70%+（时限：本周）。")
    if curr["日均"]["转化成本_日均"] and curr["日均"]["转化成本_日均"] > 30:
        actions.append("【P2】转化成本偏高：观察是否需调整出价与定向；预算结构维持稳定（时限：下周）。")
    if not actions:
        actions.append("【P2】本周无显著异常，继续保持当前投放节奏；下周复盘并固化成功模式（时限：周日）。")

    for a in actions:
        add_para(doc, f"• {a}", size=10, space_after=2)

    # ---- 页脚 ----
    add_para(doc, "─" * 40, size=10, color=LGRAY, space_after=2)
    now = datetime.now()
    add_para(doc, f"报告生成时间：{now.year} 年 {now.month:02d} 月 {now.day:02d} 日 {now.hour:02d}:{now.minute:02d}",
             size=10, color=LGRAY, space_after=1)
    add_para(doc, f"数据周期：{start_md} ~ {end_md}（共 7 天），对照上周 {prev_start[5:7]}/{prev_start[8:10]} ~ {prev_end[5:7]}/{prev_end[8:10]}（共 7 天）",
             size=10, color=LGRAY, space_after=1)
    add_para(doc, "数据来源：history/metrics_history.json 日级指标库聚合（不重新采集浏览器）",
             size=10, color=LGRAY, space_after=1)
    add_para(doc, "（周报不含素材/线索明细，需要请查 archive/<date>/ 当日 docx 报告）",
             size=10, color=LGRAY, space_after=1)
    add_para(doc, "（内容由AI生成，仅供参考）", size=10, color=LGRAY, space_after=0)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    doc.save(out_path)


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def main() -> None:
    print("[Kirin] OEM 投流周报 v1.0")
    ap = argparse.ArgumentParser(description="OEM 投流周报（基于 history 聚合）")
    ap.add_argument("--week-end", required=True, help="上周日 YYYY-MM-DD")
    ap.add_argument("--config", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    cfg_path = args.config or os.path.join(PROJECT_ROOT, "config.json")
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    history_file = cfg.get("history_file", "metrics_history.json")
    history_path = os.path.join(PROJECT_ROOT, "history", history_file)
    history = load_history(history_path)

    dates, prev_dates, start, end, prev_start, prev_end = date_range(args.week_end)
    validate_week(history, dates)
    validate_week(history, prev_dates)

    curr = compute_week(history, dates)
    prev = compute_week(history, prev_dates)
    anomalies = detect_anomalies(curr, prev, cfg)
    workday_weekend = compute_workday_weekend(curr["逐日"])
    top_bottom = compute_top_bottom(curr["逐日"])

    out_path = args.out or os.path.join(
        PROJECT_ROOT, "报告",
        f"OEM投流周报_{start}_to_{end}.docx",
    )

    build_weekly_docx(curr, prev, anomalies, workday_weekend, top_bottom, start, end, prev_start, prev_end, out_path, cfg)
    print(f"[weekly_report] 完成 -> {out_path}")
    print(f"  本周：{start} ~ {end}（{len(dates)} 天）  合计消耗 {curr['合计']['消耗']:.2f} 元 / 线索 {curr['合计']['线索留资']:.0f} 条 / 转化 {curr['合计']['转化数']:.0f} 个")
    print(f"  上周：{prev_start} ~ {prev_end}（对照）")
    print(f"  异常：{len(anomalies)} 条")


if __name__ == "__main__":
    main()