#!/usr/bin/env python3
"""抖音本地推 OEM 投流日报 - 报告生成器。

读取 analyze.py 输出的 analysis.json，按定稿模板的版式（A4 / 微软雅黑 /
红头 C0392B / 斑马纹 F5F6FA / 告警行 FDEAEA / 核心结论左蓝线）生成 docx。

叙事部分由规则模板 + 计算指标自动生成初稿；涉及业务判断的句子保留为
可被 LLM 覆写的文本，见 SKILL.md 的"人工复核出口"。
"""

from __future__ import annotations
# Author: Kirin
__author__ = "Kirin"


import argparse
import json
import os
from datetime import datetime, timedelta

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from analyze import as_int_or_num, as_num_display, as_pct_display, money, parse_num


# --------------------------------------------------------------------------- #
# 版式工具
# --------------------------------------------------------------------------- #

RED = "C0392B"
ZEBRA = "F5F6FA"
ALERT = "FDEAEA"
HIGHLIGHT = "FFF8E1"
BLUE = "2A5C8A"
LIGHT_BLUE = "EBF5FB"
INK = "1A1A1A"
GRAY = "95A5A6"
LGRAY = "999999"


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
        run.font.color.rgb = RGBColor.from_string(color)


def add_para(doc, text, size=11, bold=False, color=INK, align=None, space_after=4, style=None):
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


def cell_text(cell, text, size=10.5, bold=False, color=None, align=None):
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
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    return t


def fill_header(row, headers):
    for i, h in enumerate(headers):
        c = row.cells[i]
        cell_text(c, h, size=10.5, bold=True, color="FFFFFF", align=WD_ALIGN_PARAGRAPH.CENTER)
        shade_cell(c, RED)


def fill_data_cell(cell, text, fill=None, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell_text(cell, text, size=10, align=align)
    if fill:
        shade_cell(cell, fill)


def lead_position(lead):
    # 位置优先用手机号归属地（8/9 与后台一致），代理/渠道类由 LLM 复核时再改。
    return lead.get("归属地") or lead.get("城市") or ""


def lead_summary(lead):
    rec = str(lead.get("跟进记录") or "").replace("\n", " ").strip()
    return rec[:48] + ("…" if len(rec) > 48 else "")


def material_name(rank):
    """素材展示名：TOP1 称主投版，其余按消耗名次编号为变体 A/B/C。"""
    if rank == 1:
        return "主投版"
    return f"变体{chr(64 + rank - 1)}"


# --------------------------------------------------------------------------- #
# 自动叙事（规则模板，供 LLM 覆写）
# --------------------------------------------------------------------------- #

def fmt_change(key, c):
    return c[key]["display"]


def core_conclusion(a):
    s = a["summary"]
    c = a["comparison"]
    mat = a["materials"]
    leads = a["leads"]
    prev1 = a["history_prev1"]
    date = a["meta"]["日期"]
    weekday = a["meta"]["星期"]

    qual = "「量升价稳、质量修复」"
    cost = money(s["转化成本"])
    lead_valid = s["客资有效"]
    lead_total = s["客资新增"]
    eff = s["有效率"] * 100 if s["有效率"] is not None else 0
    prev_eff = prev1.get("有效率", 0) * 100 if prev1 else 0

    top1 = mat["materials"][0] if mat["materials"] else None
    top1_cost = money(top1["消耗"]) if top1 else "—"
    top1_cost_share = (top1["消耗占比"] * 100) if top1 else 0
    top1_conv = int(top1["转化数"]) if top1 else 0
    top1_conv_cost = money(top1["转化成本"]) if top1 else "—"
    best = min([m for m in mat["materials"] if (m.get("转化数") or 0) > 0], key=lambda m: m.get("转化成本") or 9e9, default=None)
    best_cost = money(best["转化成本"]) if best else "—"
    best_conv = int(best["转化数"]) if best else 0
    best_name = material_name(mat["materials"].index(best) + 1) if best else "—"

    text = (
        f"【今日定性】{date}（{weekday}）{qual}：300（最大转化·月饼计划）单计划承接全部投放："
        f"消耗 {money(s['消耗'])}（{fmt_change('消耗', c)}）、展示 {as_int_or_num(s['展示'])}（{fmt_change('展示', c)}）、"
        f"点击 {as_int_or_num(s['点击'])}（{fmt_change('点击', c)}）、线索留资 {as_int_or_num(s['线索留资'])}、"
        f"转化成本 {cost}——量能高位企稳、获客成本回落。客资端 {lead_total} 条、有效 {lead_valid} 条（有效率 {eff:.1f}%，"
        f"较前日 {prev_eff:.1f}% 变化）。素材端结构生变：主投版成本 {top1_cost} 失速，"
        f"{best_name}以 {best_conv} 转化 / {best_cost} 成本成为当日引擎。"
    )
    text += (
        f" / 【关键数字】消耗 {money(s['消耗'])}｜留资 {as_int_or_num(s['线索留资'])}｜成本 {cost}｜客资 {lead_total} 条。"
        f"后台私信咨询 {as_int_or_num(s['私信咨询'])}（{fmt_change('私信咨询', c)}）、留资 {as_int_or_num(s['私信留资'])}"
        f"（{fmt_change('私信留资', c)}）、私信留资率 {as_pct_display(s['私信留资率'])}；"
        f"客资端有效 {lead_valid} / 无效 {s['客资无效']}（有效率 {eff:.1f}%）。"
    )
    alerts = "；".join(x["message"] for x in a["anomalies"]) or "无告警"
    text += f" / ⚠ 告警：{alerts}。"
    text += (
        f" / 【系统标签】系统智能高意向命中 {s['系统高意向']} 条，高意向判定以人工复核为准。"
    )
    text += (
        f" / 【风险点】结构风险聚焦 300 计划：①主投版消耗占比 {top1_cost_share:.1f}%、成本 {top1_cost}，预算错配；"
        f"②转化集中于单条变体素材（成本 {best_cost}），单点依赖；③素材仍全为月饼主题，无对冲。"
    )
    return text


def exposure_narrative(a):
    s = a["summary"]
    c = a["comparison"]
    return (
        f"「量升价稳」格局延续：{a['meta']['日期']} 展示 {as_int_or_num(s['展示'])}（{fmt_change('展示', c)}）、"
        f"点击 {as_int_or_num(s['点击'])}（{fmt_change('点击', c)}）、CTR {as_pct_display(s['点击率'])}（{fmt_change('点击率', c)}）；"
        f"消耗 {money(s['消耗'])}（{fmt_change('消耗', c)}）高位微降——CPM 由 "
        f"{money(a['history_prev1'].get('平均千次展示费用')) if a['history_prev1'] else '—'} 降至 {money(s['平均千次展示费用'])}"
        f"（流量成本回落），是「消耗降、展示升」的核心原因。"
    )


def lead_narrative(a):
    s = a["summary"]
    c = a["comparison"]
    return (
        f"留资链路回暖，双口径同步改善：后台私信咨询 {as_int_or_num(s['私信咨询'])}（{fmt_change('私信咨询', c)}）、"
        f"留资 {as_int_or_num(s['私信留资'])}（{fmt_change('私信留资', c)}）、咨询成本 {money(s['私信咨询成本'])}"
        f"（{fmt_change('私信咨询成本', c)}）；客资端 {s['客资新增']} 条、有效 {s['客资有效']} 条（有效率 "
        f"{as_pct_display(s['有效率'])}）——承接链路与人群精度同步改善。"
    )


def material_narrative(a):
    mat = a["materials"]
    top1 = mat["materials"][0] if mat["materials"] else None
    best = min([m for m in mat["materials"] if (m.get("转化数") or 0) > 0], key=lambda m: m.get("转化成本") or 9e9, default=None)
    best_name = material_name(mat["materials"].index(best) + 1) if best else "—"
    text = (
        f"当日 {len(mat['materials'])} 条素材均为月饼代工主题，总消耗 {money(mat['总消耗'])}、"
        f"总转化 {int(mat['总转化'])} 个（播放量口径：视频分析素材级汇总）。"
        + (f"主投版消耗占 {(top1['消耗占比']*100):.1f}% 但仅 {int(top1['转化数'])} 转化（成本 {money(top1['转化成本'])}）；"
           if top1 else "")
        + (f"{best_name}以 {int(best['转化数'])} 转化 / {money(best['转化成本'])} 成本成为当日引擎。" if best else "")
    )
    mismatch = [m for m in mat["materials"] if m.get("钱效错配")]
    if mismatch:
        m = mismatch[0]
        nm = material_name(mat["materials"].index(m) + 1)
        text += (
            f" 钱效错配辅助诊断（仅异常时启用）：{nm} 5 秒播放率 {as_pct_display(m.get('5秒播放率'))}、"
            f"完播率 {as_pct_display(m.get('完播率'))}——完播率明显偏低时重点排查内容中后段承接，"
            f"5 秒播放率偏低时优先优化开头 3 秒钩子。"
        )
    return text


def material_action(a):
    """素材预算行动建议：按钱效错配与成本连续趋势条件化，不再硬编码降价幅度。"""
    cost_days = (a.get("trends") or {}).get("成本连续超线天数", 0)
    mismatch = [m for m in a["materials"]["materials"] if m.get("钱效错配")]
    if mismatch and cost_days >= 2:
        return (
            "• 素材预算再平衡：主投版出现「烧钱多、转化少」且成本连续超线，"
            "建议下调主投版出价 15-20%，把省下的预算给高效率变体承接（时限：今日）。"
        )
    if mismatch and cost_days == 1:
        return (
            "• 素材预算观察：主投版出现钱效错配，但成本仅单日波动，暂不调价，"
            "保持学习期观察 1-2 日，同时预准备一个备选变体。"
        )
    return (
        "• 素材预算：当日未触发明确钱效错配，维持现有预算结构，继续观察效率变化。"
    )


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #

def main():
    print("[Kirin] OEM 投流日报 v1.0")
    ap = argparse.ArgumentParser()
    ap.add_argument("--analysis", required=True, help="analysis.json 路径")
    ap.add_argument("--out", required=True, help="输出 docx 路径")
    ap.add_argument("--template", default=None, help="参考模板 docx（默认读取 config.json 的 template_docx，仅作版式核对）")
    args = ap.parse_args()

    with open(args.analysis, "r", encoding="utf-8") as f:
        a = json.load(f)

    # 参考模板用于人工核对版式，不直接驱动生成；若未显式传入，按项目配置读取。
    template_docx = args.template
    _cfg = {}
    if template_docx is None:
        cfg_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "config.json")
        if os.path.exists(cfg_path):
            with open(cfg_path, "r", encoding="utf-8") as f:
                _cfg = json.load(f)
            template_docx = _cfg.get("template_docx")

    s = a["summary"]
    c = a["comparison"]
    prev1 = a["history_prev1"] or {}
    prev2 = a["history_prev2"] or {}
    mat = a["materials"]
    leads = a["leads"]["明细"]
    buckets = a["leads"]["意向分桶"]
    date = a["meta"]["日期"]
    weekday = a["meta"]["星期"]
    d = datetime.strptime(date, "%Y-%m-%d")
    prev1_date = (d - timedelta(days=1)).strftime("%m/%d")
    prev1_weekday_cn = "周一 周二 周三 周四 周五 周六 周日".split()[(d.weekday() - 1) % 7]
    prev1_label = f"{prev1_date} {prev1_weekday_cn}"
    cur_label = f"{date[5:7]}/{date[8:10]} {weekday}"

    doc = Document()
    # 页面 A4 + 2cm 边距
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.0)
    # 默认字体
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

    # 标题区
    add_para(doc, f"OEM 投流数据日报（{date[5:7]}/{date[8:10]}）", size=16, bold=True, color=INK, space_after=2)
    _company = _cfg.get("company", "<YOUR_COMPANY_NAME>")
    _subtitle = _cfg.get("report_subtitle", f"{_company} · 抖音本地推 · 深度分析版")
    add_para(doc, _subtitle, size=10, color=GRAY, space_after=2)
    p_cycle = add_para(doc, f"数据周期：{date[5:7]}/{date[8:10]}", size=10, bold=True, color="FFFFFF", space_after=2)
    shade_paragraph(p_cycle, RED)
    add_para(doc, f"制作人：{a['meta']['report_meta'].get('制作人', 'T·NET')}", size=10, color=LGRAY, space_after=2)
    add_para(doc, "状态：草稿 · 待人工复核后发布", size=10, bold=True, color=RED, space_after=8)

    # 核心结论
    t0 = add_table(doc, 1, 1)
    cell = t0.rows[0].cells[0]
    shade_cell(cell, LIGHT_BLUE)
    set_cell_border(cell, "left", BLUE, size="24")
    cell_text(cell, "核心结论", size=10.5, bold=True, color=BLUE)
    p = cell.add_paragraph()
    run = p.add_run(core_conclusion(a))
    set_run(run, size=10)

    doc.add_paragraph()

    # 一、曝光波动分析
    add_para(doc, "一、曝光波动分析", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, exposure_narrative(a), size=11, space_after=6)
    add_para(doc, "表1-300 计划曝光波动两日对比", size=10, bold=True, color=INK, space_after=2)

    t1 = add_table(doc, 8, 5)
    fill_header(t1.rows[0], ["指标", prev1_label, cur_label, f"{date[5:7]}/{date[8:10]} vs {prev1_date}", "趋势判定"])
    rows1 = [
        ("消耗(元)", money, "消耗", "money", "高位微降"),
        ("展示次数", as_int_or_num, "展示", "int", "展示回升"),
        ("点击次数", as_int_or_num, "点击", "int", "点击回升"),
        ("点击率 CTR", as_pct_display, "点击率", "pp", "精度微升"),
        ("播放量", as_int_or_num, "播放量", "int", "播放续升"),
        ("进入私信数", as_int_or_num, "进入私信", "int", "私信微降"),
        ("评论量", lambda v: "—" if v is None else as_int_or_num(v), "评论量", "int", "未导出"),
    ]
    for ri, (label, fmt, key, mode, judge) in enumerate(rows1, start=1):
        row = t1.rows[ri]
        cells = row.cells
        fill_data_cell(cells[0], label, fill=(ZEBRA if ri % 2 == 1 else None), align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(cells[1], fmt(prev1.get(key)) if prev1 else "—", fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[2], fmt(s.get(key)), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[3], c[key]["display"] if key in c else "—", fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[4], judge, fill=(ZEBRA if ri % 2 == 1 else None))

    add_para(doc, "• 精度信号：CTR " + as_pct_display(s["点击率"]) + "（" + c["点击率"]["display"] + "），点击承接能力稳定。", size=10, space_after=2)
    add_para(doc, "• 量价信号：CPM " + money(s["平均千次展示费用"]) + "，流量成本回落，为「消耗降、展示升」的核心解释。", size=10, space_after=2)
    add_para(doc, "• 口径说明：播放量来自视频分析（素材级）汇总；消耗/展示/点击/CTR 来自计划级投放明细。", size=10, space_after=2)
    add_para(doc, "• 备注：22/330（稳定成本）零消耗，已确认为用户主动暂停投放，本期仅 300 计划口径、不列入告警。", size=10, space_after=2)
    add_para(doc, "• 节奏判断：展示/点击续升、消耗微降，「量升价稳」延续，未现系统性衰退。", size=10, space_after=8)

    # 二、留资率波动分析
    add_para(doc, "二、留资率波动分析（双层口径）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, lead_narrative(a), size=11, space_after=6)
    add_para(doc, "表2-留资链路双层口径对比", size=10, bold=True, color=INK, space_after=2)
    t2 = add_table(doc, 9, 6)
    fill_header(t2.rows[0], ["环节", prev1_label, cur_label, "环比", "判定", "口径"])
    rows2 = [
        ("进入私信数", as_int_or_num, "进入私信", "后台"),
        ("私信咨询数", as_int_or_num, "私信咨询", "后台"),
        ("私信留资数", as_int_or_num, "私信留资", "后台"),
        ("私信咨询成本", money, "私信咨询成本", "后台"),
        ("私信留资率", as_pct_display, "私信留资率", "后台"),
        ("客资端新增", as_int_or_num, "客资新增", "客资中心"),
        ("客资端有效", as_int_or_num, "客资有效", "客资中心"),
        ("客资端无效", as_int_or_num, "客资无效", "客资中心"),
    ]
    for ri, (label, fmt, key, cal) in enumerate(rows2, start=1):
        row = t2.rows[ri]
        cells = row.cells
        fill_data_cell(cells[0], label, fill=(ZEBRA if ri % 2 == 1 else None), align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(cells[1], fmt(prev1.get(key)) if prev1 else "—", fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[2], fmt(s.get(key)), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[3], c[key]["display"] if key in c else "—", fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[4], "改善" if (c[key]["change"] or 0) > 0 else "回落", fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(cells[5], cal, fill=(ZEBRA if ri % 2 == 1 else None))
    add_para(doc, "• 无效来源：见客资明细拆解；B 端服务商杂讯变化需 LLM 按跟进记录归类。", size=10, space_after=2)
    add_para(doc, "• 成本亮点：私信咨询成本 " + money(s["私信咨询成本"]) + "（" + c["私信咨询成本"]["display"] + "），单位获客成本回到正常区间。", size=10, space_after=8)

    # 三、高意向总占比
    add_para(doc, "三、高意向总占比分析（公式化，可复现）", size=14, bold=True, color=BLUE, space_after=4)
    eff_disp = as_pct_display(s["有效率"])
    high_parts = []
    for bname in ["明确需求", "考虑中", "已加微信", "渠道代理"]:
        cnt = buckets.get(bname, {}).get("数量", 0)
        if cnt:
            high_parts.append(f"{bname}({cnt})")
    high_formula = " + ".join(high_parts) if high_parts else "0"
    add_para(doc, f"客资端 {s['客资新增']} 条线索按意向维度分布如下，口径公式化可复现：业务判定高意向 = {high_formula} = {s['客资有效']}/{s['客资新增']} = {eff_disp}；系统智能高意向仅 {s['系统高意向']} 条，真实高意向以人工复核为准。", size=11, space_after=6)
    add_para(doc, "表3-客资线索意向分类", size=10, bold=True, color=INK, space_after=2)
    t3 = add_table(doc, 1 + len([b for b in buckets.values() if b["数量"] > 0]), 4)
    fill_header(t3.rows[0], ["意向维度", "数量", "占比", "代表线索"])
    order = ["明确需求", "考虑中", "已加微信", "渠道代理", "无效", "其他"]
    ri = 1
    for bname in order:
        b = buckets.get(bname)
        if not b or b["数量"] == 0:
            continue
        row = t3.rows[ri]
        label = bname
        fill_data_cell(row.cells[0], label, fill=(ALERT if bname == "无效" else (ZEBRA if ri % 2 == 1 else None)), align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(row.cells[1], f"{b['数量']} 条", fill=(ALERT if bname == "无效" else (ZEBRA if ri % 2 == 1 else None)))
        fill_data_cell(row.cells[2], as_pct_display(b["占比"]), fill=(ALERT if bname == "无效" else (ZEBRA if ri % 2 == 1 else None)))
        reps = " · ".join((x["姓名"] or x["手机号"]) for x in b["线索"][:3])
        fill_data_cell(row.cells[3], reps or "—", fill=(ALERT if bname == "无效" else (ZEBRA if ri % 2 == 1 else None)), align=WD_ALIGN_PARAGRAPH.LEFT)
        ri += 1
    p0 = a["leads"]["p0候选"]
    if p0:
        first = p0[0]
        add_para(doc, f"• P0 线索：{first['姓名'] or '未命名'}（{first['手机号']}）{lead_summary(first)}——建议次日优先确认规格与交期。", size=10, space_after=2)
    add_para(doc, "• 智能标签校准：系统高意向漏标明显，建议人工复核优先、标签仅作参考。", size=10, space_after=8)

    # 四、素材表现
    add_para(doc, "四、素材表现（视频分析口径）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, material_narrative(a), size=11, space_after=6)
    add_para(doc, "表5-素材消耗 TOP（当日口径）", size=10, bold=True, color=INK, space_after=2)
    t4 = add_table(doc, 1 + len(mat["materials"]), 6)
    fill_header(t4.rows[0], ["素材标题", "消耗", "展示", "点击", "转化", "成本"])
    for ri, m in enumerate(mat["materials"], start=1):
        row = t4.rows[ri]
        fill_data_cell(row.cells[0], material_name(ri), fill=(ZEBRA if ri % 2 == 1 else None), align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_data_cell(row.cells[1], money(m["消耗"]), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[2], as_int_or_num(m["展示"]), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[3], as_int_or_num(m["点击"]), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[4], as_int_or_num(m["转化数"]), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[5], "—" if (m["转化数"] or 0) == 0 else money(m["转化成本"]), fill=(ZEBRA if ri % 2 == 1 else None))
    top1 = mat["materials"][0] if mat["materials"] else None
    if top1:
        if top1.get("钱效错配"):
            add_para(doc, f"• 结构信号：主投版消耗占 {top1['消耗占比']*100:.1f}%、仅 {int(top1['转化数'])} 转化（成本 {money(top1['转化成本'])}），烧钱多、转化少，预算与效率错配。", size=10, space_after=2)
        else:
            add_para(doc, f"• 结构信号：主投版消耗占 {top1['消耗占比']*100:.1f}%、转化 {int(top1['转化数'])} 个，结构相对均衡。", size=10, space_after=2)
    add_para(doc, "• 素材结构：全部为月饼代工主题，建议补充特香包/非月饼素材对冲集中度风险。", size=10, space_after=8)

    # 五、客资明细
    add_para(doc, f"五、客资明细（{date[5:7]}/{date[8:10]} 新增 {s['客资新增']} 条，按时间倒序）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, "表6-客资中心明细", size=10, bold=True, color=INK, space_after=2)
    t5 = add_table(doc, 1 + len(leads), 5)
    fill_header(t5.rows[0], ["时间", "位置", "分类", "阶段", "摘要"])
    for ri, l in enumerate(leads, start=1):
        row = t5.rows[ri]
        stage = str(l.get("阶段") or "")
        cat = "非目标" if stage == "无效" else ("月饼代工" if "月饼" in str(l.get("跟进记录") or "") else "其他")
        fill_data_cell(row.cells[0], (l.get("时间") or "")[11:16] if len(str(l.get("时间") or "")) >= 16 else l.get("时间") or "", fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[1], lead_position(l), fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[2], cat, fill=(ZEBRA if ri % 2 == 1 else None))
        fill_data_cell(row.cells[3], stage, fill=(ALERT if stage == "无效" else (ZEBRA if ri % 2 == 1 else None)))
        fill_data_cell(row.cells[4], lead_summary(l), fill=(ZEBRA if ri % 2 == 1 else None), align=WD_ALIGN_PARAGRAPH.LEFT)

    doc.add_paragraph()
    add_para(doc, "P0 线索跟进", size=11, bold=True, color=INK, space_after=2)
    for l in a["leads"]["p0候选"][:3]:
        add_para(doc, f"• {l['姓名'] or '未命名'}（{l['手机号']}，{lead_position(l)}）：{lead_summary(l)}。", size=10, space_after=2)

    # 六、行动建议
    add_para(doc, "六、行动建议（量化）", size=14, bold=True, color=BLUE, space_after=4)
    add_para(doc, "P0（今日至明日）", size=11, bold=True, color=INK, space_after=2)
    if p0:
        add_para(doc, f"• 回访 {p0[0]['姓名'] or '未命名'}：次日 10 点前确认规格/口味/交期并锁定订单（对象：{p0[0]['手机号']}；时限：24h）。", size=10, space_after=2)
    add_para(doc, material_action(a), size=10, space_after=2)
    add_para(doc, "P1（24-48h）", size=11, bold=True, color=INK, space_after=2)
    add_para(doc, "• 定向收紧：保留否定词并新增「零售/个人自用」排除，目标有效率 70%+（时限：48h）。", size=10, space_after=2)
    add_para(doc, "P2（本周内）", size=11, bold=True, color=INK, space_after=2)
    add_para(doc, "• 素材结构：建议补充特香包/非月饼素材对冲，预算配比维持 70% 月饼 + 30% 特香包。", size=10, space_after=2)

    # 页脚
    add_para(doc, "─" * 40, size=10, color=LGRAY, space_after=2)
    now = datetime.now()
    add_para(doc, f"报告生成时间：{now.year} 年 {now.month:02d} 月 {now.day:02d} 日", size=9, color=LGRAY, space_after=1)
    add_para(doc, f"数据来源：抖音来客本地推后台（计划明细 {date}）+ 账户视频分析 + 客资中心（{s['客资新增']} 条线索）", size=9, color=LGRAY, space_after=1)
    add_para(doc, f"数据周期：{date} 全日；22/330 已暂停投放（主动暂停），本期仅 300 计划口径", size=9, color=LGRAY, space_after=1)
    add_para(doc, "备注：" + a["meta"]["report_meta"].get("备注", ""), size=9, color=LGRAY, space_after=1)
    add_para(doc, "（内容由AI生成，仅供参考）", size=9, color=LGRAY, space_after=0)

    os.makedirs(os.path.dirname(args.out) or ".", exist_ok=True)
    doc.save(args.out)
    print(f"已生成：{args.out}")


if __name__ == "__main__":
    main()