#!/usr/bin/env python3
"""抖音本地推 OEM 投流日报 - docx 生成器。

读取 analyze.py 输出的 analysis.json，复刻 A4 版式（红头 + 斑马纹 + 告警行 +
核心结论左蓝线），生成 6 个表格的 Word 报告 docx。

输出表格：
  1. 核心结论
  2. 8 天指标对比
  3. 环节流转
  4. 意向维度
  5. 素材标题
  6. 线索跟进
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import datetime, timedelta

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("[build_report] python-docx 未安装，请先: pip install python-docx")
    sys.exit(2)


# 颜色常量（与历史日报一致）
INK = RGBColor(0x1F, 0x29, 0x37)        # 正文深灰
GRAY = RGBColor(0x6B, 0x72, 0x80)       # 副标题灰
RED = RGBColor(0xC0, 0x39, 0x2B)        # 红头
BLUE = RGBColor(0x1E, 0x40, 0xAF)       # 核心结论左蓝线
ALERT_BG = "FDEAEA"                     # 告警行背景
ZEBRA_BG = "F5F6FA"                     # 斑马纹背景


def set_cell_bg(cell, hex_color: str) -> None:
    """设置单元格底纹（w:shd）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def set_cell_border(cell, color="DDDDDD", size="4") -> None:
    """设置单元格四边细灰边框。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), size)
        border.set(qn("w:color"), color)
        tc_borders.append(border)
    tc_pr.append(tc_borders)


def shade_paragraph(paragraph, hex_color: str) -> None:
    """给段落整段加底纹（用于红头标题）。"""
    p_pr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    p_pr.append(shd)


def add_para(doc, text, size=10.5, bold=False, color=INK, align=None, space_after=2):
    """加段落并设置字号 / 加粗 / 颜色 / 对齐。"""
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.name = "微软雅黑"
    rfonts = run._element.get_or_add_rPr().find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        run._element.get_or_add_rPr().append(rfonts)
    rfonts.set(qn("w:eastAsia"), "微软雅黑")
    if bold:
        run.bold = True
    run.font.color.rgb = color
    if space_after:
        p.paragraph_format.space_after = Pt(space_after)
    return p


def style_header_cell(cell, text):
    """表头单元格：白字 + 红底。"""
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.name = "微软雅黑"
    rfonts = run._element.get_or_add_rPr().find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        run._element.get_or_add_rPr().append(rfonts)
    rfonts.set(qn("w:eastAsia"), "微软雅黑")
    run.bold = True
    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    set_cell_bg(cell, "C0392B")


def style_data_cell(cell, text, bold=False, color=INK, bg=None):
    """数据单元格。"""
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text) if text is not None else "")
    run.font.size = Pt(10)
    run.font.name = "微软雅黑"
    rfonts = run._element.get_or_add_rPr().find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        run._element.get_or_add_rPr().append(rfonts)
    rfonts.set(qn("w:eastAsia"), "微软雅黑")
    if bold:
        run.bold = True
    run.font.color.rgb = color
    if bg:
        set_cell_bg(cell, bg)
    set_cell_border(cell)


def add_table(doc, headers, rows, alert_idx=None, zebra=True):
    """加一张表。alert_idx 是该列触发告警红底。"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.autofit = True
    # 表头
    for i, h in enumerate(headers):
        style_header_cell(table.rows[0].cells[i], h)
    # 数据
    for ri, row in enumerate(rows):
        for ci, cell_text in enumerate(row):
            bg = None
            if alert_idx is not None and ci == alert_idx:
                bg = ALERT_BG
            elif zebra and ri % 2 == 1:
                bg = ZEBRA_BG
            style_data_cell(table.rows[ri + 1].cells[ci], cell_text, bg=bg)


def build_core_table(doc, summary, anomalies):
    """表格 1：核心结论（指标 + 异常）。"""
    add_para(doc, "一、核心结论", size=13, bold=True, color=RED, space_after=4)
    headers = ["指标", "当日", "前一日", "环比"]
    rows = []
    keys = [("消耗", "￥{:.0f}"), ("展示", "{:.0f}"), ("点击", "{:.0f}"),
            ("转化数", "{:.0f}"), ("转化成本", "￥{:.2f}"),
            ("进入私信", "{:.0f}"), ("私信咨询", "{:.0f}"),
            ("私信留资", "{:.0f}"), ("客资新增", "{:.0f}"), ("客资有效", "{:.0f}")]
    for k, fmt in keys:
        cur = summary.get(k, 0)
        prev = summary.get(f"_{k}_prev", 0)
        rows.append([k, fmt.format(cur), fmt.format(prev) if prev else "—", summary.get(f"_{k}_change", "—")])

    if anomalies:
        rows.append(["⚠️ 异常", anomalies[0].get("message", ""), "", ""])

    add_table(doc, headers, rows, alert_idx=0 if anomalies else None)
    add_para(doc, "（状态：草稿 · 待人工复核后发布）", size=8, color=GRAY, space_after=8)


def build_trend_table(doc, comparison):
    """表格 2：8 天指标对比（用比较字段）。"""
    add_para(doc, "二、8 天指标对比", size=13, bold=True, color=RED, space_after=4)
    headers = ["指标", "当日", "前一日", "前两日", "环比"]
    rows = []
    keys = ["消耗", "展示", "点击", "转化数", "转化成本", "私信留资", "客资新增"]
    for k in keys:
        cmp = comparison.get(k, {})
        cur = cmp.get("cur", 0)
        prev = cmp.get("prev", 0)
        rows.append([k, f"{cur:.2f}" if isinstance(cur, float) else str(cur),
                     f"{prev:.2f}" if isinstance(prev, float) else str(prev),
                     "—", cmp.get("display", "—")])
    add_table(doc, headers, rows)


def build_funnel_table(doc, summary):
    """表格 3：环节流转（曝光→点击→私信→留资→有效）。"""
    add_para(doc, "三、环节流转", size=13, bold=True, color=RED, space_after=4)
    headers = ["环节", "数量", "转化率", "成本"]
    rows = [
        ["曝光", f"{summary.get('展示', 0):.0f}", "—", f"￥{summary.get('平均千次展示费用', 0):.2f}/千次"],
        ["点击", f"{summary.get('点击', 0):.0f}", f"{summary.get('点击率', 0) * 100:.2f}%", "—"],
        ["进入私信", f"{summary.get('进入私信', 0):.0f}", "—", "—"],
        ["私信咨询", f"{summary.get('私信咨询', 0):.0f}", "—", f"￥{summary.get('私信咨询成本', 0):.2f}"],
        ["私信留资", f"{summary.get('私信留资', 0):.0f}", f"{summary.get('私信留资率', 0) * 100:.2f}%", "—"],
        ["线索留资", f"{summary.get('线索留资', 0):.0f}", "—", "—"],
        ["转化", f"{summary.get('转化数', 0):.0f}", f"{summary.get('转化率', 0) * 100:.2f}%", f"￥{summary.get('转化成本', 0):.2f}"],
        ["客资新增", f"{summary.get('客资新增', 0):.0f}", "—", "—"],
        ["客资有效", f"{summary.get('客资有效', 0):.0f}", f"{summary.get('有效率', 0) * 100:.2f}%", "—"],
    ]
    add_table(doc, headers, rows)


def build_intent_table(doc, leads_detail):
    """表格 4：意向维度（按客资分类统计）。"""
    add_para(doc, "四、意向维度", size=13, bold=True, color=RED, space_after=4)
    headers = ["意向分桶", "数量", "占比"]
    if not leads_detail:
        rows = [["暂无数据", "0", "0%"]]
    else:
        # 按类型分组
        buckets = {}
        for r in leads_detail:
            kind = str(r.get("意向") or r.get("类型") or "未分类")
            buckets[kind] = buckets.get(kind, 0) + 1
        total = sum(buckets.values()) or 1
        rows = [[k, str(v), f"{v / total * 100:.1f}%"] for k, v in sorted(buckets.items(), key=lambda x: -x[1])]
    add_table(doc, headers, rows)


def build_material_table(doc, materials):
    """表格 5：素材标题（按消耗排名）。"""
    add_para(doc, "五、素材标题（按消耗排名）", size=13, bold=True, color=RED, space_after=4)
    headers = ["素材", "消耗", "转化", "5秒播放率", "完播率"]
    if not materials:
        rows = [["暂无数据", "—", "—", "—", "—"]]
    else:
        rows = []
        for m in materials[:15]:
            rows.append([
                str(m.get("title") or m.get("素材名称") or "—")[:30],
                f"￥{m.get('消耗', 0):.0f}",
                f"{m.get('转化数', 0):.0f}",
                f"{m.get('5秒播放率', 0) * 100:.1f}%" if m.get('5秒播放率') else "—",
                f"{m.get('完播率', 0) * 100:.1f}%" if m.get('完播率') else "—",
            ])
    add_table(doc, headers, rows)


def build_followup_table(doc, leads_p0):
    """表格 6：线索跟进（P0 候选）。"""
    add_para(doc, "六、线索跟进", size=13, bold=True, color=RED, space_after=4)
    headers = ["线索", "意向", "评分", "建议回访"]
    if not leads_p0:
        rows = [["暂无 P0 候选", "—", "—", "—"]]
    else:
        rows = []
        for r in leads_p0[:10]:
            rows.append([
                str(r.get("昵称") or r.get("name") or "—"),
                str(r.get("意向") or "高意向"),
                str(r.get("评分") or "—"),
                "24 小时内",
            ])
    add_table(doc, headers, rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--analysis", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template", default=None)
    args = ap.parse_args()

    if not os.path.exists(args.analysis):
        print(f"[build_report] analysis 文件不存在: {args.analysis}")
        sys.exit(1)

    with open(args.analysis, "r", encoding="utf-8") as f:
        a = json.load(f)

    # 参考模板用于人工核对版式
    template_docx = args.template
    _cfg = {}
    if template_docx is None:
        cfg_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "config.json")
        if os.path.exists(cfg_path):
            with open(cfg_path, "r", encoding="utf-8") as f:
                _cfg = json.load(f)
            template_docx = _cfg.get("template_docx")

    s = a.get("summary", {})
    c = a.get("comparison", {})
    materials = a.get("materials", [])
    leads = a.get("leads", {}).get("明细", [])
    buckets = a.get("leads", {}).get("意向分桶", {})
    date = a.get("meta", {}).get("日期", "")
    weekday = a.get("meta", {}).get("星期", "")

    doc = Document()

    # 全局字体
    style = doc.styles["Normal"]
    style.font.name = "微软雅黑"
    style.font.size = Pt(10.5)
    rpr = style.element.get_or_add_rPr()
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
    p_cycle = add_para(doc, f"数据周期：{date[5:7]}/{date[8:10]}", size=10, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), space_after=2)
    shade_paragraph(p_cycle, "C0392B")

    add_para(doc, "", size=6, space_after=6)

    # 6 个表格
    build_core_table(doc, s, a.get("anomalies", []))
    build_trend_table(doc, c)
    build_funnel_table(doc, s)
    build_intent_table(doc, leads)
    build_material_table(doc, materials)
    build_followup_table(doc, a.get("leads", {}).get("p0_candidates", []))

    # 行动建议（来自 anomalies 衍生）
    add_para(doc, "七、行动建议", size=13, bold=True, color=RED, space_after=4)
    actions = []
    for an in a.get("anomalies", []):
        if an.get("level") == "P0":
            actions.append(f"【P0】{an.get('message', '')}")
        elif an.get("level") == "P1":
            actions.append(f"【P1】{an.get('message', '')}")
    if not actions:
        actions.append("无显著异常，继续保持当前投放节奏。")
    for act in actions:
        add_para(doc, f"• {act}", size=10, space_after=2)

    # 落款
    add_para(doc, "", size=6, space_after=6)
    add_para(doc, f"生成时间：{datetime.now():%Y-%m-%d %H:%M}", size=8, color=GRAY)

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    doc.save(args.out)
    print(f"[build_report] 完成 -> {args.out}")


if __name__ == "__main__":
    main()
