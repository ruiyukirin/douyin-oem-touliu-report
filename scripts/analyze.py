#!/usr/bin/env python3
"""抖音本地推 OEM 投流日报 - 确定性指标计算引擎。

读取三源 xlsx（计划级投放明细 / 客资中心 / 视频分析），结合历史快照，
输出结构化 analysis.json：当日指标、环比、趋势、异常、线索分类、素材排名、
以及用于生成日报的自动化叙事与行动建议。

说明：这里只做"可确定性计算"的部分。P0 线索、无效线索归因、业务事件解释等
需要业务判断的内容，会保留原始字段供 LLM 二次加工，规则命中仅作候选。
"""

from __future__ import annotations
# Author: Kirin
__author__ = "Kirin"


import argparse
import json
import os
import re
from datetime import datetime, timedelta

import openpyxl


# --------------------------------------------------------------------------- #
# 基础工具
# --------------------------------------------------------------------------- #

def parse_num(value):
    """把单元格值解析为 float，失败返回 None。支持逗号、百分号、¥ 与空值。"""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(",", "").replace("¥", "").replace("￥", "").strip()
    if s in ("", "—", "-", "None", "null", "nan"):
        return None
    pct = s.endswith("%")
    if pct:
        s = s[:-1]
    try:
        f = float(s)
    except ValueError:
        return None
    return f / 100.0 if pct else f


def as_pct_display(value, digits=2):
    """float 比例 -> '12.34%'。"""
    if value is None:
        return "—"
    return f"{value * 100:.{digits}f}%"


def as_num_display(value, digits=2):
    if value is None:
        return "—"
    return f"{value:.{digits}f}"


def as_int_or_num(value):
    if value is None:
        return "—"
    if abs(value - round(value)) < 1e-9:
        return f"{int(round(value)):,}"
    return f"{value:,.2f}"


def money(value):
    if value is None:
        return "—"
    return f"¥{value:,.2f}"


def pct_change(cur, prev):
    if cur is None or prev is None:
        return None
    if prev == 0:
        return None
    return (cur - prev) / prev


def pct_change_display(cur, prev):
    c = pct_change(cur, prev)
    if c is None:
        return "—"
    return f"{c * 100:+,.2f}%"


def pp_change(cur, prev):
    """百分点差（用于 CTR / 有效率等本身为比例的指标）。"""
    if cur is None or prev is None:
        return None
    return (cur - prev) * 100.0


def pp_change_display(cur, prev):
    d = pp_change(cur, prev)
    if d is None:
        return "—"
    return f"{d:+,.2f}pp"


def weekday_cn(date_str):
    try:
        d = datetime.strptime(date_str, "%Y-%m-%d")
    except ValueError:
        return ""
    return "周一 周二 周三 周四 周五 周六 周日".split()[d.weekday()]


def header_col(header):
    col = {}
    for i, h in enumerate(header):
        if h is None:
            continue
        key = str(h).strip()
        # 同名列保留第一个非"计费时间"版本优先；这里先记录全部再决定。
        if key not in col:
            col[key] = i
    return col


def iter_data_rows(rows):
    for r in rows[1:]:
        if r is None:
            continue
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        yield r


def get_cell(row, col, name, default=None):
    i = col.get(name)
    if i is None or i >= len(row):
        return default
    return row[i]


def file_has_data(path):
    """校验 xlsx：文件存在且表头下有非空数据行。禁止 read_only 模式。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) <= 1:
        return False
    for r in rows[1:]:
        if any(c is not None and str(c).strip() != "" for c in r):
            return True
    return False


def validate_sources(data_dir, date):
    """按「文件存在 + 内容行数大于表头」的宽松口径校验三源。"""
    files = {
        "计划级投放明细": os.path.join(data_dir, f"计划级投放明细_{date}.xlsx"),
        "客资中心": os.path.join(data_dir, f"客资中心_{date}.xlsx"),
        "视频分析": os.path.join(data_dir, f"视频分析_{date}.xlsx"),
    }
    problems = []
    for name, path in files.items():
        if not os.path.exists(path):
            problems.append(f"缺失：{name}（{path}）")
        elif not file_has_data(path):
            problems.append(f"表头下无数据行：{name}（{path}）")
    if problems:
        raise SystemExit("数据源校验未通过：\n" + "\n".join(problems))
    return files


# --------------------------------------------------------------------------- #
# 三源读取
# --------------------------------------------------------------------------- #

def load_plan(path):
    """计划级投放明细。返回 (total, plans)。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    col = header_col(header)

    def extract(r):
        return {
            "单元ID": get_cell(r, col, "单元ID", ""),
            "单元名称": get_cell(r, col, "单元名称", ""),
            "日期": get_cell(r, col, "日期", ""),
            "消耗": parse_num(get_cell(r, col, "消耗(元)")),
            "展示": parse_num(get_cell(r, col, "展示次数")),
            "点击": parse_num(get_cell(r, col, "点击次数")),
            "点击率": parse_num(get_cell(r, col, "点击率")),
            "平均千次展示费用": parse_num(get_cell(r, col, "平均千次展示费用(元)")),
            "进入私信": parse_num(get_cell(r, col, "进入私信数")),
            "私信咨询": parse_num(get_cell(r, col, "私信咨询数")),
            "私信咨询成本": parse_num(get_cell(r, col, "私信咨询成本(元)")),
            "私信留资": parse_num(get_cell(r, col, "私信留资数")),
            "表单提交": parse_num(get_cell(r, col, "表单提交数")),
            "线索留资": parse_num(get_cell(r, col, "线索留资数")),
            "线索留资成本": parse_num(get_cell(r, col, "线索留资成本(元)")),
            "转化数": parse_num(get_cell(r, col, "转化数(计费时间)")),
            "转化率": parse_num(get_cell(r, col, "转化率(计费时间)")),
            "转化成本": parse_num(get_cell(r, col, "转化成本(元)(计费时间)")),
        }

    total = None
    plans = []
    for r in iter_data_rows(rows):
        rec = extract(r)
        uid = str(rec["单元ID"] or "").strip()
        name = str(rec["单元名称"] or "").strip()
        if not uid and not name:
            total = rec
        else:
            plans.append(rec)

    # 若导出没有总计行，则按计划求和。
    if total is None:
        total = {}
        keys = ["消耗", "展示", "点击", "进入私信", "私信咨询", "私信留资", "表单提交", "线索留资", "转化数"]
        for k in keys:
            vals = [p.get(k) for p in plans if isinstance(p.get(k), (int, float))]
            total[k] = sum(vals) if vals else 0.0
        total["点击率"] = (total.get("点击") or 0) / (total.get("展示") or 1)
        total["平均千次展示费用"] = (total.get("消耗") or 0) / ((total.get("展示") or 1) / 1000.0)
        total["线索留资成本"] = (total.get("消耗") or 0) / (total.get("线索留资") or 1)
        total["转化率"] = (total.get("转化数") or 0) / (total.get("线索留资") or 1)
        total["转化成本"] = (total.get("消耗") or 0) / (total.get("转化数") or 1)
        total["私信咨询成本"] = (total.get("消耗") or 0) / (total.get("私信咨询") or 1)
        total["单元ID"] = ""
        total["单元名称"] = "总计"
        total["日期"] = ""
    return total, plans


def load_video(path):
    """视频分析。返回材料列表（已按消耗倒序）。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    col = header_col(header)
    materials = []
    for r in iter_data_rows(rows):
        materials.append({
            "素材ID": get_cell(r, col, "素材ID", ""),
            "视频标题": get_cell(r, col, "视频标题", ""),
            "消耗": parse_num(get_cell(r, col, "消耗(元)")),
            "展示": parse_num(get_cell(r, col, "展示次数")),
            "点击": parse_num(get_cell(r, col, "点击次数")),
            "点击率": parse_num(get_cell(r, col, "点击率")),
            "转化数": parse_num(get_cell(r, col, "转化数")),
            "转化成本": parse_num(get_cell(r, col, "转化成本(元)")),
            "转化率": parse_num(get_cell(r, col, "转化率")),
            "播放数": parse_num(get_cell(r, col, "播放数")),
            "5秒播放率": parse_num(get_cell(r, col, "5秒播放率%")),
            "完播率": parse_num(get_cell(r, col, "完播率%")),
        })
    materials.sort(key=lambda m: (m.get("消耗") or 0), reverse=True)
    return materials


def load_leads(path, target_date=None):
    """客资中心。返回线索列表（保持时间倒序原样）。

    关键修复（2026-08-27）：客资导出偶尔会跨 30 天（导出弹窗默认近 30 天，覆盖了
    picker 设置的精确日期）。这里按 target_date（YYYY-MM-DD）二次过滤
    线索创建时间，避免把 7/27-8/24 这种杂数据算进 8/26 的"客资新增"。
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    col = header_col(header)
    leads = []
    for r in iter_data_rows(rows):
        time_val = str(get_cell(r, col, "线索创建时间", "")).strip()
        if target_date and not time_val.startswith(target_date):
            continue
        leads.append({
            "姓名": get_cell(r, col, "姓名", ""),
            "手机号": get_cell(r, col, "手机号", ""),
            "归属地": get_cell(r, col, "手机号归属地", ""),
            "城市": get_cell(r, col, "所在城市", "") or get_cell(r, col, "手机号归属地", ""),
            "时间": time_val,
            "阶段": get_cell(r, col, "线索阶段", ""),
            "智能意向": get_cell(r, col, "智能意向", ""),
            "互动场景": get_cell(r, col, "互动场景", ""),
            "跟进记录": get_cell(r, col, "最新跟进记录", ""),
            "线索标签": get_cell(r, col, "线索标签", ""),
            "搜索关键词": get_cell(r, col, "搜索关键词", ""),
        })
    return leads


# --------------------------------------------------------------------------- #
# 摘要与对比
# --------------------------------------------------------------------------- #

def build_summary(total, materials, leads):
    私信咨询 = total.get("私信咨询") or 0
    私信留资 = total.get("私信留资") or 0
    leads_invalid = [l for l in leads if str(l.get("阶段", "")).strip() == "无效"]
    leads_valid = [l for l in leads if str(l.get("阶段", "")).strip() not in ("无效", "")]
    sys_hi = [l for l in leads if str(l.get("智能意向", "")).strip()]

    summary = {
        "消耗": total.get("消耗"),
        "展示": total.get("展示"),
        "点击": total.get("点击"),
        "点击率": total.get("点击率"),
        "平均千次展示费用": total.get("平均千次展示费用"),
        "播放量": sum((m.get("播放数") or 0) for m in materials) if materials else None,
        "评论量": None,
        "进入私信": total.get("进入私信"),
        "私信咨询": total.get("私信咨询"),
        "私信留资": total.get("私信留资"),
        "私信咨询成本": total.get("私信咨询成本"),
        "私信留资率": (私信留资 / 私信咨询) if 私信咨询 else None,
        "线索留资": total.get("线索留资"),
        "线索留资成本": total.get("线索留资成本"),
        "转化数": total.get("转化数"),
        "转化率": total.get("转化率"),
        "转化成本": total.get("转化成本"),
        "客资新增": len(leads),
        "客资有效": len(leads_valid),
        "客资无效": len(leads_invalid),
        "有效率": (len(leads_valid) / len(leads)) if leads else None,
        "系统高意向": len(sys_hi),
    }
    return summary


def compare_metric(cur, prev):
    """通用环比；返回比例变化、百分比显示、趋势词。"""
    change = pct_change(cur, prev)
    return {
        "cur": cur,
        "prev": prev,
        "change": change,
        "display": pct_change_display(cur, prev),
    }


def trend_word(cur, prev, pct_key="change"):
    ch = prev[pct_key] if isinstance(prev, dict) else pct_change(cur, prev)
    return ""


def classify_lead(lead):
    """规则化线索分类（候选，供 LLM 复核）。"""
    stage = str(lead.get("阶段", "")).strip()
    rec = str(lead.get("跟进记录", "")) + " " + str(lead.get("线索标签", ""))
    if stage == "无效":
        return "无效"
    if stage == "已加微信":
        return "已加微信"
    # 有意向的细分
    if any(k in rec for k in ("代理商", "代理", "经销")):
        return "渠道代理"
    return "有意向"


def lead_intent_buckets(leads):
    buckets = {"明确需求": [], "考虑中": [], "已加微信": [], "渠道代理": [], "无效": [], "其他": []}
    for l in leads:
        stage = str(l.get("阶段", "")).strip()
        rec = str(l.get("跟进记录", ""))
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
    return buckets


def p0_candidates(leads):
    """P0 候选：跟進记录含明确数量/定制/已转交/已提交等强信号。"""
    strong = re.compile(r"\d+\s*(份|个|套|件|盒|箱)|定制|开发票|发票|已转交|已提交|代理|经销|加微|到厂|样品")
    out = []
    for l in leads:
        rec = str(l.get("跟进记录", ""))
        stage = str(l.get("阶段", "")).strip()
        if stage == "无效":
            continue
        if strong.search(rec):
            out.append(l)
    return out


# --------------------------------------------------------------------------- #
# 异常与行动建议（规则候选）
# --------------------------------------------------------------------------- #

def consecutive_over(cur, prev1, prev2, key, threshold, mode="gt"):
    """统计截至当日连续满足条件的自然日数（最多回看 2 天历史）。"""
    days = 0
    for v in (cur.get(key), prev1.get(key), prev2.get(key)):
        if v is None:
            break
        hit = (v > threshold) if mode == "gt" else (v < threshold)
        if not hit:
            break
        days += 1
    return days


def trend_level(days):
    """单日波动标观察，连续 2 日升 P1，连续 3 日及以上升 P0。"""
    if days >= 3:
        return "P0", f"连续 {days} 日"
    if days == 2:
        return "P1", "连续 2 日"
    return "OBSERVE", "单日波动"


def detect_anomalies(cur, prev1, prev2, cfg):
    th = cfg.get("thresholds", {})
    cost_healthy = th.get("cost_healthy", 30)
    crash = th.get("crash_pct", 0.5)
    eff_target = th.get("effective_rate_target", 0.6)
    anomalies = []

    def add(kind, level, msg, days=0):
        anomalies.append({"type": kind, "level": level, "message": msg, "连续天数": days})

    # 转化成本：趋势化告警，避免单日轻微波动就喊降价。
    cost = cur.get("转化成本")
    if cost is not None:
        days = consecutive_over(cur, prev1, prev2, "转化成本", cost_healthy, "gt")
        if days >= 1:
            lvl, label = trend_level(days)
            if lvl == "OBSERVE":
                msg = (
                    f"转化成本 {money(cost)} 单日高于健康线 {money(cost_healthy)}，"
                    "建议先观察、暂不调价，给系统继续学习的窗口。"
                )
            else:
                msg = (
                    f"转化成本 {money(cost)} 已{label}高于健康线 {money(cost_healthy)}，"
                    "建议结合出价与定向复核。"
                )
            add("成本", lvl, msg, days)

    # 量级断崖：单日大幅下滑先观察，连续两日才升级。
    for label, key in (("消耗", "消耗"), ("展示", "展示"), ("点击", "点击")):
        c = pct_change(cur.get(key), prev1.get(key))
        if c is not None and c <= -crash:
            c_prev = pct_change(prev1.get(key), prev2.get(key))
            if c_prev is not None and c_prev < 0:
                add(
                    "量级断崖",
                    "P0",
                    f"{label}连续两日下滑（本次 {c*100:+.1f}%、前日 {c_prev*100:+.1f}%），需排查预算/限流。",
                    2,
                )
            else:
                add(
                    "量级断崖",
                    "OBSERVE",
                    f"{label}单日下滑 {c*100:+.1f}%（触发断崖阈值 -{crash*100:.0f}%），先观察，明日续跌再升级。",
                    1,
                )

    # 客资有效率：同样按连续天数判断。
    eff = cur.get("有效率")
    if eff is not None:
        days = consecutive_over(cur, prev1, prev2, "有效率", eff_target, "lt")
        if days >= 1:
            lvl, label = trend_level(days)
            if lvl == "OBSERVE":
                msg = f"客资有效率 {eff*100:.1f}% 单日低于目标 {eff_target*100:.0f}%，先观察并拆解无效来源。"
            else:
                msg = f"客资有效率 {eff*100:.1f}% 已{label}低于目标 {eff_target*100:.0f}%，建议添加否定词并收紧定向。"
            add("客资质量", lvl, msg, days)

    return anomalies


def material_analysis(materials, cfg):
    total_cost = sum((m.get("消耗") or 0) for m in materials)
    total_conv = sum((m.get("转化数") or 0) for m in materials)
    th = cfg.get("thresholds", {})
    conc_th = th.get("material_concentration", 0.8)
    mismatch_th = th.get("material_mismatch", 0.25)
    out = []
    for m in materials:
        cost = m.get("消耗") or 0
        conv = m.get("转化数") or 0
        cost_share = cost / total_cost if total_cost else None
        conv_share = conv / total_conv if total_conv else None
        mismatch = (
            abs(cost_share - conv_share)
            if (cost_share is not None and conv_share is not None)
            else None
        )
        # 钱效错配 = 花得多的素材没换来同等转化占比；只有消耗占比高于转化占比才算。
        is_mismatch = bool(
            mismatch is not None
            and mismatch >= mismatch_th
            and (cost_share or 0) > (conv_share or 0)
        )
        out.append({
            **m,
            "消耗占比": cost_share,
            "转化占比": conv_share,
            "错配度": mismatch,
            "钱效错配": is_mismatch,
        })
    top1_cost_share = out[0]["消耗占比"] if out else None
    top1_conv_share = out[0]["转化占比"] if out else None
    concentration_alert = bool(
        (top1_conv_share is not None and top1_conv_share >= conc_th)
        or (top1_cost_share is not None and top1_cost_share >= conc_th)
    )
    mismatch_materials = [m for m in out if m.get("钱效错配")]
    return {
        "materials": out,
        "总消耗": total_cost,
        "总转化": total_conv,
        "top1_消耗占比": top1_cost_share,
        "top1_转化占比": top1_conv_share,
        "集中度告警": concentration_alert,
        "错配阈值": mismatch_th,
        "错配素材数": len(mismatch_materials),
        "错配素材": mismatch_materials,
    }


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #

def main():
    print("[Kirin] OEM 投流日报 v1.0")
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", required=True, help="报告主体日期 YYYY-MM-DD（前一日数据）")
    ap.add_argument("--data-dir", default=None)
    ap.add_argument("--history", default=None, help="历史快照 JSON 路径")
    ap.add_argument("--out", default=None, help="analysis.json 输出路径")
    ap.add_argument("--config", default=None)
    args = ap.parse_args()

    # 配置
    cfg_path = args.config or os.path.join(os.path.dirname(__file__), "..", "config.json")
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    data_dir = args.data_dir or cfg["data_dir"]
    date = args.date

    sources = validate_sources(data_dir, date)
    plan_path = sources["计划级投放明细"]
    leads_path = sources["客资中心"]
    video_path = sources["视频分析"]

    total, plans = load_plan(plan_path)
    materials = load_video(video_path)
    leads = load_leads(leads_path, date)

    summary = build_summary(total, materials, leads)
    summary["日期"] = date
    summary["星期"] = weekday_cn(date)

    # 历史
    # 历史指标库始终默认落在项目 history/ 目录，避免误写到数据目录。
    project_root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    history_path = args.history or os.path.join(project_root, "history", cfg["history_file"])
    history = {}
    if os.path.exists(history_path):
        with open(history_path, "r", encoding="utf-8") as f:
            history = json.load(f)

    # 前一日与前两日
    d = datetime.strptime(date, "%Y-%m-%d")
    prev1 = (d - timedelta(days=1)).strftime("%Y-%m-%d")
    prev2 = (d - timedelta(days=2)).strftime("%Y-%m-%d")
    prev1_summary = history.get(prev1)
    prev2_summary = history.get(prev2)

    # 对比
    comparison = {}
    compare_keys = [
        ("消耗", "消耗", "money"),
        ("展示", "展示", "int"),
        ("点击", "点击", "int"),
        ("点击率", "点击率", "pp"),
        ("播放量", "播放量", "int"),
        ("进入私信", "进入私信", "int"),
        ("私信咨询", "私信咨询", "int"),
        ("私信留资", "私信留资", "int"),
        ("私信咨询成本", "私信咨询成本", "money"),
        ("私信留资率", "私信留资率", "pp"),
        ("客资新增", "客资新增", "int"),
        ("客资有效", "客资有效", "int"),
        ("客资无效", "客资无效", "int"),
        ("有效率", "有效率", "pp"),
    ]
    for label, key, mode in compare_keys:
        cur = summary.get(key)
        prev = prev1_summary.get(key) if prev1_summary else None
        if mode == "pp":
            comp = pp_change(cur, prev)
            comp_display = pp_change_display(cur, prev)
        else:
            comp = pct_change(cur, prev)
            comp_display = pct_change_display(cur, prev)
        comparison[label] = {
            "cur": cur,
            "prev": prev,
            "change": comp,
            "display": comp_display,
        }

    leads_analysis = {
        "明细": leads,
        "意向分桶": {},
        "p0候选": [],
    }
    buckets = lead_intent_buckets(leads)
    for k, v in buckets.items():
        leads_analysis["意向分桶"][k] = {
            "数量": len(v),
            "占比": (len(v) / len(leads)) if leads else None,
            "线索": [{"姓名": x["姓名"], "手机号": x["手机号"], "城市": x["城市"], "跟进记录": x["跟进记录"], "阶段": x["阶段"], "时间": x["时间"], "智能意向": x["智能意向"]} for x in v],
        }
    leads_analysis["p0候选"] = [
        {"姓名": x["姓名"], "手机号": x["手机号"], "城市": x["城市"], "跟进记录": x["跟进记录"], "阶段": x["阶段"]}
        for x in p0_candidates(leads)
    ]

    mat = material_analysis(materials, cfg)
    anomalies = detect_anomalies(summary, prev1_summary or {}, prev2_summary or {}, cfg)
    th = cfg.get("thresholds", {})
    trends = {
        "成本连续超线天数": consecutive_over(
            summary, prev1_summary or {}, prev2_summary or {},
            "转化成本", th.get("cost_healthy", 30), "gt",
        ),
        "有效率连续不足天数": consecutive_over(
            summary, prev1_summary or {}, prev2_summary or {},
            "有效率", th.get("effective_rate_target", 0.6), "lt",
        ),
    }

    result = {
        "meta": {
            "日期": date,
            "星期": summary["星期"],
            "advid": cfg["advid"],
            "company": cfg["company"],
            "report_meta": cfg.get("report_meta", {}),
            "thresholds": cfg.get("thresholds", {}),
            "history_path": history_path,
        },
        "summary": summary,
        "plan_total": total,
        "plans": plans,
        "materials": mat,
        "leads": leads_analysis,
        "comparison": comparison,
        "prev_dates": {"prev1": prev1, "prev2": prev2},
        "history_prev1": prev1_summary,
        "history_prev2": prev2_summary,
        "anomalies": anomalies,
        "trends": trends,
    }

    # 更新历史快照
    history[date] = summary

    out_path = args.out or os.path.join(data_dir, "analysis.json")
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    os.makedirs(os.path.dirname(history_path) or ".", exist_ok=True)
    with open(history_path, "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)

    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()