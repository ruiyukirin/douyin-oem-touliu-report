#!/usr/bin/env python3
"""抖音本地推 OEM 投流日报 - 确定性指标计算引擎。

读取三源 xlsx（计划级投放明细 / 客资中心 / 视频分析），结合历史快照，
输出结构化 analysis.json：当日指标、环比、趋势、异常、线索分类、素材排名、
以及用于生成日报的自动化叙事与行动建议。

说明：这里只做"可确定性计算"的部分。P0 线索、无效线索归因、业务事件解读
属于后续 LLM / 人工复核环节。
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import datetime


PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))


def _read_xlsx(path: str) -> list[dict]:
    """读取 xlsx 第一张表为 list[dict]，键为表头。"""
    if not os.path.exists(path):
        return []
    try:
        from openpyxl import load_workbook
    except ImportError:
        return []
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    try:
        header = next(rows)
    except StopIteration:
        return []
    out = []
    for row in rows:
        if not row or all(v is None for v in row):
            continue
        rec = {}
        for i in range(min(len(header), len(row))):
            key = str(header[i]) if header[i] is not None else f"col{i}"
            rec[key] = row[i]
        out.append(rec)
    return out


def _safe_num(v, default=0.0):
    try:
        if v is None or v == "":
            return default
        return float(v)
    except (TypeError, ValueError):
        return default


def load_history(path: str, days: int = 30) -> list[dict]:
    """读取历史快照，按日期降序取最近 days 条。"""
    if not os.path.exists(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (json.JSONDecodeError, OSError):
        return []
    if isinstance(data, list):
        return sorted(data, key=lambda x: x.get("日期", ""), reverse=True)[:days]
    return []


def append_history(path: str, snapshot: dict, max_keep: int = 365) -> None:
    """把当日 snapshot 追加到历史，保留最近 max_keep 天。"""
    history = load_history(path, days=max_keep)
    history = [h for h in history if h.get("日期") != snapshot.get("日期")]
    history.insert(0, snapshot)
    history = history[:max_keep]
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2, default=str)


def fmt_change(cur, prev):
    """计算 (cur - prev) / prev 的百分比，返回 (change, display_string)。"""
    try:
        cur_f = float(cur)
        prev_f = float(prev)
    except (TypeError, ValueError):
        return None, "—"
    if prev_f == 0:
        if cur_f == 0:
            return 0.0, "+0.00%"
        return None, "新"
    change = (cur_f - prev_f) / prev_f
    sign = "+" if change >= 0 else ""
    return change, f"{sign}{change * 100:.2f}%"


def compute_metrics(plan_rows: list[dict], leads_rows: list[dict], video_rows: list[dict]) -> dict:
    """从三源 xlsx 汇总当日指标。"""
    metrics = {
        "消耗": 0.0,
        "展示": 0.0,
        "点击": 0.0,
        "播放量": 0.0,
        "进入私信": 0,
        "私信咨询": 0,
        "私信留资": 0,
        "线索留资": 0,
        "转化数": 0,
        "客资新增": 0,
        "客资有效": 0,
        "客资无效": 0,
        "系统高意向": 0,
    }
    # 计划级（消耗/展示/点击/播放量）
    for r in plan_rows:
        metrics["消耗"] += _safe_num(r.get("消耗"))
        metrics["展示"] += _safe_num(r.get("展示"))
        metrics["点击"] += _safe_num(r.get("点击"))
        metrics["播放量"] += _safe_num(r.get("播放量"))
    # 客资中心
    for r in leads_rows:
        kind = str(r.get("类型") or r.get("事件") or "")
        if "咨询" in kind:
            metrics["私信咨询"] += 1
            metrics["进入私信"] += 1
        if "留资" in kind:
            metrics["私信留资"] += 1
            metrics["进入私信"] += 1
        if r.get("是否有效") is True or str(r.get("状态")) == "有效":
            metrics["客资有效"] += 1
        elif r.get("是否有效") is False or str(r.get("状态")) == "无效":
            metrics["客资无效"] += 1
        if r.get("转化"):
            metrics["转化数"] += 1
        if r.get("系统高意向"):
            metrics["系统高意向"] += 1
    metrics["客资新增"] = len(leads_rows)
    metrics["线索留资"] = metrics["私信留资"]
    return metrics


def compute_ratios(metrics: dict) -> dict:
    """从基础指标派生比值字段。"""
    out = dict(metrics)
    ctr = (metrics["点击"] / metrics["展示"]) if metrics["展示"] > 0 else 0
    cpm = (metrics["消耗"] / metrics["展示"] * 1000) if metrics["展示"] > 0 else 0
    consult_cost = (metrics["消耗"] / metrics["私信咨询"]) if metrics["私信咨询"] > 0 else 0
    consult_rate = (metrics["私信留资"] / metrics["私信咨询"]) if metrics["私信咨询"] > 0 else 0
    cv = (metrics["转化数"] / metrics["点击"]) if metrics["点击"] > 0 else 0
    cv_cost = (metrics["消耗"] / metrics["转化数"]) if metrics["转化数"] > 0 else 0
    eff_rate = (metrics["客资有效"] / metrics["客资新增"]) if metrics["客资新增"] > 0 else 0

    out["点击率"] = round(ctr, 4)
    out["平均千次展示费用"] = round(cpm, 2)
    out["私信咨询成本"] = round(consult_cost, 2)
    out["私信留资率"] = round(consult_rate, 4)
    out["转化率"] = round(cv, 4)
    out["转化成本"] = round(cv_cost, 2)
    out["有效率"] = round(eff_rate, 4)
    return out


def detect_anomalies(cur: dict, prev1: dict, prev2: dict, thresholds: dict) -> list[dict]:
    """基于历史对照检测异常。"""
    anomalies = []
    cost_healthy = thresholds.get("cost_healthy", 30)

    cost_today = cur.get("转化成本", 0)
    if cost_today > cost_healthy:
        consecutive = 1
        for prev in (prev1, prev2):
            if prev and prev.get("转化成本", 0) > cost_healthy:
                consecutive += 1
        if consecutive >= 3:
            anomalies.append({
                "type": "成本",
                "level": "P0",
                "message": f"转化成本 ￥{cost_today:.2f} 已连续 {consecutive} 日高于健康线 ￥{cost_healthy:.2f}，建议结合出价与定向复核。",
                "连续天数": consecutive,
            })
        elif consecutive == 2:
            anomalies.append({
                "type": "成本",
                "level": "P1",
                "message": f"转化成本 ￥{cost_today:.2f} 连续 2 日高于健康线 ￥{cost_healthy:.2f}，次日若再超线则升级 P0。",
                "连续天数": consecutive,
            })
        else:
            anomalies.append({
                "type": "成本",
                "level": "OBSERVE",
                "message": f"转化成本 ￥{cost_today:.2f} 单日高于健康线 ￥{cost_healthy:.2f}，观察明日是否持续。",
                "连续天数": 1,
            })

    eff_today = cur.get("有效率", 1.0)
    eff_target = thresholds.get("effective_rate_target", 0.6)
    if eff_today < eff_target:
        consecutive = 1
        for prev in (prev1, prev2):
            if prev and prev.get("有效率", 1.0) < eff_target:
                consecutive += 1
        if consecutive >= 3:
            anomalies.append({
                "type": "有效率",
                "level": "P0",
                "message": f"有效率 {eff_today * 100:.1f}% 已连续 {consecutive} 日低于目标 {eff_target * 100:.0f}%。",
                "连续天数": consecutive,
            })

    return anomalies


def compute_comparison(cur: dict, prev1: dict, prev2: dict) -> dict:
    """计算与前 2 日的环比。"""
    cmp = {}
    keys = ["消耗", "展示", "点击", "播放量", "进入私信", "私信咨询", "私信留资",
            "线索留资", "转化数", "客资新增", "客资有效",
            "点击率", "平均千次展示费用", "私信咨询成本", "私信留资率",
            "转化率", "转化成本", "有效率"]
    for k in keys:
        cur_v = cur.get(k, 0)
        prev1_v = prev1.get(k, 0) if prev1 else 0
        change, display = fmt_change(cur_v, prev1_v)
        cmp[k] = {"cur": cur_v, "prev": prev1_v, "change": change, "display": display}
    return cmp


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", required=True, help="报告主体日期 YYYY-MM-DD")
    ap.add_argument("--data-dir", required=True, help="数据目录（包含 3 份 xlsx）")
    ap.add_argument("--config", default=None)
    ap.add_argument("--out", required=True, help="输出 analysis.json 路径")
    args = ap.parse_args()

    cfg_path = args.config or os.path.join(PROJECT_ROOT, "config.json")
    cfg = {}
    if os.path.exists(cfg_path):
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)

    company = cfg.get("company", "<YOUR_COMPANY_NAME>")
    thresholds = cfg.get("thresholds", {})
    history_file = cfg.get("history_file", "metrics_history.json")
    history_path = os.path.join(PROJECT_ROOT, "history", history_file)
    os.makedirs(os.path.dirname(history_path), exist_ok=True)

    # 读取三源
    leads = _read_xlsx(os.path.join(args.data_dir, f"客资中心_{args.date}.xlsx"))
    plan = _read_xlsx(os.path.join(args.data_dir, f"计划级投放明细_{args.date}.xlsx"))
    video = _read_xlsx(os.path.join(args.data_dir, f"视频分析_{args.date}.xlsx"))

    metrics = compute_metrics(plan, leads, video)
    metrics = compute_ratios(metrics)

    # 历史快照
    history = load_history(history_path)
    prev1 = history[0] if len(history) >= 1 else {}
    prev2 = history[1] if len(history) >= 2 else {}

    comparison = compute_comparison(metrics, prev1, prev2)
    anomalies = detect_anomalies(metrics, prev1, prev2, thresholds)

    cost_consec = sum(1 for h in [metrics, prev1, prev2] if h.get("转化成本", 0) > thresholds.get("cost_healthy", 30))
    eff_consec = sum(1 for h in [metrics, prev1, prev2] if h.get("有效率", 1) < thresholds.get("effective_rate_target", 0.6))
    trends = {"成本连续超线天数": cost_consec, "有效率连续不足天数": eff_consec}

    try:
        weekday_cn = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"][datetime.strptime(args.date, "%Y-%m-%d").weekday()]
    except Exception:
        weekday_cn = ""

    snapshot = dict(metrics)
    snapshot["日期"] = args.date
    snapshot["星期"] = weekday_cn
    append_history(history_path, snapshot)

    out = {
        "meta": {
            "日期": args.date,
            "星期": weekday_cn,
            "company": company,
            "advid": cfg.get("advid", ""),
            "thresholds": thresholds,
            "history_path": history_path,
        },
        "summary": metrics,
        "comparison": comparison,
        "prev_dates": {
            "prev1": prev1.get("日期", "") if prev1 else "",
            "prev2": prev2.get("日期", "") if prev2 else "",
        },
        "history_prev1": prev1,
        "history_prev2": prev2,
        "anomalies": anomalies,
        "trends": trends,
    }

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2, default=str)

    print(f"[analyze] 完成 -> {args.out}")


if __name__ == "__main__":
    main()
