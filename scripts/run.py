#!/usr/bin/env python3
# Author: Kirin
"""抖音本地推 OEM 投流日报 - 运行管线编排。

职责：运行锁 -> 数据源归档 -> 调用 analyze.py -> 调用 build_report.py，
并记录运行日志。用于技能内的一次性完整运行，避免并发覆盖和丢失原始文件。
"""

from __future__ import annotations
__author__ = "Kirin"

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from datetime import datetime


PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
RUNTIME_DIR = os.path.join(PROJECT_ROOT, "runtime")
LOCK_PATH = os.path.join(RUNTIME_DIR, "pipeline.lock")
LOG_PATH = os.path.join(RUNTIME_DIR, "run.log")
STALE_SECONDS = 60 * 60  # 锁文件超过 1 小时按残留处理


def log(message):
    os.makedirs(RUNTIME_DIR, exist_ok=True)
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(line)
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def acquire_lock():
    os.makedirs(RUNTIME_DIR, exist_ok=True)
    if os.path.exists(LOCK_PATH):
        age = time.time() - os.path.getmtime(LOCK_PATH)
        if age < STALE_SECONDS:
            raise SystemExit("已有运行中任务（锁文件存在），跳过本次运行。")
        log("检测到残留锁文件（超过 1 小时），覆盖并继续。")
    with open(LOCK_PATH, "w", encoding="utf-8") as f:
        f.write(f"pid={os.getpid()}\ntime={datetime.now():%Y-%m-%d %H:%M:%S}\n")


def release_lock():
    try:
        os.remove(LOCK_PATH)
    except OSError:
        pass


def run(cmd):
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    log("执行：" + " ".join(cmd))
    cp = subprocess.run(cmd, env=env)
    if cp.returncode != 0:
        raise SystemExit(f"命令失败（退出码 {cp.returncode}）：{' '.join(cmd)}")


def main():
    print("[Kirin] OEM 投流日报 v1.0")
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", required=True, help="报告主体日期 YYYY-MM-DD（前一日数据）")
    ap.add_argument("--data-dir", default=None)
    ap.add_argument("--report-dir", default=None)
    ap.add_argument("--report-out", default=None)
    args = ap.parse_args()

    cfg_path = os.path.join(PROJECT_ROOT, "config.json")
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    data_dir = args.data_dir or cfg["data_dir"]
    report_dir = args.report_dir or cfg["report_dir"]
    date = args.date
    analysis_out = os.path.join(PROJECT_ROOT, "out", "analysis.json")
    short = f"{date[5:7]}.{date[8:10]}"
    report_out = args.report_out or os.path.join(report_dir, f"OEM投流数据日报_{short}.docx")

    acquire_lock()
    try:
        log(f"开始：date={date}")
        # 阶段1：采集三源（collect.py）
        py = sys.executable
        log("阶段1：采集三源")
        cp = subprocess.run(
            [py, os.path.join(PROJECT_ROOT, "scripts", "collect.py"),
             "--browser", "edge", "--collect", "--date", date],
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        )
        if cp.returncode != 0:
            raise SystemExit(f"collect.py 失败（退出码 {cp.returncode}）")

        # 阶段2：归档三源 xlsx
        log("阶段2：归档到 archive")
        archive_dir = os.path.join(PROJECT_ROOT, "archive", date)
        os.makedirs(archive_dir, exist_ok=True)
        for name in ("计划级投放明细", "客资中心", "视频分析"):
            src = os.path.join(data_dir, f"{name}_{date}.xlsx")
            if os.path.exists(src):
                dst = os.path.join(archive_dir, f"{name}_{date}.xlsx")
                if os.path.exists(dst):
                    log(f"归档已存在，跳过：{name}")
                else:
                    shutil.copy2(src, dst)
                    log(f"归档：{name}")
            else:
                log(f"归档跳过（源文件缺失）：{name}")

        py = sys.executable
        run([py, os.path.join(PROJECT_ROOT, "scripts", "analyze.py"),
             "--date", date, "--data-dir", data_dir, "--out", analysis_out])
        run([py, os.path.join(PROJECT_ROOT, "scripts", "build_report.py"),
             "--analysis", analysis_out, "--out", report_out])
        log(f"完成：analysis={analysis_out} report={report_out}")
    finally:
        release_lock()


if __name__ == "__main__":
    main()