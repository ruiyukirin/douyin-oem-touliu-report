#!/usr/bin/env python3
# Author: Kirin
# -*- coding: utf-8 -*-
"""OEM 投流日报 - 邮件通知模块。

从 config/.env 读取 QQ 邮箱 SMTP 凭据，提供两个对外函数：
- send_success(date, data_files, report_file)
- send_failure(date, error_summary, log_tail_lines)

也可作为 CLI 使用：
    python notify.py success 2026-08-25 < info.json
    python notify.py failure 2026-08-25 "采集失败：xxx" < daily.log
"""

from __future__ import annotations
__author__ = "Kirin"

import json
import os
import smtplib
import ssl
import sys
from email.header import Header
from email.mime.text import MIMEText
from email.utils import formataddr, formatdate


PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ENV_PATH = os.path.join(PROJECT_ROOT, "config", ".env")
LOG_PATH = os.path.join(PROJECT_ROOT, "runtime", "daily.log")


def load_env() -> dict:
    """读取 config/.env，返回 dict。文件缺失或缺关键项则抛 SystemExit。"""
    if not os.path.exists(ENV_PATH):
        raise SystemExit(f"[notify] 凭据文件不存在：{ENV_PATH}")
    env = {}
    with open(ENV_PATH, "r", encoding="utf-8") as f:
        for raw in f:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            if "=" not in line:
                continue
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    for key in ("QQ_SMTP_HOST", "QQ_SMTP_PORT", "QQ_SMTP_USER", "QQ_SMTP_AUTH", "NOTIFY_TO"):
        if key not in env or not env[key]:
            raise SystemExit(f"[notify] 凭据缺失：{key}")
    return env


def send_email(subject: str, body_text: str) -> None:
    """通过 QQ 邮箱 SMTP_SSL 发送纯文本邮件。"""
    env = load_env()
    host = env["QQ_SMTP_HOST"]
    port = int(env["QQ_SMTP_PORT"])
    user = env["QQ_SMTP_USER"]
    auth = env["QQ_SMTP_AUTH"]
    from_name = env.get("QQ_SMTP_FROM_NAME", "OEM投流日报")
    to_addrs = [x.strip() for x in env["NOTIFY_TO"].split(",") if x.strip()]
    if not to_addrs:
        raise SystemExit("[notify] NOTIFY_TO 为空")

    msg = MIMEText(body_text, "plain", "utf-8")
    msg["Subject"] = subject
    msg["From"] = formataddr((str(Header(from_name, "utf-8")), user))
    msg["To"] = ", ".join(to_addrs)
    msg["Date"] = formatdate(localtime=True)

    ctx = ssl.create_default_context()
    with smtplib.SMTP_SSL(host, port, context=ctx, timeout=30) as smtp:
        smtp.login(user, auth)
        smtp.sendmail(user, to_addrs, msg.as_string())
    print(f"[notify] sent to {','.join(to_addrs)}")


def send_success(date: str, data_files: dict, report_file: str) -> None:
    """发送成功通知。data_files 形如 {"客资中心": "D:/...xlsx", ...}"""
    lines = [
        f"✅ OEM 投流日报 已生成",
        "",
        f"报告日期：{date}",
        "",
        "📊 数据文件：",
    ]
    if data_files:
        for label, path in data_files.items():
            lines.append(f"  · {label}：{path}")
    else:
        lines.append("  （本次无新增数据文件，可能已存在）")
    lines.append("")
    lines.append(f"📄 报告文件：{report_file}")
    lines.append("")
    lines.append("— OEM 投流日报 自动通知")
    send_email(f"[OEM投流日报] {date} 已生成", "\n".join(lines))


def send_failure(date: str, error_summary: str, log_tail: list) -> None:
    """发送失败通知。log_tail 是日志末尾若干行（list[str]）。"""
    lines = [
        f"❌ OEM 投流日报 生成失败",
        "",
        f"报告日期：{date}",
        f"失败位置：{error_summary}",
        "",
        "📋 日志末尾（最多 30 行）：",
        "-" * 60,
    ]
    lines.extend(log_tail[-30:])
    lines.append("-" * 60)
    lines.append("")
    lines.append(f"完整日志路径：{LOG_PATH}")
    lines.append("（如乱码请用 UTF-8 编码打开）")
    lines.append("")
    lines.append("— OEM 投流日报 自动通知")
    send_email(f"[OEM投流日报] {date} 失败 ✗", "\n".join(lines))


def _read_log_tail(n: int = 30) -> list:
    """读取日志末尾 n 行，尝试 GBK→UTF-8 双编码回退。"""
    if not os.path.exists(LOG_PATH):
        return ["(日志文件不存在)"]
    raw = open(LOG_PATH, "rb").read()
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        try:
            text = raw.decode("gbk")
        except Exception:
            text = raw.decode("utf-8", errors="replace")
    lines = text.splitlines()
    return lines[-n:]


def _resolve_paths_from_config(date: str):
    """从 config.json 拼出当天的数据文件路径和报告路径。"""
    cfg_path = os.path.join(PROJECT_ROOT, "config.json")
    if not os.path.exists(cfg_path):
        return {}, ""
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    data_dir = cfg.get("data_dir", "")
    report_dir = cfg.get("report_dir", "")
    data_files = {}
    if data_dir:
        for label in ("客资中心", "计划级投放明细", "视频分析"):
            p = os.path.join(data_dir, f"{label}_{date}.xlsx")
            if os.path.exists(p):
                data_files[label] = p
    report_file = ""
    if report_dir:
        short = f"{date[5:7]}.{date[8:10]}"
        report_file = os.path.join(report_dir, f"OEM投流数据日报_{short}.docx")
    return data_files, report_file




def _read_stdin_nonblocking(timeout: float = 0.5) -> str:
    """带超时读取 stdin，避免计划任务环境下 stdin 永不 EOF 导致永久阻塞。"""
    import threading
    if sys.stdin is None:
        return ""
    box: dict = {}

    def _reader():
        try:
            box["data"] = sys.stdin.read()
        except Exception:
            box["data"] = ""

    t = threading.Thread(target=_reader, daemon=True)
    t.start()
    t.join(timeout)
    if t.is_alive():
        return ""
    return box.get("data", "")


def main() -> None:
    print("[Kirin] OEM 投流日报 v1.0")
    if len(sys.argv) < 3:
        print("Usage: notify.py success|failure <date> [summary] < input")
        sys.exit(2)
    mode = sys.argv[1]
    date = sys.argv[2]
    summary = sys.argv[3] if len(sys.argv) > 3 else ""
    stdin_data = _read_stdin_nonblocking()

    try:
        if mode == "success":
            if stdin_data.strip():
                info = json.loads(stdin_data)
                data_files = info.get("data", {})
                report_file = info.get("report", "")
            else:
                data_files, report_file = _resolve_paths_from_config(date)
            send_success(date, data_files, report_file)
        elif mode == "failure":
            tail = stdin_data.splitlines() if stdin_data.strip() else _read_log_tail()
            if not tail:
                tail = _read_log_tail()
            send_failure(date, summary or "未知错误", tail)
        else:
            print(f"[notify] unknown mode: {mode}", file=sys.stderr)
            sys.exit(2)
    except SystemExit:
        raise
    except Exception as e:
        print(f"[notify] email send error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()