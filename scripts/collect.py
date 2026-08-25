#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""抖音本地推 OEM 投流日报 - 三源采集脚本。

通过 Playwright + Edge 持久化 profile 自动化采集：
  1. 客资中心 → 导出 → 拦截 download → xlsx
  2. 营销推广 → 本地推 → 数据→标准投放 → xlsx
  3. 视频分析 → 下载表格 → xlsx

登录态复用：首次跑需要扫码/手机号+验证码登录抖音来客，
之后用同一份 Edge profile 自动复用 cookie。

所有 URL / 公司名 / 账户名通过 config.json 注入，无硬编码。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from datetime import datetime


PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
RUNTIME_DIR = os.path.join(PROJECT_ROOT, "runtime")
SHOT_DIR = os.path.join(RUNTIME_DIR, "collect_shots")
DOM_DIR = os.path.join(RUNTIME_DIR, "collect_dom")
ARCHIVE_DIR = os.path.join(PROJECT_ROOT, "archive")


def _load_runtime_config():
    """运行时从 config.json 加载 URL / 公司名等敏感字段。

    缺失或格式错误时回退占位符（让脚本运行时报清晰的错）。
    """
    cfg_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "config.json")
    try:
        with open(cfg_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {
            "company": "<YOUR_COMPANY_NAME>",
            "urls": {
                "operation": "https://life.douyin.com/p/liteapp/leads_life_assistant/operation-assistant?groupid=<YOUR_GROUPID>&life_account_biz_ids=&life_biz_view_id=<YOUR_VIEW_ID>",
                "leads": "https://life.douyin.com/p/liteapp/leads_life/sales/list?groupid=<YOUR_GROUPID>&life_biz_view_id=<YOUR_VIEW_ID>&life_account_biz_ids=",
                "plan": "https://localads.chengzijianzhan.cn/lamp/pc/data2/standard?from=%2Flamp%2Fpc%2Fhome&advid=<YOUR_ADVID>",
                "video": "https://localads.chengzijianzhan.cn/lamp/pc/material_center/analysis/video?from=%2Flamp%2Fpc%2Fdata2%2FdataCenter&utm_campaign=home-promotion-center&utm_medium=laike-pc&utm_source=benditui-origin-entrance&advid=<YOUR_ADVID>",
            },
        }


_RUNTIME_CFG = _load_runtime_config()
COMPANY_NAME = _RUNTIME_CFG.get("company", "<YOUR_COMPANY_NAME>")
URLS = _RUNTIME_CFG.get("urls", {})

OPERATION_URL = URLS.get("operation", "")
LEADS_EXPORT_URL = URLS.get("leads_export") or URLS.get("leads", "")
LOCALADS_STD_URL = URLS.get("plan", "")
LOCALADS_VIDEO_URL = URLS.get("video", "")

# 飞书 / 巨量引擎一次性登录跳转
OCEANENGINE_CHECK_LOGIN = "business.oceanengine.com/check_login"

# 关弹窗关键字（按需扩展）
DISMISS_TEXTS = (
    "我知道了", "知道了", "以后再说", "暂不参与", "暂不", "跳过",
    "不再提示", "稍后再说", "下次再说", "关闭",
)


def log(msg: str) -> None:
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {msg}"
    print(line, flush=True)
    os.makedirs(RUNTIME_DIR, exist_ok=True)
    with open(os.path.join(RUNTIME_DIR, "run.log"), "a", encoding="utf-8") as f:
        f.write(line + "\n")


def parse_args():
    ap = argparse.ArgumentParser(description="OEM 投流三源采集")
    ap.add_argument("--browser", default="edge", choices=["edge", "chrome"])
    ap.add_argument("--date", default=None, help="目标日期 YYYY-MM-DD")
    ap.add_argument("--data-dir", default=None)
    ap.add_argument("--collect", action="store_true", help="真正采集下载")
    ap.add_argument("--login", action="store_true", help="只登录不采集")
    ap.add_argument("--record", action="store_true", help="手动选录模式")
    ap.add_argument("--snapshot", action="store_true", help="抓 DOM 快照（调试用）")
    ap.add_argument("--headless", action="store_true")
    ap.add_argument("--user-data-dir", default=None)
    return ap.parse_args()


def open_browser(args):
    """启动 Playwright + 持久化 profile。"""
    from playwright.sync_api import sync_playwright

    if args.user_data_dir:
        profile_dir = args.user_data_dir
    else:
        profile_dir = os.path.join(
            RUNTIME_DIR, "browser_profile_edge" if args.browser == "edge" else "browser_profile_chrome"
        )
    os.makedirs(profile_dir, exist_ok=True)

    pw = sync_playwright().start()
    if args.browser == "edge":
        browser = pw.chromium.launch_persistent_context(
            user_data_dir=profile_dir,
            channel="msedge",
            headless=args.headless,
            accept_downloads=True,
        )
    else:
        browser = pw.chromium.launch_persistent_context(
            user_data_dir=profile_dir,
            headless=args.headless,
            accept_downloads=True,
        )
    page = browser.pages[0] if browser.pages else browser.new_page()
    return pw, browser, page


def wait_for_login(page, timeout: int = 300) -> bool:
    """等待用户完成手机号 + 验证码登录。"""
    log(f"等待登录（最多 {timeout} 秒）...")
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        # 检测登录成功的标志：URL 跳转或出现用户名/账户选择
        url = page.url or ""
        if "operation-assistant" in url or "leads_life" in url or "leads_life_assistant" in url:
            log(f"登录成功：{url}")
            return True
        try:
            if page.get_by_text("总部账户", exact=False).count() > 0:
                log("检测到账户选择弹窗，登录完成。")
                return True
        except Exception:
            pass
        time.sleep(2)
    log("登录超时。")
    return False


def dismiss_popups(page):
    """点掉常见弹窗。"""
    for txt in DISMISS_TEXTS:
        try:
            btn = page.get_by_text(txt, exact=False).first
            if btn.is_visible(timeout=500):
                btn.click()
                page.wait_for_timeout(200)
        except Exception:
            continue


def collect_leads(page, date: str, data_dir: str) -> str | None:
    """采集客资中心：登录页 → 客资中心 → 设日期 → 导出 → 拦截 download。"""
    log(f"[客资中心] 开始 date={date}")
    page.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)
    dismiss_popups(page)

    # 进客资中心
    if not click_menu_item(page, "life.douyin.com", "客资中心"):
        log("[客资中心] 未找到入口")
        return None

    # 设日期：点全部预设扩范围 → 双击 8/23（间隔 5 秒）→ 点空白关面板
    if not _leads_set_date(page, date):
        log("[客资中心] 日期设置失败")
        return None

    # 导出 → 立即导出 → 风险提示 → 我已知晓
    if not _leads_export(page):
        log("[客资中心] 导出流程失败")
        return None

    # 等导出任务生成（带「生成成功」状态过滤）
    target = _leads_wait_for_export(page, timeout=180)
    if not target:
        log("[客资中心] 等导出任务超时")
        return None

    # 点最新任务的下载
    out_path = _leads_download(page, target, data_dir, date)
    log(f"[客资中心] 完成 -> {out_path}")
    return out_path


def click_menu_item(page, url_contains: str, text: str) -> bool:
    """点左侧菜单项。"""
    try:
        item = page.locator(f"text={text}").first
        item.click(timeout=5000)
        page.wait_for_timeout(2000)
        return url_contains in page.url
    except Exception as e:
        log(f"[菜单] 点击 {text} 失败：{e}")
        return False


def _leads_set_date(page, date: str) -> bool:
    """设置客资中心日期：双击同一天（间隔 5 秒）。"""
    day = date[8:10]
    try:
        # 点日期输入框打开面板
        date_input = page.locator("input[placeholder*='日期']").first
        date_input.click(timeout=5000)
        page.wait_for_timeout(1000)
    except Exception as e:
        log(f"[客资日期] 打开面板失败：{e}")
        return False

    # 双击目标日
    try:
        # 优先用 role=button + text 匹配（避开 datepicker 嵌套结构）
        btns = page.get_by_role("button").filter(has_text=re.compile(rf"^{day}$"))
        for i in range(2):
            btns.first.click(timeout=5000)
            page.wait_for_timeout(5000)
    except Exception as e:
        log(f"[客资日期] 双击 {day} 失败：{e}")
        return False

    # 点空白处关闭面板
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(500)
    except Exception:
        pass
    return True


def _leads_export(page) -> bool:
    """触发导出流程：导出 → 立即导出 → 风险提示 → 我已知晓。"""
    try:
        # 鼠标放「导出」上，hover 后点「立即导出」
        export_btn = page.get_by_text("导出", exact=False).first
        export_btn.hover()
        page.wait_for_timeout(500)
        page.get_by_text("立即导出", exact=False).first.click(timeout=5000)
        page.wait_for_timeout(1000)
        # 风险提示 → 我已知晓
        page.get_by_text("我已知晓", exact=False).first.click(timeout=5000)
        page.wait_for_timeout(1000)
        return True
    except Exception as e:
        log(f"[客资导出] 失败：{e}")
        return False


def _leads_wait_for_export(page, timeout: int = 180) -> str | None:
    """等导出任务生成，最多 timeout 秒。"""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            # 跳转到导出记录页
            page.goto(LEADS_EXPORT_URL, wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(3000)
            # 找最新带「生成成功」状态的任务
            row = page.get_by_text("生成成功").first
            if row.is_visible(timeout=2000):
                # 取所在行第一个下载按钮
                # 注意 scope 到 .byted-table-body 避免抓到顶部菜单
                body = page.locator(".byted-table-body").first
                link = body.get_by_role("link", name=re.compile(r"下载")).first
                href = link.get_attribute("href")
                if href:
                    return href
        except Exception:
            pass
        time.sleep(5)
    return None


def _leads_download(page, target_url: str, data_dir: str, date: str) -> str:
    """点下载按钮，拦截 download 落盘。"""
    os.makedirs(data_dir, exist_ok=True)
    target_file = os.path.join(data_dir, f"客资中心_{date}.xlsx")
    # 直接请求 download URL
    page.goto(target_url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)
    # 若浏览器自动触发下载，拦截；否则从 DOM 找文件路径
    try:
        with page.expect_download(timeout=30000) as dl_info:
            page.get_by_text("下载").first.click()
        dl = dl_info.value
        dl.save_as(target_file)
    except Exception as e:
        log(f"[客资下载] expect_download 失败：{e}")
        # 退而求其次：直接复制 cookies 用 requests 拉
        import requests
        cookies = {c["name"]: c["value"] for c in page.context.cookies()}
        resp = requests.get(target_url, cookies=cookies, timeout=60)
        with open(target_file, "wb") as f:
            f.write(resp.content)
    return target_file


def _enter_localads(context, page) -> "Page | None":
    """从抖音来客进本地推：营销推广 → 本地推 → 选账户 → 确认前往。"""
    page.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(2000)
    dismiss_popups(page)

    if not click_menu_item(page, "life.douyin.com", "营销推广"):
        log("[本地推] 未找到「营销推广」入口")
        return None
    page.wait_for_timeout(2000)
    # 点「本地推」
    if not click_menu_item(page, "localads", "本地推"):
        log("[本地推] 未找到「本地推」选项")
        return None

    # 等账户选择弹窗
    if not _select_account_and_confirm(page):
        log("[本地推] 账户选择失败")
        return None

    # 等新 page 跳转到 localads
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        for p in context.pages:
            if "localads" in (p.url or "").lower():
                return p
        page.wait_for_timeout(800)
    log("[本地推] 30 秒内未跳转到 localads")
    return None


def _select_account_and_confirm(page) -> bool:
    """本地推弹窗里点「总部账户」下指定公司名 → 点「确认前往」。"""
    ctx = page.context
    popup = None
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        for p in ctx.pages:
            try:
                if (p.get_by_text("总部账户", exact=False).count()
                        and p.get_by_text("确认前往", exact=False).count()):
                    popup = p
                    break
            except Exception:
                continue
        if popup:
            break
        page.wait_for_timeout(800)
    if popup is None:
        log("30 秒内未出现账户选择弹窗。")
        return False
    log("已定位账户选择弹窗。")
    picked = False
    try:
        cands = popup.get_by_role("button").filter(has_text=COMPANY_NAME)
        n = cands.count()
        log(f"账户按钮候选数：{n}")
        if n >= 2:
            cands.nth(1).click(timeout=5000)
            picked = True
        elif n == 1:
            cands.first.click(timeout=5000)
            picked = True
    except Exception as e:
        log(f"点击账户按钮失败：{e}")
    if not picked:
        return False
    # 点「确认前往」
    try:
        popup.get_by_role("button").filter(has_text="确认前往").first.click(timeout=10000)
        popup.wait_for_timeout(2000)
        return True
    except Exception as e:
        log(f"点确认前往失败：{e}")
        return False


def _localads_page(context) -> "Page | None":
    for p in context.pages:
        if "localads" in (p.url or "").lower():
            return p
    return None


def collect_plan(context, page, date: str, data_dir: str) -> str | None:
    """采集计划级：本地推 → 数据→标准投放 → 设日期 → 下载。"""
    log(f"[计划级] 开始 date={date}")
    lp = _enter_localads(context, page)
    if not lp:
        log("[计划级] 进本地推失败")
        return None
    # 进数据 → 标准投放
    try:
        lp.goto(LOCALADS_STD_URL, wait_until="domcontentloaded", timeout=60000)
        lp.wait_for_timeout(5000)
        dismiss_popups(lp)
    except Exception as e:
        log(f"[计划级] 跳转 standard 失败：{e}")
        return None
    # 设日期（picker 逻辑：双击同一天）
    if not _localads_set_date(lp, date):
        log("[计划级] 日期设置失败")
        return None
    # 等数据加载
    lp.wait_for_timeout(5000)
    # 点下载（右上角）
    target = _localads_download(lp, "计划级投放明细", data_dir, date)
    log(f"[计划级] 完成 -> {target}")
    return target


def _localads_set_date(page, date: str) -> bool:
    """本地推日期选择：点 input → 双击同一天。"""
    day = date[8:10]
    try:
        date_input = page.locator("input").filter(has_text=re.compile(r"\d{4}-\d{2}-\d{2}")).first
        date_input.click(timeout=5000)
        page.wait_for_timeout(1000)
    except Exception as e:
        log(f"[localads 日期] 打开面板失败：{e}")
        return False

    try:
        btns = page.get_by_role("button").filter(has_text=re.compile(rf"^{day}$"))
        # 双击当天（注意 nth(1) 避免错位到上周同名）
        for i in range(2):
            if btns.count() >= 2:
                btns.nth(1).click(timeout=5000)
            else:
                btns.first.click(timeout=5000)
            page.wait_for_timeout(5000)
        # 点空白关面板
        page.keyboard.press("Escape")
        page.wait_for_timeout(500)
        return True
    except Exception as e:
        log(f"[localads 日期] 双击 {day} 失败：{e}")
        return False


def _localads_download(page, prefix: str, data_dir: str, date: str) -> str | None:
    """本地推页面右上角下载按钮，拦截落盘。"""
    os.makedirs(data_dir, exist_ok=True)
    out_path = os.path.join(data_dir, f"{prefix}_{date}.xlsx")
    try:
        with page.expect_download(timeout=60000) as dl_info:
            page.get_by_text(re.compile("下载|下载表格")).first.click()
        dl = dl_info.value
        dl.save_as(out_path)
        return out_path
    except Exception as e:
        log(f"[localads 下载] {prefix} 失败：{e}")
        return None


def collect_video(context, page, date: str, data_dir: str) -> str | None:
    """采集视频分析：本地推 → 视频分析 → 设日期 → 下载表格。"""
    log(f"[视频分析] 开始 date={date}")
    lp = _localads_page(context) or _enter_localads(context, page)
    if not lp:
        log("[视频分析] 进本地推失败")
        return None
    try:
        lp.goto(LOCALADS_VIDEO_URL, wait_until="domcontentloaded", timeout=60000)
        lp.wait_for_timeout(5000)
        dismiss_popups(lp)
    except Exception as e:
        log(f"[视频分析] 跳转 video 失败：{e}")
        return None
    if not _localads_set_date(lp, date):
        log("[视频分析] 日期设置失败")
        return None
    lp.wait_for_timeout(3000)
    target = _localads_download(lp, "视频分析", data_dir, date)
    log(f"[视频分析] 完成 -> {target}")
    return target


def main():
    args = parse_args()
    date = args.date or datetime.now().strftime("%Y-%m-%d")
    data_dir = args.data_dir or os.path.join(PROJECT_ROOT, "data")
    os.makedirs(data_dir, exist_ok=True)

    pw, browser, page = open_browser(args)

    try:
        # 首次登录
        page.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
        if not wait_for_login(page):
            log("登录失败或超时。")
            sys.exit(2)

        if args.login:
            log("仅登录模式，跳过采集。")
            return

        if not args.collect:
            log("未指定 --collect，仅做登录。")
            return

        # 三源采集
        results = {}
        try:
            results["leads"] = collect_leads(page, date, data_dir)
        except Exception as e:
            log(f"[客资中心] 异常：{e}")
        try:
            results["plan"] = collect_plan(browser, page, date, data_dir)
        except Exception as e:
            log(f"[计划级] 异常：{e}")
        try:
            results["video"] = collect_video(browser, page, date, data_dir)
        except Exception as e:
            log(f"[视频分析] 异常：{e}")

        log(f"[完成] 三源结果：{results}")

    finally:
        try:
            browser.close()
        except Exception:
            pass
        try:
            pw.stop()
        except Exception:
            pass


if __name__ == "__main__":
    main()
