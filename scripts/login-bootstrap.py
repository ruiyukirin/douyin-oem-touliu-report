# -*- coding: utf-8 -*-
"""
login-bootstrap.py (Author: Kirin)
用 Playwright 打开 douyin-oem-touliu-report 技能自己的 Edge 浏览器档案，
导航到抖音来客操作台。若已有登录态则直接可用；若无则弹出窗口等人登录。
用法: python login-bootstrap.py
"""
import os
import sys
import json

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RUNTIME_DIR = os.path.join(SKILL_DIR, "runtime")
PROFILE_DIR = os.path.join(RUNTIME_DIR, "browser_profile_edge")

with open(os.path.join(SKILL_DIR, "config.json"), encoding="utf-8-sig") as f:
    CFG = json.load(f)

OPERATION_URL = CFG["urls"]["operation"]

from playwright.sync_api import sync_playwright


def is_logged_in(page) -> bool:
    url = (page.url or "").lower()
    if any(k in url for k in ("sso.douyin.com", "/login", "passport", "auth", "login.douyin")):
        return False
    if "leads_life" in url or "operation-assistant" in url:
        return True
    try:
        if page.get_by_text("客资中心").count() > 0:
            return True
    except Exception:
        pass
    return False


def main():
    os.makedirs(RUNTIME_DIR, exist_ok=True)
    with sync_playwright() as pw:
        ctx = pw.chromium.launch_persistent_context(
            user_data_dir=PROFILE_DIR,
            channel="msedge",
            headless=False,
            accept_downloads=True,
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(5000)
        if is_logged_in(page):
            print("ALREADY_LOGGED_IN: 技能浏览器档案已有登录态 ✅")
        else:
            print("NEED_LOGIN: 未登录，Edge 窗口已打开，请在窗口内完成登录")
            print("登录完成后，回到本窗口按回车（或等 60 秒自动检测）...")
            # 等待最多 120 秒，每 3 秒检测一次登录态
            for i in range(40):
                page.wait_for_timeout(3000)
                if is_logged_in(page):
                    print("LOGIN_OK: 检测到登录成功 ✅")
                    break
            else:
                print("TIMEOUT: 120 秒内未检测到登录，请重试")
        ctx.close()


if __name__ == "__main__":
    main()
