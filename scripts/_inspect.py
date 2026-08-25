"""调试工具：嗅探指定页面的 DOM 结构并保存为快照。

使用方式：
    python scripts\_inspect.py --url <URL> [--out PATH]
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time

from playwright.sync_api import sync_playwright


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", required=True)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    profile_dir = os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        "runtime",
        "browser_profile_edge",
    )
    os.makedirs(profile_dir, exist_ok=True)

    out = args.out or os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        "runtime",
        f"snapshot_{int(time.time())}.html",
    )

    with sync_playwright() as pw:
        browser = pw.chromium.launch_persistent_context(
            user_data_dir=profile_dir,
            channel="msedge",
            headless=False,
            accept_downloads=True,
        )
        page = browser.pages[0] if browser.pages else browser.new_page()
        page.goto(args.url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)
        html = page.content()
        with open(out, "w", encoding="utf-8") as f:
            f.write(html)
        print(f"snapshot saved: {out}")
        print(f"url: {page.url}")
        title = page.title()
        print(f"title: {title}")
        browser.close()


if __name__ == "__main__":
    main()
