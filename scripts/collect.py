#!/usr/bin/env python3
"""抖音本地推 OEM 投流日报 - 浏览器数据采集脚本（2026-08-24 重写版）。

流程（手动录制 + 验证 2026-08-24）：
  客资中心：抖音来客首页 → 客资中心 → 日期 `day`（点同一天两次）→ 点空白关闭
              → 导出按钮 → 立即导出 → 我已知晓 → 跳到导出记录页 → 等 30~60s
              → 下载（顶部刚生成的任务行）
  计划级：  抖音来客首页 → 营销推广 → 本地推 → 选「总部账户」块里的
              「COMPANY_NAME」→ 确认前往
              → 巨量本地推首页 → 「更多数据」链接进标准投放
              → 日期 `day`（同一天两次，中间隔 5 秒，面板自动关闭）
              → 下滑到「数据明细」区 → 投放明细 tab 默认激活
              → 点 tab 旁的「下载小按钮」（不是页面顶部那个 download-btn-wrapper）
  视频分析：巨量本地推 → 左侧「视频分析」（营销评估组下）→ 日期 `day`（同一天两次，
              间隔 5 秒）→ 下滑到「详细数据」区 → 点右上角「下载表格」

核心修复：
  - Playwright 启动时设 accept_downloads=True，下载会被路由到
    %TEMP%\\playwright-artifacts-<sid>\\<uuid>，
    文件没有扩展名，必须 page.expect_download() 接住后 download.save_as() 强制搬到
    data/<source>_<date>.xlsx。
  - 不用构建哈希 class（已多次构建变化），全部按文字定位。
  - 校验用 openpyxl 普通模式（非 read_only），校验口径：「文件存在 + 表头下有非空行」。
  - 90 分钟录制上限（旧版是 30 分钟，会自动超时）。

用法：
  python scripts\\collect.py --browser edge --collect --date 2026-08-24
  python scripts\\collect.py --browser edge --record  --date 2026-08-24
"""
from __future__ import annotations
# Author: Kirin
__author__ = "Kirin"


import argparse
import json
import os
import re
import sys
import shutil
import time
import traceback
from datetime import datetime, timedelta

try:
    import msvcrt
except ImportError:
    msvcrt = None

PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
VENDOR_DIR = os.path.join(PROJECT_ROOT, "vendor")
if VENDOR_DIR not in sys.path:
    sys.path.insert(0, VENDOR_DIR)

from playwright.sync_api import sync_playwright, Browser, BrowserContext, Page, Download


RUNTIME_DIR = os.path.join(PROJECT_ROOT, "runtime")
SHOT_DIR = os.path.join(RUNTIME_DIR, "collect_shots")
DOM_DIR = os.path.join(RUNTIME_DIR, "collect_dom")
ARCHIVE_DIR = os.path.join(PROJECT_ROOT, "archive")

def _load_runtime_config():
    """运行时从 config.json 加载 URL / 公司名等敏感字段。"""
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
DATA_DIR = _RUNTIME_CFG.get("data_dir") or os.path.join(PROJECT_ROOT, "data")

OPERATION_URL = URLS.get("operation", "")
LEADS_EXPORT_URL = URLS.get("leads_export") or URLS.get("leads", "")
LOCALADS_STD_URL = URLS.get("plan", "")
LOCALADS_VIDEO_URL = URLS.get("video", "")

# 飞书 / 巨量引擎一次性登录跳转
OCEANENGINE_CHECK_LOGIN = "business.oceanengine.com/check_login"

# 关弹窗关键字（去重自旧版，按需扩展）
DISMISS_TEXTS = (
    "我知道了", "知道了", "以后再说", "暂不参与", "暂不", "跳过",
    "不再提示", "稍后再说", "下次再说", "关闭",
)
CLOSE_SELECTORS = (
    '[aria-label="关闭"]',
    '[aria-label="Close"]',
    ".life-core-modal-close",
    ".by-dialog-close",
    ".by-modal-close",
    ".leads-modal-close",
)
# 已知的遮罩弹窗容器：若命中且点不到关闭按钮，点容器外的遮罩关闭
MODAL_BLOCKERS = (
    ".leads-modal-body",
    ".leads-modal-wrap",
    ".life-core-modal",
)


def log(msg: str) -> None:
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {msg}"
    print(line, flush=True)
    try:
        os.makedirs(RUNTIME_DIR, exist_ok=True)
        with open(os.path.join(RUNTIME_DIR, "run.log"), "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def ensure_dirs() -> None:
    for d in (DATA_DIR, RUNTIME_DIR, SHOT_DIR, DOM_DIR, ARCHIVE_DIR):
        os.makedirs(d, exist_ok=True)


def profile_dir(browser: str) -> str:
    return os.path.join(RUNTIME_DIR, f"browser_profile_{browser}")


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


def dump_page(page, name: str) -> None:
    safe = name.replace("/", "_").replace(chr(34), "_")
    url = page.url
    page.screenshot(path=os.path.join(SHOT_DIR, f"{safe}.png"), full_page=False)
    try:
        body_text = page.locator("body").inner_text(timeout=5000)
    except Exception:
        body_text = ""
    with open(os.path.join(DOM_DIR, f"{safe}.txt"), "w", encoding="utf-8") as f:
        f.write(f"URL: {url}\n\n{body_text}")
    try:
        html = page.content()
    except Exception:
        html = ""
    with open(os.path.join(DOM_DIR, f"{safe}.html"), "w", encoding="utf-8") as f:
        f.write(html)


def screenshot_pages(context, name: str) -> None:
    pages = context.pages
    for i, p in enumerate(pages):
        tag = name if len(pages) == 1 else f"{name}_tab{i}"
        safe = tag.replace("/", "_").replace(chr(34), "_")
        try:
            p.screenshot(path=os.path.join(SHOT_DIR, f"{safe}.png"), full_page=False)
        except Exception:
            continue


def _page_stamp(page):
    try:
        url = page.url or ""
    except Exception:
        url = ""
    try:
        text = page.locator("body").inner_text(timeout=3000) or ""
    except Exception:
        text = ""
    return url, text


def dump_all_pages(context, name: str) -> None:
    pages = context.pages
    if not pages:
        log(f"没有可抓取的页面：{name}")
        return
    for i, p in enumerate(pages):
        tag = name if len(pages) == 1 else f"{name}_tab{i}"
        dump_page(p, tag)


def click_menu_item(page, data_path: str, submenu_title: str | None = None) -> bool:
    """点左侧菜单项。若所属子菜单收起，先点标题展开，再点带 data-path 的项。"""
    item = page.locator(f'span[data-path="{data_path}"]').first
    try:
        item.wait_for(state="attached", timeout=15000)
    except Exception:
        log(f"未找到菜单项 data-path={data_path}")
        return False
    try:
        if not item.is_visible() and submenu_title:
            header = page.locator(".life-core-submenu-header", has_text=submenu_title).first
            header.click()
            page.wait_for_timeout(700)
        item.click()
        page.wait_for_timeout(2500)
        return True
    except Exception as e:
        log(f"点击菜单项失败 {data_path}：{e}")
        return False


def dismiss_popups(page, limit: int = 6) -> int:
    """点掉常见提示弹窗/浮层，避免遮挡下一步。"""
    closed = 0
    for _ in range(limit):
        hit = False
        for text in DISMISS_TEXTS:
            try:
                btn = page.get_by_text(text, exact=True).first
                if btn.count() and btn.is_visible():
                    btn.click(timeout=3000)
                    page.wait_for_timeout(600)
                    closed += 1
                    hit = True
                    break
            except Exception:
                continue
        if not hit:
            for sel in CLOSE_SELECTORS:
                try:
                    el = page.locator(sel).first
                    if el.count() and el.is_visible():
                        el.click(timeout=3000)
                        page.wait_for_timeout(600)
                        closed += 1
                        hit = True
                        break
                except Exception:
                    continue
        if not hit:
            # 兜底：若有已知遮罩弹窗容器仍可见，点其外左上角遮罩关闭
            try:
                modal_visible = False
                for msel in MODAL_BLOCKERS:
                    try:
                        m = page.locator(msel).first
                        if m.count() and m.is_visible():
                            modal_visible = True
                            break
                    except Exception:
                        continue
                if modal_visible:
                    page.mouse.click(8, 8)
                    page.wait_for_timeout(600)
                    closed += 1
                    hit = True
            except Exception:
                pass
        if not hit:
            break
    if closed:
        log(f"已关闭 {closed} 个提示弹窗。")
    return closed


def wait_for_login(page) -> bool:
    page.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(4000)
    dismiss_popups(page)
    dump_page(page, "00_open")
    if is_logged_in(page):
        log("检测到已有登录态，跳过登录步骤。")
        return True
    log("")
    log("==============================================================")
    log("还没登录。请在弹出的 Edge 窗口里完成登录：")
    log("  1. 输入手机号，点获取验证码；")
    log("  2. 输入收到的验证码并登录。")
    log("登录成功后，回到这个命令行窗口，直接按回车继续。")
    log("==============================================================")
    input(">>> 登录完成后按回车继续：")
    page.wait_for_timeout(3000)
    dismiss_popups(page)
    dump_page(page, "01_after_login")
    if is_logged_in(page):
        log("登录成功，登录态已保存到本地档案。")
        return True
    log("仍检测到未登录。请确认登录成功后重试。")
    return False

# ===========================================================================
# 下载捕获：Playwright accept_downloads=True 把下载路由到
# playwright-artifacts-<sid>/<uuid>，文件名无扩展名，必须接管并 save_as。
# ===========================================================================
def _capture_download(context: BrowserContext, save_path: str, expect_seconds: int = 60) -> bool:
    """在所有 tab 上等 download 事件，命中后 save_as(save_path) 并返回 True。"""
    deadline = time.monotonic() + expect_seconds
    while time.monotonic() < deadline:
        for p in ctx_pages(context):
            try:
                with p.expect_download(timeout=2000) as dl_info:
                    pass
                download = dl_info.value
                download.save_as(save_path)
                log(f"下载已保存：{save_path}  (源文件名 {download.suggested_filename})")
                return True
            except Exception:
                continue
        time.sleep(0.5)
    return False


def ctx_pages(context: BrowserContext):
    return list(context.pages)


# ===========================================================================
# 客资中心
# ===========================================================================

def _day_str(date: str) -> str:
    """从 YYYY-MM-DD 取出 day（不带前导零的两位字符串）。"""
    return date[8:10] if len(date) >= 10 else date


def _leads_open(context: BrowserContext) -> Page | None:
    """导航到客资中心列表页。"""
    p = context.pages[0] if context.pages else None
    if p is None:
        return None
    p.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
    p.wait_for_timeout(3000)
    dismiss_popups(p)
    if not click_menu_item(p, "/liteapp/leads_life/sales/list", "线索经营"):
        log("客资中心菜单点击失败。")
        return None
    p.wait_for_timeout(2500)
    dismiss_popups(p)
    return p


def _leads_set_date(page: Page, day: str, date: str) -> bool:
    """点日期范围 → 点适配预设→点 `day` 两次 → 点空白关闭。
    leads picker 里的日期单元 class 是 leads-date-date.leads-date-state-in（in=可点，disabled=不可点）。
    如果 day 超过默认 30 天窗口，先点「全部」预设。"""
    # 点开日期范围面板（React 页面用 JS dispatch 才会响应）
    clicked = page.evaluate("""() => {
        const btn = document.querySelector('.leads-date-time-range-picker-input button.leads-date-time-range-picker-item');
        if (btn) {
            btn.dispatchEvent(new MouseEvent('mousedown', {bubbles: true}));
            btn.dispatchEvent(new MouseEvent('mouseup', {bubbles: true}));
            btn.dispatchEvent(new MouseEvent('click', {bubbles: true}));
            return true;
        }
        return false;
    }""")
    if not clicked:
        page.locator(".leads-date-time-range-picker-input button.leads-date-time-range-picker-item").first.click()
    page.wait_for_timeout(2500)
    # 如果目标日期在默认 30 天以外，先点「全部」预设来拓展范围
    target_year = int(date[:4])
    target_month = int(date[5:7])
    today_year = 2026
    today_month = 8  # 默认今天是 2026-08-24
    days_ago = (today_year * 12 + today_month) - (target_year * 12 + target_month)
    if days_ago >= 1:  # 超过 30 天一般就是 90 天以外，点「全部」预设
        try:
            page.evaluate("""() => {
                const popovers = document.querySelectorAll('.leads-popover');
                for (const p of popovers) {
                    const btn = Array.from(p.querySelectorAll('*')).find(el => el.innerText && el.innerText.trim() === '最近 90 天');
                    if (btn) {
                        btn.dispatchEvent(new MouseEvent('click', {bubbles: true}));
                        return true;
                    }
                }
                return false;
            }""")
            page.wait_for_timeout(1500)
        except Exception as e:
            log(f"点「全部」预设失败：{e}")
    # 等面板渲染完成。用 page.locator 等待 day cell 出现。
    try:
        page.wait_for_selector(f".leads-date-item.leads-date-state-in", timeout=8000)
    except Exception:
        log("等待日历单元超时。")
        return False
    # 点 day 两次：第一次选 state-in（可点），第二次 React 重渲染后状态变 selected，需切换选择器。
    selectors = [
        '.leads-date-item.leads-date-state-in:has-text("' + day + '")',
        '.leads-date-item.leads-date-selected:has-text("' + day + '")',
        '.leads-date-item:has-text("' + day + '")',
    ]
    for i in range(2):
        sel = selectors[min(i, len(selectors) - 1)]
        try:
            cell = page.locator(sel).first
            if cell.count() == 0:
                log(f"找不到 day={day} 的可点单元（可能超出默认范围）。")
                return False
            cell.click(timeout=5000)
        except Exception as e:
            log(f"点 day={day} 失败：{e}")
            return False
        page.wait_for_timeout(500)
    # 点空白关闭面板（没有「确定」按钮）
    page.locator("body").click(position={"x": 5, "y": 5})
    page.wait_for_timeout(1500)
    return True


def _real_click(page, locator, desc: str, timeout: int = 5000) -> bool:
    """真实鼠标点击：滚动到元素 → hover → 按下 → 抬起。
    2026-08-28：某些按钮（如「我已知晓」）用 force 点击不会触发页面的
    React 路由切换，必须用真实鼠标事件。"""
    try:
        el = locator.first
        el.scroll_into_view_if_needed(timeout=2000)
        box = el.bounding_box()
        if box is None:
            # 兜底：用 locator.click 但不 force
            el.click(timeout=timeout)
            return True
        x = box["x"] + box["width"] / 2
        y = box["y"] + box["height"] / 2
        page.mouse.move(x, y)
        page.wait_for_timeout(150)
        page.mouse.down()
        page.wait_for_timeout(80)
        page.mouse.up()
        page.wait_for_timeout(300)
        log(f"真实点击: {desc}")
        return True
    except Exception as e:
        log(f"真实点击失败({desc}): {e}，尝试原生 click")
        try:
            locator.first.click(timeout=timeout)
            return True
        except Exception:
            return False


def _leads_submit_export(page: Page) -> bool:
    """点「导出」下拉里的「立即导出」→ 风险提示 → 我已知晓。
    不等待导出任务完成；返回 True 表示提交已发出。
    2026-08-28：全部改用真实鼠标点击（force 点击不触发页面切换）。"""
    # 0. 仪表盘可能被 picker popover 遮住，先点外边关闭
    page.mouse.click(10, 10)
    page.wait_for_timeout(500)
    # 1. 点「导出」按钮打开下拉
    export_btn = page.locator("button.leads-btn:has-text('导出')").first
    if export_btn.count() == 0:
        export_btn = page.get_by_text("导出", exact=True).first
    if not _real_click(page, export_btn, "导出按钮"):
        log("点「导出」失败")
        return False
    page.wait_for_timeout(1500)
    # 2. 下拉里点「立即导出」
    imm = page.get_by_text("立即导出", exact=True).first
    if not _real_click(page, imm, "立即导出"):
        log("点「立即导出」失败")
        return False
    page.wait_for_timeout(2500)
    # 3. 点「我已知晓」
    clicked = False
    ack = page.get_by_text("我已知晓", exact=True).first
    if ack.count():
        clicked = _real_click(page, ack, "我已知晓")
    if not clicked:
        for txt in ("已知晓", "确定", "我知道了"):
            try:
                el = page.get_by_text(txt, exact=True).first
                if el.count():
                    if _real_click(page, el, txt):
                        clicked = True
                        break
            except Exception:
                continue
    if not clicked:
        log("点「我已知晓」失败")
        return False
    # 4. 等页面切换为导出记录页（主人实测：约 2 秒）
    page.wait_for_timeout(3000)
    log("客资导出已提交。")
    return True


def _leads_wait_and_download(context: BrowserContext, dest: str, date: str, timeout: int = 180) -> bool:
    """在导出记录页等顶部最新一行生成 → 点「下载」→ 接管 download。
    2026-08-28 重写（主人提供真实 URL 后）：
      1) 提交导出后，直接导航到导出记录页 URL（LEADS_EXPORT_URL，主人实测地址）；
      2) 等约 15 秒让导出任务生成（主人实测：约 15 秒出下载按钮）；
      3) 精确匹配「下载」按钮（exact=True 避免匹配"下载手机端"），取第一个可见 = 最新一行。"""
    p = context.pages[0] if context.pages else None
    if p is None:
        return False
    export_url = URLS.get("leads_export", "")
    if export_url:
        log(f"导航到导出记录页: {export_url[:80]}...")
        try:
            p.goto(export_url, wait_until="domcontentloaded", timeout=60000)
            p.wait_for_timeout(3000)
        except Exception as e:
            log(f"导航导出记录页失败: {e}")
    log(f"等待导出任务生成（最多 {timeout}s）...")
    # 先等 15 秒让导出任务生成（主人实测：约 15 秒出下载按钮）
    p.wait_for_timeout(15000)
    deadline = time.monotonic() + timeout
    last_body = ""
    while time.monotonic() < deadline:
        try:
            # 诊断：每 20 秒抓一次页面可见文本，看页面到底长什么样
            try:
                body_text = p.locator("body").inner_text(timeout=3000)
                if body_text != last_body:
                    last_body = body_text
                    dl_hits = [ln.strip() for ln in body_text.splitlines() if "下载" in ln or "导出" in ln or "成功" in ln or "生成" in ln]
                    log(f"[诊断] 页面含关键文字: {dl_hits[:8]}")
            except Exception:
                pass
            # 精确匹配「下载」（exact=True，不会误配"下载手机端"）
            first_dl = None
            try:
                cand = p.get_by_text("下载", exact=True).first
                if cand.count() and cand.is_visible():
                    # 排除顶部「下载手机端」（exact=True 时理论不会命中，双保险）
                    if "下载手机端" in (cand.inner_text() or ""):
                        pass
                    else:
                        first_dl = cand
            except Exception:
                pass
            if first_dl is not None:
                with p.expect_download(timeout=15000) as info:
                    first_dl.click(force=True, timeout=5000)
                info.value.save_as(dest)
                log(f"客资下载落盘：{dest}")
                return True
        except Exception:
            pass
        p.wait_for_timeout(3000)
    log("导出任务生成超时。")
    return False


def _leads_open_export_records(context: BrowserContext) -> Page | None:
    """进入客资导出记录页：客资列表 → 点「导出」→ 点「导出记录」。
    2026-08-28 修复：不再依赖 leads_export URL（config 未提供），改为在客资页点按钮进入。"""
    p = context.pages[0] if context.pages else None
    if p is None:
        return None
    try:
        p.goto(URLS.get("leads", ""), wait_until="domcontentloaded", timeout=60000)
        p.wait_for_timeout(3000)
        dismiss_popups(p)
        # 点「导出」按钮（客资中心表格右上角）
        export_btn = None
        try:
            export_btn = p.locator("button.leads-btn:has-text('导出')").first
            if export_btn.count() == 0:
                export_btn = p.get_by_text("导出", exact=True).first
        except Exception:
            export_btn = p.get_by_text("导出", exact=True).first
        if export_btn is not None and export_btn.count():
            export_btn.click(force=True, timeout=5000)
            p.wait_for_timeout(1500)
        # 点下拉里的「导出记录」
        rec = p.get_by_text("导出记录", exact=True).first
        if rec.count():
            rec.click(force=True, timeout=5000)
            p.wait_for_timeout(3000)
        dismiss_popups(p)
    except Exception as e:
        log(f"进入导出记录失败：{e}，退回原页面。")
        pass
    return p


# ===========================================================================
# 计划级投放明细
# ===========================================================================
def _enter_localads(context: BrowserContext, page: Page) -> Page | None:
    """抖音来客首页 → 营销推广 → 本地推 → 选「总部账户」→ 确认前往 → 巨量本地推首页。"""
    page.goto(OPERATION_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)
    dismiss_popups(page)
    if not click_menu_item(page, "https://localads.chengzijianzhan.cn/", "营销推广"):
        log("「营销推广 → 本地推」菜单点击失败。")
        return None
    dismiss_popups(page)
    page.wait_for_timeout(2500)
    if not _select_account_and_confirm(page):
        log("本地推账户选择 / 确认前往失败。")
        return None
    lp = _localads_page(context) or page
    dismiss_popups(lp)
    lp.wait_for_timeout(3500)
    return lp


def _select_account_and_confirm(page: Page) -> bool:
    """本地推弹窗里点「总部账户」下「COMPANY_NAME」→ 点「确认前往」。
    按文字定位，扫描所有 tab，容忍弹窗晚到。"""
    ctx = page.context
    popup = None
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        for p in ctx.pages:
            try:
                if p.get_by_text("总部账户", exact=False).count() and p.get_by_text("确认前往", exact=False).count():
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
    popup.wait_for_timeout(800)
    confirm = popup.locator("button:has-text('确认前往')").first
    enabled = False
    cd = time.monotonic() + 12
    while time.monotonic() < cd:
        try:
            if confirm.count() and confirm.is_visible() and confirm.is_enabled():
                enabled = True
                break
        except Exception:
            pass
        popup.wait_for_timeout(500)
    if not enabled:
        return False
    try:
        confirm.click(timeout=5000)
        log("已点击「确认前往」。")
    except Exception as e:
        log(f"点击「确认前往」失败：{e}")
        return False
    nav_deadline = time.monotonic() + 20
    while time.monotonic() < nav_deadline:
        try:
            url = (popup.url or "").lower()
            if "localads" in url:
                break
            if popup.get_by_text("确认前往", exact=False).count() == 0:
                break
        except Exception:
            pass
        popup.wait_for_timeout(1000)
    popup.wait_for_timeout(2500)
    return True


def _localads_page(context: BrowserContext) -> Page | None:
    for p in context.pages:
        try:
            if "localads" in (p.url or "").lower():
                return p
        except Exception:
            continue
    for p in context.pages:
        try:
            if p.get_by_text("确认前往", exact=False).count() > 0:
                return p
        except Exception:
            continue
    return context.pages[0] if context.pages else None


def _plan_open_std_from_home(context: BrowserContext, lp: Page) -> Page | None:
    """从巨量本地推首页 → 点「更多数据」链接 → 进入标准投放页。"""
    # 先移除可能遮挡点击的 popup-shell / 弹窗浮层（2026-08-28 修复）
    try:
        lp.evaluate("""() => {
            const els = document.querySelectorAll('popup-shell, .marsol-popup-shell, [class*="popup-shell"]');
            els.forEach(e => e.remove());
        }""")
        lp.wait_for_timeout(500)
    except Exception:
        pass
    try:
        lp.get_by_text("更多数据", exact=False).first.click(timeout=8000)
    except Exception as e:
        log(f"点「更多数据」失败：{e}，改用 URL 直接跳。")
        lp.goto(LOCALADS_STD_URL, wait_until="domcontentloaded", timeout=60000)
    lp.wait_for_timeout(4000)
    # 跳转到 /data2/standard 后，定位新 page
    for p in context.pages:
        try:
            if "data2/standard" in (p.url or ""):
                dismiss_popups(p)
                p.wait_for_timeout(1500)
                return p
        except Exception:
            continue
    return lp


def _plan_set_date(page: Page, day: str, date: str = "") -> bool:
    """点 oc-range-picker 里的日期 input → 点 `date` 对应的当月单元格两次（间隔 5 秒）→ 面板自动关闭。

    关键修复（2026-08-27）：巨量本地推 ovui-date 是单月框日历，查看 8 月时第一行会
    bleed-through 显示上月末（7/26-7/31、8/1）。原代码仅按纯数字文本匹配 + .first，
    会把 8/26 误点到 7/26（仅 26-31 号会翻车）。
    改用 title="YYYY-MM-DD" 精确锁定当月 + 当日单元格，并加 input.value 校验。
    """
    try:
        # 点第一个日期 input（开始日期）
        page.locator(".oc-range-picker input.ovui-input").first.click()
    except Exception:
        log("日期 input 点击失败。")
        return False
    page.wait_for_timeout(2500)
    # 按 title 精确锁定；date 为 YYYY-MM-DD；兼容旧调用（未传 date 时退回纯文本）
    if date and len(date) == 10:
        cell_sel = f'.ovui-date__cell[title="{date}"]'
    else:
        cell_sel = '.ovui-date__cell-inner'
    for i in range(2):
        try:
            page.locator(cell_sel).first.click(timeout=5000)
        except Exception as e:
            log(f"第{i+1}次点 {date or day} 失败：{e}")
            return False
        if i == 0:
            page.wait_for_timeout(5000)  # 间隔 5 秒
    page.wait_for_timeout(3000)  # 等面板自动关闭
    # 校验：两个 input.value 都应为 date（~ 是 DOM 中间的分隔元素，不在 input.value 里）
    if date:
        try:
            all_v = page.evaluate("() => Array.from(document.querySelectorAll('.oc-range-picker input.ovui-input')).map(i => i.value)")
            log(f"计划级日期设置后的 input values: {all_v}")
            if all_v != [date, date]:
                log(f"计划级日期校验失败：期望 [{date}, {date}]，实际 {all_v}")
                return False
        except Exception as e:
            log(f"计划级日期校验异常：{e}")
    return True


def _plan_download(context: BrowserContext, page: Page, dest: str) -> bool:
    """下滑到「数据明细」区 → 确认『投放明细』tab 激活 → 点 tab 旁的下载小按钮 → 接 download。"""
    # 下滑
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    page.wait_for_timeout(2000)
    # 确保『投放明细』tab 激活
    try:
        active_tab = page.locator("text=/投放明细/").first
        # 检查是否已是激活态（蓝色边框 / 高亮），否则点
        # 简化：直接点一次（已经激活会无副作用）
        active_tab.click()
        page.wait_for_timeout(1000)
    except Exception:
        pass
    # tab 旁的下载小按钮：在『投放明细』右边的图标按钮
    # 旧版的 .download-btn-wrapper 可能是页面顶部；这里的「数据明细」区下载按钮 class 没固定
    # 用文字定位「下载」文字 + iconpark-icon 同区域
    dl_btn = None
    for tag in ("button", "div", "span", "a"):
        try:
            cands = page.locator(tag).filter(has_text=re.compile(r"^\s*$"))
            # 不靠谱，改用下面的方法
        except Exception:
            pass
    # 实际有效：iconpark-icon name=Download 在「数据明细」标题行右边
    try:
        dl_btn = page.locator("iconpark-icon[name='Download']").nth(1)  # 第二个：数据明细区的
    except Exception:
        pass
    if dl_btn is None or dl_btn.count() == 0:
        # 兜底：直接点 tab 行右边的图标按钮（download-btn-wrapper）
        try:
            dl_btn = page.locator(".download-btn-wrapper").first
        except Exception:
            pass
    if dl_btn is None or dl_btn.count() == 0:
        log("找不到计划级下载按钮。")
        return False
    try:
        with page.expect_download(timeout=15000) as info:
            dl_btn.click()
        info.value.save_as(dest)
        log(f"计划级下载落盘：{dest}")
        return True
    except Exception as e:
        log(f"计划级下载失败：{e}")
        return False


# ===========================================================================
# 视频分析
# ===========================================================================
def _video_open(context: BrowserContext, lp: Page) -> Page | None:
    """从巨量本地推任意页 → 点左侧「视频分析」 → 进入视频分析页。"""
    # 先尝试点左侧菜单
    try:
        if lp.locator("text=视频分析").count() > 0:
            lp.locator("text=视频分析").first.click()
        else:
            raise Exception("no link found")
    except Exception as e:
        log(f"点「视频分析」失败：{e}，改用 URL 跳。")
        # 先到 localads 首页，再跳视频分析
        try:
            lp.goto("https://localads.chengzijianzhan.cn/lamp/pc/home", wait_until="domcontentloaded", timeout=60000)
            lp.wait_for_timeout(3000)
        except Exception:
            pass
        lp.goto(LOCALADS_VIDEO_URL, wait_until="domcontentloaded", timeout=60000)
    lp.wait_for_timeout(4000)
    for p in context.pages:
        try:
            if "material_center/analysis/video" in (p.url or ""):
                dismiss_popups(p)
                p.wait_for_timeout(1500)
                return p
        except Exception:
            continue
    return lp


def _video_set_date(page: Page, day: str) -> bool:
    """视频分析日期选择器。
    点 mc-analysis-input-inner__wrapper label → 点 mc-analysis-date-item day 两次（间隔 5 秒）→ 面板自动关闭。
    视频分析 picker 独立类（mc-analysis-* 系列），不同于 leads 和 STD。"""
    try:
        # input 本身被 wrapper 遮住，需 force 点 wrapper
        page.locator('input[placeholder*="开始时间"]').nth(1).click(force=True)
    except Exception as e:
        log(f"视频分析日期 wrapper 点击失败：{e}")
        return False
    page.wait_for_timeout(2500)
    for i in range(2):
        try:
            page.locator(".mc-analysis-date-item.mc-analysis-date-grid-in").filter(has_text=re.compile(rf"^{day}$")).nth(1).click(timeout=5000)
        except Exception as e:
            log(f"第{i+1}次点 day={day} 失败：{e}")
            return False
        if i == 0:
            page.wait_for_timeout(5000)
    page.wait_for_timeout(3000)
    return True


def _video_download(context: BrowserContext, page: Page, dest: str) -> bool:
    """下滑到「详细数据」区 → 点右上角「下载表格」按钮（带「下载表格」文字）→ 接 download。"""
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    page.wait_for_timeout(2000)
    # 视频分析的下载按钮带「下载表格」文字 + download-btn-wrapper
    try:
        dl_btn = page.get_by_text(re.compile(r"下载表格|下载")).first
    except Exception:
        dl_btn = None
    if dl_btn is None or dl_btn.count() == 0:
        try:
            dl_btn = page.locator(".download-btn-wrapper").first
        except Exception:
            pass
    if dl_btn is None or dl_btn.count() == 0:
        log("找不到视频分析下载按钮。")
        return False
    try:
        with page.expect_download(timeout=15000) as info:
            dl_btn.click()
        info.value.save_as(dest)
        log(f"视频分析下载落盘：{dest}")
        return True
    except Exception as e:
        log(f"视频分析下载失败：{e}")
        return False

# ===========================================================================
# 校验
# ===========================================================================
def _validate_xlsx(path: str) -> tuple[bool, str]:
    """文件存在 + openpyxl 普通模式读得到 + 表头下至少 1 行非空。"""
    if not os.path.exists(path):
        return False, "文件不存在"
    if os.path.getsize(path) < 500:
        return False, f"文件过小（{os.path.getsize(path)} 字节）"
    try:
        import openpyxl  # type: ignore
    except Exception:
        return True, "openpyxl 不可用，仅按文件存在判定"
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        return False, f"openpyxl 无法打开：{e}"
    if not wb.sheetnames:
        return False, "无 sheet"
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        return False, f"行数 {len(rows)} 太少（< 2）"
    header = [c for c in rows[0] if c is not None]
    if not header:
        return False, "表头为空"
    has_data = False
    for r in rows[1:]:
        if any(c not in (None, "") for c in r):
            has_data = True
            break
    if not has_data:
        return False, "表头下无数据行"
    return True, f"OK ({len(rows)-1} 行数据)"


# ===========================================================================
# 归档
# ===========================================================================
def _archive_xlsx(src: str, date: str) -> None:
    dst_dir = os.path.join(ARCHIVE_DIR, date)
    os.makedirs(dst_dir, exist_ok=True)
    dst = os.path.join(dst_dir, os.path.basename(src))
    shutil.copy2(src, dst)
    log(f"已归档：{dst}")


# ===========================================================================
# 编排器
# ===========================================================================
def collect_data(context: BrowserContext, page: Page, date: str) -> dict:
    """三源采集。返回每个源的 dict：{source: {ok: bool, path: str, note: str}}"""
    ensure_dirs()
    day = _day_str(date)
    log(f"目标日期 {date} → 日 day={day}")
    results: dict[str, dict] = {}

    # ---- 客资中心 ----
    log("")
    log("=" * 60)
    log(f"客资中心  日期 {date}")
    log("=" * 60)
    leads_page = _leads_open(context)
    if leads_page is None:
        results["客资中心"] = {"ok": False, "path": "", "note": "打开客资中心失败"}
    else:
        if not _leads_set_date(leads_page, day, date):
            results["客资中心"] = {"ok": False, "path": "", "note": "日期设置失败"}
        else:
            dismiss_popups(leads_page)
            # 诊断：检查 leads 表格当前记录数量
            try:
                t = leads_page.evaluate(r"() => { const m = document.body.innerText.match(/全部\s*\((\d+)\)/); return m ? m[1] : 'none'; }")
                log(f"客资表格当前全部记录数：{t}")
            except Exception:
                pass
            if not _leads_submit_export(leads_page):
                results["客资中心"] = {"ok": False, "path": "", "note": "提交导出失败"}
            else:
                leads_dest = os.path.join(DATA_DIR, f"客资中心_{date}.xlsx")
                if _leads_wait_and_download(context, leads_dest, date):
                    ok, note = _validate_xlsx(leads_dest)
                    results["客资中心"] = {"ok": ok, "path": leads_dest, "note": note}
                    if ok:
                        _archive_xlsx(leads_dest, date)
                else:
                    results["客资中心"] = {"ok": False, "path": "", "note": "下载失败或超时"}

    # ---- 计划级投放明细 ----
    log("")
    log("=" * 60)
    log(f"计划级投放明细  日期 {date}")
    log("=" * 60)
    lp = _enter_localads(context, page)
    if lp is None:
        results["计划级投放明细"] = {"ok": False, "path": "", "note": "进入巨量本地推失败"}
    else:
        std_page = _plan_open_std_from_home(context, lp)
        if std_page is None:
            results["计划级投放明细"] = {"ok": False, "path": "", "note": "打开标准投放失败"}
        else:
            if not _plan_set_date(std_page, day, date):
                results["计划级投放明细"] = {"ok": False, "path": "", "note": "日期设置失败"}
            else:
                plan_dest = os.path.join(DATA_DIR, f"计划级投放明细_{date}.xlsx")
                if _plan_download(context, std_page, plan_dest):
                    ok, note = _validate_xlsx(plan_dest)
                    results["计划级投放明细"] = {"ok": ok, "path": plan_dest, "note": note}
                    if ok:
                        _archive_xlsx(plan_dest, date)
                else:
                    results["计划级投放明细"] = {"ok": False, "path": "", "note": "下载失败"}

    # ---- 视频分析 ----
    log("")
    log("=" * 60)
    log(f"视频分析  日期 {date}")
    log("=" * 60)
    # 从当前 std_page（仍在巨量本地推）出发
    video_page = _video_open(context, std_page if "std_page" in dir() else lp)
    if video_page is None:
        results["视频分析"] = {"ok": False, "path": "", "note": "打开视频分析失败"}
    else:
        if not _video_set_date(video_page, day):
            results["视频分析"] = {"ok": False, "path": "", "note": "日期设置失败"}
        else:
            try:
                all_v = video_page.evaluate("() => Array.from(document.querySelectorAll('.mc-analysis-input')).map(i => i.value)")
                log(f"视频分析日期设置后的 input values: {all_v}")
            except Exception:
                pass
            video_dest = os.path.join(DATA_DIR, f"视频分析_{date}.xlsx")
            if _video_download(context, video_page, video_dest):
                ok, note = _validate_xlsx(video_dest)
                results["视频分析"] = {"ok": ok, "path": video_dest, "note": note}
                if ok:
                    _archive_xlsx(video_dest, date)
            else:
                results["视频分析"] = {"ok": False, "path": "", "note": "下载失败"}

    log("")
    log("=" * 60)
    log("采集结果")
    log("=" * 60)
    for name in ("客资中心", "计划级投放明细", "视频分析"):
        r = results.get(name, {})
        ok = r.get("ok", False)
        log(f"  {name}：{'成功' if ok else '失败或跳过'}  {r.get('note','')}")
    return results


# ===========================================================================
# 录制模式（保留，90 分钟上限）
# ===========================================================================
def record_interactively(context: BrowserContext, page: Page, date: str) -> None:
    log("")
    log(f"========== 自动录制模式（目标日期：{date}） ==========")
    log("你直接在浏览器里操作，不需要等提示。我会在页面一有变化时自动抓图并保存结构。")
    log("全部操作完成后，把鼠标点回这个黑色命令行窗口，按任意键结束录制。")
    dump_all_pages(context, "R000_start")
    stamps: dict = {}
    for p in context.pages:
        stamps[p] = _page_stamp(p)
    seq = 0
    last_full = time.time()
    last_shot = time.time()
    start = time.time()
    while True:
        if msvcrt is not None and msvcrt.kbhit():
            msvcrt.getch()
            break
        if time.time() - start > 90 * 60:
            log("录制已运行 90 分钟，自动结束。")
            break
        changed = False
        for p in list(context.pages):
            stamp = _page_stamp(p)
            old = stamps.get(p)
            if old is None or old != stamp:
                changed = True
            stamps[p] = stamp
        now = time.time()
        if changed and (now - last_full >= 3.0):
            seq += 1
            log(f"检测到页面变化，第 {seq} 次抓取。")
            dump_all_pages(context, f"R{seq:03d}")
            last_full = now
            last_shot = now
        elif now - last_shot >= 5.0:
            screenshot_pages(context, f"R{seq:03d}_live")
            last_shot = now
        time.sleep(1.2)
    dump_all_pages(context, "R999_end")
    log("录制结束。请把 runtime/collect_dom 与 runtime/collect_shots 里 R 开头的快照发回。")


# ===========================================================================
# main
# ===========================================================================
def main() -> None:
    print("[Kirin] OEM 投流日报 v1.0")
    ap = argparse.ArgumentParser(description="抖音来客三源数据采集（2026-08-24 重写版）")
    ap.add_argument("--browser", choices=["edge", "chrome"], default="edge",
                    help="使用本机哪个浏览器打开（默认 edge）")
    ap.add_argument("--date", default=None, help="报告主体日期 YYYY-MM-DD（前一日数据）")
    ap.add_argument("--collect", action="store_true", help="登录后继续执行三源采集")
    ap.add_argument("--record", action="store_true",
                    help="自动录制：页面有变化就抓图，你操作完按任意键结束")
    args = ap.parse_args()
    ensure_dirs()
    date = args.date or ((datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d"))
    log(f"使用浏览器：{args.browser}；目标日期：{date}")
    channel = "msedge" if args.browser == "edge" else "chrome"
    pw = sync_playwright().start()
    try:
        context = pw.chromium.launch_persistent_context(
            user_data_dir=profile_dir(args.browser),
            channel=channel,
            headless=False,
            viewport=None,
            accept_downloads=True,
        )
    except Exception as e:
        pw.stop()
        log(f"启动浏览器失败：{e}")
        log(f"请确认本机已安装 {args.browser}（默认路径）。")
        raise SystemExit(1)
    page = context.pages[0] if context.pages else context.new_page()
    try:
        if not wait_for_login(page):
            raise SystemExit("登录未完成，退出。")
        if args.collect:
            results = collect_data(context, page, date)
            try:
                with open(os.path.join(RUNTIME_DIR, "collect_result.json"), "w",
                          encoding="utf-8") as f:
                    json.dump(results, f, ensure_ascii=False, indent=2)
            except Exception:
                pass
        elif args.record:
            record_interactively(context, page, date)
        else:
            log("")
            log("首次运行完成：登录态已保存，页面结构已抓取。")
            log("下一步：查看 runtime/collect_shots 与 runtime/collect_dom 后补全采集步骤，")
            log("再用 --collect --date YYYY-MM-DD 运行完整采集。")
    finally:
        try:
            context.close()
        except Exception:
            pass
        try:
            pw.stop()
        except Exception:
            pass


if __name__ == "__main__":
    main()