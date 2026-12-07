"""AppsFlyer：纯 Python Playwright 实现，打开应用设置页选择应用并复制读取 AF识别码（Dev Key）。"""
from __future__ import annotations

import asyncio
import ctypes
import re
import sys
import time
from ctypes import wintypes
from typing import Callable

from playwright.async_api import Locator, Page

from ad_shenbao.excel_io import AppRow

READY = True
URL = "https://hq1.appsflyer.com/apps/settings"

SELECT_BUTTON = '[data-qa-id="select-button"]'
SELECT_OPTION = '[data-qa-id="select-option-value"]'
COPY_ICON = 'main [data-qa-id="svg-icon"]'
DEV_KEY_LABEL = re.compile(r"dev\s*key|开发密钥", re.IGNORECASE)

_CF_UNICODETEXT = 13


def _clear_clipboard() -> None:
    if sys.platform != "win32":
        return
    user32 = ctypes.windll.user32
    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.OpenClipboard.restype = wintypes.BOOL
    user32.EmptyClipboard.argtypes = []
    user32.EmptyClipboard.restype = wintypes.BOOL
    user32.CloseClipboard.argtypes = []
    user32.CloseClipboard.restype = wintypes.BOOL

    for _ in range(10):
        if user32.OpenClipboard(None):
            try:
                user32.EmptyClipboard()
                return
            finally:
                user32.CloseClipboard()
        time.sleep(0.05)


def _read_clipboard() -> str:
    if sys.platform != "win32":
        return ""
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.OpenClipboard.restype = wintypes.BOOL
    user32.GetClipboardData.argtypes = [wintypes.UINT]
    user32.GetClipboardData.restype = ctypes.c_void_p
    user32.CloseClipboard.argtypes = []
    user32.CloseClipboard.restype = wintypes.BOOL
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.restype = wintypes.BOOL

    for _ in range(10):
        if user32.OpenClipboard(None):
            try:
                handle = user32.GetClipboardData(_CF_UNICODETEXT)
                if not handle:
                    return ""
                ptr = kernel32.GlobalLock(handle)
                if not ptr:
                    return ""
                try:
                    return ctypes.wstring_at(ptr)
                finally:
                    kernel32.GlobalUnlock(handle)
            finally:
                user32.CloseClipboard()
        time.sleep(0.05)
    return ""


async def _find_dev_key_copy_icon(page: Page) -> Locator:
    """优先定位「Dev key / 开发密钥」区域内的复制图标，未匹配到标签时回退录制位 main [data-qa-id='svg-icon']。"""
    label = page.locator("main").get_by_text(DEV_KEY_LABEL).first
    if await label.count() > 0:
        for ancestor in ("xpath=..", "xpath=../..", "xpath=../../.."):
            icon = label.locator(ancestor).locator('[data-qa-id="svg-icon"]').first
            if await icon.count() > 0 and await icon.is_visible():
                return icon
    return page.locator(COPY_ICON).first


async def run_appsflyer_row(
    page: Page,
    row: AppRow,
    *,
    log: Callable[[str], None] = lambda _: None,
    clear_clipboard: Callable[[], None] = _clear_clipboard,
    read_clipboard: Callable[[], str] = _read_clipboard,
) -> str:
    # 首步无条件跳转到 AppsFlyer 应用设置页
    log(f"1/5 打开 AppsFlyer 应用设置页：{URL}")
    await page.goto(URL, wait_until="domcontentloaded", timeout=30000)

    log("2/5 点击应用选择下拉框")
    select_btn = page.locator(SELECT_BUTTON).first
    await select_btn.wait_for(state="visible", timeout=20000)
    await select_btn.click()

    options = page.locator(SELECT_OPTION)
    await options.first.wait_for(state="visible", timeout=15000)
    matched = options.filter(has_text=row.package)
    if await matched.count() > 0:
        log(f"3/5 下拉列表中选中匹配包名的应用：{row.package}")
        await matched.first.click()
    else:
        first_text = re.sub(r"\s+", " ", (await options.first.inner_text()) or "").strip()
        log(f"3/5 下拉列表未见 {row.package}，选中首个应用读取账号 Dev Key：{first_text}")
        await options.first.click()

    await page.wait_for_timeout(500)
    await page.locator(COPY_ICON).first.wait_for(state="visible", timeout=15000)
    copy_icon = await _find_dev_key_copy_icon(page)
    await copy_icon.wait_for(state="visible", timeout=15000)

    log("4/5 点击 Dev Key 复制图标")
    try:
        await page.context.grant_permissions(["clipboard-read", "clipboard-write"], origin="https://hq1.appsflyer.com")
    except Exception:
        pass
    clear_clipboard()
    await copy_icon.click()

    log("5/5 读取剪贴板中的 AF识别码（Dev Key）")
    deadline = time.monotonic() + 5.0
    dev_key = ""
    while time.monotonic() < deadline:
        dev_key = read_clipboard().strip()
        if not dev_key:
            try:
                dev_key = (await page.evaluate("() => navigator.clipboard.readText()")).strip()
            except Exception:
                dev_key = ""
        if dev_key:
            break
        await asyncio.sleep(0.1)

    if not dev_key:
        raise RuntimeError("点击 AppsFlyer 复制图标后 5 秒内未读取到 AF识别码（Dev Key）")
    log(f"5/5 读取到 AF识别码：{dev_key}")
    return dev_key
