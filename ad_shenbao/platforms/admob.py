"""AdMob：纯 Python Playwright 实现，创建未上架应用并从精确匹配行 DOM 读取 ADMOB_APP_ID。"""
from __future__ import annotations

import re
from typing import Callable

from playwright.async_api import Page

from ad_shenbao.excel_io import AppRow

READY = True
URL = "https://admob.google.com/v2/apps/list"
ROOT = "#app-mgmt-child-container"
SETUP = f"{ROOT} app-creation-form start-setup"
DETAILS = f"{ROOT} app-creation-form details-step"
TABLE = f"{ROOT} app-mgmt admob-table"
BUTTON = 'material-button:not([disabled]):not([aria-disabled="true"])'
CONFIRM = f"material-yes-no-buttons > {BUTTON}.btn-yes"
ROW = f'{TABLE} :has(> ess-cell[essfield="app_mgmt_external_id"])'
APP_ID_TEXT = 'ess-cell[essfield="app_mgmt_external_id"] copy-chip-cell truncated-text div.container'
APP_ID_RE = re.compile(r"ca-app-pub-\d+~\d+")


async def run_admob_row(
    page: Page,
    row: AppRow,
    *,
    log: Callable[[str], None] = lambda _: None,
) -> str:
    log(f"1/7 打开 AdMob 应用列表：{URL}")
    await page.goto(URL, wait_until="domcontentloaded", timeout=30000)

    log("2/7 点击工具栏「添加应用」按钮")
    await page.locator(f"{TABLE} div.toolbar {BUTTON}").first.click()

    # 排除包含 radio_button_checked/unchecked 文本的图标，仅按渠道名匹配唯一单选框
    log(f"3/7 选择平台：{row.channel}")
    label = (
        "translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
        f"'abcdefghijklmnopqrstuvwxyz')='{row.channel}'"
    )
    option = page.locator(SETUP).locator(
        "xpath=.//form-card[1]//material-radio[not(@disabled) and not(@aria-disabled='true') and "
        f"(@aria-label[{label}] or .//text()[not(ancestor::material-icon) and {label}] "
        f"or .//*[not(ancestor-or-self::material-icon) and {label}])]"
    )
    await option.click()
    await option.locator(
        'xpath=self::*[@aria-checked="true"] | .//div['
        'contains(concat(" ",normalize-space(@class)," "), " icon-container ") and '
        'contains(concat(" ",normalize-space(@class)," "), " checked ")]'
    ).first.wait_for(state="visible", timeout=5000)

    log("4/7 选择未上架状态并点击「继续」")
    await page.locator(f"{SETUP} form-card.is-published material-radio:nth-of-type(2)").click()
    await page.locator(f"{SETUP} {CONFIRM}").click()

    # 照录制保留：App name 填本行包名（不依赖 form-card 序号）
    log(f"5/7 填写应用名（包名）并提交：{row.package}")
    await page.locator(f"{DETAILS} material-input input").first.fill(row.package)
    await page.locator(f"{DETAILS} {CONFIRM}").click()

    log("6/7 确认创建成功页「完成」按钮")
    await page.locator(f"{ROOT} app-creation-form success-page {BUTTON}").click()

    # 返回应用列表并按包名搜索
    log(f"7/7 返回列表搜索并读取 ADMOB_APP_ID：{row.package}")
    await page.goto(URL, wait_until="domcontentloaded", timeout=30000)
    await page.locator(f"{TABLE} admob-search-bar material-input input").fill(row.package)

    # 等待过滤结果中同时匹配本行包名和渠道的精确行出现，避免读到搜索刷新前的旧首行
    matched_row = (
        page.locator(ROW)
        .filter(has=page.get_by_text(row.package, exact=True))
        .filter(has=page.get_by_text(re.compile(rf"^\s*{row.channel}\s*$", re.IGNORECASE)))
        .first
    )
    id_cell = matched_row.locator(APP_ID_TEXT)
    await id_cell.wait_for(state="visible", timeout=15000)
    app_id = re.sub(r"\s+", "", (await id_cell.text_content()) or "")

    if not APP_ID_RE.fullmatch(app_id):
        raise RuntimeError(f"AdMob 未读取到合法 ADMOB_APP_ID（读取内容：{app_id!r}）")
    log(f"7/7 读取到 ADMOB_APP_ID：{app_id}")
    return app_id
