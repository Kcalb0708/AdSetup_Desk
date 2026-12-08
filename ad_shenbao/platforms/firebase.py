"""Firebase：纯 Python Playwright 实现，按渠道注册 Android/iOS 应用并监听接口解码保存配置文件。"""
from __future__ import annotations

import asyncio
import base64
import json
import re
from pathlib import Path
from typing import Callable

from playwright.async_api import Page, Response, TimeoutError as PlaywrightTimeoutError, expect

from ad_shenbao.excel_io import AppRow

URL = "https://console.firebase.google.com/"

FIRST_PROJECT_LINK = 'landing-entity-table-row a.entity-table-row-title-wrapper:visible'
ADD_APP_BTN = '[data-test-id="add-app-button"]'
PLATFORM_BAR = '[data-test-id="p9e-add-apps"]'
DOWNLOAD_BTN = '[data-test-id="download-artifact"]'

PKG_INPUT_NAME = re.compile(r"软件包名称|package\s*name|软件包\s*ID|bundle\s*id", re.IGNORECASE)
REGISTER_BTN_NAME = re.compile(r"注册应用|register\s*app", re.IGNORECASE)


async def _open_project_overview(page: Page, project: str | None, log: Callable[[str], None]) -> str:
    """首步无条件跳转到目标起始网址，确保每次都从干净页面开始。"""
    if project:
        raw = project.strip()
        target = raw if raw.startswith(("http://", "https://")) else f"https://console.firebase.google.com/project/{raw}/overview"
        log(f"1/7 打开指定 Firebase 项目：{target}")
        await page.goto(target, wait_until="domcontentloaded", timeout=30000)
        return target

    log(f"1/7 打开 Firebase 控制台首页：{URL}")
    await page.goto(URL, wait_until="domcontentloaded", timeout=30000)

    log("1/7 在 Firebase 首页点击第一个项目")
    try:
        await page.locator(FIRST_PROJECT_LINK).first.click(timeout=20000)
    except PlaywrightTimeoutError as exc:
        current_url = page.url.split("?")[0].split("#")[0]
        raise RuntimeError(
            f"Firebase 未能打开首页的首个可见项目（当前页面：{current_url}）。"
            "请确认当前 Chrome 工作环境已登录并有项目访问权限，或填写 Firebase 项目 ID / 概览链接。"
        ) from exc
    await page.wait_for_url(re.compile(r".*/project/[^/]+/overview.*"), timeout=20000)
    overview = page.url.split("?")[0].split("#")[0]
    log(f"1/7 已进入项目概览页：{overview}")
    return overview


async def run_firebase_row(
    page: Page,
    row: AppRow,
    *,
    project: str | None = None,
    log: Callable[[str], None] = lambda _: None,
) -> tuple[str, bytes]:
    overview_url = await _open_project_overview(page, project, log)

    # 已有应用的项目需要先点击「添加应用」展开平台栏；空项目平台栏直接可见
    log("2/7 等待「添加应用」或平台选择栏")
    add_btn = page.locator(ADD_APP_BTN)
    platform_bar = page.locator(PLATFORM_BAR)
    await add_btn.or_(platform_bar).first.wait_for(state="visible", timeout=20000)
    if await add_btn.is_visible() and not await platform_bar.is_visible():
        log("2/7 点击「添加应用」展开平台栏")
        await add_btn.click()
        await platform_bar.wait_for(state="visible", timeout=10000)

    # 按渠道选择 Android 或 iOS（优先语义按钮名 / data-test-id，无标注时回退录制按钮位）
    log(f"3/7 选择平台：{row.channel}")
    pattern = re.compile(r"android", re.IGNORECASE) if row.channel == "android" else re.compile(r"ios|apple", re.IGNORECASE)
    semantic_btn = platform_bar.get_by_role("button", name=pattern).or_(
        platform_bar.locator(
            'button[data-test-id*="android" i]'
            if row.channel == "android"
            else 'button[data-test-id*="ios" i], button[data-test-id*="apple" i]'
        )
    )
    if await semantic_btn.count() > 0:
        await semantic_btn.first.click()
    else:
        fallback_idx = 3 if row.channel == "android" else 2
        await platform_bar.locator(f"button:nth-of-type({fallback_idx})").click()

    # 第 1 步：填写包名 / Bundle ID，并限定在 form 内点击「注册应用」提交按钮（避免误点步进器标题）
    log(f"4/7 填写包名：{row.package}")
    pkg_input = page.get_by_role("textbox", name=PKG_INPUT_NAME).first
    await pkg_input.wait_for(state="visible", timeout=15000)
    await pkg_input.fill(row.package)
    await pkg_input.press("Tab")

    # 在点击「注册应用」前挂载被动响应监听，覆盖进入第 2 步自动拉取或点击下载触发两种时机
    expected_rpc = "GetAndroidAppConfig" if row.channel == "android" else "GetIosAppConfig"
    config_future: asyncio.Future[Response] = asyncio.get_running_loop().create_future()

    def on_response(resp: Response) -> None:
        if not config_future.done() and resp.status == 200 and expected_rpc in resp.url:
            config_future.set_result(resp)

    page.on("response", on_response)
    try:
        register_btn = page.locator("form").get_by_role("button", name=REGISTER_BTN_NAME).first
        await expect(register_btn).to_be_enabled(timeout=10000)
        log("4/7 点击表单「注册应用」按钮")
        await register_btn.click()

        # 第 2 步：等待下载按钮出现，再从监听到的 GetAndroidAppConfig / GetIosAppConfig 响应解码文件
        log("5/7 等待配置文件下载按钮可见")
        download_btn = page.locator(DOWNLOAD_BTN)
        try:
            await download_btn.wait_for(state="visible", timeout=20000)
        except PlaywrightTimeoutError as exc:
            err_texts = [
                t.strip()
                for t in await page.locator("form mat-error, [role='alert'], .mat-mdc-snack-bar-label").all_inner_texts()
                if t.strip()
            ]
            hint = f"（页面表单提示：{' | '.join(err_texts)}）" if err_texts else ""
            raise RuntimeError(f"点击「注册应用」后未进入下载步骤{hint}") from exc

        if config_future.done():
            log(f"6/7 已监听拦截到 {expected_rpc} 响应，直接解码配置文件")
            resp = config_future.result()
        else:
            log(f"6/7 点击下载按钮并监听拦截 {expected_rpc} 响应")
            await download_btn.click()
            resp = await asyncio.wait_for(config_future, timeout=20.0)
    finally:
        page.remove_listener("response", on_response)

    raw_text = (await resp.text()).lstrip()
    if raw_text.startswith(")]}'"):
        raw_text = raw_text.split("\n", 1)[1] if "\n" in raw_text else raw_text[4:]
    payload = json.loads(raw_text)
    if isinstance(payload, list) and len(payload) >= 2:
        filename, b64_content = str(payload[0]).strip(), str(payload[1]).strip()
    elif isinstance(payload, dict):
        filename = str(payload.get("configFilename") or "").strip()
        b64_content = str(payload.get("configFileContents") or "").strip()
    else:
        raise RuntimeError(f"Firebase {expected_rpc} 响应格式无法解析：{type(payload).__name__}")
    if not b64_content:
        raise RuntimeError(f"Firebase {expected_rpc} 未返回 Base64 文件内容")
    file_bytes = base64.b64decode(b64_content)

    filename = Path(filename).name if filename else (
        "google-services.json" if row.channel == "android" else "GoogleService-Info.plist"
    )
    log(f"6/7 已从 {expected_rpc} 解码配置文件（{filename}，{len(file_bytes)} 字节），准备直接嵌入表格")

    # 应用已在第 1 步创建、配置已在第 2 步解码拿到，后续 SDK 文档步骤无提交动作，直接回到概览页准备下一行
    log(f"7/7 返回项目概览页：{overview_url}")
    await page.goto(overview_url, wait_until="domcontentloaded", timeout=30000)
    await add_btn.wait_for(state="visible", timeout=20000)
    log("7/7 已返回项目概览页")
    return filename, file_bytes
