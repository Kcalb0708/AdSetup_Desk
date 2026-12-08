"""AppLovin MAX：按所选广告格式创建广告单元，并读取对应的 ID。"""
from __future__ import annotations

import asyncio
import re
import time
from typing import Callable, Sequence
from urllib.parse import urlsplit

from playwright.async_api import Frame, Locator, Page, expect

from ad_shenbao.excel_io import AppRow, MAX_AD_TYPE_COLUMNS, MAX_KEY_COLUMNS

URL = "https://max.applovin.com/o/mediation/ad_units"
DEFAULT_AD_TYPES: tuple[str, ...] = ("REWARD", "INTER")

_AD_FORMAT_SELECTORS: dict[str, str] = {
    "REWARD": 'label[for^="REWARD"][for$="_adFormat"]',
    "INTER": 'label[for^="INTER"][for$="_adFormat"]',
    "BANNER": 'label[for="BANNER_adFormat"]',
}
_AD_TYPE_TOKENS: dict[str, set[str]] = {
    "REWARD": {"REWARD", "REWARDED"},
    "INTER": {"INTER", "INTERSTITIAL"},
    "BANNER": {"BANNER"},
}
_AD_TYPE_ALIASES: dict[str, str] = {
    "reward": "REWARD",
    "rewarded": "REWARD",
    "inter": "INTER",
    "interstitial": "INTER",
    "banner": "BANNER",
}


def normalize_ad_types(raw: Sequence[str] | str) -> tuple[str, ...]:
    items = raw.split(",") if isinstance(raw, str) else raw
    result: list[str] = []
    for item in items:
        key = _AD_TYPE_ALIASES.get(str(item).strip().lower())
        if not key:
            raise ValueError(f"不支持的 MAX 广告位类型：{item!r}（支持：REWARD / INTER / BANNER）")
        if key not in result:
            result.append(key)
    if not result:
        raise ValueError("启用 AppLovin MAX 时请至少勾选一个广告位类型（REWARD / INTER / BANNER）")
    return tuple(result)
FRAME = "iframe#__max___max_mediation___max___max_mediation_manage_ad_units"
SEARCH = 'input[name="advancedSearch"]'
CREATE = 'div[title="Create Ad Unit"]'
APP = "#mediationAppSearch"
_LIST_PATH = re.compile(r"/mediation/ad_units(?:/\d+)?/?")
_OUTER_LIST_PATH = re.compile(r"/o" + _LIST_PATH.pattern)
MANUAL_DIALOG = 'div:has(#custom_package_name:not(:placeholder-shown)):has(div[title="Create"])'
OPTION_SELECTOR = (
    ':is([role="option"], [id*="-option-"], div[class$="-option"])'
    ':not(:is([role="option"], [id*="-option-"], div[class$="-option"]) *)'
)


def _clean(value: str | None) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


async def _matches_bundle(el: Locator, bundle: str) -> bool:
    text = (await el.inner_text()) or (await el.text_content()) or ""
    tokens = text.splitlines()
    for attr in ("title", "alt"):
        tokens.append(await el.get_attribute(attr) or "")
    for child in await el.locator("[title], [alt]").all():
        for attr in ("title", "alt"):
            tokens.append(await child.get_attribute(attr) or "")
    return any(_clean(v) == bundle or _clean(v).endswith(f"({bundle})") for v in tokens)


async def confirm_list(page: Page) -> None:
    await page.wait_for_url(
        lambda url: bool(_OUTER_LIST_PATH.fullmatch(urlsplit(url).path)), wait_until="domcontentloaded"
    )
    frame = page.frame_locator(FRAME)
    await frame.locator(SEARCH).wait_for(state="visible")
    await frame.locator(CREATE).wait_for(state="visible")
    await expect(frame.locator("#ad_unit_name")).to_have_count(0)

    iframe_el = await page.locator(FRAME).element_handle()
    content_frame = await iframe_el.content_frame() if iframe_el else None
    if content_frame is None:
        raise RuntimeError("MAX 未找到广告单元列表 iframe")
    await content_frame.wait_for_url(
        lambda url: bool(_LIST_PATH.fullmatch(urlsplit(url).path)), wait_until="domcontentloaded"
    )


async def _confirm_saved_list(page: Page) -> None:
    navigated = asyncio.Event()

    def on_navigation(frame: Frame) -> None:
        if frame == page.main_frame or urlsplit(frame.url).path.startswith("/mediation/ad_units"):
            navigated.set()

    page.on("framenavigated", on_navigation)
    try:
        async with asyncio.timeout(20):
            while True:
                navigated.clear()
                await confirm_list(page)
                try:
                    await asyncio.wait_for(navigated.wait(), timeout=1.0)
                except TimeoutError:
                    return
    finally:
        page.remove_listener("framenavigated", on_navigation)


async def create_unit(
    page: Page,
    row: AppRow,
    ad_type: str,
    log: Callable[[str], None] = lambda _: None,
) -> None:
    frame = page.frame_locator(FRAME)
    log(f"[{ad_type}] 确认位于 MAX 广告单元列表")
    await confirm_list(page)
    log(f"[{ad_type}] 点击 Create Ad Unit")
    await frame.locator(CREATE).click()
    name_input = frame.locator("#ad_unit_name")
    await name_input.wait_for(state="visible")

    log(f"[{ad_type}] 选择平台：{row.channel}")
    await frame.locator(f'label[for="{row.channel}_platform"]').click()
    await expect(frame.locator(f'[id="{row.channel}_platform"]')).to_be_checked()

    log(f"[{ad_type}] 搜索 App 包名：{row.package}")
    await frame.locator(f'{APP} :is([class$="-placeholder"], [class$="-singleValue"])').click()
    await frame.locator(f'{APP} input[id^="react-select-"][id$="-input"]').fill(row.package)
    await page.wait_for_timeout(1000)

    # 在 React Select 下拉菜单中唯一匹配已有 App 或识别手动新增入口
    menu = frame.locator(f'{APP} [class$="-menu"]')
    option_loc = menu.locator(OPTION_SELECTOR)
    mode = "error"
    deadline = time.monotonic() + 12.0
    while time.monotonic() < deadline:
        if await menu.is_visible():
            matched: list[Locator] = []
            for opt in await option_loc.all():
                if await opt.is_visible() and await _matches_bundle(opt, row.package):
                    matched.append(opt)
            if len(matched) > 1:
                mode = "ambiguous"
                break
            if len(matched) == 1:
                await matched[0].click()
                mode = "selected"
                break
            if re.search(r"here\s+to add the app manually", _clean(await menu.text_content()), re.IGNORECASE):
                mode = "manual"
                break
        await asyncio.sleep(0.2)

    log(f"[{ad_type}] App 匹配结果：{mode}")
    if mode == "manual":
        log(f"[{ad_type}] 手动新增 App：{row.package}")
        await frame.locator(f'{APP} [class$="-menu"] div > span + span').click()
        package_input = frame.locator("#custom_package_name")
        await package_input.fill(row.package)
        await page.wait_for_timeout(350)
        await frame.locator(MANUAL_DIALOG).last.locator('div[title="Create"] + div').click()
        await package_input.wait_for(state="hidden")
    elif mode != "selected":
        raise RuntimeError(f"无法唯一选择 MAX App：{mode}")

    log(f"[{ad_type}] 选择广告格式并确认 App 回显")
    format_label = frame.locator(_AD_FORMAT_SELECTORS[ad_type])
    target_id = await format_label.get_attribute("for")
    await format_label.click()
    selected_format = frame.locator(f'input[id="{target_id}"]:checked')
    if ad_type == "REWARD":
        # 选中 Rewarded 后，MAX 会将格式单选框替换为已展开的奖励设置。
        selected_format = selected_format.or_(
            frame.locator('label[for="reward"] input#reward[name="bid_floor_REWARD"]')
        )
    await expect(selected_format).to_have_count(1)

    # 等待 React Select 异步回显已选包名
    selected_app = frame.locator(f'{APP} [class$="-singleValue"]')
    custom_pkg = frame.locator("#custom_package_name")
    deadline = time.monotonic() + 3.5
    while time.monotonic() < deadline:
        if (
            await selected_app.is_visible()
            and not await custom_pkg.is_visible()
            and await _matches_bundle(selected_app, row.package)
        ):
            break
        await asyncio.sleep(0.15)
    else:
        raise RuntimeError(f"MAX 表单未同步显示已选 App：{row.package}")

    log(f"[{ad_type}] 填写广告单元名称并保存：{row.app_name}")
    await name_input.fill(row.app_name)
    await page.wait_for_timeout(800)
    await expect(name_input).to_have_value(row.app_name)

    await frame.locator('span:has(> div > div[title="Save"])').click()
    log(f"[{ad_type}] 等待返回 MAX 广告单元列表并稳定")
    await _confirm_saved_list(page)
    log(f"[{ad_type}] 保存成功并已返回列表")


KEYS_URL = "https://max.applovin.com/o/account?r=3#keys"
_KEY_SELECTORS: tuple[tuple[str, str], ...] = tuple(zip(MAX_KEY_COLUMNS, ("#sdk_key", "#safedk_key"), strict=True))
_KEY_LABEL_FALLBACKS: dict[str, tuple[str, ...]] = {
    MAX_KEY_COLUMNS[0]: ("SDK Key",),
    MAX_KEY_COLUMNS[1]: ("Ad Review Key", "SafeDK Key"),
}
_KEYS_TAB_SELECTOR = (
    'a[href$="#keys"], a[href*="/account/keys"], a[href*="/keys"], '
    '[role="tab"]:has-text("Keys"), nav a:text-is("Keys"), nav button:text-is("Keys"), '
    'a:text-is("Keys"), button:text-is("Keys")'
)


async def _read_locator_value(loc: Locator) -> str:
    tag = (await loc.evaluate("el => el.tagName.toLowerCase()")).strip()
    if tag in {"input", "textarea"}:
        return (await loc.input_value()).strip()
    return _clean(await loc.text_content())


async def _extract_keys_from_frame(frame: Frame) -> tuple[dict[str, str], bool]:
    """尝试从单个 frame 读取 SDK Key 与 Ad Review Key，返回 (已读键值对, 是否发现了密钥输入框)。"""
    found: dict[str, str] = {}
    saw_field = False

    for column, selector in _KEY_SELECTORS:
        loc = frame.locator(selector).first
        try:
            if await loc.count() == 0:
                continue
            saw_field = True
            value = await _read_locator_value(loc)
            if value:
                found[column] = value
        except Exception:
            continue

    if len(found) == len(MAX_KEY_COLUMNS):
        return found, saw_field

    # 兜底：若页面改为无固定 ID 的新版 DOM，按 "SDK Key" / "Ad Review Key" 标签邻近控件读取
    for column in MAX_KEY_COLUMNS:
        if column in found:
            continue
        for label_text in _KEY_LABEL_FALLBACKS[column]:
            try:
                value = await frame.evaluate(
                    """(targetLabel) => {
                        const norm = s => (s || '').replace(/\\s+/g, ' ').trim().toLowerCase();
                        const want = norm(targetLabel);
                        const readEl = (node) => {
                            if (!node) return '';
                            if ('value' in node && typeof node.value === 'string' && node.value.trim()) return node.value.trim();
                            const inp = node.querySelector && node.querySelector('input, textarea');
                            if (inp && inp.value && inp.value.trim()) return inp.value.trim();
                            const code = node.querySelector && node.querySelector('code, pre');
                            if (code && code.textContent && code.textContent.trim()) return code.textContent.trim();
                            return '';
                        };
                        const nodes = document.querySelectorAll('label, th, dt, span, div, h3, h4, p');
                        for (const el of nodes) {
                            if (el.children.length > 2) continue;
                            if (norm(el.textContent) !== want) continue;
                            if (el.tagName === 'LABEL' && el.htmlFor) {
                                const v = readEl(document.getElementById(el.htmlFor));
                                if (v) return v;
                            }
                            const sib = readEl(el.nextElementSibling);
                            if (sib) return sib;
                            let box = el;
                            for (let depth = 0; depth < 3 && box; depth++, box = box.parentElement) {
                                if (/^(TABLE|TBODY|DL|FORM|MAIN|BODY)$/i.test(box.tagName)) break;
                                const boxText = norm(box.textContent);
                                if (boxText.includes('sdk key') && (boxText.includes('ad review key') || boxText.includes('safedk key'))) break;
                                const v = readEl(box);
                                if (v) return v;
                            }
                        }
                        return '';
                    }""",
                    label_text,
                )
                if isinstance(value, str) and value.strip():
                    saw_field = True
                    found[column] = value.strip()
                    break
            except Exception:
                continue

    return found, saw_field


async def _try_open_keys_tab(page: Page) -> bool:
    for frame in page.frames:
        try:
            tab = frame.locator(_KEYS_TAB_SELECTOR).first
            if await tab.count() > 0 and await tab.is_visible():
                await tab.click(timeout=3000)
                return True
        except Exception:
            continue
    return False


async def read_account_keys(page: Page, *, timeout: float = 30.0) -> dict[str, str]:
    await page.goto(KEYS_URL, wait_until="domcontentloaded", timeout=30000)
    deadline = time.monotonic() + timeout
    clicked_tab = False
    tab_retry_at = time.monotonic() + 3.0
    last_found: dict[str, str] = {}
    saw_any_field = False

    while time.monotonic() < deadline:
        cur_path = urlsplit(page.url).path.lower()
        if any(token in cur_path for token in ("/login", "/signin", "/sign-in")):
            raise RuntimeError("MAX 会话未登录或已跳转到登录页，请先在登录窗口完成登录")

        merged: dict[str, str] = {}
        for frame in list(page.frames):
            try:
                part, saw = await _extract_keys_from_frame(frame)
            except Exception:
                continue
            if saw:
                saw_any_field = True
            merged.update(part)

        if merged:
            last_found = merged
        if all(merged.get(col) for col in MAX_KEY_COLUMNS):
            return {col: merged[col] for col in MAX_KEY_COLUMNS}

        if not clicked_tab and time.monotonic() >= tab_retry_at:
            clicked_tab = await _try_open_keys_tab(page)

        await asyncio.sleep(0.25)

    if saw_any_field:
        missing = [col for col in MAX_KEY_COLUMNS if not last_found.get(col)]
        raise RuntimeError(f"MAX 账号未提供 {' / '.join(missing)}，请检查账号 Keys 页面")

    frame_summary: list[str] = []
    for frame in list(page.frames):
        try:
            el = await frame.frame_element()
            fid = await el.get_attribute("id") or ""
        except Exception:
            fid = ""
        path = urlsplit(frame.url).path or frame.url
        frame_summary.append(f"{fid or '(no-id)'}:{path}")
    cur = f"{urlsplit(page.url).netloc}{urlsplit(page.url).path}"
    raise RuntimeError(
        f"等待 MAX 账号 Keys 页面超时（当前页={cur}，已加载 frame={', '.join(frame_summary[:6]) or '无'}）"
    )


async def run_max_row(
    page: Page,
    row: AppRow,
    *,
    ad_types: Sequence[str] = DEFAULT_AD_TYPES,
    account_keys: dict[str, str] | None = None,
    log: Callable[[str], None] = lambda _: None,
) -> dict[str, str]:
    selected_types = normalize_ad_types(ad_types)
    if account_keys is None:
        account_keys = {}
    if not account_keys:
        log("打开 MAX 账号 Keys 页面并读取 SDK Key 和 Ad Review Key")
        account_keys.update(await read_account_keys(page))

    # 首步无条件跳转到列表页，避免停留在旧表单/筛选状态导致误判
    log(f"打开 MAX 广告单元列表：{URL}")
    await page.goto(URL, wait_until="domcontentloaded", timeout=30000)

    for ad_type in selected_types:
        await create_unit(page, row, ad_type, log=log)

    log(f"列表搜索包名并提取所选广告位 ID（{'+'.join(selected_types)}）：{row.package}")
    frame = page.frame_locator(FRAME)
    search_input = frame.locator(SEARCH)
    await search_input.fill(row.package)
    await page.wait_for_timeout(1400)

    # 在广告单元列表表格中按应用名、包名、渠道唯一匹配每个所选广告位的 16 位十六进制 ID
    deadline = time.monotonic() + 10.0
    while time.monotonic() < deadline:
        if (await search_input.input_value()).strip() == row.package:
            for table in await frame.locator("table").all():
                headers = [_clean(t) for t in await table.locator("thead th").all_text_contents()]
                if not all(k in headers for k in ("Application", "Ad Unit", "Ad Unit ID", "Ad Type")):
                    continue
                app_i = headers.index("Application")
                name_i = headers.index("Ad Unit")
                id_i = headers.index("Ad Unit ID")
                type_i = headers.index("Ad Type")
                min_cells = max(app_i, name_i, id_i, type_i) + 1

                tr_list = await table.locator("tbody tr").all()
                if len(tr_list) >= 50:
                    continue

                found_ids: dict[str, set[str]] = {t: set() for t in selected_types}
                for tr in tr_list:
                    cells = tr.locator("td, th")
                    if await cells.count() < min_cells:
                        continue
                    if _clean(await cells.nth(name_i).text_content()) != _clean(row.app_name):
                        continue
                    app_cell = cells.nth(app_i)
                    if not await _matches_bundle(app_cell, row.package):
                        continue
                    alts = [
                        _clean(await img.get_attribute("alt")).lower()
                        for img in await app_cell.locator("img[alt]").all()
                    ]
                    app_platform = next((v for v in alts if v in {"ios", "android", "fireos"}), None)
                    if app_platform and app_platform != row.channel:
                        continue
                    unit_id = _clean(await cells.nth(id_i).text_content()).lower()
                    unit_type = _clean(await cells.nth(type_i).text_content()).upper()
                    if not re.fullmatch(r"[0-9a-f]{16}", unit_id):
                        continue
                    for target_type in selected_types:
                        if unit_type in _AD_TYPE_TOKENS[target_type]:
                            found_ids[target_type].add(unit_id)

                if any(len(ids) > 1 for ids in found_ids.values()):
                    raise RuntimeError("MAX 找到多条同包名、同名称、同类型的广告单元，无法唯一确定本行 ID")
                if all(len(found_ids[t]) == 1 for t in selected_types):
                    picked = {t: next(iter(found_ids[t])) for t in selected_types}
                    if len(set(picked.values())) == len(selected_types):
                        return {**account_keys, **{MAX_AD_TYPE_COLUMNS[t]: picked[t] for t in selected_types}}
        await asyncio.sleep(0.2)

    raise RuntimeError(f"MAX 未确认唯一的 {' / '.join(selected_types)} ID，请核对列表、重复记录及分页")
