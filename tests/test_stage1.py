"""阶段 1 验收测试：入口单次校验、原表副本回填、MAX+AdMob 离线全链路、本地 Chrome 持久化启动。"""
from __future__ import annotations

import asyncio
import base64
import ctypes
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import asynccontextmanager
from pathlib import Path
from unittest.mock import AsyncMock, patch

from openpyxl import Workbook, load_workbook
from playwright.async_api import async_playwright, expect

from ad_shenbao.excel_io import (
    export_template,
    load_rows,
    prepare_output_workbook,
    write_row_result,
)
from ad_shenbao.runner import (
    ALL_PLATFORMS,
    find_chrome_path,
    list_profiles,
    open_work_chrome,
    resolve_profile_dir,
    run_batch,
)

ADMOB_HTML = """
<div id="app-mgmt-child-container"><app-mgmt><admob-table>
<div class="toolbar"><div><material-button onclick="setup()">Add</material-button></div></div>
<admob-search-bar><material-input><input oninput="showResult(this.value)"></material-input></admob-search-bar>
<div id="result"></div></admob-table></app-mgmt></div>
<script>
const root = document.querySelector('#app-mgmt-child-container');
const btn = (fn, text) => '<material-yes-no-buttons><material-button class="btn-yes" onclick="'+fn+'">'+text+'</material-button></material-yes-no-buttons>';
function setup() {
  root.innerHTML='<app-creation-form><start-setup><form-card id="platform"></form-card>'
    +'<form-card class="is-published"><material-radio>Yes</material-radio><material-radio>No</material-radio></form-card>'
    + btn('details()','Continue')+'</start-setup></app-creation-form>';
  for(const label of ['iOS','Android']) {
    const radio=document.createElement('material-radio');
    radio.innerHTML='<div class="icon-container"><material-icon>radio_button_unchecked</material-icon></div><span>'+label+'</span>';
    radio.onclick=()=>{radio.querySelector('div').classList.add('checked');sessionStorage.platform=label;};
    document.querySelector('#platform').append(radio);
  }
}
function details() {
  root.innerHTML='<app-creation-form><details-step><form-card></form-card>'
    +'<form-card><material-input><input></material-input></form-card>'+btn('save()','Add')+'</details-step></app-creation-form>';
}
function save() {
  const name=root.querySelector('input').value;
  const saved=JSON.parse(sessionStorage.saved||'[]');
  const id='ca-app-pub-1234567890123456~'+(1000000000+saved.length+1);
  saved.push({platform: sessionStorage.platform, name, id});
  sessionStorage.saved=JSON.stringify(saved);
  root.innerHTML='<app-creation-form><success-page><material-button>Done</material-button></success-page></app-creation-form>';
}
function showResult(name) {
  const saved=JSON.parse(sessionStorage.saved||'[]');
  const host=document.querySelector('#result');
  // 模拟搜索延迟：先展示一条无关旧行，再异步刷新为目标过滤结果，验证不会读错旧首行
  host.innerHTML='<div class="particle-table-row"><ess-cell>Android</ess-cell><ess-cell><span class="text">com.unrelated.stale</span></ess-cell>'
    +'<ess-cell essfield="app_mgmt_external_id"><copy-chip-cell><copy-chip><material-chip role="button">'
    +'<truncated-text><div class="container"><span class="text">ca-app-pub-9999999999999999~</span><span class="end-text">9999999999</span></div></truncated-text>'
    +'</material-chip></copy-chip></copy-chip-cell></ess-cell></div>';
  setTimeout(()=>{
    const matched=saved.filter(x=>x.name===name);
    host.innerHTML='';
    for (const item of matched) {
      const [prefix, suffix] = item.id.split('~');
      const row=document.createElement('div');
      row.className='particle-table-row';
      row.innerHTML='<ess-cell>'+item.platform+'</ess-cell><ess-cell><span class="text">'+item.name+'</span></ess-cell>'
        +'<ess-cell essfield="app_mgmt_external_id"><copy-chip-cell><copy-chip><material-chip role="button" aria-label="复制到剪贴板">'
        +'<truncated-text><div class="container"><span class="text">'+prefix+'~</span><span class="end-text">'+suffix+'</span></div></truncated-text>'
        +'</material-chip></copy-chip></copy-chip-cell></ess-cell>';
      host.append(row);
    }
  }, 600);
}
</script>
"""

FRAME_ID = "__max___max_mediation___max___max_mediation_manage_ad_units"
MAX_FRAME_HTML = """
<body></body><script>
const base='/mediation/ad_units';
let returningAfterReward=false;
function list() {
 history.replaceState(null,'',base);
 document.body.innerHTML='<div title="Create Ad Unit" onclick="form()">Create</div>'
  +'<input name="advancedSearch"><table><thead><tr>'+['Application','Ad Unit','Ad Unit ID','Ad Type']
  .map(x=>'<th>'+x+'</th>').join('')+'</tr></thead><tbody></tbody></table>';
 const rows=JSON.parse(sessionStorage.units||'[]');
 for(const r of rows){
  const tr=document.querySelector('tbody').insertRow();
  tr.insertCell().innerHTML='<img alt="'+r.platform+'">'+r.pkg;
  tr.insertCell().textContent=r.name;
  tr.insertCell().textContent=r.id;
  tr.insertCell().textContent=r.type;
 }
}
function form(){
 history.replaceState(null,'',base+'/create/1');
 if (returningAfterReward) {
  document.body.innerHTML='Loading';
  return;
 }
 document.body.innerHTML=['android','ios','fireos'].map(x=>'<input type="radio" name="p" id="'+x+'_platform">'
  +'<label for="'+x+'_platform">'+x+'</label>').join('')
  +'<div id="mediationAppSearch"><div class="app-placeholder">Choose</div><input id="react-select-1-input" oninput="menu(this.value)"></div>'
  +['REWARDED','BANNER','INTER'].map(x=>'<input type="radio" name="format" id="'+x+'_adFormat">'
    +'<label for="'+x+'_adFormat">'+x+'</label>').join('')
  +'<input id="ad_unit_name"><span onclick="saveUnit()"><div><div title="Save">Save</div></div></span>';
 const rewardFormat=document.querySelector('#REWARDED_adFormat');
 rewardFormat.onchange=()=>{
  if(!document.querySelector('#android_platform').checked) return;
  rewardFormat.nextElementSibling.outerHTML='<label for="reward"><input id="reward" name="bid_floor_REWARD" type="radio" checked>Rewarded</label>';
  rewardFormat.remove();
 };
}
function menu(pkg){
 const host=document.querySelector('#mediationAppSearch');
 host.querySelector('.app-menu')?.remove();
 const menu=document.createElement('div');menu.className='app-menu';host.append(menu);
 if(pkg.includes('manual') && !sessionStorage['manual_'+pkg]){
  menu.innerHTML='<div><span>or</span><span onclick="dialog()">here to add the app manually</span></div>';
 }else{
  const option=document.createElement('div');option.setAttribute('role','option');option.textContent=pkg;
  option.onclick=()=>choose(pkg);menu.append(option);
 }
}
function choose(pkg) {
 document.querySelector('#mediationAppSearch').innerHTML='<div class="app-singleValue"></div>';
 const value=document.querySelector('.app-singleValue');
 value.textContent='Updating';
 setTimeout(()=>value.textContent=pkg,200);
}
function dialog(){
 const div=document.createElement('div');div.className='random-new-hash';
 div.innerHTML='<input id="custom_package_name" placeholder="Package"><div title="Create"></div><div id="manual">Create</div>';
 document.body.append(div);
 div.querySelector('#manual').onclick=()=>{let pkg=div.querySelector('input').value;sessionStorage['manual_'+pkg]='1';div.remove();choose(pkg);};
}
function saveUnit(){
 const expandedReward=document.querySelector('input[name=bid_floor_REWARD]');
 const type=expandedReward?'REWARD':document.querySelector('input[name=format]:checked').id.split('_')[0];
 const platform=document.querySelector('input[name=p]:checked').id.split('_')[0];
 const rows=JSON.parse(sessionStorage.units||'[]');
 rows.push({pkg:document.querySelector('.app-singleValue').textContent,name:document.querySelector('#ad_unit_name').value,
  type,id:(rows.length+1).toString(16).padStart(16,'0'),platform});
 sessionStorage.units=JSON.stringify(rows);
 if(type==='REWARD' && platform==='android'){
  // 第一次回到列表后，延迟到达的第二次导航会覆盖提前打开的表单。
  setTimeout(()=>{returningAfterReward=true;list();},6000);
  setTimeout(()=>{returningAfterReward=false;list();},6750);
 }else{
  list();
 }
}
list();
</script>
"""


def _write_xlsx(path: Path, rows: list[list[object]], *, sheet_name: str = "Sheet") -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()


class Stage1Tests(unittest.TestCase):
    def test_reference_excel_writeback_preserves_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "ref.xlsx"
            out = Path(tmp) / "ref_out.xlsx"
            _write_xlsx(
                src,
                [
                    [
                        "应用名", "包名", "渠道", "AF识别码", "REWARD Ad Unit ID",
                        "INTER Ad Unit ID", "ADMOB_APP_ID", "Ad Firebase Key", "隐私链接",
                    ],
                    ["Demo App", "com.example.reference", "iOS", None, None, None, None, None, "https://example.com/privacy"],
                ],
                sheet_name="AppLovin_MAX",
            )

            rows = load_rows(src, ("applovin_max", "admob"))
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].excel_row, 2)
            self.assertEqual(rows[0].channel, "ios")

            wb, col_map = prepare_output_workbook(
                src,
                out,
                ("appsflyer", "applovin_max", "admob", "firebase"),
                max_ad_types=("REWARD", "INTER", "BANNER"),
            )
            try:
                fake_cfg = Path(tmp) / "google-services.json"
                fake_cfg.write_text('{"ok":true}', encoding="utf-8")
                write_row_result(
                    wb,
                    col_map,
                    out,
                    rows[0].excel_row,
                    {
                        "AF识别码": "AF_DEV_KEY_DEMO",
                        "banner Ad Unit ID": "0000111122223333",
                        "INTER Ad Unit ID": "4444555566667777",
                        "ADMOB_APP_ID": "ca-app-pub-123~456",
                    },
                    embed_files={"Ad Firebase Key": fake_cfg},
                )
            finally:
                wb.close()

            res = load_workbook(out)
            try:
                ws = res.worksheets[0]
                self.assertEqual(ws.title, "AppLovin_MAX")
                headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
                self.assertIn("REWARD Ad Unit ID", headers)
                self.assertIn("隐私链接", headers)
                self.assertEqual(ws.cell(2, headers.index("隐私链接") + 1).value, "https://example.com/privacy")
                self.assertIn("Ad Firebase Key", headers)
                self.assertNotIn("Firebase配置文件", headers)
                self.assertEqual(headers[-1], "banner Ad Unit ID")
                self.assertEqual(ws.cell(2, headers.index("AF识别码") + 1).value, "AF_DEV_KEY_DEMO")
                self.assertEqual(ws.cell(2, headers.index("banner Ad Unit ID") + 1).value, "0000111122223333")
                self.assertEqual(ws.cell(2, headers.index("banner Ad Unit ID") + 1).data_type, "s")
                self.assertEqual(ws.cell(2, headers.index("INTER Ad Unit ID") + 1).value, "4444555566667777")
                self.assertEqual(ws.cell(2, headers.index("ADMOB_APP_ID") + 1).value, "ca-app-pub-123~456")
            finally:
                res.close()

    def test_entry_validation_and_template_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            tpl = export_template(folder / "tpl.xlsx")
            wb = load_workbook(tpl, read_only=True)
            try:
                self.assertEqual(wb.sheetnames, ["申报表", "填写说明"])
                self.assertEqual(
                    list(next(wb["申报表"].values)),
                    [
                        "应用名",
                        "包名",
                        "渠道",
                        "AF识别码",
                        "Apploving  SDK Key",
                        "Ad Review Key",
                        "REWARD Ad Unit ID",
                        "INTER Ad Unit ID",
                        "banner Ad Unit ID",
                        "ADMOB_APP_ID",
                        "Ad Firebase Key",
                        "广告变现源",
                        "隐私链接",
                        "用户条款",
                    ],
                )
            finally:
                wb.close()

            # AdMob 独跑：空包名跳过，FireOS 直接在入口拦截
            f1 = folder / "admob_valid.xlsx"
            _write_xlsx(f1, [["包名", "渠道"], ["com.a", " Android "], [None, "ios"], ["com.b", "iOS"]])
            rows = load_rows(f1, ("admob",))
            self.assertEqual([(r.excel_row, r.package, r.channel) for r in rows], [(2, "com.a", "android"), (4, "com.b", "ios")])

            f2 = folder / "fireos.xlsx"
            _write_xlsx(f2, [["应用名", "包名", "渠道"], ["F", "com.f", "FireOS"]])
            self.assertEqual(load_rows(f2, ("applovin_max",))[0].channel, "fireos")
            with self.assertRaisesRegex(ValueError, "第 2 行"):
                load_rows(f2, ("applovin_max", "admob"))

            with self.assertRaisesRegex(ValueError, "不能与输入表格相同"):
                prepare_output_workbook(f2, f2, ("applovin_max",))

            # 四平台均已就绪；使用带 FireOS 的表在入口即被拦截，不会生成输出表
            with self.assertRaisesRegex(ValueError, "第 2 行"):
                asyncio.run(run_batch(ALL_PLATFORMS, f2, folder / "never.xlsx", folder / "prof"))
            self.assertFalse((folder / "never.xlsx").exists())

    def test_desktop_initializes_after_webview_api_is_ready(self):
        async def _run():
            ui = Path(__file__).resolve().parents[1] / "ad_shenbao/ui/index.html"
            async with async_playwright() as pw:
                browser = await pw.chromium.launch(headless=True)
                try:
                    page = await browser.new_page()
                    await page.add_init_script("window.pywebview = {api: {}}; window.bootCalls = 0;")
                    await page.goto(ui.as_uri())
                    badge = page.locator("#chromeBadgeText")
                    await expect(badge).to_have_text("正在检测本机 Chrome...")

                    await page.evaluate("""() => {
                        window.pywebview.api.get_initial_state = async () => {
                            window.bootCalls++;
                            return {profiles: ['test-profile'], settings: {profile: 'test-profile'}, chrome_ok: true};
                        };
                        window.savedSettings = [];
                        window.pywebview.api.save_settings = async s => window.savedSettings.push(s);
                        window.dispatchEvent(new Event('pywebviewready'));
                        window.dispatchEvent(new Event('pywebviewready'));
                    }""")
                    await expect(badge).to_have_text("Chrome 已就绪")
                    await expect(page.locator("#profileSelect")).to_have_value("test-profile")
                    self.assertEqual(await page.evaluate("window.bootCalls"), 1)
                    self.assertEqual(await page.evaluate("window.savedSettings.length"), 0)
                    await page.locator("#modeHeadless").click()
                    self.assertTrue(await page.evaluate("window.savedSettings.at(-1).headless"))
                    await page.evaluate("""() => {
                        window.__onLog('测试日志');
                        window.pywebview.api.copy_text = async () => ({ok: false, error: '剪贴板被占用'});
                    }""")
                    await page.locator("#btnCopyLogs").click()
                    await expect(page.locator("#toast")).to_have_text("剪贴板被占用")
                    await page.evaluate("window.pywebview.api.copy_text = async () => ({ok: true})")
                    await page.locator("#btnCopyLogs").click()
                    await expect(page.locator("#toast")).to_have_text("已复制全部日志")
                finally:
                    await browser.close()

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)

    def test_max_and_admob_chained_offline_two_rows(self):
        async def _run():
            with tempfile.TemporaryDirectory() as tmp:
                folder = Path(tmp)
                src = folder / "in.xlsx"
                out = folder / "out.xlsx"
                _write_xlsx(
                    src,
                    [
                        ["应用名", "包名", "渠道", "INTER Ad Unit ID", "ADMOB_APP_ID", "自定义列"],
                        ["App One", "com.manual.one", " Android ", None, None, "keep-1"],
                        [None, None, None, None, None, None],
                        ["App Two", "com.existing.two", "iOS", None, None, "keep-2"],
                    ],
                )

                async with async_playwright() as pw:
                    browser = await pw.chromium.launch(headless=True)
                    context = await browser.new_context()
                    try:
                        key_visits = []
                        async def route_handler(route):
                            url = route.request.url
                            fixtures = {
                                "https://max.applovin.com/o/account?r=3": '<iframe id="__account___account_general_basic_info" src="/account-keys-test"></iframe>',
                                "https://max.applovin.com/account-keys-test": '<div id="keys_section"><input id="sdk_key" value="test-sdk"><input id="safedk_key" value="test-review"></div>',
                                "https://max.applovin.com/o/mediation/ad_units": f'<iframe id="{FRAME_ID}" src="/mediation/ad_units"></iframe>',
                                "https://max.applovin.com/mediation/ad_units": MAX_FRAME_HTML,
                                "https://admob.google.com/v2/apps/list": ADMOB_HTML,
                            }
                            url = url.split("#")[0]
                            if url.endswith("/o/account?r=3"):
                                key_visits.append(url)
                            if url in fixtures:
                                await route.fulfill(content_type="text/html; charset=utf-8", body=fixtures[url])
                            else:
                                await route.abort()

                        await context.route("**/*", route_handler)

                        @asynccontextmanager
                        async def fake_ctx(_profile_dir: Path):
                            yield context

                        report = await run_batch(
                            ("applovin_max", "admob"),
                            src,
                            out,
                            folder / "prof",
                            max_ad_types=("REWARD", "INTER", "BANNER"),
                            fill_values={"广告变现源": "=示例", "隐私链接": "https://example.com/privacy", "用户条款": "https://example.com/terms"},
                            context_factory=fake_ctx,
                        )
                        self.assertEqual(report.total_rows, 2)
                        self.assertEqual(report.succeeded_tasks, 4)
                        self.assertEqual(report.failed_tasks, ())

                        wb = load_workbook(out, read_only=True)
                        try:
                            data = list(wb.worksheets[0].values)
                            headers = list(data[0])
                            r2 = dict(zip(headers, data[1]))
                            r4 = dict(zip(headers, data[3]))
                        finally:
                            wb.close()

                        self.assertEqual(r2["自定义列"], "keep-1")
                        self.assertEqual(len(key_visits), 1)
                        for row in (r2, r4):
                            self.assertEqual(row["Apploving  SDK Key"], "test-sdk")
                            self.assertEqual(row["Ad Review Key"], "test-review")
                            self.assertEqual(row["广告变现源"], "=示例")
                            self.assertEqual(row["隐私链接"], "https://example.com/privacy")
                            self.assertEqual(row["用户条款"], "https://example.com/terms")
                        self.assertIsNone(data[2][headers.index("广告变现源")])
                        self.assertEqual(r2["REWARD Ad Unit ID"], "0000000000000001")
                        self.assertEqual(r2["INTER Ad Unit ID"], "0000000000000002")
                        self.assertEqual(r2["banner Ad Unit ID"], "0000000000000003")
                        self.assertEqual(r2["ADMOB_APP_ID"], "ca-app-pub-1234567890123456~1000000001")

                        self.assertEqual(r4["自定义列"], "keep-2")
                        self.assertEqual(r4["REWARD Ad Unit ID"], "0000000000000004")
                        self.assertEqual(r4["INTER Ad Unit ID"], "0000000000000005")
                        self.assertEqual(r4["banner Ad Unit ID"], "0000000000000006")
                        self.assertEqual(r4["ADMOB_APP_ID"], "ca-app-pub-1234567890123456~1000000002")
                    finally:
                        await browser.close()

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)

    def test_max_read_account_keys_resilient_frames_and_tab_click(self):
        """验证 MAX 账号 Keys 读取：支持异名/隐藏 iframe、异步填值以及需点击 Keys 标签页的场景。"""
        from ad_shenbao.platforms.applovin_max import read_account_keys

        async def _run():
            async with async_playwright() as pw:
                browser = await pw.chromium.launch(headless=True)
                context = await browser.new_context()
                try:
                    # 场景 1：不同 iframe ID + 隐藏 #keys_section + 异步填充输入值
                    page1 = await context.new_page()
                    await page1.route(
                        "https://max.applovin.com/o/account*",
                        lambda route: route.fulfill(
                            content_type="text/html; charset=utf-8",
                            body='<iframe id="__account___account_general_keys" src="/keys-async"></iframe>',
                        ),
                    )
                    await page1.route(
                        "https://max.applovin.com/keys-async",
                        lambda route: route.fulfill(
                            content_type="text/html; charset=utf-8",
                            body=(
                                '<div id="keys_section" style="display:none">'
                                '<input id="sdk_key" value=""><input id="safedk_key" value="">'
                                '</div><script>setTimeout(()=>{'
                                'document.querySelector("#sdk_key").value="sdk-async-1";'
                                'document.querySelector("#safedk_key").value="review-async-2";'
                                '}, 300);</script>'
                            ),
                        ),
                    )
                    res1 = await read_account_keys(page1, timeout=6.0)
                    self.assertEqual(res1, {"Apploving  SDK Key": "sdk-async-1", "Ad Review Key": "review-async-2"})
                    await page1.close()

                    # 场景 2：首屏停在 Basic Info，需点击 Keys 标签后以无固定 ID 的标签邻近 DOM 呈现密钥
                    page2 = await context.new_page()
                    await page2.route(
                        "https://max.applovin.com/o/account*",
                        lambda route: route.fulfill(
                            content_type="text/html; charset=utf-8",
                            body=(
                                '<nav><a href="#keys" onclick="openKeys()">Keys</a></nav><div id="host">Basic Info</div>'
                                '<script>function openKeys(){document.querySelector("#host").innerHTML='
                                "'<dl><dt>SDK Key</dt><dd><code>sdk-tab-3</code></dd>"
                                "<dt>Ad Review Key</dt><dd><code>review-tab-4</code></dd></dl>';}</script>"
                            ),
                        ),
                    )
                    res2 = await read_account_keys(page2, timeout=8.0)
                    self.assertEqual(res2, {"Apploving  SDK Key": "sdk-tab-3", "Ad Review Key": "review-tab-4"})
                    await page2.close()
                finally:
                    await browser.close()

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)

    def test_firebase_android_and_ios_download(self):
        """离线验证 Firebase：从首页点击第一个项目进入概览页 -> 按渠道点选 Android/iOS -> 下载配置并回到概览页。"""
        landing_html = """
        <div class="entity-table-rows-container">
          <landing-entity-table-row class="entity-table-row" hidden>
            <a class="entity-table-row-title-wrapper" href="/project/hidden-project/overview">Hidden project</a>
          </landing-entity-table-row>
          <landing-entity-table-row class="entity-table-row">
            <a class="fire-router-link-host entity-table-row-title-wrapper fire-popover-trigger" aria-label="打开“Demo Project”"
               href="/" onclick="event.preventDefault(); location.assign('/project/demo-project/overview')">
              <span class="entity-table-title-text">Demo Project</span>
              <span class="entity-table-subtitle">demo-project</span>
            </a>
            <button aria-label="加注星标">star</button>
          </landing-entity-table-row>
          <landing-entity-table-row class="entity-table-row">
            <a class="fire-router-link-host entity-table-row-title-wrapper fire-popover-trigger" aria-label="打开“Backup Project”" href="/project/backup-project/overview">
              <span class="entity-table-title-text">Backup Project</span>
            </a>
          </landing-entity-table-row>
        </div>
        """
        firebase_html = """
        <div id="main">
          <button data-test-id="add-app-button" onclick="openBar()">添加应用</button>
          <div data-test-id="p9e-add-apps" style="display:none">
            <button aria-label="关闭">X</button>
            <button aria-label="iOS+" onclick="start('ios')">iOS</button>
            <button aria-label="Android" onclick="start('android')">Android</button>
          </div>
          <div id="wizard"></div>
        </div>
        <script>
        function openBar() {
          document.querySelector('[data-test-id="p9e-add-apps"]').style.display = 'block';
        }
        function start(ch) {
          window._ch = ch;
          const label = ch === 'android' ? 'Android 软件包名称' : 'Apple 软件包 ID';
          document.querySelector('[data-test-id="add-app-button"]').style.display = 'none';
          document.querySelector('[data-test-id="p9e-add-apps"]').style.display = 'none';
          // 模拟真实 Angular mat-stepper：外部有步进器标题按钮且步骤 2 下载按钮先以 hidden 存在于 DOM
          document.querySelector('#wizard').innerHTML =
            '<button type="button" onclick="window._wrongHeaderClicked=true">1 注册应用</button>'
            + '<form><input aria-label="'+label+'"><button type="button" onclick="step2()">注册应用</button></form>'
            + '<div id="step2" style="display:none"><a data-test-id="download-artifact">下载</a></div>';
        }
        function step2() {
          const pkg = document.querySelector('#wizard form input').value;
          const isAndroid = window._ch === 'android';
          document.querySelector('#wizard').innerHTML =
            '<button type="button" data-test-id="download-artifact" onclick="fetchConfig()">下载</button>';
          window._pkg = pkg;
          // 模拟 Android 进入第 2 步自动拉取 GetAndroidAppConfig，iOS 点击下载按钮时触发 GetIosAppConfig
          if (isAndroid) {
            fetchConfig();
          }
        }
        function fetchConfig() {
          const isAndroid = window._ch === 'android';
          const endpoint = isAndroid
            ? 'https://firebase.clients6.google.com/$rpc/google.firebase.service.v1beta1.AndroidAppService/GetAndroidAppConfig'
            : 'https://firebase.clients6.google.com/$rpc/google.firebase.service.v1beta1.IosAppService/GetIosAppConfig';
          fetch(endpoint, {method: 'POST', body: JSON.stringify(window._pkg)});
        }
        </script>
        """

        async def _run():
            with tempfile.TemporaryDirectory() as tmp:
                folder = Path(tmp)
                src = folder / "fb_in.xlsx"
                out = folder / "fb_out.xlsx"
                fb_dir = folder / "configs"
                _write_xlsx(
                    src,
                    [
                        ["应用名", "包名", "渠道"],
                        ["App A", "com.demo.android", "Android"],
                        ["App I", "com.demo.ios", "iOS"],
                    ],
                )
                android_bytes = json.dumps({"client": [{"package": "com.demo.android"}]}).encode("utf-8")
                ios_bytes = b"<plist>" + (b"<!-- pad -->\n" * 400) + b"<string>com.demo.ios</string></plist>"

                async with async_playwright() as pw:
                    browser = await pw.chromium.launch(headless=True)
                    context = await browser.new_context()
                    try:
                        async def handler(route):
                            url = route.request.url
                            if url == "https://console.firebase.google.com/":
                                await route.fulfill(content_type="text/html; charset=utf-8", body=landing_html)
                            elif url.startswith("https://console.firebase.google.com/project/demo-project/overview"):
                                await route.fulfill(content_type="text/html; charset=utf-8", body=firebase_html)
                            elif "GetAndroidAppConfig" in url:
                                body = json.dumps(["google-services.json", base64.b64encode(android_bytes).decode()])
                                await route.fulfill(
                                    content_type="application/json; charset=utf-8",
                                    headers={"Access-Control-Allow-Origin": "*"},
                                    body=body,
                                )
                            elif "GetIosAppConfig" in url:
                                body = json.dumps(["GoogleService-Info.plist", base64.b64encode(ios_bytes).decode()])
                                await route.fulfill(
                                    content_type="application/json; charset=utf-8",
                                    headers={"Access-Control-Allow-Origin": "*"},
                                    body=body,
                                )
                            else:
                                await route.abort()

                        await context.route("**/*", handler)

                        @asynccontextmanager
                        async def fake_ctx(_profile_dir: Path):
                            yield context

                        logs: list[str] = []
                        report = await run_batch(
                            ("firebase",),
                            src,
                            out,
                            folder / "prof",
                            on_log=logs.append,
                            context_factory=fake_ctx,
                        )
                        self.assertEqual(report.total_rows, 2)
                        self.assertEqual(report.succeeded_tasks, 2)
                        self.assertEqual(report.failed_tasks, ())
                        self.assertTrue(any("GetAndroidAppConfig" in line for line in logs))
                        self.assertTrue(any("GetIosAppConfig" in line for line in logs))
                        self.assertTrue(any("7/7 已返回项目概览页" in line for line in logs))

                        # 校验表格内为嵌入附件（单元格不再写本地路径，也不再额外生成本地备份目录）
                        wb = load_workbook(out, read_only=True)
                        try:
                            rows = list(wb.worksheets[0].values)
                            headers = list(rows[0])
                            r1 = dict(zip(headers, rows[1]))
                            r2 = dict(zip(headers, rows[2]))
                        finally:
                            wb.close()
                        self.assertIsNone(r1["Ad Firebase Key"])
                        self.assertIsNone(r2["Ad Firebase Key"])
                        self.assertNotIn("Firebase配置文件", headers)
                        self.assertFalse((folder / "firebase_configs").exists())

                        # 校验 .xlsx 内嵌标准 CFBF OLE 附件与完整解码内容
                        with zipfile.ZipFile(out, "r") as zf:
                            names = set(zf.namelist())
                            self.assertIn("xl/embeddings/oleObject1.bin", names)
                            self.assertIn("xl/embeddings/oleObject2.bin", names)
                            self.assertIn("xl/drawings/vmlDrawing1.vml", names)
                            bin1 = zf.read("xl/embeddings/oleObject1.bin")
                            bin2 = zf.read("xl/embeddings/oleObject2.bin")
                            self.assertIn(android_bytes, bin1)
                            self.assertIn(ios_bytes, bin2)
                            if sys.platform == "win32":
                                for idx, raw_bin in enumerate((bin1, bin2), start=1):
                                    p = folder / f"check_{idx}.bin"
                                    p.write_bytes(raw_bin)
                                    self.assertEqual(ctypes.windll.ole32.StgIsStorageFile(str(p)), 0)
                    finally:
                        await browser.close()

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)

    def test_appsflyer_settings_copy_dev_key(self):
        """离线验证 AppsFlyer：强制打开 apps/settings -> 下拉选匹配包名或首个应用 -> 点击复制图标读取 Dev Key。"""
        from ad_shenbao.excel_io import AppRow
        from ad_shenbao.platforms.appsflyer import run_appsflyer_row

        af_html = r"""
        <div data-qa-id="select-button" onclick="openMenu()">
          <div class="AFSelect-labelWrapper"><div>Select app</div></div>
        </div>
        <div id="menu" style="display:none">
          <div data-qa-id="option-0"><div data-qa-id="select-option-value" onclick="pick('com.example.firstapp', 'DEV_KEY_FIRST_111')"><div>First App (com.example.firstapp)</div></div></div>
          <div data-qa-id="option-4"><div data-qa-id="select-option-value" onclick="pick('com.example.matchedapp', 'DEV_KEY_MATCH_222')"><div>Matched App (com.example.matchedapp)</div></div></div>
        </div>
        <main id="content"></main>
        <script>
        function openMenu() {
          document.querySelector('#menu').style.display = 'block';
        }
        function pick(pkg, key) {
          document.querySelector('#menu').style.display = 'none';
          window._copied = '';
          document.querySelector('#content').innerHTML =
            '<section><span>Other Icon</span><svg width="16" height="16" data-qa-id="svg-icon" onclick="window._copied=\'WRONG\'"></svg></section>'
            + '<section><div><span>Dev key</span><svg width="16" height="16" data-qa-id="svg-icon" onclick="window._copied=\'' + key + '\'"><path/><path/></svg></div></section>';
        }
        </script>
        """

        async def _run():
            async with async_playwright() as pw:
                browser = await pw.chromium.launch(headless=True)
                context = await browser.new_context()
                try:
                    await context.route(
                        "https://hq1.appsflyer.com/apps/settings*",
                        lambda route: route.fulfill(content_type="text/html; charset=utf-8", body=af_html),
                    )
                    page = await context.new_page()
                    clip = {"val": ""}

                    # 将点击复制写入内存 clip（避免单元测试改动用户真实剪贴板）
                    await page.expose_function("__setClip", lambda v: clip.__setitem__("val", v))
                    await page.add_init_script(
                        "Object.defineProperty(window, '_copied', { set(v){ window.__setClip(v); }, get(){ return ''; } });"
                    )

                    logs: list[str] = []
                    # 1. 匹配包名 com.example.matchedapp
                    k1 = await run_appsflyer_row(
                        page,
                        AppRow(2, "Matched App", "com.example.matchedapp", "android"),
                        log=logs.append,
                        clear_clipboard=lambda: clip.__setitem__("val", ""),
                        read_clipboard=lambda: clip["val"],
                    )
                    self.assertEqual(k1, "DEV_KEY_MATCH_222")
                    self.assertNotIn(k1, "\n".join(logs))
                    self.assertTrue(any("选中匹配包名的应用" in s for s in logs))

                    # 连续复制相同的 Key：模拟系统序号延后更新，不能提前读取旧内容。
                    if sys.platform == "win32":
                        with (
                            patch.object(ctypes.windll.user32, "GetClipboardSequenceNumber",
                                         side_effect=[41, 41, 42]) as sequence,
                            patch("ad_shenbao.platforms.appsflyer._read_clipboard",
                                  side_effect=lambda: k1 if sequence.call_count == 3 else "stale") as reader,
                        ):
                            repeated = await run_appsflyer_row(page, AppRow(2, "Matched App", "com.example.matchedapp", "android"))
                        self.assertEqual(repeated, k1)
                        reader.assert_called_once_with()

                    # 2. 新应用未出现在下拉列表时，回退选首个应用读取账号 Dev Key
                    logs.clear()
                    k2 = await run_appsflyer_row(
                        page,
                        AppRow(3, "Brand New", "com.brand.new.app", "ios"),
                        log=logs.append,
                        clear_clipboard=lambda: clip.__setitem__("val", ""),
                        read_clipboard=lambda: clip["val"],
                    )
                    self.assertEqual(k2, "DEV_KEY_FIRST_111")
                    self.assertNotIn(k2, "\n".join(logs))
                    self.assertTrue(any("选中首个应用读取账号 Dev Key" in s for s in logs))

                    await page.route(
                        "https://hq1.appsflyer.com/apps/settings*",
                        lambda route: route.fulfill(status=403, body="Access denied"),
                    )
                    logs.clear()
                    with self.assertRaisesRegex(RuntimeError, "^AppsFlyer 应用设置页返回 HTTP 403$"):
                        await run_appsflyer_row(page, AppRow(4, "Demo", "com.example.demo", "android"), log=logs.append)
                    self.assertEqual(len(logs), 1)
                finally:
                    await browser.close()

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)

    def test_fault_tolerance_skips_failed_platform_and_summarizes(self):
        """验证单平台出错时跳过并继续跑完其余平台，最后输出清晰失败汇总。"""
        async def _run():
            with tempfile.TemporaryDirectory() as tmp:
                folder = Path(tmp)
                src = folder / "ft_in.xlsx"
                out = folder / "ft_out.xlsx"
                _write_xlsx(src, [["应用名", "包名", "渠道"], ["App FT", "com.ft.one", "android"]])
                async with async_playwright() as pw:
                    browser = await pw.chromium.launch(headless=True)
                    context = await browser.new_context()
                    try:
                        async def handler(route):
                            if route.request.url == "https://admob.google.com/v2/apps/list":
                                await route.fulfill(content_type="text/html; charset=utf-8", body=ADMOB_HTML)
                            else:
                                await route.abort()  # 故意让 Firebase 网络失败

                        await context.route("**/*", handler)

                        @asynccontextmanager
                        async def fake_ctx(_profile_dir: Path):
                            yield context

                        logs: list[str] = []
                        progress = []
                        with patch("ad_shenbao.platforms.appsflyer.run_appsflyer_row",
                                   new=AsyncMock(return_value="test-only-dev-key")):
                            report = await run_batch(
                                ("firebase", "appsflyer", "admob"),
                                src,
                                out,
                                folder / "prof",
                                on_log=logs.append,
                                on_progress=progress.append,
                                context_factory=fake_ctx,
                            )
                        self.assertEqual(report.succeeded_tasks, 2)
                        self.assertEqual(len(report.failed_tasks), 1)
                        self.assertEqual(report.failed_tasks[0].platform, "firebase")
                        self.assertTrue(any("执行汇总：成功 2/3，失败 1" in line for line in logs))
                        self.assertNotIn("test-only-dev-key", "\n".join(logs))
                        self.assertNotIn("test-only-dev-key", str(progress))
                        self.assertTrue(any(p["step"].startswith("跳过") for p in progress if p["platform"] == "firebase"))
                        self.assertEqual((progress[-1]["step"], progress[-1]["done_tasks"]), ("已完成", 3))
                        wb = load_workbook(out, read_only=True)
                        try:
                            data = list(wb.worksheets[0].values)
                            row2 = dict(zip(data[0], data[1]))
                            self.assertEqual(row2["AF识别码"], "test-only-dev-key")
                        finally:
                            wb.close()
                        self.assertEqual(row2["ADMOB_APP_ID"], "ca-app-pub-1234567890123456~1000000001")
                    finally:
                        await browser.close()

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)

    def test_chrome_path_and_profile_dirs(self):
        detected = find_chrome_path()
        self.assertTrue(detected.is_file())

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with self.assertRaises(FileNotFoundError):
                find_chrome_path(root / "no_chrome.exe")

            self.assertEqual(list_profiles(root), [])
            p4 = resolve_profile_dir("4", root=root)
            p5 = resolve_profile_dir("账号A", root=root)
            p4.mkdir(parents=True)
            p5.mkdir(parents=True)
            self.assertEqual(list_profiles(root), ["4", "账号A"])

            for bad in ("", "   ", "..", "a/b", "bad:name"):
                with self.assertRaisesRegex(ValueError, "工作环境名不合法"):
                    resolve_profile_dir(bad, root=root)

    def test_real_native_chrome_reuse_keeps_session_and_lock_detection(self):
        """实机验证 Chrome 157：保持窗口不关复用会话（防止 MAX 关窗掉登录）+ 未开启调试窗口占用提示。"""
        async def _run():
            with tempfile.TemporaryDirectory() as tmp:
                prof = Path(tmp) / "work4"
                # 第 1 轮打开并写入页面会话，退出时不关闭 Chrome
                async with open_work_chrome(prof, close_on_exit=False) as context:
                    page = await context.new_page()
                    await page.set_content('<div id="s">SessionKept</div>')

                # 第 2 轮直接复用仍在运行的同一 Chrome 窗口，验证上次标签页仍在且未重启，结束后关闭清理
                async with open_work_chrome(prof, close_on_exit=True) as context:
                    found = []
                    for p in context.pages:
                        if await p.locator("#s").count():
                            found.append(await p.locator("#s").inner_text())
                    self.assertEqual(found, ["SessionKept"])

                # 故意保持一个无调试参数的纯原生登录窗口打开，验证能快速报错提示关闭
                chrome_exe = find_chrome_path()
                login_proc = subprocess.Popen(
                    [str(chrome_exe), f"--user-data-dir={prof}", "--no-first-run", "--no-default-browser-check", "about:blank"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                try:
                    await asyncio.sleep(1.5)
                    with self.assertRaisesRegex(RuntimeError, "请先关闭它后重试"):
                        async with open_work_chrome(prof, startup_timeout=6.0):
                            pass
                finally:
                    login_proc.terminate()
                    try:
                        login_proc.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        login_proc.kill()
                        login_proc.wait(timeout=3)

        loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
        asyncio.run(_run(), loop_factory=loop_factory)


if __name__ == "__main__":
    unittest.main()
