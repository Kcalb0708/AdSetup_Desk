"""本机原生 Chrome（零弹窗调试端口 + 有头/无头模式）与四平台容错调度入口。"""
from __future__ import annotations

import argparse
import asyncio
import http.client
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
from contextlib import asynccontextmanager
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence
from urllib.parse import urlsplit

from playwright.async_api import Page, async_playwright

from ad_shenbao.excel_io import (
    AppRow,
    export_template,
    load_rows,
    prepare_output_workbook,
    write_row_result,
)
from ad_shenbao.platforms import admob, applovin_max, appsflyer, firebase

ALL_PLATFORMS: tuple[str, ...] = ("appsflyer", "applovin_max", "admob", "firebase")

PLATFORM_LABELS: dict[str, str] = {
    "appsflyer": "AppsFlyer",
    "applovin_max": "AppLovin MAX",
    "admob": "AdMob",
    "firebase": "Firebase",
}

_ALIASES: dict[str, str] = {
    "af": "appsflyer",
    "appsflyer": "appsflyer",
    "max": "applovin_max",
    "applovin": "applovin_max",
    "applovin_max": "applovin_max",
    "admob": "admob",
    "fb": "firebase",
    "firebase": "firebase",
}

_MODULES = {
    "appsflyer": appsflyer,
    "applovin_max": applovin_max,
    "admob": admob,
    "firebase": firebase,
}

_INVALID_NAME = re.compile(r'[<>:"/\\|?*]')


@dataclass(frozen=True, slots=True)
class TaskFailure:
    excel_row: int
    package: str
    platform: str
    step: str
    error: str


@dataclass(frozen=True, slots=True)
class BatchReport:
    total_rows: int
    succeeded_tasks: int
    failed_tasks: tuple[TaskFailure, ...]
    stopped: bool
    output_excel: Path


def profiles_root_dir() -> Path:
    if sys.platform == "win32" and os.environ.get("LOCALAPPDATA"):
        return Path(os.environ["LOCALAPPDATA"]) / "AutoAdShenbao" / "profiles"
    return Path.home() / ".auto_ad_shenbao" / "profiles"


def resolve_profile_dir(profile_name: str, *, root: Path | None = None) -> Path:
    """入口单次校验工作环境名，并映射到软件独立的 Chrome 配置目录。"""
    name = profile_name.strip()
    if not name or name in {".", ".."} or _INVALID_NAME.search(name):
        raise ValueError(f"工作环境名不合法：{profile_name!r}（请使用单个合法目录名，如 4、5、账号A）")
    base = (root or profiles_root_dir()).expanduser().resolve()
    return (base / name).resolve()


def list_profiles(root: Path | None = None) -> list[str]:
    base = (root or profiles_root_dir()).expanduser().resolve()
    if not base.is_dir():
        return []
    return sorted(p.name for p in base.iterdir() if p.is_dir())


def find_chrome_path(explicit: Path | None = None) -> Path:
    """入口解析本机 chrome.exe：手动路径 > Windows 注册表 App Paths > 常见默认路径。"""
    if explicit is not None:
        path = explicit.expanduser().resolve()
        if not path.is_file():
            raise FileNotFoundError(f"指定的 Chrome 路径不存在：{path}")
        return path

    candidates: list[Path] = []
    if sys.platform == "win32":
        import winreg

        subkey = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"
        for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(root, subkey) as key:
                    value, _ = winreg.QueryValueEx(key, "")
                candidates.append(Path(value))
            except OSError:
                continue
        for env_key in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_key)
            if base:
                candidates.append(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe")
    elif sys.platform == "darwin":
        candidates.append(Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"))
    else:
        candidates.extend(Path(p) for p in ("/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser"))

    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()

    raise FileNotFoundError("未找到本机 Google Chrome，请先安装 Chrome 或通过 --chrome-path 指定 chrome.exe 路径。")


def parse_platforms(raw: str) -> tuple[str, ...]:
    result: list[str] = []
    for item in raw.split(","):
        token = item.strip().lower()
        if not token:
            continue
        key = _ALIASES.get(token)
        if not key:
            raise ValueError(f"未知平台：{item!r}（支持：appsflyer / applovin_max / admob / firebase）")
        if key not in result:
            result.append(key)
    if not result:
        raise ValueError("请至少勾选一个要执行的平台")
    return tuple(result)


def _chrome_popen_kwargs(*, hidden: bool = False) -> dict:
    kwargs: dict = {"stdout": subprocess.DEVNULL, "stderr": subprocess.DEVNULL}
    if sys.platform == "win32":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0 if hidden else 1  # SW_HIDE / SW_SHOWNORMAL
        kwargs["startupinfo"] = si
        if hidden:
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
    return kwargs


def _probe_live_ws_url(profile_dir: Path) -> str | None:
    """探活该工作环境是否已有调试 Chrome 在运行，并返回 WebSocket 端点。"""
    active_file = profile_dir / "DevToolsActivePort"
    if not active_file.is_file():
        return None
    lines = [line.strip() for line in active_file.read_text(encoding="utf-8", errors="ignore").splitlines() if line.strip()]
    if not lines or not lines[0].isdigit():
        return None
    port = int(lines[0])
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=0.8)
    try:
        conn.request("GET", "/json/version")
        resp = conn.getresponse()
        if resp.status == 200:
            info = json.loads(resp.read(65536))
            ws = info.get("webSocketDebuggerUrl") if isinstance(info, dict) else None
            if isinstance(ws, str) and ws.startswith(f"ws://127.0.0.1:{port}/devtools/browser/"):
                return ws
    except (http.client.HTTPException, OSError, ValueError):
        pass
    finally:
        conn.close()

    try:
        with socket.create_connection(("127.0.0.1", port), timeout=0.5):
            return f"ws://localhost:{port}/devtools/browser"
    except OSError:
        return None


def launch_work_window(
    profile_dir: Path,
    platforms: Sequence[str],
    *,
    chrome_path: Path | None = None,
    with_debug: bool = True,
) -> str:
    """打开工作环境可见 Chrome 窗口（默认带零弹窗调试端口 + 隐藏 webdriver，登完保持打开可直接复用）。"""
    chrome_exe = find_chrome_path(chrome_path)
    profile_dir.mkdir(parents=True, exist_ok=True)
    if with_debug:
        live = _probe_live_ws_url(profile_dir)
        if live:
            msg = f"工作环境「{profile_dir.name}」的调试 Chrome 已在运行（端口 {urlsplit(live).port}），可直接登录并运行。"
            print(msg, flush=True)
            return msg

    urls = [_MODULES[p].URL for p in (platforms or ALL_PLATFORMS)]
    cmd = [
        str(chrome_exe),
        f"--user-data-dir={profile_dir}",
        "--no-first-run",
        "--no-default-browser-check",
    ]
    if with_debug:
        cmd.extend(
            [
                "--remote-debugging-port=0",
                "--remote-debugging-address=127.0.0.1",
                "--disable-blink-features=AutomationControlled",
            ]
        )
    cmd.extend(urls)
    proc = subprocess.Popen(cmd, **_chrome_popen_kwargs(hidden=False))
    if not with_debug:
        msg = f"已用纯原生模式打开工作环境「{profile_dir.name}」（{profile_dir}）。登完请关闭该窗口。"
        print(msg, flush=True)
        return msg

    deadline = time.monotonic() + 10.0
    while time.monotonic() < deadline:
        live = _probe_live_ws_url(profile_dir)
        if live:
            msg = (
                f"已打开零弹窗工作环境「{profile_dir.name}」（端口 {urlsplit(live).port}）。"
                "登录四平台后：保持窗口打开可用「有头模式」直接复用；关闭窗口后可切「无头模式」静默运行。"
            )
            print(msg, flush=True)
            return msg
        if proc.poll() is not None:
            raise RuntimeError(
                f"工作环境「{profile_dir.name}」已有未开启调试模式的旧 Chrome 窗口在运行，"
                f"请先彻底关闭环境「{profile_dir.name}」的所有 Chrome 窗口后重试。"
            )
        time.sleep(0.2)
    raise RuntimeError(f"工作环境「{profile_dir.name}」已启动但 10 秒内未检测到调试端口，请关闭该环境所有窗口后重试。")


@asynccontextmanager
async def open_work_chrome(
    profile_dir: Path,
    *,
    chrome_path: Path | None = None,
    headless: bool = False,
    startup_timeout: float = 15.0,
    close_on_exit: bool = False,
):
    """接入本机工作环境 Chrome：支持有头复用（零弹窗）与无头静默启动（结束自动关闭）。"""
    profile_dir = profile_dir.expanduser().resolve()
    profile_dir.mkdir(parents=True, exist_ok=True)
    ws_url = _probe_live_ws_url(profile_dir) or ""
    proc: subprocess.Popen | None = None
    effective_close = close_on_exit or headless

    if headless and ws_url:
        raise RuntimeError(
            f"工作环境「{profile_dir.name}」当前已有运行中的 Chrome 窗口，无法同时以无头模式启动同一环境；"
            "请先关闭该窗口再跑无头模式，或直接切回「有头模式」复用当前窗口。"
        )

    if not ws_url:
        chrome_exe = find_chrome_path(chrome_path)
        active_file = profile_dir / "DevToolsActivePort"
        old_sig = (
            (active_file.stat().st_mtime_ns, active_file.read_text(encoding="utf-8", errors="ignore"))
            if active_file.is_file()
            else None
        )
        started_ns = time.time_ns()
        cmd = [
            str(chrome_exe),
            f"--user-data-dir={profile_dir}",
            "--remote-debugging-port=0",
            "--remote-debugging-address=127.0.0.1",
            "--disable-blink-features=AutomationControlled",
            "--no-first-run",
            "--no-default-browser-check",
        ]
        if headless:
            cmd.extend(["--headless=new", "--window-size=1440,960"])

        proc = subprocess.Popen(cmd, **_chrome_popen_kwargs(hidden=headless))

        deadline = time.monotonic() + startup_timeout
        while time.monotonic() < deadline:
            if proc.poll() is not None:
                raise RuntimeError(
                    f"工作环境「{profile_dir.name}」启动后立即退出（退出码 {proc.returncode}）。"
                    "说明该环境已由其他 Chrome 窗口占用，请先关闭它后重试。"
                )
            if active_file.is_file():
                stat = active_file.stat()
                content = active_file.read_text(encoding="utf-8", errors="ignore")
                is_fresh = stat.st_mtime_ns >= started_ns or (old_sig is not None and (stat.st_mtime_ns, content) != old_sig)
                if is_fresh:
                    live = _probe_live_ws_url(profile_dir)
                    if live:
                        ws_url = live
                        break
            await asyncio.sleep(0.2)

        if not ws_url:
            if proc.poll() is None:
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except subprocess.TimeoutExpired:
                    proc.kill()
            raise RuntimeError(
                f"等待工作环境「{profile_dir.name}」调试端口超时（{startup_timeout:.0f}s），请先关闭该环境窗口后重试。"
            )

    if ws_url.endswith("/devtools/browser"):
        print(f"正在连接工作环境「{profile_dir.name}」，如 Chrome 弹出远程调试提示请点击「允许」...", flush=True)

    async with async_playwright() as pw:
        browser = await pw.chromium.connect_over_cdp(ws_url, timeout=60000)
        try:
            if not browser.contexts:
                raise RuntimeError(f"已连接工作环境「{profile_dir.name}」，但未找到默认浏览器上下文。")
            yield browser.contexts[0]
        finally:
            if effective_close:
                try:
                    cdp = await browser.new_browser_cdp_session()
                    await cdp.send("Browser.close")
                except Exception:
                    pass
                if proc is not None and proc.poll() is None:
                    try:
                        proc.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        proc.terminate()
                        proc.wait(timeout=3)


async def _run_one(
    platform: str,
    page: Page,
    row: AppRow,
    *,
    firebase_project: str | None = None,
    max_ad_types: Sequence[str] = applovin_max.DEFAULT_AD_TYPES,
    log: Callable[[str], None] = lambda _: None,
) -> tuple[dict[str, str], dict[str, tuple[str, bytes]]]:
    if platform == "appsflyer":
        return {"AF识别码": await appsflyer.run_appsflyer_row(page, row, log=log)}, {}
    if platform == "applovin_max":
        return await applovin_max.run_max_row(page, row, ad_types=max_ad_types, log=log), {}
    if platform == "admob":
        return {"ADMOB_APP_ID": await admob.run_admob_row(page, row, log=log)}, {}
    if platform == "firebase":
        filename, raw_bytes = await firebase.run_firebase_row(page, row, project=firebase_project, log=log)
        return {}, {"Ad Firebase Key": (filename, raw_bytes)}
    raise ValueError(f"未知平台：{platform}")


async def run_batch(
    platforms: Sequence[str],
    input_excel: Path,
    output_excel: Path,
    profile_dir: Path,
    *,
    chrome_path: Path | None = None,
    firebase_project: str | None = None,
    max_ad_types: Sequence[str] = applovin_max.DEFAULT_AD_TYPES,
    headless: bool = False,
    stop_event: threading.Event | None = None,
    on_log: Callable[[str], None] | None = None,
    on_progress: Callable[[dict], None] | None = None,
    context_factory=None,
) -> BatchReport:
    """按输入表格逐行串联执行所选平台；单平台失败记录卡点后跳过继续，结束后输出完整异常汇总。"""
    if not platforms:
        raise ValueError("请至少勾选一个要执行的平台")
    unready = [p for p in platforms if not _MODULES[p].READY]
    if unready:
        raise NotImplementedError(f"以下平台暂不可执行：{', '.join(unready)}")

    selected_max_types = (
        applovin_max.normalize_ad_types(max_ad_types) if "applovin_max" in platforms else ()
    )

    def emit(message: str) -> None:
        line = f"[{datetime.now().strftime('%H:%M:%S')}] {message}"
        if on_log is not None:
            on_log(line)
        else:
            print(line, flush=True)

    def report_progress(payload: dict) -> None:
        if on_progress is not None:
            on_progress(payload)

    rows = load_rows(input_excel, platforms)
    workbook, col_map = prepare_output_workbook(
        input_excel,
        output_excel,
        platforms,
        max_ad_types=selected_max_types or applovin_max.DEFAULT_AD_TYPES,
    )
    mode_label = "无头静默模式" if headless else "有头复用模式"
    emit(f"已校验输入表：{input_excel.name}（共 {len(rows)} 行，{mode_label}），结果副本：{output_excel}")

    total_tasks = len(rows) * len(platforms)
    done_tasks = 0
    succeeded = 0
    failures: list[TaskFailure] = []
    stopped = False

    try:
        if not rows:
            emit("输入表无有效数据行，已生成结果副本。")
            return BatchReport(0, 0, (), False, output_excel)

        opener = (
            open_work_chrome(profile_dir, chrome_path=chrome_path, headless=headless)
            if context_factory is None
            else context_factory(profile_dir)
        )
        async with opener as context:
            pages: dict[str, Page] = {}
            for name in platforms:
                host = urlsplit(_MODULES[name].URL).netloc.lower()
                existing = next((p for p in context.pages if urlsplit(p.url).netloc.lower() == host), None)
                page = existing if existing is not None else await context.new_page()
                page.set_default_timeout(20000)
                pages[name] = page

            for row_idx, row in enumerate(rows, start=1):
                if stop_event is not None and stop_event.is_set():
                    stopped = True
                    emit("收到停止指令，已安全中止剩余任务。")
                    break
                for name in platforms:
                    if stop_event is not None and stop_event.is_set():
                        stopped = True
                        emit("收到停止指令，已安全中止剩余任务。")
                        break
                    current_ctx = f"第 {row.excel_row} 行 | 包名={row.package} | 平台={name}"
                    last_step = "开始"

                    def step_log(step: str) -> None:
                        nonlocal last_step
                        last_step = step
                        emit(f"[{current_ctx}] {step}")
                        report_progress(
                            {
                                "row_index": row_idx,
                                "total_rows": len(rows),
                                "excel_row": row.excel_row,
                                "package": row.package,
                                "platform": name,
                                "step": step,
                                "done_tasks": done_tasks,
                                "total_tasks": total_tasks,
                                "succeeded": succeeded,
                                "failed": len(failures),
                            }
                        )

                    step_log("开始")
                    try:
                        if not headless:
                            await pages[name].bring_to_front()
                        values, embed_files = await _run_one(
                            name,
                            pages[name],
                            row,
                            firebase_project=firebase_project,
                            max_ad_types=selected_max_types or applovin_max.DEFAULT_AD_TYPES,
                            log=step_log,
                        )
                        write_row_result(workbook, col_map, output_excel, row.excel_row, values, embed_files=embed_files)
                        summary = {**values, **{k: f"已嵌入附件({v[0]})" for k, v in embed_files.items()}}
                        succeeded += 1
                        emit(f"[{current_ctx}] 完成 -> {summary}")
                    except Exception as exc:
                        err_text = f"{type(exc).__name__}: {exc}"
                        failures.append(TaskFailure(row.excel_row, row.package, name, last_step, err_text))
                        emit(f"[{current_ctx} | 卡点={last_step}] 失败（跳过该平台继续）：{err_text}")
                    finally:
                        done_tasks += 1
                        report_progress(
                            {
                                "row_index": row_idx,
                                "total_rows": len(rows),
                                "excel_row": row.excel_row,
                                "package": row.package,
                                "platform": name,
                                "step": "已完成" if not failures or failures[-1].platform != name or failures[-1].excel_row != row.excel_row else f"跳过（{last_step}）",
                                "done_tasks": done_tasks,
                                "total_tasks": total_tasks,
                                "succeeded": succeeded,
                                "failed": len(failures),
                            }
                        )
                if stopped:
                    break

        emit(f"===== 执行汇总：成功 {succeeded}/{done_tasks}，失败 {len(failures)} =====")
        if failures:
            for item in failures:
                emit(
                    f"  [失败] 第 {item.excel_row} 行 | 包名={item.package} | "
                    f"平台={item.platform} | 卡点={item.step} | 原因={item.error}"
                )
        else:
            emit("全部所选平台均执行成功，无异常项。")
        return BatchReport(len(rows), succeeded, tuple(failures), stopped, output_excel)
    finally:
        workbook.close()


def _pick_excel_paths(input_excel: Path | None, output_excel: Path | None, platforms: Sequence[str]) -> tuple[Path, Path]:
    if input_excel is not None and output_excel is not None:
        return input_excel.expanduser().resolve(), output_excel.expanduser().resolve()

    from tkinter import Tk, filedialog

    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        if input_excel is None:
            selected = filedialog.askopenfilename(title="选择申报输入表格 (.xlsx)", filetypes=[("Excel", "*.xlsx")])
            if not selected:
                raise ValueError("已取消选择输入表格")
            input_excel = Path(selected)
        if output_excel is None:
            default_name = f"{input_excel.stem}-{'-'.join(platforms)}-结果.xlsx"
            saved = filedialog.asksaveasfilename(
                title="选择结果表格保存路径 (.xlsx)",
                initialdir=str(input_excel.parent),
                initialfile=default_name,
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
            )
            if not saved:
                raise ValueError("已取消选择结果保存路径")
            output_excel = Path(saved)
    finally:
        root.destroy()
    return input_excel.expanduser().resolve(), output_excel.expanduser().resolve()


def run_cli(description: str, *, fixed_platforms: tuple[str, ...] | None = None, argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=description)
    if fixed_platforms is None:
        parser.add_argument(
            "--platforms",
            default=",".join(ALL_PLATFORMS),
            help="按顺序串联的平台（逗号分隔，支持别名 af,max,admob,fb）",
        )
    parser.add_argument("--chrome-profile", default="default", help="工作环境名（如 4 / 5 / 账号A）")
    parser.add_argument("--list-profiles", action="store_true", help="列出本机已创建的工作环境及 Chrome 路径后退出")
    parser.add_argument("--open", action="store_true", help="打开零弹窗工作环境 Chrome（登录四平台后保持窗口可复用，关窗后可跑无头）")
    parser.add_argument("--login", action="store_true", help="用纯原生无调试模式打开该工作环境（仅在首次登录遇到风控时使用）")
    parser.add_argument("--headless", action="store_true", help="使用无头静默模式运行（需先关闭同环境的可见 Chrome 窗口）")
    parser.add_argument("--max-types", default="REWARD,INTER", help="MAX 广告位类型（逗号分隔：REWARD,INTER,BANNER）")
    parser.add_argument("--chrome-path", type=Path, help="手动指定本机 chrome.exe 路径（默认自动查 Windows 注册表）")
    parser.add_argument("--excel", type=Path, help="输入 .xlsx 路径；省略时弹窗选择")
    parser.add_argument("--output", type=Path, help="结果 .xlsx 保存路径；省略时弹窗另存为")
    parser.add_argument("--firebase-project", help="Firebase 目标项目 ID 或概览页 URL（省略时每次从首页进入第一个项目）")
    parser.add_argument("--export-template", type=Path, help="导出可填写的 14 列 Excel 模板示例到指定路径后退出")
    args = parser.parse_args(argv)

    loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
    try:
        if args.list_profiles:
            chrome = find_chrome_path(args.chrome_path)
            root = profiles_root_dir()
            profiles = list_profiles(root)
            print(f"本机 Chrome：{chrome}")
            print(f"工作环境目录：{root}（推荐运行 --chrome-profile <名称> --open 打开零弹窗窗口）")
            if profiles:
                for name in profiles:
                    print(f"  - {name}")
            else:
                print("  （尚未创建工作环境）")
            return 0

        if args.export_template is not None:
            saved = export_template(args.export_template)
            print(f"模板示例已导出：{saved}", flush=True)
            return 0

        profile_dir = resolve_profile_dir(args.chrome_profile)
        platforms = fixed_platforms if fixed_platforms is not None else parse_platforms(args.platforms)
        if args.open:
            launch_work_window(profile_dir, platforms, chrome_path=args.chrome_path, with_debug=True)
            return 0
        if args.login:
            launch_work_window(profile_dir, platforms, chrome_path=args.chrome_path, with_debug=False)
            return 0

        max_types = applovin_max.normalize_ad_types(args.max_types) if "applovin_max" in platforms else ()
        input_path, output_path = _pick_excel_paths(args.excel, args.output, platforms)
        report = asyncio.run(
            run_batch(
                platforms,
                input_path,
                output_path,
                profile_dir,
                chrome_path=args.chrome_path,
                firebase_project=args.firebase_project,
                max_ad_types=max_types or applovin_max.DEFAULT_AD_TYPES,
                headless=args.headless,
            ),
            loop_factory=loop_factory,
        )
    except Exception as exc:
        print(f"执行失败：{exc}", file=sys.stderr)
        return 1

    if report.failed_tasks:
        print(
            f"执行完成（含 {len(report.failed_tasks)} 项失败已跳过）：成功 {report.succeeded_tasks} 项，结果已保存至 {output_path}",
            flush=True,
        )
        return 1
    print(f"全部完成：共处理 {report.total_rows} 行（{report.succeeded_tasks} 项成功），结果已保存至 {output_path}", flush=True)
    return 0
