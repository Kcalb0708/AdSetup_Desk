"""pywebview 桌面端壳程序：连接前端工作台与四平台自动化调度引擎。"""
from __future__ import annotations

import asyncio
import ctypes
import json
import os
import subprocess
import sys
import threading
from ctypes import wintypes
from pathlib import Path
from typing import Any

import webview

from ad_shenbao.excel_io import export_template, load_rows
from ad_shenbao.platforms import applovin_max
from ad_shenbao.runner import (
    ALL_PLATFORMS,
    find_chrome_path,
    launch_work_window,
    list_profiles,
    profiles_root_dir,
    resolve_profile_dir,
    run_batch,
)


def _resource_path(rel_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return (base / rel_path).resolve()


def _settings_file() -> Path:
    return profiles_root_dir().parent / "ui_settings.json"


def _load_settings() -> dict[str, Any]:
    path = _settings_file()
    defaults: dict[str, Any] = {
        "profile": "default",
        "headless": False,
        "platforms": list(ALL_PLATFORMS),
        "max_ad_types": list(applovin_max.DEFAULT_AD_TYPES),
        "firebase_project": "",
    }
    if not path.is_file():
        return defaults
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            defaults.update(data)
    except Exception:
        pass
    return defaults


def _save_settings(data: dict[str, Any]) -> None:
    path = _settings_file()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _set_windows_clipboard(text: str) -> None:
    if sys.platform != "win32":
        return
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.OpenClipboard.restype = wintypes.BOOL
    user32.EmptyClipboard.argtypes = []
    user32.EmptyClipboard.restype = wintypes.BOOL
    user32.SetClipboardData.argtypes = [wintypes.UINT, ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    user32.CloseClipboard.argtypes = []
    user32.CloseClipboard.restype = wintypes.BOOL
    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.restype = wintypes.BOOL

    encoded = (text + "\x00").encode("utf-16-le")
    hglobal = kernel32.GlobalAlloc(0x0002, len(encoded))
    ptr = kernel32.GlobalLock(hglobal)
    ctypes.memmove(ptr, encoded, len(encoded))
    kernel32.GlobalUnlock(hglobal)
    if user32.OpenClipboard(None):
        try:
            user32.EmptyClipboard()
            user32.SetClipboardData(13, hglobal)
        finally:
            user32.CloseClipboard()


class DesktopApi:
    """暴露给前端页面的同步/异步桥接 API（内部状态统一以下划线开头，避免被 pywebview 递归序列化）。"""

    def __init__(self) -> None:
        self._window: webview.Window | None = None
        self._stop_event = threading.Event()
        self._worker: threading.Thread | None = None

    def _set_window(self, window: webview.Window) -> None:
        self._window = window

    def _push(self, fn_name: str, payload: Any) -> None:
        if self._window is None:
            return
        try:
            self._window.evaluate_js(f"window.{fn_name}({json.dumps(payload, ensure_ascii=False)})")
        except Exception:
            pass

    def get_initial_state(self) -> dict[str, Any]:
        chrome_ok = False
        chrome_detail = ""
        try:
            chrome_detail = str(find_chrome_path())
            chrome_ok = True
        except Exception as exc:
            chrome_detail = str(exc)
        return {
            "profiles": list_profiles(),
            "chrome_ok": chrome_ok,
            "chrome_detail": chrome_detail,
            "settings": _load_settings(),
        }

    def list_profiles(self) -> dict[str, Any]:
        return {"profiles": list_profiles()}

    def create_profile(self, name: str) -> dict[str, Any]:
        try:
            target = resolve_profile_dir(name)
            target.mkdir(parents=True, exist_ok=True)
            return {"ok": True, "profiles": list_profiles()}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def save_settings(self, settings: dict[str, Any]) -> dict[str, Any]:
        _save_settings(settings)
        return {"ok": True}

    def open_login_chrome(self, profile_name: str, platforms: list[str]) -> dict[str, Any]:
        try:
            profile_dir = resolve_profile_dir(profile_name)
            msg = launch_work_window(profile_dir, platforms or list(ALL_PLATFORMS), with_debug=True)
            return {"ok": True, "message": msg}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def export_template_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "窗口未就绪"}
        selected = self._window.create_file_dialog(
            webview.FileDialog.SAVE,
            save_filename="四平台广告申报模板.xlsx",
            file_types=("Excel 表格 (*.xlsx)",),
        )
        if not selected:
            return {"ok": False, "error": ""}
        path_str = selected[0] if isinstance(selected, (list, tuple)) else str(selected)
        try:
            saved = export_template(Path(path_str))
            return {"ok": True, "path": str(saved)}
        except Exception as exc:
            return {"ok": False, "error": f"导出失败：{exc}"}

    def pick_input_excel(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False}
        selected = self._window.create_file_dialog(
            webview.FileDialog.OPEN,
            allow_multiple=False,
            file_types=("Excel 表格 (*.xlsx)",),
        )
        if not selected:
            return {"ok": False}
        in_path = Path(selected[0]).resolve()
        suggested = in_path.parent / f"{in_path.stem}-申报结果.xlsx"
        return {"ok": True, "input_path": str(in_path), "suggested_output": str(suggested)}

    def pick_output_excel(self, input_path_str: str = "") -> dict[str, Any]:
        if self._window is None:
            return {"ok": False}
        in_path = Path(input_path_str).resolve() if input_path_str else Path.home()
        init_dir = str(in_path.parent if in_path.is_file() else in_path)
        default_name = f"{in_path.stem}-申报结果.xlsx" if in_path.is_file() else "四平台申报结果.xlsx"
        selected = self._window.create_file_dialog(
            webview.FileDialog.SAVE,
            directory=init_dir,
            save_filename=default_name,
            file_types=("Excel 表格 (*.xlsx)",),
        )
        if not selected:
            return {"ok": False}
        out_str = selected[0] if isinstance(selected, (list, tuple)) else str(selected)
        out_path = Path(out_str)
        if out_path.suffix.lower() != ".xlsx":
            out_path = out_path.with_suffix(".xlsx")
        return {"ok": True, "output_path": str(out_path.resolve())}

    def preview_excel(self, excel_path_str: str, platforms: list[str]) -> dict[str, Any]:
        try:
            chosen = tuple(platforms) if platforms else ALL_PLATFORMS
            rows = load_rows(Path(excel_path_str), chosen)
            return {
                "ok": True,
                "row_count": len(rows),
                "android": sum(1 for r in rows if r.channel == "android"),
                "ios": sum(1 for r in rows if r.channel == "ios"),
                "fireos": sum(1 for r in rows if r.channel == "fireos"),
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def start_batch(self, payload: dict[str, Any]) -> dict[str, Any]:
        if self._worker is not None and self._worker.is_alive():
            return {"ok": False, "error": "当前已有申报任务正在运行"}
        try:
            profile_dir = resolve_profile_dir(str(payload.get("profile") or "default"))
            platforms = tuple(payload.get("platforms") or ())
            if not platforms:
                raise ValueError("请至少勾选一个要执行的平台")
            input_excel = Path(str(payload.get("input_excel") or "")).expanduser().resolve()
            output_excel = Path(str(payload.get("output_excel") or "")).expanduser().resolve()
            if not input_excel.is_file():
                raise FileNotFoundError(f"输入表格不存在：{input_excel}")
            max_types = (
                applovin_max.normalize_ad_types(payload.get("max_ad_types") or ())
                if "applovin_max" in platforms
                else ()
            )
            firebase_project = str(payload.get("firebase_project") or "").strip() or None
            headless = bool(payload.get("headless"))
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

        self._stop_event.clear()

        def worker() -> None:
            loop_factory = asyncio.ProactorEventLoop if sys.platform == "win32" else None
            try:
                report = asyncio.run(
                    run_batch(
                        platforms,
                        input_excel,
                        output_excel,
                        profile_dir,
                        firebase_project=firebase_project,
                        max_ad_types=max_types or applovin_max.DEFAULT_AD_TYPES,
                        headless=headless,
                        stop_event=self._stop_event,
                        on_log=lambda line: self._push("__onLog", line),
                        on_progress=lambda p: self._push("__onProgress", p),
                    ),
                    loop_factory=loop_factory,
                )
                self._push(
                    "__onFinished",
                    {
                        "total_rows": report.total_rows,
                        "succeeded_tasks": report.succeeded_tasks,
                        "stopped": report.stopped,
                        "output_excel": str(report.output_excel),
                        "failed_tasks": [
                            {
                                "excel_row": f.excel_row,
                                "package": f.package,
                                "platform": f.platform,
                                "step": f.step,
                                "error": f.error,
                            }
                            for f in report.failed_tasks
                        ],
                    },
                )
            except Exception as exc:
                self._push("__onFinished", {"fatal_error": f"{type(exc).__name__}: {exc}"})

        self._worker = threading.Thread(target=worker, daemon=True)
        self._worker.start()
        return {"ok": True}

    def stop_batch(self) -> dict[str, Any]:
        self._stop_event.set()
        return {"ok": True}

    def copy_text(self, text: str) -> dict[str, Any]:
        _set_windows_clipboard(text)
        return {"ok": True}

    def open_result_file(self, path_str: str) -> dict[str, Any]:
        target = Path(path_str)
        if target.is_file() and sys.platform == "win32":
            os.startfile(str(target))
            return {"ok": True}
        return {"ok": False}

    def open_result_folder(self, path_str: str) -> dict[str, Any]:
        target = Path(path_str)
        if sys.platform == "win32":
            if target.is_file():
                subprocess.Popen(["explorer", "/select,", str(target)])
            elif target.parent.is_dir():
                os.startfile(str(target.parent))
            return {"ok": True}
        return {"ok": False}


def launch_desktop() -> None:
    api = DesktopApi()
    html_file = _resource_path("ad_shenbao/ui/index.html")
    window = webview.create_window(
        "四平台广告自动申报",
        url=html_file.as_uri(),
        js_api=api,
        width=1180,
        height=820,
        min_size=(920, 640),
        background_color="#F4F6F9",
    )
    api._set_window(window)
    webview.start(gui="edgechromium" if sys.platform == "win32" else None, debug=False)
