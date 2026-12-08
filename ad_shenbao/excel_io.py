"""Excel 入口单次校验、原表副本按行回填与模板示例导出。"""
from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Literal, Sequence
from weakref import WeakKeyDictionary

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from ad_shenbao.ole_embed import OleAttachment, embed_ole_attachments

_WORKBOOK_ATTACHMENTS: WeakKeyDictionary[Workbook, dict[tuple[int, int], OleAttachment]] = WeakKeyDictionary()

Channel = Literal["android", "ios", "fireos"]
MANUAL_COLUMNS = ("广告变现源", "隐私链接", "用户条款")
MAX_KEY_COLUMNS = ("Apploving  SDK Key", "Ad Review Key")

MAX_AD_TYPE_COLUMNS: dict[str, str] = {
    "REWARD": "REWARD Ad Unit ID",
    "INTER": "INTER Ad Unit ID",
    "BANNER": "banner Ad Unit ID",
}

PLATFORM_OUTPUT_COLUMNS: dict[str, tuple[str, ...]] = {
    "appsflyer": ("AF识别码",),
    "applovin_max": ("REWARD Ad Unit ID", "INTER Ad Unit ID", "banner Ad Unit ID"),
    "admob": ("ADMOB_APP_ID",),
    "firebase": ("Ad Firebase Key",),
}

TEMPLATE_COLUMNS: tuple[str, ...] = (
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
)

_TEMPLATE_COL_WIDTHS: tuple[float, ...] = (
    26.0, 38.0, 10.0, 18.0, 23.0, 17.0, 22.0, 21.0, 21.0, 22.0, 28.0, 14.0, 24.0, 24.0
)


@dataclass(frozen=True, slots=True)
class AppRow:
    """入口校验完成后的单行申报数据，供各平台直接使用。"""

    excel_row: int
    app_name: str
    package: str
    channel: Channel


def _save_atomic(
    workbook: Workbook,
    output_path: Path,
    attachments: Sequence[OleAttachment] = (),
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output_path.parent, suffix=".xlsx", delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        workbook.save(temp_path)
        if attachments:
            embed_ole_attachments(temp_path, attachments)
        os.replace(temp_path, output_path)
    finally:
        temp_path.unlink(missing_ok=True)


def load_rows(excel_path: Path, platforms: Sequence[str]) -> list[AppRow]:
    """边界单次读表并完成字段与渠道校验；失败在开浏览器前直接抛错。"""
    admob_only = tuple(platforms) == ("admob",)
    required_headers = ("包名", "渠道") if admob_only else ("应用名", "包名", "渠道")
    allowed_channels = {"android", "ios", "fireos"} if tuple(platforms) == ("applovin_max",) else {"android", "ios"}

    wb = load_workbook(excel_path, read_only=True, data_only=True)
    try:
        rows_iter = iter(wb.worksheets[0].values)
        headers = [str(v or "").strip() for v in next(rows_iter, ())]
        for name in required_headers:
            if headers.count(name) != 1:
                raise ValueError(f"第一张工作表需要唯一列：{name}")

        pkg_idx = headers.index("包名")
        ch_idx = headers.index("渠道")
        name_idx = headers.index("应用名") if "应用名" in headers else None

        result: list[AppRow] = []
        for excel_row, values in enumerate(rows_iter, start=2):
            if not values or all(v is None or str(v).strip() == "" for v in values):
                continue

            package = str(values[pkg_idx]).strip() if pkg_idx < len(values) and values[pkg_idx] is not None else ""
            raw_channel = str(values[ch_idx]).strip() if ch_idx < len(values) and values[ch_idx] is not None else ""
            app_name = (
                str(values[name_idx]).strip()
                if name_idx is not None and name_idx < len(values) and values[name_idx] is not None
                else ""
            )

            # AdMob 独跑沿用 admob .gz 语义：空包名跳过
            if admob_only and not package:
                continue

            if not package:
                raise ValueError(f"第 {excel_row} 行缺少「包名」")
            if not admob_only and not app_name:
                raise ValueError(f"第 {excel_row} 行缺少「应用名」")

            channel = raw_channel.lower()
            if channel not in allowed_channels:
                allowed_text = " / ".join(sorted(allowed_channels))
                raise ValueError(f"第 {excel_row} 行「渠道」={raw_channel!r} 不支持，当前需要：{allowed_text}")

            result.append(AppRow(excel_row=excel_row, app_name=app_name, package=package, channel=channel))  # type: ignore[arg-type]
        return result
    finally:
        wb.close()


def prepare_output_workbook(
    input_path: Path,
    output_path: Path,
    platforms: Sequence[str],
    *,
    max_ad_types: Sequence[str] = ("REWARD", "INTER"),
    rows: Sequence[AppRow] = (),
    fill_values: dict[str, str] | None = None,
) -> tuple[Workbook, dict[str, int]]:
    """基于输入表生成结果副本，保留全部原有列并在末尾追加缺失的输出列。"""
    if input_path.resolve() == output_path.resolve():
        raise ValueError("结果保存路径不能与输入表格相同，请指定新的 .xlsx 路径")
    output_columns: list[str] = []
    for platform in platforms:
        cols = (
            (*MAX_KEY_COLUMNS, *(MAX_AD_TYPE_COLUMNS[t] for t in max_ad_types))
            if platform == "applovin_max"
            else PLATFORM_OUTPUT_COLUMNS[platform]
        )
        for col in cols:
            if col not in output_columns:
                output_columns.append(col)

    manual = {key: fill_values[key].strip() for key in MANUAL_COLUMNS if fill_values and fill_values.get(key, "").strip()}
    output_columns.extend(manual)
    wb = load_workbook(input_path)
    ws = wb.worksheets[0]

    # 定位现有非空表头列（1-based）
    col_map: dict[str, int] = {}
    last_non_empty_col = 0
    for col_idx in range(1, ws.max_column + 1):
        raw = ws.cell(row=1, column=col_idx).value
        text = str(raw).strip() if raw is not None else ""
        if text:
            last_non_empty_col = col_idx
            col_map.setdefault(text, col_idx)

    for col_name in output_columns:
        if col_name not in col_map:
            last_non_empty_col += 1
            ws.cell(row=1, column=last_non_empty_col, value=col_name)
            col_map[col_name] = last_non_empty_col

    for row in rows:
        for key, value in manual.items():
            cell = ws.cell(row=row.excel_row, column=col_map[key], value=value)
            cell.data_type = "s"

    # 开浏览器前即落盘一次，确保目标路径可写且未占用
    _save_atomic(wb, output_path)
    return wb, col_map


def write_row_result(
    workbook: Workbook,
    col_map: dict[str, int],
    output_path: Path,
    excel_row: int,
    values: dict[str, str],
    *,
    embed_files: dict[str, Path | tuple[str, bytes]] | None = None,
) -> None:
    """按原表物理行号回填新参数（强制文本格式）及嵌入文件附件，并原子保存。"""
    ws = workbook.worksheets[0]
    for key, val in values.items():
        cell = ws.cell(row=excel_row, column=col_map[key], value=val)
        cell.data_type = "s"

    store = _WORKBOOK_ATTACHMENTS.get(workbook)
    if embed_files:
        if store is None:
            store = {}
            _WORKBOOK_ATTACHMENTS[workbook] = store
        for key, source in embed_files.items():
            col_idx = col_map[key]
            ws.cell(row=excel_row, column=col_idx, value=None)
            cur_height = ws.row_dimensions[excel_row].height or 0
            if cur_height < 38:
                ws.row_dimensions[excel_row].height = 38
            col_letter = get_column_letter(col_idx)
            cur_width = ws.column_dimensions[col_letter].width or 0
            if cur_width < 28:
                ws.column_dimensions[col_letter].width = 28
            filename, payload = (
                (source.name, source.read_bytes()) if isinstance(source, Path) else source
            )
            store[(excel_row, col_idx)] = OleAttachment(
                excel_row=excel_row,
                col_idx=col_idx,
                filename=filename,
                payload=payload,
            )

    attachments = list(store.values()) if store else ()
    _save_atomic(workbook, output_path, attachments)


def export_template(output_path: Path) -> Path:
    """导出可供用户填写的标准申报模板示例。"""
    target = output_path.expanduser().resolve()
    if target.suffix.lower() != ".xlsx":
        target = target.with_suffix(".xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "申报表"
    ws.append(list(TEMPLATE_COLUMNS))
    header_fill = PatternFill(fill_type="solid", start_color="FF22354C", end_color="FF22354C")
    header_font = Font(name="宋体", size=11, bold=True, color="FFFFFFFF")
    header_align = Alignment(vertical="center")
    ws.row_dimensions[1].height = 24
    for col_idx, width in enumerate(_TEMPLATE_COL_WIDTHS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    empty_rest = [""] * (len(TEMPLATE_COLUMNS) - 3)
    ws.append(["示例应用 Android", "com.example.demo.android", "android", *empty_rest])
    ws.append(["示例应用 iOS", "com.example.demo.ios", "ios", *empty_rest])
    ws.freeze_panes = "A2"

    dv = DataValidation(type="list", formula1='"android,ios,fireos"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C2:C500")

    guide = wb.create_sheet("填写说明")
    guide.append(["列名", "填写方", "说明"])
    guide.append(["应用名", "用户填写", "App 名称（MAX 广告单元名 / 其他平台应用名）"])
    guide.append(["包名", "用户填写", "Android 包名或 iOS Bundle ID"])
    guide.append(["渠道", "用户填写", "android / ios（仅 MAX 独跑支持 fireos）"])
    guide.append(["AF识别码", "自动回填", "AppsFlyer Dev Key"])
    guide.append(["Apploving  SDK Key", "自动回填", "MAX 账号 SDK Key"])
    guide.append(["Ad Review Key", "自动回填", "MAX 账号 Ad Review Key"])
    guide.append(["REWARD Ad Unit ID", "自动回填", "AppLovin MAX Rewarded 激励视频广告单元 ID"])
    guide.append(["INTER Ad Unit ID", "自动回填", "AppLovin MAX Interstitial 插屏广告单元 ID"])
    guide.append(["banner Ad Unit ID", "自动回填", "AppLovin MAX Banner 横幅广告单元 ID（勾选 Banner 时回填）"])
    guide.append(["ADMOB_APP_ID", "自动回填", "AdMob App ID（ca-app-pub-xxx~yyy）"])
    guide.append(["Ad Firebase Key", "自动回填", "Firebase 配置文件附件（已嵌入表格，双击图标可打开/保存）"])
    guide.append(["广告变现源", "按需填写/保留", "广告变现源备注"])
    guide.append(["隐私链接", "按需填写/保留", "隐私政策链接"])
    guide.append(["用户条款", "按需填写/保留", "用户条款链接"])

    try:
        _save_atomic(wb, target)
    finally:
        wb.close()
    return target
