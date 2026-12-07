"""纯 Python 将文件作为标准 OLE Package 附件嵌入 .xlsx 单元格（无需本机安装 Office/WPS COM）。"""
from __future__ import annotations

import io
import math
import os
import re
import struct
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence
from xml.etree import ElementTree as ET

from PIL import Image, ImageDraw, ImageFont

_SECTOR = 512
_MINI_SECTOR = 64
_MINI_CUTOFF = 4096
_FREESECT = 0xFFFFFFFF
_ENDOFCHAIN = 0xFFFFFFFE
_FATSECT = 0xFFFFFFFD
_NOSTREAM = 0xFFFFFFFF

_CLSID_PACKAGE = bytes.fromhex("0c00030000000000c000000000000046")
_COMPOBJ_STREAM = bytes.fromhex(
    "0100feff030a0000ffffffff0c00030000000000c000000000000046"
    "0c0000004f4c45205061636b6167650000000000080000005061636b"
    "61676500f439b271000000000000000000000000"
)
_OBJINFO_STREAM = bytes.fromhex("000003000100")

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
_NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

_REL_TYPE_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
_REL_TYPE_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
_REL_TYPE_OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
_REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


@dataclass(frozen=True, slots=True)
class OleAttachment:
    excel_row: int  # 1-based
    col_idx: int  # 1-based
    filename: str
    payload: bytes


def _build_ole10_native(filename: str, payload: bytes) -> bytes:
    """构造 Windows Packager.dll 标准 \\x01Ole10Native 流（含 ANSI 与 UTF-16LE 字段）。"""
    safe_name = Path(filename).name
    fake_path = f"C:\\{safe_name}"
    label_ansi = safe_name.encode("ascii", errors="replace")
    path_ansi = fake_path.encode("ascii", errors="replace")

    body = bytearray()
    body += struct.pack("<H", 0x0002)
    body += label_ansi + b"\x00"
    body += path_ansi + b"\x00"
    body += struct.pack("<HH", 0x0000, 0x0003)
    body += struct.pack("<I", len(path_ansi) + 1) + path_ansi + b"\x00"
    body += struct.pack("<I", len(payload)) + payload
    body += struct.pack("<I", len(fake_path)) + fake_path.encode("utf-16-le")
    body += struct.pack("<I", len(safe_name)) + safe_name.encode("utf-16-le")
    body += struct.pack("<I", len(fake_path)) + fake_path.encode("utf-16-le")
    return struct.pack("<I", len(body)) + bytes(body)


def _dir_entry(
    name: str,
    obj_type: int,
    *,
    left: int = _NOSTREAM,
    right: int = _NOSTREAM,
    child: int = _NOSTREAM,
    clsid: bytes = b"\x00" * 16,
    start_sector: int = 0,
    size: int = 0,
) -> bytes:
    raw_name = (name + "\x00").encode("utf-16-le")
    buf = bytearray(128)
    buf[: len(raw_name)] = raw_name
    struct.pack_into("<HBBIII", buf, 64, len(raw_name), obj_type, 1, left, right, child)
    buf[80:96] = clsid
    struct.pack_into("<IQ", buf, 116, start_sector, size)
    return bytes(buf)


def build_ole_package(filename: str, payload: bytes) -> bytes:
    """构造标准 CFBF v3 OLE Package 二进制（\\x01CompObj + \\x03ObjInfo + \\x01Ole10Native）。"""
    streams = [
        ("\x01CompObj", _COMPOBJ_STREAM),
        ("\x03ObjInfo", _OBJINFO_STREAM),
        ("\x01Ole10Native", _build_ole10_native(filename, payload)),
    ]

    # 分配普通扇区（>= 4096B）与迷你流（< 4096B）
    mini_buf = bytearray()
    minifat: list[int] = []
    stream_meta: list[tuple[int, int]] = []  # (start_sector, byte_size)

    # Sector 0 预留给 Directory（4 个 128B 目录项）
    fat: list[int] = [_ENDOFCHAIN]
    sectors: list[bytes] = [b""]

    def alloc_sectors(raw: bytes) -> int:
        if not raw:
            return _ENDOFCHAIN
        start = len(sectors)
        count = math.ceil(len(raw) / _SECTOR)
        padded = raw.ljust(count * _SECTOR, b"\x00")
        for i in range(count):
            sectors.append(padded[i * _SECTOR : (i + 1) * _SECTOR])
            fat.append(start + i + 1 if i + 1 < count else _ENDOFCHAIN)
        return start

    for _name, raw in streams:
        if len(raw) < _MINI_CUTOFF:
            start_mini = len(minifat)
            count = max(1, math.ceil(len(raw) / _MINI_SECTOR))
            mini_buf.extend(raw.ljust(count * _MINI_SECTOR, b"\x00"))
            for i in range(count):
                minifat.append(start_mini + i + 1 if i + 1 < count else _ENDOFCHAIN)
            stream_meta.append((start_mini, len(raw)))
        else:
            start_sec = alloc_sectors(raw)
            stream_meta.append((start_sec, len(raw)))

    minifat_start = _ENDOFCHAIN
    minifat_count = 0
    if minifat:
        padded_mf = minifat + [_FREESECT] * ((-len(minifat)) % (_SECTOR // 4))
        minifat_bytes = struct.pack(f"<{len(padded_mf)}I", *padded_mf)
        minifat_start = alloc_sectors(minifat_bytes)
        minifat_count = len(minifat_bytes) // _SECTOR

    mini_stream_start = alloc_sectors(bytes(mini_buf)) if mini_buf else _ENDOFCHAIN

    # 填充 Directory 扇区（Root + 平衡红黑树：CompObj < ObjInfo < Ole10Native）
    dir_bytes = (
        _dir_entry("Root Entry", 5, child=2, clsid=_CLSID_PACKAGE, start_sector=mini_stream_start, size=len(mini_buf))
        + _dir_entry("\x01CompObj", 2, start_sector=stream_meta[0][0], size=stream_meta[0][1])
        + _dir_entry("\x03ObjInfo", 2, left=1, right=3, start_sector=stream_meta[1][0], size=stream_meta[1][1])
        + _dir_entry("\x01Ole10Native", 2, start_sector=stream_meta[2][0], size=stream_meta[2][1])
    )
    sectors[0] = dir_bytes

    # 分配 FAT 扇区并写入 DIFAT（单头最多 109 个 FAT 扇区，可覆盖 ~7MB 附件）
    fat_sectors: list[int] = []
    entries_per_fat = _SECTOR // 4
    while True:
        needed = math.ceil((len(fat) + len(fat_sectors)) / entries_per_fat)
        if len(fat_sectors) == needed:
            break
        fat_sectors.append(len(sectors))
        sectors.append(b"")
        fat.append(_FATSECT)
    if len(fat_sectors) > 109:
        raise ValueError("单个嵌入附件过大（超出基础 CFBF 大小限制）")

    padded_fat = fat + [_FREESECT] * (len(fat_sectors) * entries_per_fat - len(fat))
    for idx, sec_id in enumerate(fat_sectors):
        chunk = padded_fat[idx * entries_per_fat : (idx + 1) * entries_per_fat]
        sectors[sec_id] = struct.pack(f"<{entries_per_fat}I", *chunk)

    header = bytearray(_SECTOR)
    header[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into(
        "<HHHHHH",
        header,
        24,
        0x003E,  # minorVersion
        0x0003,  # majorVersion (v3)
        0xFFFE,  # little-endian
        9,  # sectorShift (512)
        6,  # miniSectorShift (64)
        0,
    )
    struct.pack_into(
        "<IIIIIIIII",
        header,
        40,
        0,  # numDirSectors (v3 = 0)
        len(fat_sectors),
        0,  # firstDirSector
        0,  # transactionSignature
        _MINI_CUTOFF,
        minifat_start,
        minifat_count,
        _ENDOFCHAIN,  # firstDifatSector
        0,  # numDifatSectors
    )
    difat = fat_sectors + [_FREESECT] * (109 - len(fat_sectors))
    struct.pack_into("<109I", header, 76, *difat)
    return bytes(header) + b"".join(sectors)


def _render_icon_png(filename: str) -> bytes:
    """绘制清晰的文件图标 PNG 供 Excel / WPS 单元格展示。"""
    w, h = 184, 42
    img = Image.new("RGBA", (w, h), (255, 255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((1, 1, w - 2, h - 2), radius=6, fill=(248, 250, 252, 255), outline=(203, 213, 225, 255), width=1)

    ext = Path(filename).suffix.lstrip(".").upper()[:5] or "FILE"
    badge_color = (37, 99, 235, 255) if ext == "JSON" else (217, 119, 6, 255)
    draw.rounded_rectangle((7, 7, 47, h - 8), radius=4, fill=badge_color)

    font_small = ImageFont.load_default()
    font_label = ImageFont.load_default()
    for font_path in (
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "segoeui.ttf",
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "msyh.ttc",
    ):
        if font_path.is_file():
            font_small = ImageFont.truetype(str(font_path), 10)
            font_label = ImageFont.truetype(str(font_path), 12)
            break

    draw.text((27, h // 2), ext, fill=(255, 255, 255, 255), font=font_small, anchor="mm")
    label = filename if len(filename) <= 22 else filename[:19] + "..."
    draw.text((55, h // 2), label, fill=(15, 23, 42, 255), font=font_label, anchor="lm")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _next_rid(rels_root: ET.Element) -> str:
    used = {
        int(m.group(1))
        for el in rels_root
        if (m := re.fullmatch(r"rId(\d+)", el.attrib.get("Id", "")))
    }
    n = 1
    while n in used:
        n += 1
    return f"rId{n}"


def _resolve_first_sheet_path(entries: dict[str, bytes]) -> str:
    wb_root = ET.fromstring(entries["xl/workbook.xml"])
    sheet = wb_root.find(f".//{{{_NS_MAIN}}}sheets/{{{_NS_MAIN}}}sheet")
    if sheet is None:
        return "xl/worksheets/sheet1.xml"
    rid = sheet.attrib.get(f"{{{_NS_REL}}}id")
    wb_rels = ET.fromstring(entries["xl/_rels/workbook.xml.rels"])
    for rel in wb_rels:
        if rel.attrib.get("Id") == rid:
            target = rel.attrib["Target"].lstrip("/")
            return target if target.startswith("xl/") else f"xl/{target}"
    return "xl/worksheets/sheet1.xml"


def _ensure_content_types(ct_bytes: bytes, drawing_part: str) -> bytes:
    ET.register_namespace("", _NS_CT)
    root = ET.fromstring(ct_bytes)
    existing_ext = {el.attrib.get("Extension", "").lower() for el in root.findall(f"{{{_NS_CT}}}Default")}
    for ext, ctype in (
        ("bin", "application/vnd.openxmlformats-officedocument.oleObject"),
        ("vml", "application/vnd.openxmlformats-officedocument.vmlDrawing"),
        ("png", "image/png"),
    ):
        if ext not in existing_ext:
            ET.SubElement(root, f"{{{_NS_CT}}}Default", {"Extension": ext, "ContentType": ctype})

    part_name = "/" + drawing_part.lstrip("/")
    existing_parts = {el.attrib.get("PartName") for el in root.findall(f"{{{_NS_CT}}}Override")}
    if part_name not in existing_parts:
        ET.SubElement(
            root,
            f"{{{_NS_CT}}}Override",
            {"PartName": part_name, "ContentType": "application/vnd.openxmlformats-officedocument.drawing+xml"},
        )
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def embed_ole_attachments(xlsx_path: Path, attachments: Sequence[OleAttachment]) -> None:
    """将多个附件以标准 OLE Package 形式嵌入第一张工作表的指定单元格并原子替换 .xlsx。"""
    if not attachments:
        return

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    sheet_path = _resolve_first_sheet_path(entries)
    sheet_name = Path(sheet_path).name
    sheet_rels_path = f"xl/worksheets/_rels/{sheet_name}.rels"

    ET.register_namespace("", _NS_PKG_REL)
    rels_root = (
        ET.fromstring(entries[sheet_rels_path])
        if sheet_rels_path in entries
        else ET.Element(f"{{{_NS_PKG_REL}}}Relationships")
    )

    # 复用已有 drawing 或新建 drawing1.xml
    drawing_rid = ""
    drawing_path = "xl/drawings/drawing1.xml"
    for rel in rels_root:
        if rel.attrib.get("Type") == _REL_TYPE_DRAWING:
            drawing_rid = rel.attrib["Id"]
            target = rel.attrib["Target"]
            drawing_path = (
                f"xl/{target[3:]}" if target.startswith("../") else target.lstrip("/")
            )
            break
    if not drawing_rid:
        drawing_rid = _next_rid(rels_root)
        ET.SubElement(
            rels_root,
            f"{{{_NS_PKG_REL}}}Relationship",
            {"Id": drawing_rid, "Type": _REL_TYPE_DRAWING, "Target": "../drawings/drawing1.xml"},
        )

    vml_path = "xl/drawings/vmlDrawing1.vml"
    vml_rels_path = "xl/drawings/_rels/vmlDrawing1.vml.rels"
    vml_rid = ""
    for rel in rels_root:
        if rel.attrib.get("Type") == _REL_TYPE_VML:
            vml_rid = rel.attrib["Id"]
            break
    if not vml_rid:
        vml_rid = _next_rid(rels_root)
        ET.SubElement(
            rels_root,
            f"{{{_NS_PKG_REL}}}Relationship",
            {"Id": vml_rid, "Type": _REL_TYPE_VML, "Target": "../drawings/vmlDrawing1.vml"},
        )

    vml_rels_root = ET.Element(f"{{{_NS_PKG_REL}}}Relationships")
    ole_xml_items: list[str] = []
    vml_shapes: list[str] = []
    drawing_anchors: list[str] = []

    for idx, att in enumerate(attachments, start=1):
        shape_id = 1024 + idx
        c0 = att.col_idx - 1
        r0 = att.excel_row - 1
        bin_name = f"oleObject{idx}.bin"
        img_name = f"oleIcon{idx}.png"

        entries[f"xl/embeddings/{bin_name}"] = build_ole_package(att.filename, att.payload)
        entries[f"xl/media/{img_name}"] = _render_icon_png(att.filename)

        ole_rid = _next_rid(rels_root)
        ET.SubElement(
            rels_root,
            f"{{{_NS_PKG_REL}}}Relationship",
            {"Id": ole_rid, "Type": _REL_TYPE_OLE, "Target": f"../embeddings/{bin_name}"},
        )
        img_rid = _next_rid(rels_root)
        ET.SubElement(
            rels_root,
            f"{{{_NS_PKG_REL}}}Relationship",
            {"Id": img_rid, "Type": _REL_TYPE_IMAGE, "Target": f"../media/{img_name}"},
        )
        vml_img_rid = f"rId{idx}"
        ET.SubElement(
            vml_rels_root,
            f"{{{_NS_PKG_REL}}}Relationship",
            {"Id": vml_img_rid, "Type": _REL_TYPE_IMAGE, "Target": f"../media/{img_name}"},
        )

        # 锚定在单元格内部（184x42 px ≈ 1752600x400050 EMU）
        ole_xml_items.append(
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}">'
            f'<mc:Choice Requires="x14">'
            f'<oleObject progId="Package" shapeId="{shape_id}" r:id="{ole_rid}">'
            f'<objectPr defaultSize="0" r:id="{img_rid}">'
            f'<anchor moveWithCells="1">'
            f"<from><xdr:col>{c0}</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>28575</xdr:rowOff></from>"
            f"<to><xdr:col>{c0}</xdr:col><xdr:colOff>1790700</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>428625</xdr:rowOff></to>"
            f"</anchor></objectPr></oleObject>"
            f"</mc:Choice>"
            f'<mc:Fallback><oleObject progId="Package" shapeId="{shape_id}" r:id="{ole_rid}"/></mc:Fallback>'
            f"</mc:AlternateContent>"
        )
        vml_shapes.append(
            f'<v:shape id="_x0000_s{shape_id}" o:spt="75" type="#_x0000_t75" '
            f'style="position:absolute;width:138pt;height:31.5pt;" o:ole="t" '
            f'fillcolor="window [65]" filled="t" o:preferrelative="t" stroked="f" coordsize="21600,21600">'
            f'<v:imagedata o:relid="{vml_img_rid}" o:title=""/>'
            f'<o:lock v:ext="edit" aspectratio="t"/>'
            f'<x:ClientData ObjectType="Pict"><x:SizeWithCells/>'
            f"<x:Anchor>{c0}, 4, {r0}, 3, {c0}, 188, {r0}, 45</x:Anchor>"
            f"<x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape>"
        )
        drawing_anchors.append(
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}">'
            f'<mc:Choice xmlns:a14="{_NS_A14}" Requires="a14">'
            f'<xdr:twoCellAnchor editAs="oneCell">'
            f"<xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>28575</xdr:rowOff></xdr:from>"
            f"<xdr:to><xdr:col>{c0}</xdr:col><xdr:colOff>1790700</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>428625</xdr:rowOff></xdr:to>"
            f'<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{shape_id}" name="Object {idx}" hidden="1">'
            f'<a:extLst><a:ext uri="{{63B3BB69-23CF-44E3-9099-C40C66FF867C}}">'
            f'<a14:compatExt spid="_x0000_s{shape_id}"/></a:ext></a:extLst>'
            f"</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr>"
            f'<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>'
            f"<xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>"
        )

    # 写入/合并 drawing1.xml
    if drawing_path in entries:
        existing_dr = entries[drawing_path].decode("utf-8")
        merged_dr = existing_dr.replace("</xdr:wsDr>", "".join(drawing_anchors) + "</xdr:wsDr>")
        entries[drawing_path] = merged_dr.encode("utf-8")
    else:
        entries[drawing_path] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<xdr:wsDr xmlns:xdr="{_NS_XDR}" xmlns:r="{_NS_REL}" xmlns:a="{_NS_A}">'
            + "".join(drawing_anchors)
            + "</xdr:wsDr>"
        ).encode("utf-8")

    # 写入 vmlDrawing1.vml 与其 rels
    entries[vml_path] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel">'
        '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
        '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
        'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
        '<v:stroke joinstyle="miter"/>'
        '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
        '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
        + "".join(vml_shapes)
        + "</xml>"
    ).encode("utf-8")
    entries[vml_rels_path] = ET.tostring(vml_rels_root, encoding="utf-8", xml_declaration=True)
    entries[sheet_rels_path] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)
    entries["[Content_Types].xml"] = _ensure_content_types(entries["[Content_Types].xml"], drawing_path)

    # 按 OOXML schema 严格顺序注入 sheet1.xml：<drawing> -> <legacyDrawing> -> <oleObjects>
    sheet_xml = entries[sheet_path].decode("utf-8")
    for prefix, uri in (("r", _NS_REL), ("xdr", _NS_XDR), ("x14", _NS_X14), ("mc", _NS_MC)):
        if f'xmlns:{prefix}="' not in sheet_xml:
            sheet_xml = sheet_xml.replace("<worksheet ", f'<worksheet xmlns:{prefix}="{uri}" ', 1)

    sheet_xml = re.sub(r"<legacyDrawing\b[^>]*/>", "", sheet_xml)
    sheet_xml = re.sub(r"<oleObjects\b.*?</oleObjects>", "", sheet_xml, flags=re.DOTALL)

    has_drawing = re.search(r"<drawing\b[^>]*/>", sheet_xml) is not None
    tail_block = ("" if has_drawing else f'<drawing r:id="{drawing_rid}"/>') + f'<legacyDrawing r:id="{vml_rid}"/>' + f"<oleObjects>{''.join(ole_xml_items)}</oleObjects>"

    if has_drawing:
        sheet_xml = re.sub(r"(<drawing\b[^>]*/>)", r"\1" + tail_block, sheet_xml, count=1)
    else:
        insert_before = re.search(r"<(?:controls|webPublishItems|tableParts|extLst)\b|</worksheet>", sheet_xml)
        pos = insert_before.start() if insert_before else sheet_xml.rfind("</worksheet>")
        sheet_xml = sheet_xml[:pos] + tail_block + sheet_xml[pos:]
    entries[sheet_path] = sheet_xml.encode("utf-8")

    with tempfile.NamedTemporaryFile(dir=xlsx_path.parent, suffix=".xlsx", delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        os.replace(temp_path, xlsx_path)
    finally:
        temp_path.unlink(missing_ok=True)
