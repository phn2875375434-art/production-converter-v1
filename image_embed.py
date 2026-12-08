from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Iterable
import copy
import math
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET

from PIL import Image, ImageOps

from xlsx_xml import XlsxError, _sheet_paths, NS_MAIN, NS_REL_DOC, NS_REL_PKG, NS_CT

NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
EMU_PER_PIXEL = 9525

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL_DOC)
ET.register_namespace("xdr", NS_XDR)
ET.register_namespace("a", NS_A)


def _xml_bytes(root: ET.Element, default_ns: str | None = None) -> bytes:
    if default_ns:
        ET.register_namespace("", default_ns)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


@dataclass
class ImagePlacement:
    image_bytes: bytes
    base_col_1based: int
    image_label_row: int
    name: str = "产品图"
    row_1based: int | None = None
    col_span: int = 8
    padding: float = 10.0
    move_and_size: bool = False
    max_size_px: float | None = None


def _sheet_rels_path(sheet_path: str) -> str:
    folder, filename = posixpath.split(sheet_path)
    return posixpath.join(folder, "_rels", filename + ".rels")


def _drawing_rels_path(drawing_path: str) -> str:
    folder, filename = posixpath.split(drawing_path)
    return posixpath.join(folder, "_rels", filename + ".rels")


def _next_rid(root: ET.Element) -> str:
    used: set[int] = set()
    for rel in root.findall(f"{{{NS_REL_PKG}}}Relationship"):
        match = re.fullmatch(r"rId(\d+)", rel.attrib.get("Id", ""))
        if match:
            used.add(int(match.group(1)))
    n = 1
    while n in used:
        n += 1
    return f"rId{n}"


def _next_drawing_path(existing_names: set[str]) -> str:
    n = 1
    while f"xl/drawings/drawing{n}.xml" in existing_names:
        n += 1
    return f"xl/drawings/drawing{n}.xml"


def _col_widths_px(sheet_root: ET.Element) -> tuple[dict[int, float], float]:
    sf = sheet_root.find(f"{{{NS_MAIN}}}sheetFormatPr")
    default_width = float(sf.attrib.get("defaultColWidth", "8.43")) if sf is not None else 8.43
    widths: dict[int, float] = {}
    cols = sheet_root.find(f"{{{NS_MAIN}}}cols")
    if cols is not None:
        for col in cols.findall(f"{{{NS_MAIN}}}col"):
            start = int(col.attrib.get("min", "1"))
            end = int(col.attrib.get("max", str(start)))
            width = float(col.attrib.get("width", str(default_width)))
            for idx in range(start, end + 1):
                widths[idx] = width

    def to_px(width: float) -> float:
        # Excel/WPS 列宽到像素的常用近似，足够用于图片居中。
        return max(1.0, width * 7.0 + 5.0)

    return {k: to_px(v) for k, v in widths.items()}, to_px(default_width)


def _row_heights_px(sheet_root: ET.Element) -> tuple[dict[int, float], float]:
    sf = sheet_root.find(f"{{{NS_MAIN}}}sheetFormatPr")
    default_height_pt = float(sf.attrib.get("defaultRowHeight", "15")) if sf is not None else 15.0
    heights: dict[int, float] = {}
    sheet_data = sheet_root.find(f"{{{NS_MAIN}}}sheetData")
    if sheet_data is not None:
        for row in sheet_data.findall(f"{{{NS_MAIN}}}row"):
            r = int(row.attrib.get("r", "0"))
            if not r:
                continue
            h = float(row.attrib.get("ht", str(default_height_pt)))
            heights[r] = h * 96.0 / 72.0
    return heights, default_height_pt * 96.0 / 72.0


def _choose_image_row(label_row: int, row_heights: dict[int, float], default_row_px: float) -> tuple[int, float]:
    # 模板的产品图片区位于“图片”标签后的数行内；选其中最高的一行作为大图片区。
    candidates = range(label_row + 1, label_row + 5)
    best_row = label_row + 1
    best_height = row_heights.get(best_row, default_row_px)
    for row in candidates:
        h = row_heights.get(row, default_row_px)
        if h > best_height:
            best_row, best_height = row, h
    return best_row, best_height


def _prepare_image(raw: bytes, max_side: int = 1600) -> tuple[bytes, int, int]:
    try:
        with Image.open(BytesIO(raw)) as src:
            src = ImageOps.exif_transpose(src)
            src.load()
            if src.mode not in ("RGB", "L"):
                bg = Image.new("RGB", src.size, "white")
                if "A" in src.getbands():
                    bg.paste(src, mask=src.getchannel("A"))
                else:
                    bg.paste(src.convert("RGB"))
                image = bg
            else:
                image = src.convert("RGB")
            image.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
            width, height = image.size
            out = BytesIO()
            image.save(out, format="JPEG", quality=88, optimize=True)
            return out.getvalue(), width, height
    except Exception as exc:
        raise XlsxError(f"产品图片无法读取：{exc}") from exc


def _fit_size(src_w: int, src_h: int, box_w: float, box_h: float) -> tuple[float, float]:
    if src_w <= 0 or src_h <= 0:
        return max(1.0, box_w), max(1.0, box_h)
    scale = min(box_w / src_w, box_h / src_h)
    scale = max(scale, 0.01)
    return src_w * scale, src_h * scale


def _add_picture_anchor(drawing_root: ET.Element, rel_id: str, pic_id: int,
                        base_col_1based: int, image_row_1based: int,
                        slot_width_px: float, row_height_px: float,
                        image_width_px: float, image_height_px: float,
                        name: str, padding: float = 10.0, move_and_size: bool = False) -> None:
    xoff = max(padding, (slot_width_px - image_width_px) / 2.0)
    yoff = max(padding, (row_height_px - image_height_px) / 2.0)

    anchor = ET.SubElement(drawing_root, f"{{{NS_XDR}}}{'twoCellAnchor' if move_and_size else 'oneCellAnchor'}",
                          {'editAs':'twoCell'} if move_and_size else {})
    frm = ET.SubElement(anchor, f"{{{NS_XDR}}}from")
    ET.SubElement(frm, f"{{{NS_XDR}}}col").text = str(base_col_1based - 1)
    ET.SubElement(frm, f"{{{NS_XDR}}}colOff").text = str(int(round(xoff * EMU_PER_PIXEL)))
    ET.SubElement(frm, f"{{{NS_XDR}}}row").text = str(image_row_1based - 1)
    ET.SubElement(frm, f"{{{NS_XDR}}}rowOff").text = str(int(round(yoff * EMU_PER_PIXEL)))
    if move_and_size:
        to = ET.SubElement(anchor, f'{{{NS_XDR}}}to')
        ET.SubElement(to, f'{{{NS_XDR}}}col').text = str(base_col_1based - 1)
        ET.SubElement(to, f'{{{NS_XDR}}}colOff').text = str(int(round((xoff + image_width_px) * EMU_PER_PIXEL)))
        ET.SubElement(to, f'{{{NS_XDR}}}row').text = str(image_row_1based - 1)
        ET.SubElement(to, f'{{{NS_XDR}}}rowOff').text = str(int(round((yoff + image_height_px) * EMU_PER_PIXEL)))
    else:
        ET.SubElement(anchor, f"{{{NS_XDR}}}ext", {
            "cx": str(int(round(image_width_px * EMU_PER_PIXEL))),
            "cy": str(int(round(image_height_px * EMU_PER_PIXEL))),
        })

    pic = ET.SubElement(anchor, f"{{{NS_XDR}}}pic")
    nv = ET.SubElement(pic, f"{{{NS_XDR}}}nvPicPr")
    ET.SubElement(nv, f"{{{NS_XDR}}}cNvPr", {"id": str(pic_id), "name": f"{name}_{pic_id}"})
    cnv = ET.SubElement(nv, f"{{{NS_XDR}}}cNvPicPr")
    ET.SubElement(cnv, f"{{{NS_A}}}picLocks", {"noChangeAspect": "1"})

    blip_fill = ET.SubElement(pic, f"{{{NS_XDR}}}blipFill")
    ET.SubElement(blip_fill, f"{{{NS_A}}}blip", {f"{{{NS_REL_DOC}}}embed": rel_id})
    stretch = ET.SubElement(blip_fill, f"{{{NS_A}}}stretch")
    ET.SubElement(stretch, f"{{{NS_A}}}fillRect")

    sppr = ET.SubElement(pic, f"{{{NS_XDR}}}spPr")
    transform = ET.SubElement(sppr, f'{{{NS_A}}}xfrm')
    ET.SubElement(transform, f'{{{NS_A}}}off', {'x':'0', 'y':'0'})
    ET.SubElement(transform, f'{{{NS_A}}}ext', {
        'cx':str(int(round(image_width_px * EMU_PER_PIXEL))),
        'cy':str(int(round(image_height_px * EMU_PER_PIXEL)))})
    ET.SubElement(sppr, f"{{{NS_A}}}prstGeom", {"prst": "rect"})
    ET.SubElement(anchor, f"{{{NS_XDR}}}clientData")


def embed_product_images(xlsx_path: str | Path, sheet_name: str,
                         placements: Iterable[ImagePlacement], checkpoint=None) -> int:
    placements = [p for p in placements if p.image_bytes]
    if not placements:
        return 0

    xlsx_path = Path(xlsx_path)
    raw = xlsx_path.read_bytes()
    with zipfile.ZipFile(BytesIO(raw), "r") as zin:
        names = set(zin.namelist())
        paths = _sheet_paths(zin)
        if sheet_name not in paths:
            raise XlsxError(f"找不到工作表“{sheet_name}”。")
        sheet_path = paths[sheet_name]
        sheet_root = ET.fromstring(zin.read(sheet_path))
        col_widths, default_col_px = _col_widths_px(sheet_root)
        row_heights, default_row_px = _row_heights_px(sheet_root)

        sheet_rels_path = _sheet_rels_path(sheet_path)
        if sheet_rels_path in names:
            sheet_rels_root = ET.fromstring(zin.read(sheet_rels_path))
        else:
            sheet_rels_root = ET.Element(f"{{{NS_REL_PKG}}}Relationships")

        drawing_rel = None
        for rel in sheet_rels_root.findall(f"{{{NS_REL_PKG}}}Relationship"):
            if rel.attrib.get("Type", "").endswith("/drawing"):
                drawing_rel = rel
                break

        if drawing_rel is not None:
            target = drawing_rel.attrib.get("Target", "")
            drawing_path = posixpath.normpath(posixpath.join(posixpath.dirname(sheet_path), target))
            if drawing_path.startswith("../") or drawing_path.startswith("/"):
                drawing_path = target.lstrip("/")
            if drawing_path not in names:
                # 兼容绝对 Target=/xl/drawings/drawing1.xml
                drawing_path = target.lstrip("/")
            drawing_root = ET.fromstring(zin.read(drawing_path)) if drawing_path in names else ET.Element(f"{{{NS_XDR}}}wsDr")
        else:
            drawing_path = _next_drawing_path(names)
            drawing_root = ET.Element(f"{{{NS_XDR}}}wsDr")
            rid = _next_rid(sheet_rels_root)
            drawing_rel = ET.SubElement(sheet_rels_root, f"{{{NS_REL_PKG}}}Relationship", {
                "Id": rid,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
                "Target": posixpath.relpath(drawing_path, posixpath.dirname(sheet_path)),
            })
            # worksheet 里追加 drawing 引用。
            ET.SubElement(sheet_root, f"{{{NS_MAIN}}}drawing", {f"{{{NS_REL_DOC}}}id": rid})

        drawing_rels_path = _drawing_rels_path(drawing_path)
        if drawing_rels_path in names:
            drawing_rels_root = ET.fromstring(zin.read(drawing_rels_path))
        else:
            drawing_rels_root = ET.Element(f"{{{NS_REL_PKG}}}Relationships")

        # 非可视图片 ID 从已有 anchor 后继续递增。
        pic_ids = []
        for node in drawing_root.iter(f"{{{NS_XDR}}}cNvPr"):
            try:
                pic_ids.append(int(node.attrib.get("id", "0")))
            except ValueError:
                pass
        next_pic_id = max(pic_ids, default=0) + 1

        replacements: dict[str, bytes] = {}
        additions: dict[str, bytes] = {}
        added = 0

        for idx, placement in enumerate(placements, start=1):
            if checkpoint:
                checkpoint()
            try:
                image_bytes, src_w, src_h = _prepare_image(placement.image_bytes)
            except XlsxError:
                continue

            media_num = 1
            while f"xl/media/product_{media_num}.jpg" in names or f"xl/media/product_{media_num}.jpg" in additions:
                media_num += 1
            media_path = f"xl/media/product_{media_num}.jpg"
            rel_id = _next_rid(drawing_rels_root)
            ET.SubElement(drawing_rels_root, f"{{{NS_REL_PKG}}}Relationship", {
                "Id": rel_id,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                "Target": posixpath.relpath(media_path, posixpath.dirname(drawing_path)),
            })

            slot_width_px = sum(col_widths.get(c, default_col_px) for c in range(placement.base_col_1based, placement.base_col_1based + placement.col_span))
            if placement.row_1based is not None:
                image_row = placement.row_1based
                row_height_px = row_heights.get(image_row, default_row_px)
            else:
                image_row, row_height_px = _choose_image_row(placement.image_label_row, row_heights, default_row_px)
            box_w = max(1.0, slot_width_px - placement.padding * 2)
            box_h = max(1.0, row_height_px - placement.padding * 2)
            if placement.max_size_px is not None:
                box_w = min(box_w, placement.max_size_px)
                box_h = min(box_h, placement.max_size_px)
            display_w, display_h = _fit_size(src_w, src_h, box_w, box_h)

            _add_picture_anchor(
                drawing_root, rel_id, next_pic_id,
                placement.base_col_1based, image_row,
                slot_width_px, row_height_px,
                display_w, display_h, placement.name, placement.padding, placement.move_and_size,
            )
            next_pic_id += 1
            additions[media_path] = image_bytes
            names.add(media_path)
            added += 1

        if not added:
            return 0

        replacements[sheet_path] = _xml_bytes(sheet_root, NS_MAIN)
        replacements[sheet_rels_path] = _xml_bytes(sheet_rels_root, NS_REL_PKG)
        # drawing 本身使用 xdr/a/r 前缀，不设置默认命名空间。
        ET.register_namespace("xdr", NS_XDR)
        ET.register_namespace("a", NS_A)
        ET.register_namespace("r", NS_REL_DOC)
        replacements[drawing_path] = ET.tostring(drawing_root, encoding="utf-8", xml_declaration=True)
        replacements[drawing_rels_path] = _xml_bytes(drawing_rels_root, NS_REL_PKG)

        # Content Types：增加 jpg 默认类型、drawing override。
        ct_path = "[Content_Types].xml"
        ct_root = ET.fromstring(zin.read(ct_path))
        has_jpg = any(n.tag == f"{{{NS_CT}}}Default" and n.attrib.get("Extension", "").lower() == "jpg" for n in ct_root)
        if not has_jpg:
            ET.SubElement(ct_root, f"{{{NS_CT}}}Default", {"Extension": "jpg", "ContentType": "image/jpeg"})
        drawing_part = "/" + drawing_path
        has_drawing = any(n.tag == f"{{{NS_CT}}}Override" and n.attrib.get("PartName") == drawing_part for n in ct_root)
        if not has_drawing:
            ET.SubElement(ct_root, f"{{{NS_CT}}}Override", {
                "PartName": drawing_part,
                "ContentType": "application/vnd.openxmlformats-officedocument.drawing+xml",
            })
        replacements[ct_path] = _xml_bytes(ct_root, NS_CT)

        # The caller owns this staging workbook. Avoid an untracked .tmp file
        # on cancellation/write failure; publication is handled by converter.
        buffer = BytesIO()
        with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in additions:
                    continue
                if info.filename in replacements:
                    data = replacements[info.filename]
                else:
                    data = zin.read(info.filename)
                new_info = copy.copy(info)
                zout.writestr(new_info, data)
            # 新增的 rel/drawing 文件可能原 zip 不存在。
            for name, data in replacements.items():
                if name not in names:
                    zout.writestr(name, data)
            for name, data in additions.items():
                zout.writestr(name, data)
        if checkpoint:
            checkpoint()
        xlsx_path.write_bytes(buffer.getvalue())
    return added
