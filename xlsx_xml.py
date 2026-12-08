from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any, Iterable
import copy
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"x": NS_MAIN, "r": NS_REL_DOC, "p": NS_REL_PKG}
ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL_DOC)


class XlsxError(Exception):
    pass


def _open_xlsx(data: bytes) -> zipfile.ZipFile:
    try:
        return zipfile.ZipFile(BytesIO(data), "r")
    except zipfile.BadZipFile as exc:
        raise XlsxError("这不是可识别的 xlsx 文件，文件可能已损坏。") from exc


def _source_bytes(source: str | Path | bytes) -> bytes:
    if isinstance(source, bytes):
        return source
    return Path(source).read_bytes()


def _normalize_target(base: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base, target))


def _sheet_paths(zf: zipfile.ZipFile) -> dict[str, str]:
    try:
        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    except KeyError as exc:
        raise XlsxError("这不是可识别的 xlsx 文件。") from exc

    rel_map: dict[str, str] = {}
    for rel in rels.findall(f"{{{NS_REL_PKG}}}Relationship"):
        rid = rel.attrib.get("Id", "")
        target = rel.attrib.get("Target", "")
        if rid and target:
            rel_map[rid] = _normalize_target("xl", target)

    result: dict[str, str] = {}
    sheets = workbook.find(f"{{{NS_MAIN}}}sheets")
    if sheets is None:
        return result
    for sheet in sheets:
        name = sheet.attrib.get("name", "")
        rid = sheet.attrib.get(f"{{{NS_REL_DOC}}}id", "")
        if name and rid in rel_map:
            result[name] = rel_map[rid]
    return result


def sheet_names(source: str | Path | bytes) -> list[str]:
    data = _source_bytes(source)
    with _open_xlsx(data) as zf:
        try:
            return list(_sheet_paths(zf).keys())
        except ET.ParseError as exc:
            raise XlsxError("xlsx 文件结构已损坏，无法读取工作表。") from exc


def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    values: list[str] = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        pieces: list[str] = []
        t = si.find(f"{{{NS_MAIN}}}t")
        if t is not None and t.text is not None:
            pieces.append(t.text)
        for run in si.findall(f"{{{NS_MAIN}}}r"):
            rt = run.find(f"{{{NS_MAIN}}}t")
            if rt is not None and rt.text is not None:
                pieces.append(rt.text)
        values.append("".join(pieces))
    return values


def _cell_value(cell: ET.Element, shared: list[str]) -> Any:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        inline = cell.find(f"{{{NS_MAIN}}}is")
        if inline is None:
            return ""
        pieces: list[str] = []
        t = inline.find(f"{{{NS_MAIN}}}t")
        if t is not None and t.text is not None:
            pieces.append(t.text)
        for run in inline.findall(f"{{{NS_MAIN}}}r"):
            rt = run.find(f"{{{NS_MAIN}}}t")
            if rt is not None and rt.text is not None:
                pieces.append(rt.text)
        return "".join(pieces)

    v = cell.find(f"{{{NS_MAIN}}}v")
    if v is None or v.text is None:
        return None
    text = v.text
    if cell_type == "s":
        try:
            return shared[int(text)]
        except (ValueError, IndexError):
            return text
    if cell_type in ("str", "e"):
        return text
    if cell_type == "b":
        return text == "1"
    try:
        number = float(text)
        if number.is_integer():
            return int(number)
        return number
    except ValueError:
        return text


def _col_index_from_ref(ref: str) -> int:
    match = re.match(r"([A-Z]+)", ref.upper())
    if not match:
        return 0
    n = 0
    for char in match.group(1):
        n = n * 26 + ord(char) - 64
    return n - 1


def read_sheet_rows(source: str | Path | bytes, sheet_name: str | None = None) -> list[list[Any]]:
    data = _source_bytes(source)
    with _open_xlsx(data) as zf:
        try:
            paths = _sheet_paths(zf)
        except ET.ParseError as exc:
            raise XlsxError("xlsx 文件结构已损坏，无法读取工作表。") from exc
        if not paths:
            raise XlsxError("工作簿中没有工作表。")
        if sheet_name is None:
            sheet_name = next(iter(paths))
        if sheet_name not in paths:
            raise XlsxError(f"找不到工作表“{sheet_name}”。")
        shared = _shared_strings(zf)
        try:
            root = ET.fromstring(zf.read(paths[sheet_name]))
        except (ET.ParseError, KeyError) as exc:
            raise XlsxError(f"工作表“{sheet_name}”结构已损坏。") from exc
        sheet_data = root.find(f"{{{NS_MAIN}}}sheetData")
        if sheet_data is None:
            return []

        rows_out: list[list[Any]] = []
        current_row = 1
        for row in sheet_data.findall(f"{{{NS_MAIN}}}row"):
            row_number = int(row.attrib.get("r", current_row))
            while current_row < row_number:
                rows_out.append([])
                current_row += 1
            row_values: dict[int, Any] = {}
            max_col = -1
            for cell in row.findall(f"{{{NS_MAIN}}}c"):
                ref = cell.attrib.get("r", "A1")
                col_idx = _col_index_from_ref(ref)
                row_values[col_idx] = _cell_value(cell, shared)
                max_col = max(max_col, col_idx)
            if max_col < 0:
                rows_out.append([])
            else:
                values = [None] * (max_col + 1)
                for idx, value in row_values.items():
                    values[idx] = value
                rows_out.append(values)
            current_row = row_number + 1
        return rows_out


def records_from_sheet(source: str | Path | bytes, sheet_name: str, required_headers: Iterable[str] = ()) -> list[dict[str, Any]]:
    rows = read_sheet_rows(source, sheet_name)
    if not rows:
        return []
    headers = [str(v).strip() if v is not None else "" for v in rows[0]]
    missing = [h for h in required_headers if h not in headers]
    if missing:
        raise XlsxError("缺少必要字段：" + "、".join(missing))
    records: list[dict[str, Any]] = []
    for values in rows[1:]:
        padded = values + [None] * max(0, len(headers) - len(values))
        records.append({headers[i]: padded[i] for i in range(len(headers)) if headers[i]})
    return records


def _row_number_from_ref(ref: str) -> int:
    match = re.search(r"(\d+)$", ref)
    return int(match.group(1)) if match else 1


def _cell_sort_key(ref: str) -> int:
    return _col_index_from_ref(ref)


def _get_or_create_row(sheet_data: ET.Element, row_number: int) -> ET.Element:
    rows = list(sheet_data.findall(f"{{{NS_MAIN}}}row"))
    for row in rows:
        if int(row.attrib.get("r", "0")) == row_number:
            return row
    new_row = ET.Element(f"{{{NS_MAIN}}}row", {"r": str(row_number)})
    inserted = False
    for idx, row in enumerate(rows):
        if int(row.attrib.get("r", "0")) > row_number:
            sheet_data.insert(idx, new_row)
            inserted = True
            break
    if not inserted:
        sheet_data.append(new_row)
    return new_row


def _get_or_create_cell(row: ET.Element, ref: str) -> ET.Element:
    cells = list(row.findall(f"{{{NS_MAIN}}}c"))
    for cell in cells:
        if cell.attrib.get("r") == ref:
            return cell
    new_cell = ET.Element(f"{{{NS_MAIN}}}c", {"r": ref})
    key = _cell_sort_key(ref)
    inserted = False
    for idx, cell in enumerate(cells):
        if _cell_sort_key(cell.attrib.get("r", "A1")) > key:
            row.insert(idx, new_cell)
            inserted = True
            break
    if not inserted:
        row.append(new_cell)
    return new_cell


def _set_cell(cell: ET.Element, value: Any) -> None:
    # 保留样式 s / 单元格引用 r，只替换内容。
    for child in list(cell):
        if child.tag in {
            f"{{{NS_MAIN}}}f",
            f"{{{NS_MAIN}}}v",
            f"{{{NS_MAIN}}}is",
        }:
            cell.remove(child)
    cell.attrib.pop("t", None)

    if value is None or value == "":
        return
    if isinstance(value, bool):
        cell.attrib["t"] = "b"
        v = ET.SubElement(cell, f"{{{NS_MAIN}}}v")
        v.text = "1" if value else "0"
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        v = ET.SubElement(cell, f"{{{NS_MAIN}}}v")
        v.text = str(value)
    else:
        cell.attrib["t"] = "inlineStr"
        is_node = ET.SubElement(cell, f"{{{NS_MAIN}}}is")
        t = ET.SubElement(is_node, f"{{{NS_MAIN}}}t")
        text = str(value)
        if text.startswith(" ") or text.endswith(" "):
            t.attrib["{http://www.w3.org/XML/1998/namespace}space"] = "preserve"
        t.text = text


def _strip_wps_cell_images(zin: zipfile.ZipFile, replacements: dict[str, bytes], skip: set[str]) -> None:
    """移除模板中旧的 WPS 单元格图片资源。

    转换结果会把材料图片位置清空，并用标准 drawing 写入新的产品图；
    因此旧 cellimages 既无显示价值又会让输出文件膨胀到几十 MB。
    """
    rels_path = "xl/_rels/cellimages.xml.rels"
    cellimages_path = "xl/cellimages.xml"

    if rels_path in zin.namelist():
        try:
            rel_root = ET.fromstring(zin.read(rels_path))
            for rel in rel_root.findall(f"{{{NS_REL_PKG}}}Relationship"):
                target = rel.attrib.get("Target", "")
                if target:
                    skip.add(_normalize_target("xl", target))
        except ET.ParseError:
            pass
    skip.update({rels_path, cellimages_path})

    workbook_rels_path = "xl/_rels/workbook.xml.rels"
    if workbook_rels_path in zin.namelist():
        root = ET.fromstring(zin.read(workbook_rels_path))
        changed = False
        for rel in list(root.findall(f"{{{NS_REL_PKG}}}Relationship")):
            if "cellImage" in rel.attrib.get("Type", ""):
                root.remove(rel)
                changed = True
        if changed:
            replacements[workbook_rels_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    content_types_path = "[Content_Types].xml"
    if content_types_path in zin.namelist():
        root = ET.fromstring(zin.read(content_types_path))
        changed = False
        for node in list(root):
            if node.tag == f"{{{NS_CT}}}Override" and node.attrib.get("PartName") == "/xl/cellimages.xml":
                root.remove(node)
                changed = True
            # 某些 WPS 导出模板会写入无效的 image/.jpg；旧 cellimages 移除后可安全删除。
            if (node.tag == f"{{{NS_CT}}}Default"
                    and node.attrib.get("Extension", "").lower() == "jpg"
                    and node.attrib.get("ContentType", "").lower() != "image/jpeg"):
                root.remove(node)
                changed = True
        if changed:
            replacements[content_types_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)


def patch_workbook(template_path: str | Path, output_path: str | Path, sheet_name: str,
                   updates: dict[str, Any], strip_cell_images: bool = True) -> Path:
    """复制模板并只改指定单元格；可同时清理旧 WPS cellimages 资源。"""
    template_path = Path(template_path)
    output_path = Path(output_path)
    if not template_path.exists():
        raise XlsxError(f"找不到模板：{template_path}")

    raw = template_path.read_bytes()
    with _open_xlsx(raw) as zin:
        try:
            paths = _sheet_paths(zin)
        except ET.ParseError as exc:
            raise XlsxError("模板文件结构已损坏，无法读取工作表。") from exc
        if sheet_name not in paths:
            raise XlsxError(f"模板中找不到工作表“{sheet_name}”。")
        target_sheet = paths[sheet_name]
        try:
            root = ET.fromstring(zin.read(target_sheet))
        except (ET.ParseError, KeyError) as exc:
            raise XlsxError(f"模板工作表“{sheet_name}”结构已损坏。") from exc
        sheet_data = root.find(f"{{{NS_MAIN}}}sheetData")
        if sheet_data is None:
            raise XlsxError("模板工作表缺少 sheetData。")

        for ref, value in updates.items():
            row_number = _row_number_from_ref(ref)
            row = _get_or_create_row(sheet_data, row_number)
            cell = _get_or_create_cell(row, ref.upper())
            _set_cell(cell, value)

        replacements: dict[str, bytes] = {
            target_sheet: ET.tostring(root, encoding="utf-8", xml_declaration=True)
        }
        skip: set[str] = set()
        if strip_cell_images:
            _strip_wps_cell_images(zin, replacements, skip)
        # Some WPS templates use the invalid MIME image/.jpg. Preserve media,
        # but normalize its declaration so standard OOXML readers can open it.
        ct_path = '[Content_Types].xml'
        ct = ET.fromstring(replacements.get(ct_path, zin.read(ct_path)))
        changed = False
        for node in ct:
            if node.get('Extension', '').lower() in ('jpg', 'jpeg') and node.get('ContentType') == 'image/.jpg':
                node.set('ContentType', 'image/jpeg')
                changed = True
        # OPC readers expect the content-types document's default namespace.
        ET.register_namespace('', NS_CT)
        replacements[ct_path] = ET.tostring(ct, encoding='utf-8', xml_declaration=True)
        ET.register_namespace('', NS_MAIN)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in skip:
                    continue
                data = replacements.get(info.filename, zin.read(info.filename))
                new_info = copy.copy(info)
                zout.writestr(new_info, data)
    return output_path
