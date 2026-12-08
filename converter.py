from __future__ import annotations

from collections import Counter, OrderedDict
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Iterable
import math
import re
import uuid

from catalog import ProductCatalog
from image_embed import ImagePlacement, embed_product_images
from xlsx_xml import XlsxError, patch_workbook, read_sheet_rows, records_from_sheet

SOURCE_SHEET_NAME = "生产订单用料表"
TEMPLATE_SHEET_NAME = "Sheet1"
MAX_MATERIAL_LINES = 14

COLOR_RULES = [
    ("白+KC金", "KC金"),
    ("白+白K", "白K"),
    ("KC金", "KC金"),
    ("白K", "白K"),
    ("仿金", "仿金"),
    ("古银", "古银"),
    ("银色", "银色"),
    ("透明", "透明"),
    ("白色", "白色"),
    ("黑色", "黑色"),
    ("真金", "真金"),
]


@dataclass
class MaterialLine:
    material_name: str
    material_name_full: str
    quantity: str | float | int | None
    unit_count: float | int | str | None
    total_use: float | int | str | None
    material_source: str = ""
    material_code: str = ""


@dataclass
class ProductionOrder:
    order_no: str
    sku: str
    quantity: int | float | None
    color: str
    lines: list[MaterialLine]
    order_date: str = ""
    expected_date: str = ""
    page_no: int = 1
    page_count: int = 1
    usage_source: str = ""


@dataclass(frozen=True)
class TemplateSlot:
    order_row: int
    base_col: str
    image_label_row: int


@dataclass
class GenerationResult:
    files: list[Path]
    selected_count: int
    images_inserted: int = 0
    images_missing: int = 0
    material_images_inserted: int = 0
    material_images_missing: int = 0
    page_count: int = 0
    summary_file: Path | None = None
    correction_file: Path | None = None
    summary_images_inserted: int = 0
    summary_images_missing: int = 0
    warnings: list[str] = field(default_factory=list)


class ConversionError(Exception):
    pass


class GenerationCancelled(ConversionError):
    pass


def paginate_orders(orders):
    pages = []
    for order in orders:
        count = max(1, math.ceil(len(order.lines) / MAX_MATERIAL_LINES))
        for page in range(count):
            lines = [replace(line) for line in order.lines[page * MAX_MATERIAL_LINES:(page + 1) * MAX_MATERIAL_LINES]]
            if lines:
                lines[0].material_name = lines[0].material_name_full
            pages.append(replace(order, lines=lines, page_no=page + 1, page_count=count))
    return pages


def _to_float(value: Any) -> float | None:
    if value is None or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _clean_number(value: float) -> int | float:
    if math.isclose(value, round(value), abs_tol=1e-9):
        return int(round(value))
    return round(value, 6)


def _format_cm(meters: float) -> str:
    cm = meters * 100
    if math.isclose(cm, round(cm), abs_tol=1e-9):
        text = str(int(round(cm)))
    else:
        text = f"{cm:.2f}".rstrip("0").rstrip(".")
    return f"{text}CM"


def _extract_row_color(bom_text: str, sku: str) -> str | None:
    text = (bom_text or "").strip()
    prefix = f"{sku}-"
    if sku and text.startswith(prefix):
        text = text[len(prefix):]
    head = text[:14]
    for keyword, normalized in COLOR_RULES:
        if head.startswith(keyword) or keyword in head:
            return normalized
    return None


def _main_color(rows: list[dict[str, Any]], sku: str) -> str:
    colors: list[str] = []
    for row in rows:
        color = _extract_row_color(str(row.get("BOM明细") or ""), sku)
        if color:
            colors.append(color)
    if not colors:
        return ""
    counts = Counter(colors)
    max_count = max(counts.values())
    return next(color for color in colors if counts[color] == max_count)


def _order_sku(rows: list[dict[str, Any]], order_no: str) -> str:
    """Return the single non-empty SKU used by an order, rejecting mixed data."""
    values = list(dict.fromkeys(
        str(row.get("货号") or "").strip()
        for row in rows
        if str(row.get("货号") or "").strip()
    ))
    if len(values) > 1:
        raise ConversionError(f"{order_no} 包含多个货号：{'、'.join(values)}。请先检查钉钉导出数据。")
    return values[0] if values else ""


def _order_quantity(rows: list[dict[str, Any]], order_no: str) -> int | float | None:
    """Return a consistent order quantity instead of silently trusting the first row."""
    values: list[int | float] = []
    for row in rows:
        raw = row.get("订单数量")
        if raw is None or str(raw).strip() == "":
            continue
        number = _to_float(raw)
        if number is None or not math.isfinite(number):
            raise ConversionError(f"{order_no} 的订单数量无法识别：{raw}。")
        cleaned = _clean_number(number)
        if cleaned not in values:
            values.append(cleaned)
    if len(values) > 1:
        text = "、".join(str(value) for value in values)
        raise ConversionError(f"{order_no} 包含多个订单数量：{text}。请先检查钉钉导出数据。")
    return values[0] if values else None


def read_source_orders(source_path: str | Path) -> OrderedDict[str, list[dict[str, Any]]]:
    source_path = Path(source_path)
    if not source_path.exists():
        raise ConversionError(f"找不到钉钉导出文件：{source_path}")
    required = {"生产单号", "货号", "订单数量", "BOM明细", "材料别名", "物料编号", "单件用量", "单位"}
    try:
        records = records_from_sheet(source_path, SOURCE_SHEET_NAME, required)
    except XlsxError as exc:
        raise ConversionError(str(exc)) from exc

    orders: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for row in records:
        order_no = str(row.get("生产单号") or "").strip()
        if not order_no:
            continue
        orders.setdefault(order_no, []).append(row)
    return orders


def transform_order(rows: list[dict[str, Any]]) -> ProductionOrder:
    rows = [row for row in rows if str(row.get('材料类别') or '').strip() != '工费']
    if not rows:
        raise ConversionError("生产单没有 BOM 数据。")
    first = rows[0]
    order_no = str(first.get("生产单号") or "").strip()
    sku = _order_sku(rows, order_no)
    quantity = _order_quantity(rows, order_no)
    color = _main_color(rows, sku)

    groups: OrderedDict[tuple[Any, ...], dict[str, Any]] = OrderedDict()
    for row in rows:
        alias = str(row.get("材料别名") or "").strip()
        bom = str(row.get("BOM明细") or "").strip()
        material_code = str(row.get("物料编号") or "").strip()
        unit = str(row.get("单位") or "").strip()
        use = _to_float(row.get("单件用量"))
        name = alias or bom
        identity = row.get('_identity') or material_code or name

        if unit.lower() == "m" and use is not None:
            key = ("m", identity, round(use, 9))
            groups.setdefault(key, {"kind": "m", "name": name, "code": material_code, "length_m": use, "count": 0})
            groups[key]["count"] += 1
        elif unit == "个" and use is not None:
            key = ("piece", identity)
            groups.setdefault(key, {"kind": "piece", "name": name, "code": material_code, "per_count": 0.0})
            groups[key]["per_count"] += use
        else:
            # 特殊/未完善 BOM 保留原样，不做过度猜测。
            key = ("other", identity, unit, use, len(groups))
            groups[key] = {"kind": "other", "name": name, "code": material_code, "unit": unit, "raw_use": use}

    lines: list[MaterialLine] = []
    previous_full_name: str | None = None
    for group in groups.values():
        full_name = group["name"]
        display_name = full_name if full_name != previous_full_name else ""
        previous_full_name = full_name

        if group["kind"] == "m":
            strip_count = int(group["count"])
            total = quantity * strip_count if quantity is not None else None
            lines.append(MaterialLine(
                display_name, full_name, _format_cm(float(group["length_m"])), strip_count,
                _clean_number(float(total)) if total is not None else None,
                material_code=group["code"],
            ))
        elif group["kind"] == "piece":
            per_count = _clean_number(float(group["per_count"]))
            total = quantity * per_count if quantity is not None else None
            lines.append(MaterialLine(
                display_name, full_name, None, per_count,
                _clean_number(float(total)) if total is not None else None,
                material_code=group["code"],
            ))
        else:
            raw = group.get("raw_use")
            lines.append(MaterialLine(
                display_name, full_name,
                _clean_number(raw) if isinstance(raw, float) else raw,
                None, None, material_code=group["code"],
            ))

    return ProductionOrder(order_no, sku, quantity, color, lines)


def _order_sort_key(order_no: str) -> tuple:
    parts = re.split(r"(\d+)", order_no)
    return tuple(int(p) if p.isdigit() else p for p in parts)


def analyze_source(source_path: str | Path) -> list[ProductionOrder]:
    from import_workflow import load_import
    return load_import(source_path).select_orders()


def _col_to_num(col: str) -> int:
    number = 0
    for c in col.upper():
        number = number * 26 + ord(c) - 64
    return number


def _col_letter(number: int) -> str:
    text = ""
    while number:
        number, rem = divmod(number - 1, 26)
        text = chr(65 + rem) + text
    return text


def _cell(row: int, col: int) -> str:
    return f"{_col_letter(col)}{row}"


def detect_template_slots(template_path: str | Path) -> list[TemplateSlot]:
    """按模板里的“生产单号”和“图片”标签自动识别三组左右生产单位置。"""
    try:
        rows = read_sheet_rows(template_path, TEMPLATE_SHEET_NAME)
    except XlsxError as exc:
        raise ConversionError(str(exc)) from exc

    order_rows: list[int] = []
    image_rows: list[int] = []
    for row_no, values in enumerate(rows, start=1):
        left = str(values[1]).strip() if len(values) > 1 and values[1] is not None else ""
        right = str(values[10]).strip() if len(values) > 10 and values[10] is not None else ""
        if left == "生产单号" and right == "生产单号":
            order_rows.append(row_no)
        if left == "图片" and right == "图片":
            image_rows.append(row_no)

    if not order_rows:
        raise ConversionError("无法从模板识别“生产单号”位置，请确认选择的是生产部生产单模板。")

    slots: list[TemplateSlot] = []
    for idx, order_row in enumerate(order_rows):
        next_order = order_rows[idx + 1] if idx + 1 < len(order_rows) else 10**9
        image_row = next((r for r in image_rows if order_row < r < next_order), order_row + 17)
        slots.extend([
            TemplateSlot(order_row, "B", image_row),
            TemplateSlot(order_row, "K", image_row),
        ])
    return slots


def _slot_updates(slot: TemplateSlot, order: ProductionOrder | None,
                  order_date: str = "", expected_date: str = "") -> dict[str, Any]:
    base = _col_to_num(slot.base_col)
    updates: dict[str, Any] = {}

    # 模板结构：生产单号行 / 货号行 / BOM 表头行 / 14 行材料 / 图片标签。
    order_row = slot.order_row
    sku_row = order_row + 1
    material_start = order_row + 3

    # 清空旧生产单数据，保留模板文字、边框、合并单元格和“图片”标签。
    updates[_cell(order_row, base + 1)] = None
    updates[_cell(order_row, base + 3)] = None
    updates[_cell(order_row, base + 5)] = None
    updates[_cell(order_row, base + 7)] = "及时沟通"
    updates[_cell(sku_row, base + 1)] = None

    for r in range(material_start, material_start + MAX_MATERIAL_LINES):
        for c in range(base, base + 8):
            updates[_cell(r, c)] = None

    # 模板旧的产品图通常是 WPS DISPIMG 公式，清掉公式；V0.4 再按需写标准图片。
    updates[_cell(slot.image_label_row + 1, base)] = None

    if order is None:
        return updates

    if len(order.lines) > MAX_MATERIAL_LINES:
        raise ConversionError('材料超过单页上限，必须先分页，不能截断或覆盖模板。')
    if order.page_count > 1:
        updates[_cell(order_row, base + 7)] = f'第{order.page_no}/{order.page_count}页'

    updates[_cell(order_row, base + 1)] = order.order_no
    if order.usage_source:
        updates[_cell(order_row, base + 7)] = order.usage_source + (f' 第{order.page_no}/{order.page_count}页' if order.page_count>1 else '')
    updates[_cell(order_row, base + 3)] = order_date or order.order_date or None
    updates[_cell(order_row, base + 5)] = expected_date or order.expected_date or None
    updates[_cell(sku_row, base + 1)] = order.sku

    for idx, line in enumerate(order.lines):
        row = material_start + idx
        updates[_cell(row, base)] = order.color if idx == 0 else None
        updates[_cell(row, base + 1)] = order.quantity if idx == 0 else None
        updates[_cell(row, base + 2)] = None  # 配图阶段写入标准图片或缺图标记。
        updates[_cell(row, base + 3)] = line.material_name or None
        updates[_cell(row, base + 4)] = line.quantity
        updates[_cell(row, base + 5)] = line.unit_count
        updates[_cell(row, base + 6)] = line.total_use
        updates[_cell(row, base + 7)] = line.material_source or None
    return updates


def build_batch_updates(batch: list[ProductionOrder], slots: list[TemplateSlot],
                        order_date: str = "", expected_date: str = "") -> dict[str, Any]:
    updates: dict[str, Any] = {}
    for slot_index, slot in enumerate(slots):
        order = batch[slot_index] if slot_index < len(batch) else None
        updates.update(_slot_updates(slot, order, order_date, expected_date))
    return updates


def _image_placements(batch: list[ProductionOrder], slots: list[TemplateSlot], catalog: ProductCatalog) -> tuple[list[ImagePlacement], int]:
    placements: list[ImagePlacement] = []
    missing = 0
    for idx, order in enumerate(batch):
        info = catalog.get(order.sku)
        raw = catalog.first_image_bytes(order.sku) if info and info.has_image else None
        if not raw:
            missing += 1
            continue
        slot = slots[idx]
        placements.append(ImagePlacement(
            image_bytes=raw,
            base_col_1based=_col_to_num(slot.base_col),
            image_label_row=slot.image_label_row,
            name=f"{order.order_no}_{order.sku}",
        ))
    return placements, missing


def _unique_output_path(path: Path) -> Path:
    """Avoid overwriting a production sheet that may already contain manual edits."""
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    for index in range(2, 1000):
        candidate = path.with_name(f"{stem}_{index}{suffix}")
        if not candidate.exists():
            return candidate
    raise ConversionError(f"输出目录中同名文件过多：{path.name}")


def _staging_output_path(output_dir: Path, final_path: Path) -> Path:
    """Create a same-folder temporary name so the final rename stays atomic."""
    for _ in range(20):
        candidate = output_dir / f".{final_path.stem}.{uuid.uuid4().hex}.tmp.xlsx"
        if not candidate.exists():
            return candidate
    raise ConversionError("无法创建临时输出文件，请重试。")


def _remove_generated_files(paths: Iterable[Path]) -> list[Path]:
    remaining = []
    for path in paths:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            remaining.append(path)
    return remaining


def _publish_staged_file(staging_path: Path, requested_path: Path) -> Path:
    """Reserve a free final name, then atomically replace only that reservation."""
    for _ in range(20):
        final_path = _unique_output_path(requested_path)
        try:
            # 独占创建可防止两个程序实例同时选中同一个文件名。
            with final_path.open("xb"):
                pass
        except FileExistsError:
            continue
        try:
            staging_path.replace(final_path)
        except Exception:
            final_path.unlink(missing_ok=True)
            raise
        return final_path
    raise ConversionError(f"无法安全创建输出文件：{requested_path.name}")


def generate_files(source_path: str | Path, template_path: str | Path, output_dir: str | Path,
                   selected_order_nos: Iterable[str] | None = None,
                   order_date: str = "", expected_date: str = "",
                   catalog: ProductCatalog | None = None,
                   include_product_images: bool = True, *, session=None,
                   allow_review: bool = False, expected_template_stamp=None,
                   include_material_images: bool = False, include_summary: bool = False,
                   a4_monochrome: bool = False,
                   original_template: bool = False,
                   cancel_event=None, progress_callback=None) -> GenerationResult:
    from import_workflow import load_import, valid_date
    from workbook_source import FileStamp
    def checkpoint():
        if cancel_event is not None and cancel_event.is_set():
            raise GenerationCancelled('已取消生成；本次临时文件和已发布文件已回滚，原有文件未改动。')
    def progress(done, total, message):
        checkpoint()
        if progress_callback:
            progress_callback(done, total, message)
        checkpoint()
    checkpoint()
    if not valid_date(order_date) or not valid_date(expected_date):
        raise ConversionError('覆盖日期请填写 YYYY-MM-DD，或留空使用每单源日期。')
    template_path = Path(template_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    if not template_path.exists():
        raise ConversionError(f"找不到生产单模板：{template_path}")

    if expected_template_stamp is not None:
        expected_template_stamp.check()
        if expected_template_stamp.path != template_path.resolve():
            raise ConversionError('模板与已读取的模板不同，请重新读取。')

    template_stamp = expected_template_stamp or FileStamp.capture(template_path)
    slots = detect_template_slots(template_path)
    max_orders_per_file = len(slots)
    if max_orders_per_file < 2:
        raise ConversionError("模板中识别到的生产单位置不足。")

    if session is None:
        session = load_import(source_path, str(catalog.zip_path) if isinstance(catalog, ProductCatalog) else '')
    if session.source != Path(source_path).resolve():
        raise ConversionError('所选源文件与已读取快照不同，请重新读取。')
    all_orders = session.select_orders(selected_order_nos, allow_review=allow_review)
    if original_template:
        # Keep the original template's remarks rather than injecting source labels.
        # Detailed provenance remains in the preparation details and audit file.
        all_orders=[replace(o,usage_source='') for o in all_orders]
    catalog = session.catalog
    pages = all_orders if a4_monochrome else paginate_orders(all_orders)
    selected = {o.order_no for o in all_orders}
    entries = [e for e in session.entries if e.order.order_no in selected]
    material_catalog = session.material_catalog
    material_cache = {}
    warnings = []
    material_inserted = material_missing = 0
    summary_image_stats = {}
    audit_text = session.correction_text(selected)
    task_count = (math.ceil(len(pages) / max_orders_per_file) + int(include_summary) + bool(audit_text)) * 2
    done = 0
    progress(done, task_count, '准备生成')

    output_files: list[Path] = []
    staged_files: list[tuple[Path, Path]] = []
    total_inserted = 0
    total_missing = 0

    try:
        for batch_index in range(0, len(pages), max_orders_per_file):
            batch = pages[batch_index: batch_index + max_orders_per_file]
            progress(done, task_count, f'生成单据页 {batch_index+1}–{batch_index+len(batch)} / {len(pages)}')
            first_no, last_no = batch[0].order_no, batch[-1].order_no
            out_path = _unique_output_path(output_dir / f"生产单_{first_no}_{last_no}.xlsx")
            staging_path = _staging_output_path(output_dir, out_path)
            staged_files.append((staging_path, out_path))
            if a4_monochrome:
                from print_a4 import write_batch
                stats=write_batch(staging_path,batch,session,order_date,expected_date,
                                  include_product_images,include_material_images,checkpoint)
                total_inserted+=stats['product'];total_missing+=stats['product_missing']
                material_inserted+=stats['material'];material_missing+=stats['material_missing']
                warnings.extend(stats['warnings']);done+=1
                progress(done,task_count,'A4 黑白单据准备完成')
                continue
            updates = build_batch_updates(batch, slots, order_date, expected_date)
            material_placements = []
            if include_material_images:
                for idx, order in enumerate(batch):
                    for line_index, line in enumerate(order.lines):
                        checkpoint()
                        code = line.material_code
                        if code not in material_cache:
                            material_cache[code] = material_catalog.image(code) if material_catalog else (None, '未加载材料图片库')
                        raw, reason = material_cache[code]
                        row = slots[idx].order_row + 3 + line_index
                        col = _col_to_num(slots[idx].base_col) + 2
                        if raw:
                            material_placements.append(ImagePlacement(raw, col, 0,
                                f'材料_{order.order_no}_{code}', row_1based=row, col_span=1, padding=2))
                        else:
                            updates[_cell(row, col)] = '缺图'
                            material_missing += 1
                            warning = f'{order.order_no} / {order.sku} / {line.material_name_full}（{code or "缺编号"}）：{reason}'
                            if warning not in warnings:
                                warnings.append(warning)
            patch_workbook(
                template_path, staging_path, TEMPLATE_SHEET_NAME,
                updates,
                strip_cell_images=False,
            )
            if include_product_images and catalog is not None:
                placements, missing = _image_placements(batch, slots, catalog)
                inserted = embed_product_images(staging_path, TEMPLATE_SHEET_NAME, placements, checkpoint=checkpoint)
                total_inserted += inserted
                # 图片损坏导致未写入时也计入缺图。
                total_missing += missing + max(0, len(placements) - inserted)
            elif include_product_images:
                total_missing += len(batch)
            if material_placements:
                inserted = embed_product_images(staging_path, TEMPLATE_SHEET_NAME, material_placements, checkpoint=checkpoint)
                material_inserted += inserted
                material_missing += len(material_placements) - inserted
                if inserted != len(material_placements):
                    raise ConversionError('材料图片写入不完整，已停止发布，请查看日志。')
            done += 1
            progress(done, task_count, '本批单据准备完成')

        if include_summary:
            from preparation import write_preparation
            progress(done, task_count, '计算备料汇总和来源明细')
            requested = _unique_output_path(output_dir / f'备料汇总_{all_orders[0].order_no}_{all_orders[-1].order_no}.xlsx')
            staged = _staging_output_path(output_dir, requested)
            staged_files.append((staged, requested))
            write_preparation(staged, entries, session.source.name, checkpoint,
                              material_catalog=material_catalog, include_images=include_material_images,
                              image_cache=material_cache, image_stats=summary_image_stats)
            warnings.extend(summary_image_stats.get('warnings', []))
            done += 1

        if audit_text:
            requested = _unique_output_path(output_dir / f'本地修正记录_{all_orders[0].order_no}_{all_orders[-1].order_no}.txt')
            staged = _staging_output_path(output_dir, requested)
            staged_files.append((staged, requested))
            staged.write_text(audit_text + '\n\n本次生成订单：' + '、'.join(o.order_no for o in all_orders), encoding='utf-8-sig')
            done += 1

        # 所有批次都成功后才公开最终文件，避免失败时留下可被误用的半成品。
        session.assert_unchanged()
        template_stamp.check()
        for staging_path, requested_path in staged_files:
            progress(done, task_count, '发布完整输出文件')
            final_path = _publish_staged_file(staging_path, requested_path)
            output_files.append(final_path)
            done += 1
        progress(done, task_count, '生成完成')
    except Exception as exc:
        remaining = _remove_generated_files(path for path, _ in staged_files)
        remaining += _remove_generated_files(output_files)
        if remaining:
            raise ConversionError('生成未完成，以下本次文件因占用等原因未能清理，请勿使用并手动移除：\n' + '\n'.join(map(str, remaining))) from exc
        if isinstance(exc, XlsxError):
            raise ConversionError(str(exc)) from exc
        raise

    return GenerationResult(
        files=[p for p in output_files if p.suffix == '.xlsx'],
        selected_count=len(all_orders),
        images_inserted=total_inserted,
        images_missing=total_missing,
        material_images_inserted=material_inserted,
        material_images_missing=material_missing,
        page_count=len(pages),
        summary_file=next((p for p in output_files if p.name.startswith('备料汇总_')), None),
        correction_file=next((p for p in output_files if p.name.startswith('本地修正记录_')), None),
        summary_images_inserted=summary_image_stats.get('inserted', 0),
        summary_images_missing=summary_image_stats.get('missing', 0),
        warnings=warnings,
    )
