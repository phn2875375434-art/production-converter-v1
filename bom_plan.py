"""BOM-only plans: exact SKU, no implicit parent expansion or source edits."""
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from datetime import datetime
from decimal import Decimal
import math
import re

from import_workflow import _records, text, number, OrderEntry, ImportSession
from converter import (ProductionOrder, ConversionError, GenerationCancelled,
                       _staging_output_path, _publish_staged_file, _remove_generated_files)
from workbook_source import read_workbook, FileStamp
from xlsx_xml import sheet_names, read_sheet_rows
from catalog import load_product_catalog
from material_catalog import load_material_catalog
from preparation import write_preparation
from converter import transform_order


@dataclass
class BomStyle:
    sku: str
    rows: list
    problems: list = field(default_factory=list)
    reviews: list = field(default_factory=list)
    excluded: int = 0

    @property
    def level(self):
        return '不能生成' if self.problems else '需要复核' if self.reviews else '正常'


class BomPlan:
    def __init__(self, source, tables, stamp=None, catalog=None, material_catalog=None):
        self.source, self.stamp = Path(source), stamp
        self.catalog, self.material_catalog = catalog, material_catalog
        self.styles = {}
        self.global_problems = []
        self.empty_rows = 0
        masters = defaultdict(list)
        products = defaultdict(list)
        for r in tables.get('材料表', []):
            masters[text(r.get('材料编号'))].append(r)
        for r in tables.get('产品款式表', []):
            products[text(r.get('货号'))].append(r)
        groups = defaultdict(list)
        for r in tables.get('BOM单', []):
            sku = text(r.get('货号'))
            if not sku:
                if (text(r.get('货号＋材料名称')) in ('', '--') and
                    not any(text(r.get(k)) for k in ('部件编号','材料类别','材料名称','单向关联','材料编号','单件用量','单位'))):
                    self.empty_rows += 1
                    continue
                self.global_problems.append(f"BOM单第 {r['_row']} 行：{text(r.get('材料名称'))}（{text(r.get('材料编号'))}）缺少货号，无法归属。")
            else:
                groups[sku].append(r)
        for sku in sorted(set(groups) | set(products)):
            style = BomStyle(sku, [])
            self.styles[sku] = style
            if not groups[sku]:
                style.problems.append('此货号没有直接对应的 BOM；不借用父款或子款 BOM。')
            variants = products[sku]
            if len({text(r.get('父记录')) for r in variants}) > 1:
                style.problems.append('同货号包含不同父记录，BOM 无记录级关联，无法区分单件/组合版本。请在源系统使用明确货号。')
            elif len(variants) > 1:
                style.reviews.append('产品款式表存在重复货号；请核对本次采用该货号的完整直接 BOM。')
            if any(text(r.get('父记录')) for r in variants) or any(text(r.get('父记录')) == sku for rows in products.values() for r in rows):
                style.reviews.append('存在父子款关系：只计算当前货号直接 BOM，不自动展开、合并或倍乘父子款。')
            if not variants:
                style.reviews.append('产品款式表没有此货号，请核对款式身份。')
            for r in groups[sku]:
                code, name = text(r.get('材料编号')), text(r.get('材料名称'))
                context = f"{sku} / {name or '缺材料名称'}（{code or '缺编号'}） / BOM单第 {r['_row']} 行"
                hit = masters.get(code, []) if code else []
                categories = {p.strip() for value in [r.get('材料类别')] + [m.get('材料类别') for m in hit] for p in re.split('[,，\n]', text(value)) if p.strip()}
                if categories == {'工费'}:
                    style.excluded += 1
                    continue
                def block(msg):
                    style.problems.append(context + '：' + msg)
                if '工费' in categories:
                    block('材料类别冲突，无法判断是否剔除。')
                if not categories:
                    style.reviews.append(context + '：材料类别缺失，需确认不是工费。')
                if not code or not hit:
                    block('材料编号缺失或材料表无对应编号。')
                identities = {(text(m.get('材料名称')), text(m.get('单位')).lower(), text(m.get('材料类别'))) for m in hit}
                if len(identities) > 1:
                    block('同编号对应不同材料，必须回源修正。')
                if len(identities) == 1 and name:
                    known_names = {text(m.get(k)) for m in hit for k in ('材料名称', '别名') if text(m.get(k))}
                    if name not in known_names:
                        block('BOM 材料名称与此编号的材料主表名称/别名不一致，不自动按编号合并。')
                if not name:
                    block('材料名称为空。')
                unit = text(r.get('单位'))
                if unit.lower() == 'm':
                    unit = 'm'
                if unit not in ('m', '个'):
                    block('单位必须为 m 或个。')
                if hit and any(text(m.get('单位')).lower() != unit.lower() for m in hit):
                    block('BOM 与材料表单位不一致。')
                use = number(r.get('单件用量'))
                if use is None or use < 0:
                    block('单件用量为空、非有限数字或负数。')
                elif use == 0:
                    style.reviews.append(context + '：单件用量为 0，请复核。')
                # A material can occur on several BOM lines, even with the same
                # usage and no part number. Preserve each source row.
                key = text(r.get('货号＋材料名称')) or text(r.get('部件编号')) or name
                # Master identity determines grouping; BOM aliases remain in trace.
                canonical = text(hit[0].get('材料名称')) if len(identities) == 1 else name
                style.rows.append(dict(r, 物料编号=code, 材料别名=canonical or name,
                    BOM明细=key, 单位=unit,
                    _origin=f"{r.get('_origin', '')} / BOM材料：{name} / 部件：{text(r.get('部件编号'))}"))
            if not style.rows and groups[sku]:
                style.problems.append('剔除工费后没有实体材料。')

    def check(self):
        if self.stamp:
            self.stamp.check()

    def entries(self, quantities, allow_review=False):
        self.check()
        if not quantities:
            raise ConversionError('请先添加款式并填写生产数量。')
        errors = list(self.global_problems)
        reviews, entries = [], []
        for index, (sku, value) in enumerate(quantities.items(), 1):
            style = self.styles.get(sku)
            if style is None:
                errors.append(f'{sku} 不在当前 BOM 快照中。')
                continue
            qty = number(value)
            if isinstance(value, bool) or qty is None or qty <= 0:
                errors.append(f'{sku}：生产数量必须为大于 0 的有限数字。')
                continue
            errors.extend(style.problems)
            reviews.extend(f'{sku}：{p}' for p in style.reviews)
            for row in style.rows:
                use = number(row.get('单件用量'))
                if use is not None and not math.isfinite(qty * use):
                    errors.append(f'{sku}：计算结果超出有效数值范围。')
            entries.append(OrderEntry(ProductionOrder(f'BOM-{index:03}', sku, qty, '', []), material_rows=style.rows))
        if errors:
            raise ConversionError('\n'.join(errors))
        if reviews and not allow_review:
            raise ConversionError('请复核后确认：\n' + '\n'.join(reviews))
        return entries


def load_bom_plan(source):
    stamp = FileStamp.capture(source)
    data, member = read_workbook(source, 'BOM单')
    names = sheet_names(data)
    for sheet, required in [('BOM单', {'货号','材料编号','材料名称','单件用量','单位'}),
                             ('材料表', {'材料编号','材料名称','单位','材料类别'}),
                             ('产品款式表', {'货号'})]:
        if sheet not in names:
            raise ConversionError(f'缺少 {sheet}，请选择完整综合 ZIP。')
        headers = set(text(v) for v in read_sheet_rows(data, sheet)[0])
        if required - headers:
            raise ConversionError(f'{sheet} 缺少字段：' + '、'.join(sorted(required - headers)))
    tables = {name: _records(data, name, Path(source).name + '/' + member) for name in ('BOM单','材料表','产品款式表')}
    zipped = Path(source).suffix.lower() == '.zip'
    plan = BomPlan(source, tables, stamp,
        load_product_catalog(source, data) if zipped else None,
        load_material_catalog(source, data) if zipped else None)
    plan.check()
    return plan


def bom_order_session(plan, entries, order_numbers, order_date):
    """Adapt checked BOM rows to the shared production workbook generator."""
    orders = []
    for entry in entries:
        sku = entry.order.sku
        rows = [
            dict(row, 生产单号=order_numbers[sku], 订单数量=entry.order.quantity)
            for row in entry.material_rows
        ]
        order = transform_order(rows)
        order.order_date = order_date.isoformat()
        order.usage_source = '直接 BOM'
        orders.append(OrderEntry(order, material_rows=rows))
    return ImportSession(
        source=plan.source.resolve(), stamps=[plan.stamp], entries=orders, catalog=plan.catalog,
        issues=[], workbook_name=plan.source.name, material_catalog=plan.material_catalog,
    )


def generate_bom_plan(plan, quantities, output, *, allow_review=False, include_images=True, cancel_event=None):
    def checkpoint():
        if cancel_event and cancel_event.is_set():
            raise GenerationCancelled('已取消 BOM 备料生成。')
    checkpoint()
    entries = plan.entries(quantities, allow_review)
    folder = Path(output)
    folder.mkdir(parents=True, exist_ok=True)
    requested = folder / ('BOM计划备料_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '.xlsx')
    staged = _staging_output_path(folder, requested)
    stats = {}
    published = None
    try:
        write_preparation(staged, entries, plan.source.name, checkpoint,
            material_catalog=plan.material_catalog, include_images=include_images,
            image_stats=stats, plan_mode=True)
        checkpoint()
        plan.check()
        published = _publish_staged_file(staged, requested)
        return published, stats
    except Exception:
        remaining = _remove_generated_files([staged] + ([published] if published else []))
        if remaining:
            raise ConversionError('生成失败，以下临时文件未能清理，请勿使用：' + '、'.join(map(str, remaining)))
        raise
