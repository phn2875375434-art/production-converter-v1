"""Traceable material requirements from validated raw usage, never display CM."""
from collections import OrderedDict, defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path
import copy
import math
import unicodedata
import zipfile
import xml.etree.ElementTree as ET

from app_paths import resource_path
from image_embed import ImagePlacement, embed_product_images
from xlsx_xml import NS_MAIN, XlsxError, _sheet_paths, _get_or_create_cell, _set_cell


def preparation_data(entries):
    groups = OrderedDict()
    details = []
    codes = defaultdict(set)
    for entry in entries:
        if not entry.material_rows:
            raise ValueError(f'{entry.order.order_no} 缺少原始用料快照，不能生成备料汇总，请重新读取。')
        for row in entry.material_rows:
            code = str(row.get('物料编号') or '').strip()
            name = str(row.get('材料别名') or row.get('BOM明细') or '').strip()
            unit = str(row.get('单位') or '').strip()
            unit = 'm' if unit.lower() == 'm' else unit
            qty, use = Decimal(str(entry.order.quantity)), Decimal(str(row.get('单件用量')))
            if not qty.is_finite() or not use.is_finite() or qty <= 0 or use < 0 or unit not in ('m', '个'):
                raise ValueError(f'{entry.order.order_no} / {code} 备料数据无效，请修正源表。')
            # Unknown codes never merge. Different aliases remain separate to
            # avoid treating an unverified identity as the same material.
            key = (code, name, unit) if code else ('missing', entry.order.order_no, row['_row'])
            if key not in groups:
                groups[key] = dict(code=code, name=name, unit=unit, amount=Decimal(0), orders=[],
                                   key=f'M{len(groups)+1:05}', note='' if code else '缺编号，本行独立保留')
            group = groups[key]
            group['amount'] += qty * use
            if entry.order.order_no not in group['orders']:
                group['orders'].append(entry.order.order_no)
            if code:
                codes[code].add((name, unit))
            origin = f'{row.get("_origin", "")} / {row.get("_sheet", "生产订单用料表")} 第 {row["_row"]} 行'
            details.append([entry.order.order_no, entry.order.sku, code, name, unit,
                            float(qty), float(use), float(qty * use), origin, group['key']])
    for group in groups.values():
        if len(codes[group['code']]) > 1:
            group['note'] = '同编号名称或单位不同，分列汇总，请复核'
    return list(groups.values()), details


def write_preparation(path, entries, source_name, checkpoint=lambda: None, *,
                      material_catalog=None, include_images=False, image_cache=None,
                      image_stats=None, plan_mode=False):
    groups, details = preparation_data(entries)
    cache = image_cache if image_cache is not None else {}
    summary, placements, warnings = [], [], []
    missing = 0
    for row_index, g in enumerate(groups, 6):
        checkpoint()
        marker, note = '未启用', g['note']
        if include_images:
            if g['code'] not in cache:
                cache[g['code']] = material_catalog.image(g['code']) if material_catalog else (None, '未加载材料图片库')
            raw, reason = cache[g['code']]
            if raw:
                marker = None
                placements.append(ImagePlacement(raw, 3, 0, f'备料_{g["key"]}_{g["code"]}',
                                                  row_1based=row_index, col_span=1, padding=6, move_and_size=True, max_size_px=88))
            else:
                marker = '需复核' if '冲突' in reason or '重名' in reason else '缺图'
                missing += 1
                note = '；'.join(filter(None, [note, reason]))
                warnings.append(f'备料汇总 / {g["name"]}（{g["code"] or "缺编号"}）：{reason}')
        summary.append([g['code'], g['name'], marker, g['unit'], float(g['amount']), len(g['orders']),
                        '\n'.join('、'.join(g['orders'][i:i+3]) for i in range(0, len(g['orders']), 3)), note, g['key']])
    with zipfile.ZipFile(resource_path('assets/备料汇总模板.xlsx')) as zin:
        replacements = {}
        paths = _sheet_paths(zin)
        for name, rows, end_col in [('备料汇总', summary, 'I'), ('用料明细', details, 'J')]:
            checkpoint()
            root = ET.fromstring(zin.read(paths[name]))
            props = root.find(f'{{{NS_MAIN}}}sheetPr')
            if props is None:
                props = ET.Element(f'{{{NS_MAIN}}}sheetPr')
                root.insert(0, props)
            setup = props.find(f'{{{NS_MAIN}}}pageSetUpPr')
            if setup is None:
                setup = ET.SubElement(props, f'{{{NS_MAIN}}}pageSetUpPr')
            setup.set('fitToPage', '1')
            data = root.find(f'{{{NS_MAIN}}}sheetData')
            style_row = next(r for r in data if r.get('r') == '6')
            style_rows = {int(r.get('r')): r for r in data if 6 <= int(r.get('r', '0')) <= 9}
            for r in list(data):
                if int(r.get('r', '0')) >= 6:
                    data.remove(r)
            for index, values in enumerate(rows, 6):
                checkpoint()
                model = 6 + (index % 2) + (2 if name == '备料汇总' and float(values[4]).is_integer() else 0)
                r = copy.deepcopy(style_rows.get(model, style_row) if name == '备料汇总' else style_row)
                r.set('r', str(index))
                for c in r:
                    c.set('r', ''.join(x for x in c.get('r', '') if x.isalpha()) + str(index))
                data.append(r)
                for col, value in enumerate(values):
                    ref = f'{chr(65+col)}{index}'
                    cell = _get_or_create_cell(r, ref)
                    _set_cell(cell, value)
                    if (name == '用料明细' and col == 7) or (name == '备料汇总' and col == 4):
                        formula = f'F{index}*G{index}' if name == '用料明细' else f'SUMIFS(\'用料明细\'!$H$6:$H${5+len(details)},\'用料明细\'!$J$6:$J${5+len(details)},I{index})'
                        node = ET.Element(f'{{{NS_MAIN}}}f')
                        node.text = formula
                        cell.insert(0, node)  # Numeric value remains as verified cached result.
                # Long names and source order lists must remain readable.
                wrapped = max(len(str(v or '')) // (22 if c in (1, 3) else 45) + 1 for c, v in enumerate(values))
                minimum_height = 78 if name == '备料汇总' and include_images else 34
                if name == '备料汇总':
                    widths = [17, 30, 16, 7, 21, 9, 44, 26]
                    def lines(value, width):
                        return sum(max(1, math.ceil(sum(2 if unicodedata.east_asian_width(ch) in 'WF' else 1 for ch in line) / (width - 2))) for line in str(value or '').split('\n'))
                    wrapped = max(lines(v, widths[c]) for c, v in enumerate(values[:8]))
                    r.set('ht', str(min(409, max(minimum_height, wrapped * 14 + 12))))
                else:
                    r.set('ht', str(min(180, max(minimum_height, wrapped * 15))))
                r.set('customHeight', '1')
            row4 = next(r for r in data if r.get('r') == '4')
            _set_cell(_get_or_create_cell(row4, 'A4'), f'来源：{source_name}；本次 {len(entries)} 单。源数据修正后请重新生成。')
            if plan_mode:
                def label(ref, value):
                    row = next(r for r in data if r.get('r') == ''.join(c for c in ref if c.isdigit()))
                    _set_cell(_get_or_create_cell(row, ref), value)
                label('A2', 'BOM计划备料汇总' if name == '备料汇总' else 'BOM计划用料明细')
                label('A3', 'BOM单件用量 × 手填生产数量；不含工费、损耗与库存抵扣，不代表已下生产订单。')
                label('A4', f'来源：{source_name}；本次 {len(entries)} 款。BOM-序号为本次计划项，货号与数量见用料明细。')
                if name == '备料汇总':
                    label('F5', '计划项数')
                    label('G5', '来源计划项')
                else:
                    label('A5', '计划项编号')
                    label('F5', '计划生产数量')
            dim = root.find(f'{{{NS_MAIN}}}dimension')
            if dim is not None:
                dim.set('ref', f'A1:{end_col}{5+len(rows)}')
            if name == '备料汇总':
                cols = root.find(f'{{{NS_MAIN}}}cols')
                if cols is not None:
                    for col in cols:
                        if col.get('min') == '9' and col.get('max') == '9':
                            col.set('hidden', '1')
            for tag in ('autoFilter', 'pageMargins', 'pageSetup'):
                for old in root.findall(f'{{{NS_MAIN}}}{tag}'):
                    root.remove(old)
            filter_node = ET.Element(f'{{{NS_MAIN}}}autoFilter', {'ref':f'A5:{end_col}{5+len(rows)}'})
            root.insert(list(root).index(data)+1, filter_node)
            ET.SubElement(root, f'{{{NS_MAIN}}}pageMargins', {'left':'.25','right':'.25','top':'.4','bottom':'.4','header':'.2','footer':'.2'})
            ET.SubElement(root, f'{{{NS_MAIN}}}pageSetup', {'orientation':'landscape','paperSize':'9','fitToWidth':'1','fitToHeight':'0'})
            replacements[paths[name]] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
        workbook = ET.fromstring(zin.read('xl/workbook.xml'))
        defined = workbook.find(f'{{{NS_MAIN}}}definedNames')
        if defined is None:
            defined = ET.Element(f'{{{NS_MAIN}}}definedNames')
            sheets_node = workbook.find(f'{{{NS_MAIN}}}sheets')
            workbook.insert(list(workbook).index(sheets_node)+1, defined)
        for index, (name, count, last_col) in enumerate([('备料汇总',len(summary),'H'), ('用料明细',len(details),'J')]):
            for old in list(defined):
                if old.get('localSheetId') == str(index) and old.get('name') in ('_xlnm.Print_Titles', '_xlnm.Print_Area'):
                    defined.remove(old)
            for label, target in [('_xlnm.Print_Titles', f"'{name}'!$5:$5"),
                                  ('_xlnm.Print_Area', f"'{name}'!$A$1:${last_col}${count+5}")]:
                node = ET.SubElement(defined, f'{{{NS_MAIN}}}definedName', {'name':label,'localSheetId':str(index)})
                node.text = target
        calc = workbook.find(f'{{{NS_MAIN}}}calcPr')
        if calc is None:
            calc = ET.SubElement(workbook, f'{{{NS_MAIN}}}calcPr')
        calc.set('fullCalcOnLoad', '1')
        calc.set('calcMode', 'auto')
        replacements['xl/workbook.xml'] = ET.tostring(workbook, encoding='utf-8', xml_declaration=True)
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, replacements.get(item.filename, zin.read(item.filename)))
    inserted = embed_product_images(path, '备料汇总', placements, checkpoint=checkpoint)
    if inserted != len(placements):
        raise XlsxError('备料汇总图片写入不完整，已停止本次发布。')
    if image_stats is not None:
        image_stats.update(inserted=inserted, missing=missing, warnings=warnings)
    return len(groups)
