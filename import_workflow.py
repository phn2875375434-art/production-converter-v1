"""V0.6: source snapshots, auditable preflight and per-order validation.

Never writes source workbooks. Labor is excluded only on explicit category
evidence. Ambiguous material codes must be corrected in the source, not guessed.
"""
from __future__ import annotations
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from copy import deepcopy
from datetime import datetime
import math
import re

from catalog import ProductCatalog, load_product_catalog
from converter import ConversionError, ProductionOrder, transform_order, _order_sort_key
from workbook_source import FileStamp, read_workbook
from xlsx_xml import read_sheet_rows, sheet_names

REQUIRED = {'生产单号', '货号', '订单数量', 'BOM明细', '材料别名', '物料编号', '单件用量', '单位'}


def text(value):
    return '' if value is None else str(value).strip()


def number(value):
    try:
        result = float(value)
        return result if math.isfinite(result) else None
    except (TypeError, ValueError):
        return None


def valid_date(value):
    if not value:
        return True
    try:
        date.fromisoformat(value)
        return bool(re.fullmatch(r'\d{4}-\d{2}-\d{2}', value))
    except ValueError:
        return False


@dataclass(frozen=True)
class Issue:
    severity: str
    order_no: str
    location: str
    field: str
    message: str
    code: str = ''
    fatal: bool = False
    sku: str = ''
    material_name: str = ''
    material_code: str = ''
    action: str = ''

    def line(self):
        parts = [f'[{self.severity}] {self.order_no or "全局"}']
        if self.sku:
            parts.append(f'产品货号：{self.sku}')
        if self.material_name or self.material_code:
            parts.extend([f'材料名称：{self.material_name or "源表未填写"}',
                          f'材料编号：{self.material_code or "源表未填写"}'])
        parts.append(f'问题字段：{self.field}；{self.message}')
        if self.action:
            parts.append(f'处理建议：{self.action}')
        parts.append(f'辅助定位（导出文件）：{self.location}')
        return '\n'.join(parts)


@dataclass
class OrderEntry:
    order: ProductionOrder
    issues: list[Issue] = field(default_factory=list)
    excluded_rows: list[int] = field(default_factory=list)
    status: str = ''
    factory: str = ''
    source_rows: list[int] = field(default_factory=list)
    material_rows: list[dict] = field(default_factory=list)


@dataclass
class ImportSession:
    source: Path
    stamps: list[FileStamp]
    entries: list[OrderEntry]
    catalog: ProductCatalog | None
    issues: list[Issue]
    workbook_name: str
    material_catalog: object = None
    source_tables: dict = field(default_factory=dict, repr=False)
    corrections: dict = field(default_factory=dict)
    quantity_corrections: dict = field(default_factory=dict)
    correction_history: list = field(default_factory=list)

    def usage_rows(self, order_no):
        """Return isolated source records; row identity is scoped to this snapshot."""
        return [deepcopy(r) for r in self.source_tables.get('生产订单用料表', [])
                if text(r.get('生产单号')) == order_no]

    def correct_usage(self, order_no, row_no, value=None, *, confirmed=False, undo=False):
        self.assert_unchanged()
        rows = [r for r in self.usage_rows(order_no) if r['_row'] == row_no]
        if len(rows) != 1:
            raise ConversionError('无法唯一定位用料记录，请重新读取。')
        row = rows[0]
        entry = next(e for e in self.entries if e.order.order_no == order_no)
        if row_no in entry.excluded_rows:
            raise ConversionError('工费行不支持本地修改。')
        key = (order_no, row_no)
        if undo and key not in self.corrections:
            raise ConversionError('本行没有可撤销的修正。')
        if not undo and (not confirmed or isinstance(value, bool) or number(value) is None or number(value) < 0):
            raise ConversionError('请确认源系统已完成相同修正，并填写非负有限数字。')
        changes = dict(self.corrections)
        before = changes.get(key, row.get('单件用量'))
        if undo:
            del changes[key]
            after = row.get('单件用量')
        else:
            after = text(value)
            changes[key] = after
        checked = self._recheck(changes, self.quantity_corrections)
        self.entries, self.issues = checked.entries, checked.issues
        self.corrections = changes
        self.correction_history.append(dict(time=datetime.now().astimezone().isoformat(timespec='seconds'),
            order_no=order_no, sku=text(row.get('货号')), row=row_no,
            material_code=text(row.get('物料编号')), material_name=text(row.get('材料别名')),
            unit=text(row.get('单位')), before=before, after=after,
            action='撤销本地修正（不修改源系统）' if undo else '本地修正；用户确认源系统已同步修改'))

    def _recheck(self, changes, quantities):
        tables = deepcopy(self.source_tables)
        for r in tables.get('生产订单用料表', []):
            identity = (text(r.get('生产单号')), r['_row'])
            if identity in changes:
                r['单件用量'] = changes[identity]
            if identity[0] in quantities:
                r['订单数量'] = quantities[identity[0]]
        for r in tables.get('生产进度表', []):
            no = text(r.get('生产单号'))
            if no in quantities:
                r['生产数量'] = quantities[no]
        return inspect_tables(self.source, self.stamps, tables, self.catalog, self.workbook_name)

    def correct_quantity(self, order_no, value=None, *, confirmed=False, undo=False):
        self.assert_unchanged()
        rows = self.usage_rows(order_no)
        if not rows:
            raise ConversionError('生产单不存在，请重新读取。')
        if undo and order_no not in self.quantity_corrections:
            raise ConversionError('本单没有可撤销的数量修正。')
        if not undo and (not confirmed or isinstance(value, bool) or number(value) is None or number(value) <= 0):
            raise ConversionError('请确认源系统已同步修改，并填写大于 0 的有限数字。')
        quantities = dict(self.quantity_corrections)
        original = '；'.join(f"用料表第 {r['_row']} 行={r.get('订单数量')!r}" for r in rows)
        original += '；' + '；'.join(f"进度表第 {r['_row']} 行={r.get('生产数量')!r}" for r in self.source_tables.get('生产进度表', []) if text(r.get('生产单号')) == order_no)
        before = quantities.get(order_no, original)
        if undo:
            del quantities[order_no]
            after = original
        else:
            after = text(value)
            quantities[order_no] = after
        checked = self._recheck(self.corrections, quantities)
        self.entries, self.issues = checked.entries, checked.issues
        self.quantity_corrections = quantities
        self.correction_history.append(dict(time=datetime.now().astimezone().isoformat(timespec='seconds'),
            order_no=order_no, sku=text(rows[0].get('货号')), row='整单', field='生产单数量',
            material_code='', material_name='本单全部用料行及同单号进度记录',
            unit='', before=before, after=after,
            action='撤销本地修正（不修改源系统）' if undo else '本地修正；用户确认源系统已同步修改'))

    def correction_text(self, selected=None):
        events = [e for e in self.correction_history if selected is None or e['order_no'] in selected]
        if not events:
            return ''
        lines = [f'本地修正记录\n源文件：{self.source}\n包内工作簿：{self.workbook_name}',
                 '仅记录本次读取会话。原始文件未修改；源系统修正由用户声明，软件未自动核实。',
                 '字段：单件用量（原单位）或生产单数量；撤销仅恢复本地导出快照，不撤销源系统。']
        lines.extend(f'读取快照：{s.path} | 大小 {s.size} | 修改时间(ns) {s.modified}' for s in self.stamps)
        for e in events:
            active = e['order_no'] in self.quantity_corrections if e.get('field') == '生产单数量' else (e['order_no'], e['row']) in self.corrections
            lines.append(f"{e['time']} | {e['order_no']} | {e['sku']} | {e['material_name']}（{e['material_code']}） | "
                         f"{e.get('field', '单件用量')} / 第 {e['row']} 行 | {e['before']!r} → {e['after']!r} {e['unit']} | {e['action']} | "
                         f"当前：{'已本地修正' if active else '已恢复源快照'}")
        return '\n'.join(lines)

    def assert_unchanged(self):
        for stamp in self.stamps:
            stamp.check()

    def issues_for(self, entry):
        info = self.catalog.get(entry.order.sku) if self.catalog else None
        return [issue for issue in entry.issues
                if not (issue.code == 'product_conflict' and info and not info.needs_choice)]

    def is_locally_corrected(self, entry):
        no = entry.order.order_no
        return no in self.quantity_corrections or any(k[0] == no for k in self.corrections)

    def matches_check_filter(self, entry, category):
        if category == '全部检查结果':
            return True
        if category == '本地已修正':
            return self.is_locally_corrected(entry)
        if category == '正常（未本地修正）':
            return self.level(entry) == '正常' and not self.is_locally_corrected(entry)
        return self.level(entry) == category

    def level(self, entry):
        levels = {i.severity for i in self.issues_for(entry)}
        return '不能生成' if '不能生成' in levels else '需要复核' if '待复核' in levels else '正常'

    def select_orders(self, selected=None, allow_review=False):
        self.assert_unchanged()
        by_no = {e.order.order_no: e for e in self.entries}
        wanted = set(by_no) if selected is None else set(selected)
        missing = wanted - set(by_no)
        if missing:
            raise ConversionError('所选订单不存在，请重新读取：' + '、'.join(sorted(missing)))
        chosen = [e for e in self.entries if e.order.order_no in wanted]
        if not chosen:
            raise ConversionError('没有选中可生成的生产单。')
        blocked = [i for i in self.issues if i.fatal]
        blocked += [i for e in chosen for i in self.issues_for(e) if i.severity == '不能生成']
        if blocked:
            raise ConversionError('请先修正源数据或取消选择问题订单：\n' + '\n'.join(i.line() for i in blocked[:15]))
        review = [i for e in chosen for i in self.issues_for(e) if i.severity == '待复核']
        if review and not allow_review:
            raise ConversionError('所选订单需要复核，请在问题清单中查看并明确确认后生成。\n' + '\n'.join(i.line() for i in review[:10]))
        return [e.order for e in chosen]

    def report_text(self, order_no=None):
        issues = list(self.issues) if order_no is None else []
        for entry in self.entries:
            if order_no is None or entry.order.order_no == order_no:
                issues.extend(self.issues_for(entry))
        title = f'源文件：{self.source}\n包内工作簿：{self.workbook_name}\n'
        title += '规则：明确工费剔除；材料编码冲突回源修正；父子货号不合并、不借图。\n'
        report = title + '\n'.join(i.line() for i in issues) if issues else title + '\n没有发现检查项异常。'
        return report + '\n\n' + self.correction_text({order_no} if order_no else None)


def _records(data, name, origin):
    rows = read_sheet_rows(data, name)
    if not rows:
        return []
    headers = [text(h) for h in rows[0]]
    if name == '生产订单用料表' and REQUIRED - set(headers):
        raise ConversionError('生产订单用料表缺少必要字段：' + '、'.join(sorted(REQUIRED - set(headers))))
    result = []
    for row_no, values in enumerate(rows[1:], 2):
        if not any(v not in (None, '') for v in values):
            continue
        record = {h: values[i] if i < len(values) else None for i, h in enumerate(headers) if h}
        record.update(_row=row_no, _sheet=name, _origin=origin)
        result.append(record)
    return result


def _location(row):
    return f'{row["_origin"]} / {row["_sheet"]} 第 {row["_row"]} 行'


def _index(records, key):
    result = defaultdict(list)
    for row in records:
        if text(row.get(key)):
            result[text(row[key])].append(row)
    return result


def _bom_hits(row, index):
    value = text(row.get('BOM明细'))
    if value in index:
        return index[value]
    # Exported multi-relations may contain several explicitly named labor BOMs.
    parts = [p.strip() for p in re.split('[,，\n]', value) if p.strip()]
    if len(parts) > 1 and all(p in index for p in parts):
        return [r for p in parts for r in index[p]]
    return []


def inspect_tables(source, stamps, tables, catalog=None, workbook_name=''):
    """Separate pure validation from file IO for regression testing."""
    original_tables = deepcopy(tables)
    global_issues, entries = [], []
    materials = _index(tables.get('材料表', []), '材料编号')
    bom = _index(tables.get('BOM单', []), '货号＋材料名称')
    progress = _index(tables.get('生产进度表', []), '生产单号')
    material_conflicts = {}
    for code, records in materials.items():
        identities = {(text(r.get('材料名称')), text(r.get('单位')), text(r.get('材料类别'))) for r in records}
        if len(identities) > 1:
            locations = '；'.join(f'第 {r["_row"]} 行 {text(r.get("材料名称"))}' for r in records)
            material_conflicts[code] = locations
            global_issues.append(Issue('不能生成', '', _location(records[0]), '材料编号', f'{code} 对应不同材料：{locations}。请在材料表修正编号；仅阻断引用此编号的订单。'))
    grouped = defaultdict(list)
    for row in tables.get('生产订单用料表', []):
        no = text(row.get('生产单号'))
        if no:
            grouped[no].append(row)
        else:
            global_issues.append(Issue('不能生成', '', _location(row), '生产单号', '非空用料行缺生产单号，无法确定所属订单。', fatal=True))

    for no, raw_rows in grouped.items():
        first = raw_rows[0]
        sku = next((text(r.get('货号')) for r in raw_rows if text(r.get('货号'))), '')
        quantity = next((number(r.get('订单数量')) for r in raw_rows if text(r.get('订单数量'))), None)
        entry = OrderEntry(ProductionOrder(no, sku, quantity, '', []), source_rows=[r['_row'] for r in raw_rows])
        entries.append(entry)

        def issue(level, row, field, message, code='', action='', material_context=True):
            material_fields = {'BOM明细', '材料类别', '物料编号', '材料别名', '材料名称', '单件用量', '单位'}
            name, material_code = '', ''
            if material_context and field in material_fields and row.get('_sheet') == '生产订单用料表':
                name = text(row.get('材料别名'))
                if not name or len(name) > 200:
                    name = text(row.get('BOM明细'))
                    name = ('BOM关联：' + name) if name else '源表未填写'
                if len(name) > 200:
                    name = name[:200] + '…（异常长文本，仅展示前200字）'
                material_code = text(row.get('物料编号'))
            entry.issues.append(Issue(level, no, _location(row), field, message, code,
                                      sku=sku, material_name=name, material_code=material_code, action=action))

        for field_name in ('货号', '订单数量', '生产状态', '生产方'):
            values = {text(r.get(field_name)) for r in raw_rows if text(r.get(field_name))}
            if len(values) > 1 and not (field_name == '订单数量' and len({number(v) for v in values}) == 1):
                issue('不能生成', first, field_name, '同一生产单内存在不同值：' + '、'.join(sorted(values)))
        if not sku:
            issue('不能生成', first, '货号', '缺少货号。')
        if re.search(r'[<>:"/\\|?*\x00-\x1f]', no):
            issue('不能生成', first, '生产单号', '包含不能用于 Windows 文件名的字符，请修正单号。')
        if quantity is None or quantity <= 0:
            issue('不能生成', first, '订单数量', '必须是大于零的有效数字。')
        for r in raw_rows:
            if text(r.get('订单数量')) and number(r.get('订单数量')) is None:
                issue('不能生成', r, '订单数量', '不是有效有限数值。')

        kept, uncertain_category = [], []
        local_names = defaultdict(set)
        for raw in raw_rows:
            row = dict(raw)
            code = text(row.get('物料编号'))
            matches = _bom_hits(row, bom)
            if any(text(b.get('货号')) != sku for b in matches):
                issue('不能生成', row, 'BOM明细', '关联 BOM 的货号与订单货号不同。')
                matches = []
            categories = {text(b.get('材料类别')) for b in matches if text(b.get('材料类别'))}
            if text(row.get('材料类别')):
                categories.add(text(row['材料类别']))
            material_matches = materials.get(code, []) if code else []
            if code not in material_conflicts and material_matches:
                categories.update(text(m.get('材料类别')) for m in material_matches if text(m.get('材料类别')))
            categories = {part.strip() for value in categories for part in re.split('[,，\n]', value) if part.strip()}
            if categories == {'工费'}:
                entry.excluded_rows.append(row['_row'])
                evidence = '；'.join(_location(b) for b in matches) or (_location(row) if text(row.get('材料类别')) else '；'.join(_location(m) for m in material_matches))
                issue('信息', row, '材料类别', f'已剔除工费：{text(row.get("BOM明细"))}；类别依据：{evidence}。请在源系统取消其进入生产订单用料表。', 'labor_removed')
                continue
            if '工费' in categories:
                issue('不能生成', row, '材料类别', '同一用料关联的类别冲突（含工费），不能确定是否剔除，请修正关联。')
            if not categories:
                uncertain_category.append(row['_row'])
            if code in material_conflicts:
                issue('不能生成', row, '物料编号', f'{code} 共用于不同材料：{material_conflicts[code]}。请修正材料表编号及关联；不会自动改号或合并。')
            if materials and code and not material_matches:
                issue('不能生成', row, '物料编号', f'材料表中不存在 {code}，请核对数据版本与编号。')
            if not code:
                issue('待复核', row, '物料编号', '编号为空；本行独立保留，不与其他材料合并。')
                row['_identity'] = ('source_row', row['_row'])
            alias = text(row.get('材料别名'))
            if len(alias) > 200:
                issue('不能生成', row, '材料别名', f'异常长文本（{len(alias)} 字），疑似关联展开错误。请修正源表关联，不自动截短或猜材料。')
            if not alias and not text(row.get('BOM明细')):
                issue('不能生成', row, '材料名称', '材料别名和 BOM 明细均为空。')
            usage = number(row.get('单件用量'))
            usage_text = text(row.get('单件用量'))
            if not usage_text:
                issue('不能生成', row, '单件用量', '单件用量为空。',
                      action='请在源系统的生产订单用料表中，按上述订单和材料补齐单件用量；已修正源系统时，可使用“本单用量修正”录入相同值并重新校验，也可重新导出读取。')
            elif usage is None:
                issue('不能生成', row, '单件用量', f'单件用量“{usage_text}”不是有效有限数字。',
                      action='请在源系统将单件用量修正为实际数值，再使用“本单用量修正”录入相同值并重新校验，或重新导出读取。')
            elif usage < 0:
                issue('不能生成', row, '单件用量', f'单件用量为负数（{usage_text}）。',
                      action='请在源系统核实并修正实际单件用量，再使用“本单用量修正”录入相同值并重新校验，或重新导出读取。')
            elif usage == 0:
                issue('待复核', row, '单件用量', '用量为零，请确认是否确实无需用料。')
            unit = text(row.get('单位'))
            if unit.lower() != 'm' and unit != '个':
                issue('不能生成', row, '单位', f'单位“{unit or "空"}”缺失或未支持；目前支持 m、个。')
            # Detect code collisions even when no material master was provided.
            names = {text(b.get('材料名称')) for b in matches if text(b.get('材料名称'))}
            if not names:
                name = text(row.get('BOM明细'))
                if sku and name.startswith(sku + '-'):
                    name = name[len(sku) + 1:]
                name = re.sub(r'-\d+$', '', name)
                names = {name or alias}
            if code:
                local_names[code].update(names)
            if len(matches) == 1:
                b = matches[0]
                for key, other in [('物料编号', '材料编号'), ('单位', '单位'), ('单件用量', '单件用量')]:
                    a, c = text(row.get(key)), text(b.get(other))
                    same = number(a) == number(c) if key == '单件用量' else a.lower() == c.lower()
                    if a and c and not same:
                        issue('不能生成', row, key, f'与 {_location(b)} 不一致（用料表：{a}；BOM：{c}），请核对版本/关联。')
            kept.append(row)
        for code, names in local_names.items():
            if len(names) > 1 and code not in material_conflicts:
                conflict_row = next(r for r in raw_rows if text(r.get('物料编号')) == code)
                issue('不能生成', conflict_row, '物料编号', f'{code} 在本单对应不同 BOM 材料：' + '、'.join(sorted(names)) + '。请核对编号。', material_context=False)
        if uncertain_category:
            issue('待复核', first, '材料类别', '以下源行缺少明确类别，无法确认是否含工费：' + '、'.join(map(str, uncertain_category)) + '。建议补充含 BOM/材料表的综合 ZIP，或在源表填写材料类别。', material_context=False)
        if not kept:
            issue('不能生成', first, '材料', '剔除工费后没有可输出的实体材料。')

        entry.material_rows = kept
        if not any(i.severity == '不能生成' for i in entry.issues):
            try:
                entry.order = transform_order(kept)
                if not entry.order.color:
                    issue('待复核', first, '颜色', '未识别颜色，输出将留空，请人工补充。')
            except (ConversionError, ValueError, OverflowError) as exc:
                issue('不能生成', first, '转换', str(exc))

        entry.status = next((text(r.get('生产状态')) for r in raw_rows if text(r.get('生产状态'))), '')
        entry.factory = next((text(r.get('生产方')) for r in raw_rows if text(r.get('生产方'))), '')
        meta = progress.get(no, [])
        if len(meta) > 1:
            issue('不能生成', meta[0], '生产单号', '生产进度表中有重复单号，不能确定采用哪条日期和状态。')
        elif len(meta) == 1:
            p = meta[0]
            for value, key in [(sku, '货号'), (entry.status, '生产状态'), (entry.factory, '生产方')]:
                if value and text(p.get(key)) and value != text(p[key]):
                    issue('不能生成', p, key, f'进度表与用料表不一致：{text(p[key])} / {value}。')
            if number(p.get('生产数量')) != quantity:
                issue('不能生成', p, '生产数量', '进度表与用料表数量不一致。')
            entry.status = entry.status or text(p.get('生产状态'))
            entry.factory = entry.factory or text(p.get('生产方'))
            for key, attr in [('下单日期', 'order_date'), ('预计完成日期', 'expected_date')]:
                value = text(p.get(key))
                if not valid_date(value):
                    issue('待复核', p, key, f'不能识别日期“{value}”，输出将留空，请填写 YYYY-MM-DD。')
                else:
                    setattr(entry.order, attr, value)
        elif progress:
            issue('待复核', first, '生产单号', '进度表无完全相同的单号，未自动带入日期，也未自动改号。')
        if not entry.status:
            issue('待复核', first, '生产状态', '源数据未提供状态，请确认是否为已完成/历史订单。')
        info = catalog.get(sku) if catalog else None
        if catalog and not info:
            issue('待复核', first, '款式资料', '未找到此货号，不借用父货号/相似货号的资料。')
        if info:
            if info.conflict:
                issue('不能生成', first, '款式资料', '存在不同的同货号记录，请在“款式记录选择”中明确选择。', 'product_conflict')
            if not info.has_image:
                issue('待复核', first, '产品图片', '没有唯一匹配的图片附件，图片将留空。')
    for no, records in progress.items():
        if no not in grouped:
            global_issues.append(Issue('待复核', no, _location(records[0]), '生产订单用料表', '进度表有单号、用料表无对应单号；不会自动创建或猜配订单。'))
    if catalog:
        for sku, info in catalog.products.items():
            for warning in info.warnings:
                global_issues.append(Issue('待复核', '', '产品款式表 / ' + sku, '款式图片', warning))
    entries.sort(key=lambda e: _order_sort_key(e.order.order_no))
    return ImportSession(Path(source).resolve(), stamps, entries, catalog, global_issues, workbook_name,
                         source_tables=original_tables)


def load_import(source, catalog_path=''):
    source = Path(source).resolve()
    stamps = [FileStamp.capture(source)]
    data, workbook_name = read_workbook(source, '生产订单用料表')
    names = sheet_names(data)
    tables = {}
    for name in ('生产订单用料表', '材料表', 'BOM单', '生产进度表'):
        if name in names:
            tables[name] = _records(data, name, source.name + '/' + workbook_name)
    catalog = None
    material_catalog = None
    if source.suffix.lower() == '.zip':
        if '产品款式表' in names:
            catalog = load_product_catalog(source, data)
        if '材料表' in names:
            from material_catalog import load_material_catalog
            material_catalog = load_material_catalog(source, data)
    elif catalog_path:
        stamps.append(FileStamp.capture(catalog_path))
        supplemental, member = read_workbook(catalog_path, '产品款式表')
        extra_names = sheet_names(supplemental)
        catalog = load_product_catalog(catalog_path, supplemental)
        # Do not borrow images from a different material table when the main
        # workbook already supplies its own material master.
        if '材料表' not in tables and '材料表' in extra_names:
            from material_catalog import load_material_catalog
            material_catalog = load_material_catalog(catalog_path, supplemental)
        for name in ('材料表', 'BOM单', '生产进度表'):
            if name not in tables and name in extra_names:
                tables[name] = _records(supplemental, name, Path(catalog_path).name + '/' + member)
    report = inspect_tables(source, stamps, tables, catalog, workbook_name)
    report.material_catalog = material_catalog
    report.assert_unchanged()
    return report
