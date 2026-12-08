from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
import re
import zipfile

from PIL import Image
from workbook_source import read_workbook
from xlsx_xml import XlsxError, read_sheet_rows


@dataclass
class ProductRecord:
    row: int
    product_name: str
    category: str
    parent: str
    image_names: list[str]
    image_members: list[str]
    signatures: tuple = ()


@dataclass
class ProductInfo:
    sku: str
    product_name: str = ''
    category: str = ''
    image_names: list[str] = field(default_factory=list)
    image_members: list[str] = field(default_factory=list)
    records: list[ProductRecord] = field(default_factory=list)
    parents: list[str] = field(default_factory=list)
    children: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    conflict: bool = False
    selected_row: int | None = None

    @property
    def has_image(self):
        return bool(self.image_members)

    @property
    def needs_choice(self):
        return self.conflict and self.selected_row is None


class ProductCatalog:
    def __init__(self, zip_path, products):
        self.zip_path = Path(zip_path)
        self.products = products

    def get(self, sku):
        return self.products.get((sku or '').strip())

    def choose_record(self, sku, row):
        info = self.products[sku]
        record = next(r for r in info.records if r.row == row)
        info.product_name = record.product_name or info.product_name
        info.category = record.category or info.category
        info.image_names = list(record.image_names)
        info.image_members = list(record.image_members)
        info.selected_row = row

    def first_image_bytes(self, sku):
        info = self.get(sku)
        if not info or info.needs_choice:
            return None
        try:
            with zipfile.ZipFile(self.zip_path) as archive:
                for member in info.image_members:
                    try:
                        data = archive.read(member)
                        with Image.open(BytesIO(data)) as picture:
                            picture.verify()
                        return data
                    except (KeyError, OSError, ValueError, Image.DecompressionBombError):
                        continue
        except zipfile.BadZipFile as exc:
            raise XlsxError('综合表 ZIP 已损坏或不是有效的 ZIP 文件。') from exc
        return None


def load_product_catalog(zip_path, excel_bytes=None):
    if excel_bytes is None:
        excel_bytes, _ = read_workbook(zip_path, '产品款式表')
    rows = read_sheet_rows(excel_bytes, '产品款式表')
    if not rows:
        return ProductCatalog(zip_path, {})
    headers = [str(v or '').strip() for v in rows[0]]
    if '货号' not in headers:
        raise XlsxError('产品款式表缺少“货号”字段。')
    products = {}
    with zipfile.ZipFile(zip_path) as archive:
        by_name = defaultdict(list)
        for member in archive.infolist():
            if not member.is_dir() and Path(member.filename).suffix.lower() in ('.jpg', '.jpeg', '.png', '.webp', '.bmp'):
                by_name[Path(member.filename).name].append(member)
        for row_no, values in enumerate(rows[1:], 2):
            def value(name):
                index = headers.index(name) if name in headers else -1
                return str(values[index] or '').strip() if 0 <= index < len(values) else ''
            sku = value('货号')
            if not sku:
                continue
            info = products.setdefault(sku, ProductInfo(sku))
            image_names = []
            for index, header in enumerate(headers):
                if header == '图片' and index < len(values) and values[index]:
                    image_names.extend(x.strip() for x in re.split('[,，\\n]', str(values[index])) if x.strip())
            members, signatures = [], []
            for name in dict.fromkeys(image_names):
                hits = by_name.get(name, [])
                scoped = [x for x in hits if '/产品款式表/' in x.filename]
                hits = scoped or hits
                if len(hits) == 1:
                    members.append(hits[0].filename)
                    signatures.append((hits[0].CRC, hits[0].file_size))
                else:
                    info.warnings.append(f'产品款式表第 {row_no} 行：图片附件{"重名，不能确定来源" if hits else "未找到"}：{name}')
            info.records.append(ProductRecord(row_no, value('产品名称'), value('类目'), value('父记录'), image_names, members, tuple(signatures)))

    for info in products.values():
        # Reused components retain their own identity, never borrow parent images.
        candidates = [r for r in info.records if not r.parent] or info.records
        info.product_name = next((r.product_name for r in candidates if r.product_name), '')
        info.category = next((r.category for r in candidates if r.category), '')
        info.parents = list(dict.fromkeys(r.parent for r in info.records if r.parent))
        info.image_names = list(dict.fromkeys(n for r in candidates for n in r.image_names))
        seen = set()
        for record in candidates:
            for member, signature in zip(record.image_members, record.signatures):
                if signature not in seen:
                    seen.add(signature)
                    info.image_members.append(member)
        image_sets = {tuple(sorted(set(r.signatures))) for r in candidates if r.signatures}
        info.conflict = (len(image_sets) > 1 or len({r.product_name for r in candidates if r.product_name}) > 1
                         or len({r.category for r in candidates if r.category}) > 1)
        if info.conflict:
            info.warnings.append('同货号有多份不同的独立款式资料，请选择本次使用的记录。')
    for sku, info in products.items():
        for parent in info.parents:
            if parent in products and sku not in products[parent].children:
                products[parent].children.append(sku)
    return ProductCatalog(zip_path, products)
