"""Material images: exact code and table-scoped attachment matching only."""
from collections import defaultdict
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import PurePosixPath, Path
import re
import zipfile

from PIL import Image
from image_embed import _prepare_image
from xlsx_xml import read_sheet_rows, XlsxError


@dataclass
class MaterialInfo:
    code: str
    name: str = ''
    unit: str = ''
    members: list[str] = field(default_factory=list)
    conflict: bool = False
    problem: str = ''


class MaterialCatalog:
    def __init__(self, path, records):
        self.zip_path = Path(path)
        self.records = records

    def image(self, code):
        info = self.records.get(code)
        if not code:
            return None, '缺材料编号，未配图'
        if not info:
            return None, '材料表无对应编号，未配图'
        if info.conflict:
            return None, '同编号材料或图片有冲突，未配图'
        if not info.members:
            return None, info.problem or '材料未提供图片'
        with zipfile.ZipFile(self.zip_path) as archive:
            for member in info.members:
                try:
                    if archive.getinfo(member).file_size > 40 * 1024 * 1024:
                        continue
                    raw = archive.read(member)
                    # Decode once and bound the image cached for this generation.
                    data, _, _ = _prepare_image(raw, max_side=800)
                    return data, '已配图'
                except (KeyError, OSError, ValueError, Image.DecompressionBombError, XlsxError):
                    continue
        return None, '图片损坏或过大，未配图'


def load_material_catalog(path, data):
    rows = read_sheet_rows(data, '材料表')
    if not rows:
        return MaterialCatalog(path, {})
    headers = [str(v or '').strip() for v in rows[0]]
    grouped = defaultdict(list)
    with zipfile.ZipFile(path) as archive:
        by_name = defaultdict(list)
        for member in archive.infolist():
            if not member.is_dir() and '/材料表/' in member.filename.replace('\\', '/'):
                by_name[PurePosixPath(member.filename.replace('\\', '/')).name].append(member)
        for values in rows[1:]:
            def get(name):
                i = headers.index(name) if name in headers else -1
                return str(values[i] or '').strip() if 0 <= i < len(values) else ''
            code = get('材料编号')
            if not code:
                continue
            names = []
            for i, h in enumerate(headers):
                if h == '图片' and i < len(values) and values[i]:
                    names.extend(n.strip() for n in re.split('[,，\n]', str(values[i])) if n.strip())
            members, signatures, problem = [], set(), ''
            for name in dict.fromkeys(names):
                hits = by_name.get(name, [])
                if len(hits) == 1:
                    members.append(hits[0].filename)
                    signatures.add((hits[0].CRC, hits[0].file_size))
                else:
                    problem = '图片附件重名，未配图' if hits else '未找到图片附件'
            grouped[code].append((get('材料名称'), get('单位'), get('材料类别'), members, frozenset(signatures), problem))
    result = {}
    for code, records in grouped.items():
        identity_conflict = len({r[:3] for r in records}) > 1
        image_conflict = len({r[4] for r in records if r[4]}) > 1
        result[code] = MaterialInfo(code, records[0][0], records[0][1],
                                   list(dict.fromkeys(m for r in records for m in r[3])),
                                   identity_conflict or image_conflict or any(r[5] == '图片附件重名，未配图' for r in records),
                                   next((r[5] for r in records if r[5]), ''))
    return MaterialCatalog(path, result)
