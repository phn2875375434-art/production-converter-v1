"""Read one identified workbook without extracting the image archive."""
from dataclasses import dataclass
from pathlib import Path
import zipfile
from xlsx_xml import XlsxError, sheet_names

@dataclass(frozen=True)
class FileStamp:
    path: Path
    size: int
    modified: int

    @classmethod
    def capture(cls, path):
        path = Path(path).resolve()
        stat = path.stat()
        return cls(path, stat.st_size, stat.st_mtime_ns)

    def check(self):
        try:
            current = self.capture(self.path)
        except OSError as exc:
            raise XlsxError(f"源文件已不可用，请重新读取：{self.path}") from exc
        if current != self:
            raise XlsxError(f"文件已变化，请重新读取后再生成：{self.path}")

def read_workbook(path, required_sheet):
    path = Path(path)
    if not path.is_file():
        raise XlsxError(f"找不到文件：{path}")
    if path.suffix.lower() == '.xlsx':
        data = path.read_bytes()
        if required_sheet not in sheet_names(data):
            raise XlsxError(f"工作簿缺少“{required_sheet}”。")
        return data, path.name
    if path.suffix.lower() != '.zip':
        raise XlsxError("请选择 .xlsx 或 .zip 文件。")
    try:
        with zipfile.ZipFile(path) as archive:
            candidates = []
            for info in archive.infolist():
                if not info.filename.lower().endswith('.xlsx') or info.filename.startswith('__MACOSX/') or Path(info.filename).name.startswith('~$'):
                    continue
                if info.file_size > 256 * 1024 * 1024:
                    raise XlsxError(f"包内 Excel 过大，无法安全读取：{info.filename}")
                data = archive.read(info)
                if required_sheet in sheet_names(data):
                    candidates.append((data, info.filename))
            if not candidates:
                hint = "此包可能只有款式资料，请另选用料表 Excel，并将此包作为补充资料 ZIP。" if required_sheet == '生产订单用料表' else ""
                raise XlsxError(f"ZIP 中没有包含“{required_sheet}”的 Excel。{hint}")
            if len(candidates) != 1:
                raise XlsxError(f"ZIP 中有多份包含“{required_sheet}”的 Excel，请拆分后重试。")
            return candidates[0]
    except zipfile.BadZipFile as exc:
        raise XlsxError("综合表 ZIP 已损坏或不是有效的 ZIP 文件。") from exc
