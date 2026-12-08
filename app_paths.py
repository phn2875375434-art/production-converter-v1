from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path

APP_DIR_NAME = "ProductionOrderConverter"


def _ensure_directory(path: Path) -> Path | None:
    try:
        path.mkdir(parents=True, exist_ok=True)
        return path
    except OSError:
        return None


def user_data_dir() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or Path.home())
    preferred = base / APP_DIR_NAME
    fallback = Path(tempfile.gettempdir()) / APP_DIR_NAME
    for candidate in dict.fromkeys((preferred, fallback)):
        available = _ensure_directory(candidate)
        if available is not None:
            return available
    raise OSError("无法创建软件设置和日志目录。")


def resource_path(relative: str) -> Path:
    """Resolve bundled resources under PyInstaller and normal source execution."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative


def default_template_path() -> Path:
    return resource_path("assets/生产部生产单模板.xlsx")


def default_output_dir() -> Path:
    home = Path.home()
    for candidate in (home / "Desktop", home / "桌面", home / "Documents", home / "文档"):
        if candidate.exists():
            return candidate / "生产单输出"
    return home / "生产单输出"
