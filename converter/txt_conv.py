"""Чтение текстовых исходников."""

from pathlib import Path

from .config import Config


def convert_txt(path: Path, cfg: Config) -> str:
    for encoding in ("utf-8", "utf-8-sig", "cp1251", "cp1252"):
        try:
            return path.read_text(encoding=encoding)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace")
