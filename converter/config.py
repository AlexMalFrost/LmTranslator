# -- coding: utf-8
"""Настройки и константы конвертера."""

import logging
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Optional

SKIP_DIR_NAMES = {".venv", "venv", "__pycache__", ".git", ".obsidian", "graphify-out", ".converter"}
SKIP_DIR_PREFIXES = ("md_output",)
SKIP_FILENAMES = {"desktop.ini", "Thumbs.db", ".DS_Store"}
DEFAULT_LOG_LEVEL = logging.INFO
TXT_EXT = ".txt"
DOCX_EXT = ".docx"
EXCEL_EXTS = frozenset({".xlsx", ".xls"})
SUPPORTED = {TXT_EXT, DOCX_EXT, *EXCEL_EXTS}
# DOCX не связывается с соседними глобальными фильтрами.
FILTER_TARGET_EXTS = {".xlsx", ".xls"}
UNSUPPORTED_LEGACY_EXTS = {".doc"}
XSL_LOOP_START = "%%#xsl:for-each"
XSL_ONCE_START = "%%#xsl:once"
XSL_IF_START = "%%#xsl:if"
XSL_END = "%%#xsl:end"
FILTER_PREFIX = "filter_"
MD_EXT = ".md"
TEMP_PREFIX = "~$"
XLSX_ENGINE_CALAMINE = "calamine"
XLSX_ENGINE_OPENPYXL = "openpyxl"
XLS_ENGINE = "xlrd"


@dataclass(frozen=True)
class Config:
    root: Path
    output_dir: Path
    manifest_path: Path | None = None
    output_alongside: bool = False
    resync: bool = True
    avoid_overwrite: bool = True
    overwrite: bool = False
    dry_run: bool = False
    skip_temp: bool = True
    skip_empty_sheets: bool = True
    skip_dir_names: frozenset[str] = field(default_factory=lambda: frozenset(SKIP_DIR_NAMES))
    skip_dir_prefixes: tuple[str, ...] = field(default_factory=lambda: tuple(SKIP_DIR_PREFIXES))
    skip_filenames: frozenset[str] = field(default_factory=lambda: frozenset(SKIP_FILENAMES))
    wide_limit: int = 10
    max_cell_len: int = 3000
    add_semantic_metadata: bool = True
    use_calamine: bool = True
    workers: int = 1


def default_config(root: Optional[Path] = None) -> Config:
    if root is None:
        root = Path(__file__).resolve().parent.parent
    return Config(root=root, output_dir=root / "md_output", manifest_path=root / "md_output" / "manifest.json")


@lru_cache(maxsize=1)
def _calamine_available() -> bool:
    try:
        import python_calamine  # noqa: F401
        return True
    except ImportError:
        return False


def xlsx_engine(cfg: Config) -> str:
    return XLSX_ENGINE_CALAMINE if cfg.use_calamine and _calamine_available() else XLSX_ENGINE_OPENPYXL
