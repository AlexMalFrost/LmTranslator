# -- coding: utf-8 --
"""Настройки и константы конвертера."""

from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Optional


# ==================== МОДУЛЬНЫЕ КОНСТАНТЫ ====================

# Имена/префиксы
SKIP_DIR_NAMES = {".venv", "venv", "__pycache__", ".git", ".obsidian", "graphify-out"}
SKIP_DIR_PREFIXES = ("md_output",)
SKIP_FILENAMES = {"desktop.ini", "Thumbs.db", ".DS_Store"}

# Расширения
TXT_EXT = ".txt"
EXCEL_EXTS = frozenset({".xlsx", ".xls"})
SUPPORTED = {".txt", ".xlsx", ".xls"}               # этап 4: + .docx
FILTER_TARGET_EXTS = {".xlsx", ".xls"}              # этап 4: НЕ трогать
UNSUPPORTED_LEGACY_EXTS = {".doc"}

# XSL-директивы
XSL_LOOP_START = "%%#xsl:for-each"
XSL_ONCE_START = "%%#xsl:once"
XSL_IF_START = "%%#xsl:if"
XSL_END = "%%#xsl:end"

# Префиксы/суффиксы
FILTER_PREFIX = "filter_"
MD_EXT = ".md"
TEMP_PREFIX = "~$"

# Движки
XLSX_ENGINE_CALAMINE = "calamine"
XLSX_ENGINE_OPENPYXL = "openpyxl"
XLS_ENGINE = "xlrd"


# ==================== CONFIG ====================

@dataclass(frozen=True)
class Config:
    """Настройки одного прогона конвертера.

    frozen=True: поля не переприсваиваются в рантайме.
    Коллекции — только frozenset/tuple, чтобы содержимое тоже не мутировалось.
    """
    root: Path
    output_dir: Path

    # поведение обхода/записи
    output_alongside: bool = False
    resync: bool = True
    avoid_overwrite: bool = True
    skip_temp: bool = True
    skip_empty_sheets: bool = True

    # обход ФС
    skip_dir_names: frozenset[str] = field(
        default_factory=lambda: frozenset(SKIP_DIR_NAMES)
    )
    skip_dir_prefixes: tuple[str, ...] = field(
        default_factory=lambda: tuple(SKIP_DIR_PREFIXES)
    )
    skip_filenames: frozenset[str] = field(
        default_factory=lambda: frozenset(SKIP_FILENAMES)
    )

    # рендер
    wide_limit: int = 10
    max_cell_len: int = 3000

    # метаданные
    add_semantic_metadata: bool = True

    # движок
    use_calamine: bool = True


def default_config(root: Optional[Path] = None) -> Config:
    """Config с настройками v3 по умолчанию.
    Значения совпадают с convert_to_md_new_v3.py — поведение байт-в-байт.
    """
    if root is None:
        root = Path(__file__).resolve().parent.parent
    return Config(root=root, output_dir=root / "md_output")


# ==================== ДВИЖОК XLSX ====================

@lru_cache(maxsize=1)
def _calamine_available() -> bool:
    """Установлен ли python-calamine. Кэшируется — импорт небыстрый."""
    try:
        import python_calamine  # noqa: F401
        return True
    except ImportError:
        return False


def xlsx_engine(cfg: Config) -> str:
    """Движок для .xlsx: calamine (быстрее) или openpyxl."""
    if cfg.use_calamine and _calamine_available():
        return XLSX_ENGINE_CALAMINE
    return XLSX_ENGINE_OPENPYXL