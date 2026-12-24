"""Обход дерева исходников и операции с путями."""

import os
from functools import lru_cache
from pathlib import Path

from .config import Config, FILTER_PREFIX, TXT_EXT


@lru_cache(maxsize=None)
def _dir_listing(directory: Path) -> tuple[Path, ...]:
    # При параллельном запуске каждый процесс будет иметь собственный кэш.
    if not directory.is_dir():
        return ()
    return tuple(sorted(p for p in directory.iterdir() if p.is_file()))


def iter_files(root: Path, cfg: Config):
    out_dir = cfg.output_dir.resolve()
    for dirpath, dirnames, filenames in os.walk(root):
        directory = Path(dirpath)
        # Штатная проверка запускается на отдельной копии tests/golden.
        # Исключаем только tests непосредственно в корне обхода.
        dirnames[:] = [
            name for name in dirnames
            if not (directory == root and os.path.normcase(name) == "tests")
            and name not in cfg.skip_dir_names
            and not name.startswith(cfg.skip_dir_prefixes)
            and (cfg.output_alongside or (directory / name).resolve() != out_dir)
        ]
        for name in filenames:
            yield directory / name


def find_global_filter(file_path: Path, cfg: Config, listing=_dir_listing) -> str:
    filter_stem = FILTER_PREFIX + file_path.stem
    parent = file_path.parent
    if (parent / (filter_stem + TXT_EXT)).is_file():
        return filter_stem
    try:
        rel = file_path.relative_to(cfg.root)
        entity_dir = cfg.root / rel.parts[0] if len(rel.parts) > 1 else cfg.root
    except ValueError:
        entity_dir = parent

    for directory in (entity_dir, parent) if entity_dir != parent else (parent,):
        for item in listing(directory):
            if item.suffix.lower() == TXT_EXT and item.stem.casefold() == filter_stem.casefold():
                return item.stem
    # В alongside рядом могут остаться filter_*.txt.md от удалённого TXT.
    for item in listing(parent):
        if item.suffix.lower() == TXT_EXT and item.name.lower().startswith(FILTER_PREFIX):
            return item.stem
    return ""


def win_long_path(path: Path) -> Path:
    resolved = str(path.resolve())
    prefix = "\\\\?\\"
    if os.name == "nt" and not resolved.startswith(prefix) and len(resolved) > 240:
        return Path(prefix + resolved)
    return path


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not candidate.exists():
            return candidate
        i += 1
