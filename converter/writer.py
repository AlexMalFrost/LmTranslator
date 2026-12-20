"""Планирование, запись и очистка выходных Markdown-файлов."""

import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Protocol

from .config import Config, MD_EXT
from .paths import unique_path, win_long_path

logger = logging.getLogger(__name__)


class OutputSpec(Protocol):
    @property
    def sheet_name(self) -> str | None: ...

    @property
    def safe_base(self) -> str: ...


@dataclass(frozen=True)
class PlannedOutput:
    src: Path
    out: Path
    sheet: str | None


def output_path_for(src: Path, cfg: Config, sheet_suffix: str | None = None) -> Path:
    name = src.name + (f'.{sheet_suffix}' if sheet_suffix else '') + MD_EXT
    return (src.parent if cfg.output_alongside else cfg.output_dir) / name


def plan_outputs(src: Path, sheets: Iterable[OutputSpec], cfg: Config) -> list[PlannedOutput]:
    return [PlannedOutput(src, output_path_for(src, cfg, sheet.safe_base if sheet.sheet_name is not None else None),
                          sheet.sheet_name) for sheet in sheets]


def _frontmatter_filename(out: Path) -> str:
    try:
        with out.open('r', encoding='utf-8') as stream:
            if stream.readline().strip() != '---':
                return ''
            for line in stream:
                line = line.strip()
                if line == '---':
                    break
                if line.startswith('filename:'):
                    value = line[len('filename:'):].strip().strip("'\"")
                    return value[2:-2] if value.startswith('[[') and value.endswith(']]') else value
    except OSError:
        return ''
    return ''


def is_stale(src: Path, out: Path, cfg: Config) -> bool:
    return not out.exists() or (cfg.resync and src.stat().st_mtime > out.stat().st_mtime)


def write_md(planned: PlannedOutput, frontmatter: str, content: str, cfg: Config) -> Path:
    out = planned.out
    if cfg.avoid_overwrite and out.exists() and _frontmatter_filename(out) != planned.src.stem:
        out = unique_path(out)
    safe = win_long_path(out)
    safe.parent.mkdir(parents=True, exist_ok=True)
    safe.write_text(frontmatter + content, encoding='utf-8')
    return out


def prune_stale(src: Path, expected: set[Path], cfg: Config) -> list[Path]:
    if cfg.avoid_overwrite:
        return []
    directory = src.parent if cfg.output_alongside else cfg.output_dir
    if not directory.exists():
        return []
    removed = []
    legacy = src.name + MD_EXT
    for old in directory.iterdir():
        if (old.name != legacy and old.name.startswith(src.name + '.')
                and old.name.endswith(MD_EXT) and old.is_file() and old.resolve() not in expected):
            old.unlink()
            removed.append(old)
            logger.info('Удалён устаревший %s', old.name)
    return removed
