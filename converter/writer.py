"""Планирование, запись и очистка выходных Markdown-файлов."""

import json
import logging
import os
import tempfile
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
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


def _manifest_relative_path(value: object, *, field: str) -> PurePosixPath:
    if not isinstance(value, str) or not value or "\\" in value:
        raise ValueError(f'{field}: ожидается относительный путь с разделителем /')
    path = PurePosixPath(value)
    if path.is_absolute() or any(part in ('', '.', '..') for part in value.split('/')):
        raise ValueError(f'{field}: недопустимый относительный путь: {value!r}')
    if path.parts and ':' in path.parts[0]:
        raise ValueError(f'{field}: абсолютный путь запрещён: {value!r}')
    return path


def load_manifest(path: Path, root: Path, output_dir: Path, *, alongside: bool = False) -> dict[str, list[str]]:
    """Прочитать manifest.json и проверить схему, границы путей и владельцев."""
    try:
        with path.open('r', encoding='utf-8') as stream:
            data = json.load(stream)
    except FileNotFoundError:
        return {}
    if not isinstance(data, dict):
        raise ValueError(f'Некорректный манифест {path}: корень должен быть объектом')

    root, output_dir = root.resolve(), output_dir.resolve()
    result: dict[str, list[str]] = {}
    owners: dict[str, str] = {}
    for source, outputs in data.items():
        src_rel = _manifest_relative_path(source, field='source')
        src_path = (root / Path(*src_rel.parts)).resolve()
        if root not in src_path.parents:
            raise ValueError(f'Путь исходника выходит за root: {source!r}')
        if not isinstance(outputs, list):
            raise ValueError(f'Выходы для {source!r} должны быть списком')
        normalized: list[str] = []
        for output in outputs:
            out_rel = _manifest_relative_path(output, field=f'output для {source!r}')
            out_path = (root / Path(*out_rel.parts)).resolve()
            if root not in out_path.parents:
                raise ValueError(f'Путь выхода выходит за root: {output!r}')
            if alongside:
                if out_path.parent != src_path.parent:
                    raise ValueError(f'Выход alongside должен быть рядом с исходником: {output!r}')
            elif output_dir not in out_path.parents:
                raise ValueError(f'Выход находится вне выбранного output: {output!r}')
            canonical = out_path.as_posix().casefold()
            previous = owners.setdefault(canonical, source)
            if previous != source:
                raise ValueError(f'Выход {output!r} указан у двух источников: {previous!r}, {source!r}')
            normalized.append(out_rel.as_posix())
        result[src_rel.as_posix()] = normalized
    return result


def save_manifest(path: Path, manifest: dict[str, list[str]]) -> bool:
    """Атомарно сохранить JSON; вернуть False, если содержимое не изменилось."""
    path = Path(path)
    if path.exists():
        with path.open('r', encoding='utf-8') as stream:
            if json.load(stream) == manifest:
                return False
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_name: str | None = None
    try:
        with tempfile.NamedTemporaryFile('w', encoding='utf-8', newline='\n', dir=path.parent,
                                         prefix=f'.{path.name}.', suffix='.tmp', delete=False) as stream:
            temp_name = stream.name
            json.dump(manifest, stream, ensure_ascii=False, indent=2)
            stream.write('\n')
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp_name, path)
        return True
    finally:
        if temp_name is not None:
            try:
                os.unlink(temp_name)
            except FileNotFoundError:
                pass


def output_path_for(src: Path, cfg: Config, sheet_suffix: str | None = None) -> Path:
    name = src.name + (f'.{sheet_suffix}' if sheet_suffix else '') + MD_EXT
    return (src.parent if cfg.output_alongside else cfg.output_dir) / name


def plan_outputs(src: Path, sheets: Iterable[OutputSpec], cfg: Config,
                 manifest: dict[str, list[str]] | None = None,
                 reserved: set[str] | None = None) -> list[PlannedOutput]:
    """Планировать выходы с учётом владельцев из манифеста и файлов на диске."""
    manifest = manifest or {}
    reserved = reserved if reserved is not None else set()
    root = cfg.root.resolve()
    source_key = src.resolve().relative_to(root).as_posix()
    owned = set(manifest.get(source_key, []))
    owner_by_output = {out: owner for owner, outputs in manifest.items() for out in outputs}
    result = []
    for sheet in sheets:
        candidate = output_path_for(src, cfg, sheet.safe_base if sheet.sheet_name is not None else None)
        candidate_key = candidate.resolve().relative_to(root).as_posix()
        if candidate_key in owned:
            chosen = candidate
        else:
            chosen = candidate
            index = 2
            while True:
                key = chosen.resolve().relative_to(root).as_posix()
                owner = owner_by_output.get(key)
                if key not in reserved and owner in (None, source_key) and (not chosen.exists() or owner == source_key):
                    if owner is None and chosen.exists():
                        logger.warning('Путь занят неотслеживаемым Markdown, выбрано новое имя: %s', chosen)
                        chosen = chosen.with_name(f'{chosen.stem}_{index}{chosen.suffix}')
                        index += 1
                        continue
                    break
                chosen = candidate.with_name(f'{candidate.stem}_{index}{candidate.suffix}')
                index += 1
        key = chosen.resolve().relative_to(root).as_posix()
        if key in reserved:
            raise ValueError(f'Коллизия выходного пути: {chosen}')
        reserved.add(key)
        result.append(PlannedOutput(src, chosen, sheet.sheet_name))
    return result


def is_stale(src: Path, out: Path, cfg: Config) -> bool:
    return not out.exists() or (cfg.resync and src.stat().st_mtime > out.stat().st_mtime)


def write_md(planned: PlannedOutput, frontmatter: str, content: str, cfg: Config) -> Path:
    out = planned.out
    safe = win_long_path(out)
    safe.parent.mkdir(parents=True, exist_ok=True)
    safe.write_text(frontmatter + content, encoding='utf-8')
    return out


def prune_stale(old_outputs: Iterable[str], expected: set[str], root: Path) -> list[Path]:
    removed = []
    for relative in old_outputs:
        if relative in expected:
            continue
        path = root / Path(*relative.split('/'))
        if path.is_file():
            path.unlink()
            removed.append(path)
            logger.info('Удалён устаревший %s', relative)
    return removed
