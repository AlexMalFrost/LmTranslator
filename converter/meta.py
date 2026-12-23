"""Формирование YAML frontmatter."""

import re
from datetime import date
from pathlib import Path

import yaml

from .config import Config, DOCX_EXT, FILTER_PREFIX, FILTER_TARGET_EXTS, MD_EXT, TXT_EXT
from .paths import find_global_filter

_RE_UQO = re.compile(r'uqo\s*\(\s*"([^"]+)"')
_RE_PARAM = re.compile(r'param\s*\(\s*([A-Za-z_][A-Za-z0-9_]*)\s*[,)]')
_RE_WORDS = re.compile(r"[A-Za-zА-Яа-яЁё0-9]{3,}")


def strip_ext(name: str) -> str:
    for ext in (".xlsx", ".xls", DOCX_EXT, TXT_EXT, MD_EXT):
        if name.lower().endswith(ext):
            return name[:-len(ext)]
    return name


def humanize(name: str) -> str:
    return re.sub(r"\s{2,}", " ", name.replace("_", " ")).strip() or "Без названия"


def extract_parameters(content: str) -> list[str]:
    return list(dict.fromkeys(_RE_UQO.findall(content) + _RE_PARAM.findall(content)))


def make_keywords(title: str, entity: str, sheet: str | None) -> list[str]:
    keywords = list(dict.fromkeys(_RE_WORDS.findall(title)))
    for extra in (entity, sheet):
        if extra and extra not in keywords:
            keywords.append(extra)
    return keywords[:12]


def build_frontmatter(file_path: Path, cfg: Config, sheet: str | None = None,
                      content: str = "", empty: bool = False) -> str:
    relative = file_path.relative_to(cfg.root)
    folders = relative.parts[:-1]
    entity = folders[0] if folders else cfg.root.name
    suffix = file_path.suffix.lower()
    is_filter_txt = suffix == TXT_EXT and file_path.name.startswith(FILTER_PREFIX)
    meta = {
        "filename": f"[[{file_path.stem}]]",
        "entity": f"[[{entity}]]",
        "folders": [f"[[{folder}]]" for folder in folders],
        "file_type": suffix.lstrip("."),
        "converted": date.today().isoformat(),
    }
    if suffix in FILTER_TARGET_EXTS:
        global_filter = find_global_filter(file_path, cfg)
        if global_filter:
            meta["globalfilter"] = f"[[{global_filter}]]"
    if sheet is not None:
        meta["sheet"] = sheet
    if cfg.add_semantic_metadata:
        stem = strip_ext(file_path.name)
        base = humanize(stem[len(FILTER_PREFIX):] if is_filter_txt else stem)
        if is_filter_txt:
            title = f"Фильтр: {base}"
            description = f"Глобальный фильтр отчёта «{base}»"
        else:
            title = f"{base} — {sheet}" if sheet else base
            description = f"Шаблон отчёта «{base}»"
            if sheet:
                description += f", лист «{sheet}»"
        if empty:
            description += " (пустой лист)"
        meta["title"] = title
        meta["description"] = description
        keywords = make_keywords(base, entity, sheet)
        if keywords:
            meta["keywords"] = keywords
        parameters = extract_parameters(content)
        if parameters:
            meta["parameters"] = parameters
    if empty:
        meta["empty"] = True
    return "---\n" + yaml.safe_dump(meta, allow_unicode=True, sort_keys=False, width=10**6) + "---\n\n"
