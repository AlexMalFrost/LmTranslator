# -- coding: utf-8 --
"""Очистка значений ячеек для Markdown.

Публичная функция одна: clean_cell. Зависит от Config.max_cell_len.
"""

import math
import re
from datetime import date, datetime

from .config import Config


# ==================== ПРЕДКОМПИЛИРОВАННЫЕ REGEX ====================

# 2+ пробела/таба -> один пробел
_RE_WS2 = re.compile(r"[ \t]{2,}")

# Переносы строк с окружающими пробелами -> "; "
# (чтобы не ломать Markdown-таблицы)
_RE_NEWLINES = re.compile(r"\s*\n\s*")

# Плейсхолдеры защищённых %%-блоков: \x01TPL0\x01, \x01TPL1\x01, ...
_RE_TOKEN = re.compile(r"\x01TPL\d+\x01")


def _protect_percent_blocks(s: str):
    """Прячет все блоки %%...%% за плейсхолдеры \x01TPL0\x01, \x01TPL1\x01, ...

    Зачем: при очистке ячеек (переносы строк, схлопывание пробелов)
    нельзя разрезать или модифицировать %%-шаблоны.

    Возвращает:
    - строка с плейсхолдерами вместо блоков
    - словарь {плейсхолдер: оригинальный_блок_включая_оба_%%}

    Обрабатывает соседние блоки ...end%%%%begin... корректно.
    """
    protected = {}
    out = []
    i = 0
    idx = 0

    while True:
        start = s.find("%%", i)
        if start == -1:
            out.append(s[i:])
            break

        end = s.find("%%", start + 2)
        if end == -1:
            # Одиночные %% без пары — не трогаем дальше
            out.append(s[i:])
            break

        out.append(s[i:start])

        token = f"\x01TPL{idx}\x01"
        protected[token] = s[start:end + 2]
        out.append(token)

        idx += 1
        i = end + 2

    return "".join(out), protected


def clean_cell(v, cfg: Config) -> str:
    """Очищает значение ячейки Excel для Markdown.

    Шаги:
    1) None, NaN, даты
    2) Защита %%-блоков (прячем за плейсхолдеры)
    3) Экранирование |, замена переносов, схлопывание пробелов
    4) Обрезка длинных ячеек (если нет %%-блоков)
    5) Восстановление %%-блоков
    """
    if v is None:
        return ""
    if isinstance(v, float) and math.isnan(v):
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%Y")

    s = str(v).strip()
    if s.lower() == "nan":
        return ""

    # 1) Прячем всё между %%...%% включительно
    s, templates = _protect_percent_blocks(s)

    # 2) Чистим только обычный текст, НЕ трогая плейсхолдеры
    s = s.replace("|", "\\|")
    s = _RE_NEWLINES.sub("; ", s)
    s = _RE_WS2.sub(" ", s)

    # 3) Обрезание — до восстановления шаблонов, чтобы не разрезать %%-блок
    if len(s) > cfg.max_cell_len and not templates:
        s = s[:cfg.max_cell_len] + " …[обрезано]"

    # 4) Возвращаем шаблоны на место одним re.sub
    if templates:
        s = _RE_TOKEN.sub(lambda m: templates[m.group(0)], s)

    return s