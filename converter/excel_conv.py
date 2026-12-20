"""Excel: имена листов, чтение книги и рендер Markdown."""

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import pandas as pd

from .cells import clean_cell
from .config import Config, XLS_ENGINE, XSL_END, XSL_IF_START, XSL_LOOP_START, XSL_ONCE_START, xlsx_engine
from .tables import _collapse_zero_rows, _is_meaningful_row, minimal_table, records_block

_RE_BAD_CHARS = re.compile(r'[\/:*?"<>|\x00-\x1f]')
_RE_PERCENT_TAG = re.compile(r'(%%.*?%%)', re.DOTALL)


@dataclass(frozen=True)
class SheetPlan:
    sheet_name: str | None
    safe_base: str


@dataclass(frozen=True)
class SheetResult(SheetPlan):
    content: str
    is_empty: bool


def _sanitize_sheet_name(name: str) -> str:
    return _RE_BAD_CHARS.sub(' ', str(name)).strip(' .') or 'sheet'


def _unique_sheet_bases(sheet_names: list[str]) -> list[str]:
    bases, seen = [], set()
    for name in sheet_names:
        base = _sanitize_sheet_name(name)
        candidate, i = base, 2
        while candidate in seen:
            candidate = f'{base}{i}'
            i += 1
        seen.add(candidate)
        bases.append(candidate)
    return bases


def plan_excel_sheets(sheet_names: list[str]) -> list[SheetPlan]:
    return [SheetPlan(name, base) for name, base in zip(sheet_names, _unique_sheet_bases(sheet_names))]


def _is_xsl_directive(value: str) -> bool:
    # В отличие от tables._is_xsl, здесь учитываются все четыре директивы.
    return value.lstrip().startswith((XSL_LOOP_START, XSL_ONCE_START, XSL_IF_START, XSL_END))


def _format_xsl_tag(tag: str, stack: list, counters: dict) -> str:
    value = tag.strip()
    if value.startswith(XSL_LOOP_START):
        num = counters['loop'] = counters.get('loop', 0) + 1
        stack.append(('loop', num))
        return f'**Цикл для перебора коллекции #{num}:** `{value}`'
    if value.startswith(XSL_ONCE_START):
        stack.append(('once', None))
        return f'**Открывающая команда, задающая условие, что блок внутри выполнится только один раз:** `{value}`'
    if value.startswith(XSL_IF_START):
        stack.append(('if', None))
        return f'**Условие отображения блока:** `{value}`'
    if value.startswith(XSL_END):
        kind, num = stack.pop() if stack else ('unknown', None)
        labels = {'once': 'Закрывающая команда условия однократного выполнения',
                  'loop': f'Конец цикла #{num}', 'if': 'Конец условия'}
        return f'**{labels.get(kind, "Конец блока")}:** `{value}`'
    return f'`{value}`'


def _format_value_with_code(value: str) -> str:
    return _RE_PERCENT_TAG.sub(r'`\1`', value.replace('%%%%', '%%\n%%')) if '%%' in value else value


def _is_template_block(rows: list) -> bool:
    total = 0
    for row in rows:
        for cell in row:
            if '%%#xsl:' in cell:
                return True
            total += cell.count('%%')
    return total >= 2


def _render_xsl_template_block(rows: list) -> str:
    stack, counters, out = [], {}, []
    pending_headers = None
    for row in rows:
        non_empty = [(i, value) for i, value in enumerate(row) if value != '']
        if not non_empty:
            continue
        if len(non_empty) == 1 and _is_xsl_directive(non_empty[0][1]):
            out.append(_format_xsl_tag(non_empty[0][1], stack, counters))
            continue
        if len(non_empty) == 1 and '%%' not in non_empty[0][1]:
            if pending_headers:
                out.extend(f'- **{header}**' for header in pending_headers if header)
                pending_headers = None
            out.append(f'### {non_empty[0][1]}')
            continue
        if not any('%%' in value for _, value in non_empty):
            if pending_headers:
                out.extend(f'- **{header}**' for header in pending_headers if header)
            pending_headers = row
        elif pending_headers:
            for i in range(max(len(pending_headers), len(row))):
                header = pending_headers[i] if i < len(pending_headers) else ''
                value = row[i] if i < len(row) else ''
                if header and value:
                    out.append(f'- **{header}:** {_format_value_with_code(value)}')
                elif value:
                    out.append(f'- **Поле {i + 1}:** {_format_value_with_code(value)}')
                elif header:
                    out.append(f'- **{header}**')
            pending_headers = None
        else:
            out.extend(f'- **Колонка {i + 1}:** {_format_value_with_code(value)}'
                       for i, value in non_empty)
    if pending_headers:
        out.extend(f'- **{header}**' for header in pending_headers if header)
    return '\n\n'.join(out).strip()


def _split_into_blocks(raw: pd.DataFrame, cfg: Config) -> list:
    blocks, current = [], []
    for row in raw.itertuples(index=False, name=None):
        cleaned = [clean_cell(value, cfg) for value in row]
        if any(cleaned):
            current.append(cleaned)
        elif current:
            blocks.append(current)
            current = []
    if current:
        blocks.append(current)
    return blocks


def _render_table_block(rows: list, table_num: int, cfg: Config) -> str:
    rows = [row for row in rows if _is_meaningful_row(row)]
    if not rows:
        return ''
    if _is_template_block(rows):
        return _render_xsl_template_block(rows)

    pre = []
    while rows and sum(bool(cell) for cell in rows[0]) == 1 and not any('%%' in cell for cell in rows[0]):
        pre.append(next(cell for cell in rows.pop(0) if cell))
    if not rows:
        return '\n'.join(pre)

    header, data_start = rows[0], 1
    if len(rows) > 1:
        sub = rows[1]
        if not sub[0] and sum(bool(cell) for cell in sub) >= 3 and not any('%%' in cell for cell in sub):
            merged, last_top = [], ''
            for top, bottom in zip(header, sub):
                if top:
                    last_top = top
                if top and bottom and top != bottom:
                    merged.append(f'{top} ({bottom})')
                elif bottom:
                    merged.append(f'{last_top} ({bottom})' if last_top else bottom)
                else:
                    merged.append(top)
            header, data_start = merged, 2

    body = [row for row in rows[data_start:] if row != header]
    keep = [i for i in range(len(header)) if header[i] or any(i < len(row) and row[i] for row in body)]
    if keep:
        header = [header[i] or f'Колонка {i + 1}' for i in keep]
        body = [[row[i] if i < len(row) else '' for i in keep] for row in body]
    body, notes = _collapse_zero_rows(body)
    out = ['\n'.join(pre) + '\n'] if pre else []
    if not body:
        out.append(', '.join(header))
    elif len(header) > cfg.wide_limit:
        out.append(f'### Таблица {table_num} ({len(header)} столбцов, {len(body)} строк)\n')
        out.append(records_block(header, body))
    else:
        out.append(minimal_table(header, body))
    if notes:
        out.append('\n' + '\n'.join(notes))
    return '\n'.join(out).strip()


def convert_excel(path: Path, cfg: Config, *, should_convert: Callable[[list[SheetPlan]], bool] | None = None) -> list[SheetResult] | None:
    """Открывает книгу один раз. None означает, что выходы уже актуальны."""
    engine = xlsx_engine(cfg) if path.suffix.lower() == '.xlsx' else XLS_ENGINE
    results = []
    with pd.ExcelFile(path, engine=engine) as book:
        sheets = plan_excel_sheets(book.sheet_names)
        if should_convert is not None and not should_convert(sheets):
            return None
        for sheet in sheets:
            name = sheet.sheet_name
            raw = pd.read_excel(book, sheet_name=name, header=None, dtype=object)
            raw = raw.dropna(how='all', axis=1)
            rendered = []
            if not raw.dropna(how='all', axis=0).empty:
                for index, block in enumerate(_split_into_blocks(raw, cfg), 1):
                    text = _render_table_block(block, index, cfg)
                    if text:
                        rendered.append(text)
            if rendered:
                content = '\n\n'.join([f'## Лист: {name}', '', *rendered]).strip()
            else:
                content = f'## Лист: {name}\n\n*(пустой лист)*\n'
            results.append(SheetResult(name, sheet.safe_base, content, not rendered))
    return results
