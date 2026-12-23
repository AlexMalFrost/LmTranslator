"""Преобразование тела DOCX в Markdown без записи результата."""

import re
from pathlib import Path

from docx import Document
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

from .config import Config
from .tables import minimal_table

_HEADING_BY_ID = {
    **{str(level): level for level in range(1, 5)},
    **{f"heading{level}": min(level, 4) for level in range(1, 10)},
    "title": 1,
}
_HEADING_NAME = re.compile(r"(?:heading|заголовок)\s*([1-9])")
_LIST_NAME = re.compile(r"^(?:list|список|маркированный список|нумерованный список)(?:\s|$)")
_CELL_NEWLINE = re.compile(r"\s*\n\s*")
_CELL_SPACES = re.compile(r"[ \t]{2,}")


def _heading_level(style_id: str, style_name: str) -> int:
    if style_id in _HEADING_BY_ID:
        return _HEADING_BY_ID[style_id]
    if style_name in {"title", "название"}:
        return 1
    match = _HEADING_NAME.fullmatch(style_name)
    return min(int(match[1]), 4) if match else 0


def _is_list(paragraph: Paragraph, style_id: str, style_name: str) -> bool:
    props = paragraph._p.pPr
    num = props.numPr if props is not None else None
    if num is not None and num.numId is not None:
        return num.numId.val != 0
    return style_id.startswith("list") or bool(_LIST_NAME.match(style_name))


def _clean_cell(text: str, max_len: int) -> str:
    # В Word нет Excel/XSL-исключения для %%…%%: разделители экранируем везде.
    text = text.strip()
    if text.lower() == "nan":
        return ""
    text = (text.replace("\\", "\\\\").replace("|", "\\|"))
    text = _CELL_SPACES.sub(" ", _CELL_NEWLINE.sub("; ", text))
    if len(text) > max_len:
        text = text[:max_len] + " …[обрезано]"
    return text


def _render_table(table: Table, cfg: Config) -> str:
    rows = []
    for row in table.rows:
        cells = [""] * row.grid_cols_before
        # row.cells повторяет исходную ячейку на каждой позиции объединения.
        # Обходим физические ячейки Word: текст только в начале объединения.
        for tc in row._tr.tc_lst:
            if tc.vMerge == "continue":
                cells.extend([""] * tc.grid_span)
            else:
                cells.append(_clean_cell(_Cell(tc, table).text, cfg.max_cell_len))
                cells.extend([""] * (tc.grid_span - 1))
        cells.extend([""] * row.grid_cols_after)
        if any(cells) and (not rows or cells != rows[-1]):
            rows.append(cells)
    if not rows:
        return ""
    width = max(map(len, rows))
    for row in rows:
        row.extend([""] * (width - len(row)))
    return minimal_table(rows[0], rows[1:])


def convert_docx(path: Path, cfg: Config) -> str:
    """Вернуть Markdown без YAML; ошибки чтения передать вызывающему коду."""
    # iter_inner_content отдаёт абзацы и таблицы в исходном порядке.
    doc = Document(path)
    blocks: list[str] = []
    list_items: list[str] = []

    def flush_list() -> None:
        if list_items:
            blocks.append("\n".join(list_items))
            list_items.clear()

    for item in doc.iter_inner_content():
        if isinstance(item, Table):
            table_md = _render_table(item, cfg)
            if table_md:
                flush_list()
                blocks.append(table_md)
            continue
        text = item.text.strip()
        if not text:
            continue
        style = item.style
        style_id = (style.style_id or "").casefold() if style else ""
        style_name = (style.name or "").strip().casefold() if style else ""
        level = _heading_level(style_id, style_name)
        if not level and _is_list(item, style_id, style_name):
            list_items.append(f"- {text}")
            continue
        flush_list()
        blocks.append(f"{'#' * level} {text}" if level else text)

    flush_list()
    return "\n\n".join(blocks)
