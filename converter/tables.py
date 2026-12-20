"""Рендер таблиц и обработка очищенных строк."""

from .config import XSL_END, XSL_LOOP_START


def minimal_table(header: list, rows: list) -> str:
    return "\n".join([
        "| " + " | ".join(header) + " |",
        "| " + "| ".join([" --- "] * len(header)) + "|",
        *("| " + " | ".join(row) + " |" for row in rows),
    ])


def _is_xsl(value: str) -> bool:
    # Для нумерации в широких таблицах учитываются только loop и end.
    return value.lstrip().startswith((XSL_LOOP_START, XSL_END))


def _pair_label(header_name: str, value: str) -> str:
    value = value.lstrip()
    if value.startswith(XSL_LOOP_START):
        return "Цикл для перебора коллекции"
    if value.startswith(XSL_END):
        return "Конец цикла"
    return header_name


def records_block(header: list, rows: list) -> str:
    out = []
    for i, row in enumerate(rows, 1):
        counter = 0
        pairs = []
        for name, value in zip(header, row):
            if not value:
                continue
            label = _pair_label(name, value)
            if _is_xsl(value):
                counter += 1
                label += f" #{counter}"
            pairs.append(f"- {label}: {value}")
        if pairs:
            out.append(f"#### Строка {i}\n" + "\n".join(pairs) + "\n")
    return "\n".join(out).strip()


def _is_meaningful_row(row: list) -> bool:
    non_empty = [(i, value) for i, value in enumerate(row) if value != ""]
    return bool(non_empty) and not (
        len(non_empty) == 1 and non_empty[0][0] == 0 and non_empty[0][1].isdigit()
    )


def _is_zero_template_row(row: list) -> bool:
    non_empty = [value for value in row if value != ""]
    zeros = sum(value in ("0", "0.0", "0,0") for value in non_empty)
    return zeros >= 2 and len(non_empty) - zeros <= 2


def _collapse_zero_rows(rows: list) -> tuple[list, list]:
    if len(rows) < 5:
        return rows, []
    kept, skipped = [], []
    group, examples = "Общий список", set()
    for row in rows:
        if sum(value != "" for value in row) == 1 and row[0] != "":
            group = row[0]
        elif _is_zero_template_row(row):
            label = row[1] if len(row) > 1 and row[1] else row[0]
            if not label.lower().startswith("итого"):
                if group in examples:
                    skipped.append(label)
                    continue
                examples.add(group)
        kept.append(row)
    if not skipped:
        return kept, []
    preview = ", ".join(skipped[:5])
    more = f" и ещё {len(skipped) - 5}" if len(skipped) > 5 else ""
    return kept, [f"*(Схлопнуто {len(skipped)} однотипных нулевых строк-заготовок МО: {preview}{more})*"]
