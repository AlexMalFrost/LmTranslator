#!/usr/bin/env python3
"""Свертка: сравнивает свежий выхлоп конвертера с эталоном (baseline).

Использование:
    python scripts/verify.py                  # сравнить tests/actual с tests/baseline
    python scripts/verify.py --snapshot       # зафиксировать baseline из tests/actual

Параметры:
    --actual    папка свежего выхлопа (по умолчанию tests/actual)
    --baseline  папка эталона (по умолчанию tests/baseline)

Коды возврата: 0 — совпадает, 1 — есть расхождения, 2 — ошибка запуска.
"""
import argparse
import re
import shutil
import sys
from pathlib import Path

# Строка "converted: ..." содержит дату, поэтому она всегда "отличается".
# Свертка игнорирует её содержимое, сверяя только факт наличия строки.
CONVERTED_RE = re.compile(r"^converted:.*$", re.MULTILINE)
SKIP_DIRS = {"__pycache__", ".git"}


def collect_files(root: Path) -> dict:
    """Относительные пути всех файлов под root."""
    out = {}
    for p in root.rglob("*"):
        if not p.is_file():
            continue
        parts = p.relative_to(root).parts
        if any(part in SKIP_DIRS for part in parts[:-1]):
            continue
        out["/".join(parts)] = p
    return out


def normalize(path: Path):
    """Текст: убрать строку converted и привести переводы строк. Бинарник: None."""
    try:
        text = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        return None
    text = CONVERTED_RE.sub("converted: <normalized>", text)
    return text.replace("\r\n", "\n")


def files_equal(a: Path, b: Path) -> bool:
    na, nb = normalize(a), normalize(b)
    if na is not None and nb is not None:
        return na == nb
    if na is None and nb is None:
        return a.read_bytes() == b.read_bytes()
    return False  # текстовый сравнивается с бинарным — расхождение


def main() -> int:
    ap = argparse.ArgumentParser(description="Свертка выхлопа конвертера с эталоном")
    ap.add_argument("--actual", default="tests/actual")
    ap.add_argument("--baseline", default="tests/baseline")
    ap.add_argument("--snapshot", action="store_true",
                    help="зафиксировать tests/actual как новый baseline")
    args = ap.parse_args()

    actual, baseline = Path(args.actual), Path(args.baseline)
    if not actual.is_dir():
        print(f"[ОШИБКА] нет папки с выхлопом: {actual}")
        return 2

    if args.snapshot or not baseline.is_dir():
        if baseline.exists():
            shutil.rmtree(baseline)
        shutil.copytree(actual, baseline)
        print(f"Baseline зафиксирован: {actual} -> {baseline}")
        return 0

    act = collect_files(actual)
    base = collect_files(baseline)

    added = sorted(set(act) - set(base))
    missing = sorted(set(base) - set(act))
    changed = sorted(
        rel for rel in set(act) & set(base)
        if not files_equal(act[rel], base[rel])
    )

    total = len(base)
    if added or missing or changed:
        for rel in missing:
            print(f"  ОТСУТСТВУЕТ в выхлопе:  {rel}")
        for rel in added:
            print(f"  ЛИШНИЙ в выхлопе:       {rel}")
        for rel in changed:
            print(f"  ИЗМЕНИЛСЯ:              {rel}")
        print()
        print(f"РАСХОЖДЕНИЯ: изменено {len(changed)}, лишних {len(added)}, "
              f"отсутствует {len(missing)} из {total} эталонных файлов.")
        return 1

    print(f"OK: {total} файлов совпадают с baseline.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
