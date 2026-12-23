#!/usr/bin/env python3
"""Проверяет пакет на golden-фикстурах, при необходимости — на копии корпуса."""

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
DATE_LINE = re.compile(rb'^converted:[^\r\n]*', re.MULTILINE)


def comparable(path: Path) -> bytes:
    data = path.read_bytes()
    data = data.replace(b"\r\n", b"\n")
    lines = data.splitlines(keepends=True)
    if not lines or lines[0].rstrip(b'\r\n') != b'---':
        return data
    for index in range(1, len(lines)):
        if lines[index].rstrip(b'\r\n') == b'---':
            header = DATE_LINE.sub(b'converted: <normalized>', b''.join(lines[1:index]))
            return lines[0] + header + b''.join(lines[index:])
    return data


def collect(root: Path) -> dict[str, Path]:
    # The manifest is converter bookkeeping, not part of the Markdown baseline.
    return {path.relative_to(root).as_posix(): path
            for path in root.rglob('*')
            if path.is_file() and path != root / 'manifest.json'}


def compare(actual: Path, expected: Path, label: str) -> bool:
    result, baseline = collect(actual), collect(expected)
    missing = sorted(baseline.keys() - result.keys())
    extra = sorted(result.keys() - baseline.keys())
    changed = sorted(name for name in result.keys() & baseline.keys()
                     if comparable(result[name]) != comparable(baseline[name]))
    for message, paths in (('не найден', missing), ('лишний', extra), ('отличается', changed)):
        for name in paths:
            print(f'{label}: {message}: {name}')
    if missing or extra or changed:
        return False
    print(f'{label}: OK, совпало файлов: {len(baseline)}')
    return True


def run(root: Path, *args: str) -> None:
    subprocess.run([sys.executable, '-B', *args], cwd=root, check=True)


def stage(src: Path, root: Path) -> None:
    ignore = shutil.ignore_patterns('.git', '.venv', 'venv', '__pycache__', '.obsidian',
                                    'graphify-out', 'md_output*')
    shutil.copytree(src, root, ignore=ignore)
    if (root / 'converter').exists() or (root / 'convert_to_md_new_v3.py').exists():
        raise ValueError('Для прогона укажите папку с исходными документами без файлов проекта.')


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--corpus', type=Path,
                        help='отдельная папка исходных документов для сравнения с монолитом')
    args = parser.parse_args()
    try:
        golden = PROJECT / 'tests' / 'golden'
        baseline = PROJECT / 'tests' / 'baseline' / 'md_output'
        if not golden.is_dir() or not baseline.is_dir() or not collect(baseline):
            raise ValueError('Нет golden-фикстур или непустого tests/baseline/md_output.')
        # Сокращаем только служебные части пути: вложенность внутри golden
        # должна остаться неизменной, иначе изменятся метаданные документов.
        with tempfile.TemporaryDirectory(prefix='d') as directory:
            work = Path(directory)
            fixture_root = work / 'g'
            stage(golden, fixture_root)
            shutil.copytree(PROJECT / 'converter', fixture_root / 'converter',
                            ignore=shutil.ignore_patterns('__pycache__'))
            run(fixture_root, '-m', 'converter.run')
            matches = compare(fixture_root / 'md_output', baseline, 'Фикстуры')
            if args.corpus is not None:
                source = args.corpus.resolve()
                if not source.is_dir() or source == PROJECT or source in work.parents:
                    raise ValueError('--corpus должен указывать на отдельную папку исходников.')
                package_root = work / 'package' / source.name
                monolith_root = work / 'monolith' / source.name
                stage(source, package_root)
                shutil.copytree(package_root, monolith_root)
                shutil.copytree(PROJECT / 'converter', package_root / 'converter',
                                ignore=shutil.ignore_patterns('__pycache__'))
                script = 'convert_to_md_new_v3.py'
                shutil.copy2(PROJECT / script, monolith_root / script)
                run(package_root, '-m', 'converter.run')
                run(monolith_root, script)
                expected = monolith_root / 'md_output'
                if not collect(expected):
                    raise ValueError('Монолит не создал файлов на корпусе; сравнение не показательно.')
                matches = compare(package_root / 'md_output', expected, 'Корпус') and matches
            return 0 if matches else 1
    except (OSError, ValueError, subprocess.CalledProcessError) as exc:
        print(f'Ошибка проверки: {exc}', file=sys.stderr)
        return 2


if __name__ == '__main__':
    sys.exit(main())
