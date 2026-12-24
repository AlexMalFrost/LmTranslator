#!/usr/bin/env python3
"""Сравнить --workers 1 и 4 на временных копиях фикстур или рабочего корпуса."""

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from accept_stage3 import require, snapshot
from verify_converter import PROJECT, comparable, stage


def cli(root: Path, mode: tuple[str, ...], workers: int, *flags: str) -> str:
    result = subprocess.run(
        [sys.executable, '-B', '-X', 'utf8', '-m', 'converter.run', '--root', str(root),
         *mode, '--workers', str(workers), '--overwrite', '--log-level', 'INFO', *flags],
        cwd=PROJECT, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        encoding='utf-8', timeout=1800,
    )
    require(result.returncode == 0, f'CLI завершился с кодом {result.returncode}:\n{result.stdout}')
    return result.stdout


def check_copy(root: Path, mode: tuple[str, ...], manifest_rel: str, workers: int):
    before = snapshot(root)
    log = cli(root, mode, workers, '--dry-run')
    require(snapshot(root) == before, '--dry-run изменил песочницу')
    planned = []
    for line in log.splitlines():
        _, sep, path = line.partition(' INFO DRY-RUN: создать ')
        if sep:
            planned.append(Path(path).relative_to(root).as_posix())
    cli(root, mode, workers)
    after = snapshot(root)
    new_md = {name for name in after.keys() - before.keys()
              if after[name] is not None and Path(name).suffix.lower() == '.md'}
    require(bool(new_md), 'Нет новых Markdown: сравнение не показательно')
    require(sorted(planned) == sorted(new_md),
            f'План создания не совпал с фактом: план={sorted(planned)}, факт={sorted(new_md)}')
    require(all(after.get(name) == value for name, value in before.items()),
            'Первый запуск изменил существующий файл или каталог')
    manifest = json.loads((root / manifest_rel).read_text(encoding='utf-8'))
    tracked = [path for outputs in manifest.values() for path in outputs]
    require(sorted(tracked) == sorted(new_md), 'Манифест не соответствует созданным Markdown')
    repeat = cli(root, mode, workers)
    require('Готово: записано 0 .md,' in repeat and snapshot(root) == after,
            'Повторный запуск записал файлы или изменил состояние песочницы')
    return new_md, manifest


def check_mode(source: Path, left: Path, right: Path, label: str,
               flags: tuple[str, ...], manifest_rel: str) -> str:
    for root in (left, right):
        stage(source, root)
        # Манифест исходного корпуса не должен определять владение в чистом прогоне.
        service = root / '.converter'
        if service.is_dir():
            shutil.rmtree(service)
    require(snapshot(left) == snapshot(right), 'Копии исходного корпуса различаются')
    names, manifest = check_copy(left, flags, manifest_rel, 1)
    other_names, other_manifest = check_copy(right, flags, manifest_rel, 4)
    require(names == other_names, f'{label}: разные пути Markdown: {sorted(names ^ other_names)}')
    require(manifest == other_manifest, f'{label}: разные манифесты')
    changed = [name for name in sorted(names) if comparable(left / name) != comparable(right / name)]
    require(not changed, f'{label}: отличается Markdown: {changed}')
    return f'{label}: OK, workers 1 == 4, Markdown: {len(names)}, исходников: {len(manifest)}'


def accept(source: Path, temp_base: Path, root_name: str) -> None:
    for label, flags, manifest_rel in (
        ('--out', ('--out', 'md_output_stage5'), 'md_output_stage5/manifest.json'),
        ('--alongside', ('--alongside',), '.converter/manifest-alongside.json'),
    ):
        # Отдельные копии для каждого режима. На Windows TemporaryDirectory
        # при очистке умеет повторить удаление после сброса read-only атрибутов.
        phase = 'подготовка и сравнение'
        try:
            with tempfile.TemporaryDirectory(prefix='d', dir=temp_base) as left_dir, \
                    tempfile.TemporaryDirectory(prefix='d', dir=temp_base) as right_dir:
                summary = check_mode(source, Path(left_dir) / root_name, Path(right_dir) / root_name,
                                     label, flags, manifest_rel)
                phase = 'очистка временных копий'
        except OSError as exc:
            raise OSError(f'{label}, {phase}: {exc}') from exc
        print(summary, flush=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--corpus', type=Path,
                        help='отдельная папка исходных документов; по умолчанию tests/golden')
    parser.add_argument('--temp-dir', type=Path,
                        help='существующая папка для временных копий; на Windows выбирайте короткий путь')
    args = parser.parse_args()
    try:
        source = (args.corpus or PROJECT / 'tests' / 'golden').resolve(strict=True)
        require(source.is_dir() and not PROJECT.is_relative_to(source),
                '--corpus должен указывать на отдельную папку исходных документов')
        temp_base = (args.temp_dir or Path(tempfile.gettempdir())).resolve(strict=True)
        require(temp_base.is_dir() and not temp_base.is_relative_to(source),
                'Папка временных копий должна находиться вне исходного корпуса')
        # Как и в verify.py, сокращаем только служебную часть пути фикстур.
        # Для рабочего корпуса сохраняем имя корня: оно участвует в YAML entity.
        root_name = source.name if args.corpus else 'g'
        accept(source, temp_base, root_name)
        return 0
    except (OSError, ValueError, subprocess.SubprocessError) as exc:
        print(f'Ошибка приёмки: {exc}', file=sys.stderr)
        if sys.platform == 'win32' and isinstance(exc, OSError):
            print('Для длинных путей укажите короткую существующую папку через --temp-dir.',
                  file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
