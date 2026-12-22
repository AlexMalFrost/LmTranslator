#!/usr/bin/env python3
"""Приёмка миграции этапа 3 на временных копиях корпуса; исходный корпус только читается."""

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from verify_converter import PROJECT, collect, compare, run, stage

OUT = 'md_output_stage3'


def snapshot(root: Path) -> dict[str, tuple | None]:
    """Имена, содержимое и mtime файлов; отдельно учитываем пустые каталоги."""
    state = {}
    for path in root.rglob('*'):
        name = path.relative_to(root).as_posix()
        if path.is_dir():
            state[name] = None
        elif path.is_file():
            with path.open('rb') as stream:
                digest = hashlib.file_digest(stream, 'sha256').hexdigest()
            state[name] = (digest, path.stat().st_mtime_ns)
    return state


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def capture_dry_run(root: Path, *args: str) -> str:
    # Один поток сохраняет порядок сообщений; UTF-8 нужен для путей с кириллицей
    # в перенаправленном выводе Windows. -B не создаёт __pycache__ в песочнице.
    result = subprocess.run(
        [sys.executable, '-B', '-X', 'utf8', *args, '--dry-run', '--log-level', 'INFO'],
        cwd=root, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        encoding='utf-8',
    )
    print(result.stdout, end='', flush=True)
    result.check_returncode()
    return result.stdout


def preview_creations(log: str, output: Path) -> set[str]:
    paths: set[str] = set()
    for line in log.splitlines():
        fields = line.split(' ', 3)  # дата, время, уровень, сообщение logging
        if len(fields) != 4 or fields[2] != 'INFO':
            continue
        prefix = 'DRY-RUN: создать '
        if not fields[3].startswith(prefix):
            continue
        path = Path(fields[3][len(prefix):])
        require(path.is_absolute() and path.suffix.lower() == '.md'
                and path.resolve().is_relative_to(output.resolve()),
                f'Неожиданный путь создания в --dry-run: {path}')
        key = path.resolve().relative_to(output.resolve()).as_posix()
        require(key not in paths, f'Повторное создание в --dry-run: {key}')
        paths.add(key)
    return paths


def check_preview(log: str, output: Path) -> None:
    planned = preview_creations(log, output)
    actual = {name for name, path in collect(output).items() if path.suffix.lower() == '.md'}
    require(bool(actual), 'Первый запуск не создал Markdown.')
    missing = sorted(actual - planned)
    extra = sorted(planned - actual)
    require(not missing and not extra,
            f'--dry-run не совпал с первым запуском. Не показаны: {missing}; '
            f'показаны, но не созданы: {extra}.')
    print(f'Dry-run: OK, все {len(actual)} путей создания совпали с первым запуском.', flush=True)


def check_manifest(root: Path, output: Path) -> None:
    records = json.loads((output / 'manifest.json').read_text(encoding='utf-8'))
    require(isinstance(records, dict) and bool(records), 'Нет записей в манифесте.')
    tracked = []
    for source, paths in records.items():
        candidate = root / source
        require(candidate.is_file() and candidate.resolve().is_relative_to(root.resolve())
                and candidate.resolve().relative_to(root.resolve()).as_posix() == source
                and candidate.suffix.lower() in {'.xlsx', '.xls', '.txt'},
                f'Неверный исходник в манифесте: {source}')
        require(isinstance(paths, list) and all(isinstance(path, str) for path in paths),
                f'Неверный список выходов для {source}')
        tracked.extend(paths)
    actual = {path.relative_to(root).as_posix() for path in collect(output).values()
              if path.suffix.lower() == '.md'}
    require(bool(actual), 'На корпусе не создано ни одного Markdown.')
    require(len(tracked) == len(set(tracked)) and set(tracked) == actual,
            'Манифест не соответствует фактически созданным Markdown.')
    print(f'Манифест: OK, источников {len(records)}, Markdown {len(actual)}', flush=True)


def accept(source: Path, work: Path) -> None:
    package = work / 'package' / source.name
    monolith = work / 'monolith' / source.name
    stage(source, package)
    shutil.copytree(package, monolith)
    shutil.copytree(PROJECT / 'converter', package / 'converter',
                    ignore=shutil.ignore_patterns('__pycache__'))
    script = 'convert_to_md_new_v3.py'
    shutil.copy2(PROJECT / script, monolith / script)
    runtime = ('-m', 'converter.run', '--root', str(package), '--out', OUT)
    output = package / OUT

    before = snapshot(package)
    dry_log = capture_dry_run(package, *runtime)
    require(not output.exists() and snapshot(package) == before,
            '--dry-run изменил файлы или каталоги песочницы.')
    print('Dry-run: OK, песочница не изменилась.', flush=True)

    run(package, *runtime)
    check_preview(dry_log, output)
    check_manifest(package, output)
    run(monolith, script)
    expected = monolith / 'md_output'
    require(bool(collect(expected)), 'Монолит не создал выходов для сравнения.')
    require(compare(output, expected, 'Корпус'), 'Новый вывод отличается от монолита.')

    before = snapshot(output)
    run(package, *runtime)
    require(snapshot(output) == before,
            'Повторный запуск изменил состав файлов, содержимое или mtime выходов.')
    print('Повторный запуск: OK, пути, SHA-256 и mtime Markdown и манифеста не изменились.', flush=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--corpus', type=Path, required=True, help='отдельная папка с копией исходников')
    args = parser.parse_args()
    try:
        source = args.corpus.resolve(strict=True)
        with tempfile.TemporaryDirectory(prefix='lmtranslator-stage3-') as directory:
            work = Path(directory).resolve()
            require(source.is_dir() and source != PROJECT and not PROJECT.is_relative_to(source)
                    and not work.is_relative_to(source),
                    '--corpus должен указывать на отдельную папку исходников, не на проект или его родителя.')
            accept(source, work)
    except (OSError, ValueError, subprocess.CalledProcessError) as exc:
        print(f'Приёмка остановлена: {exc}', file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
