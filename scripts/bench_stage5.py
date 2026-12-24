#!/usr/bin/env python3
"""Сравнить время и суммарный RSS для --workers 1, 2 и 4 на копиях корпуса."""

import argparse
import json
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from statistics import median

from verify_converter import PROJECT, stage

WORKERS = (1, 2, 4)
OUT = 'md_output_bench'
SUMMARY = re.compile(r'Готово: записано (\d+) \.md, пропущено \d+ \(актуальны\), ошибок (\d+)$', re.MULTILINE)


def measure(root: Path, workers: int, log: Path, psutil) -> tuple[float, int, int]:
    command = [sys.executable, '-B', '-X', 'utf8', '-m', 'converter.run',
               '--root', str(root), '--out', OUT, '--workers', str(workers),
               '--log-level', 'INFO']
    peak = 0
    with log.open('wb') as stream:
        start = time.perf_counter()
        with subprocess.Popen(command, cwd=PROJECT, stdout=stream, stderr=subprocess.STDOUT) as proc:
            try:
                parent = psutil.Process(proc.pid)
                while proc.poll() is None:
                    rss = 0
                    for process in [parent, *parent.children(recursive=True)]:
                        try:
                            rss += process.memory_info().rss
                        except psutil.NoSuchProcess:
                            pass  # Процесс мог завершиться между обходом и замером.
                    peak = max(peak, rss)
                    try:
                        proc.wait(timeout=0.02)
                    except subprocess.TimeoutExpired:
                        pass
            except psutil.NoSuchProcess:
                pass  # CLI успел завершиться до первого замера.
            proc.wait()
            elapsed = time.perf_counter() - start
    text = log.read_text(encoding='utf-8', errors='replace')
    matches = SUMMARY.findall(text)
    if proc.returncode or len(matches) != 1 or int(matches[0][1]):
        raise ValueError(f'workers={workers}: CLI завершился некорректно (код {proc.returncode}):\n{text[-4000:]}')
    if peak == 0:
        raise ValueError(f'workers={workers}: не удалось снять ни одного замера RSS')
    return elapsed, peak, int(matches[0][0])


def bench(source: Path, temp_base: Path, repeats: int, psutil) -> None:
    groups = {(n, phase): [] for n in WORKERS for phase in ('clean', 'repeat')}
    expected = None
    print('Раунд | workers | прогон | секунды | пик RSS (МиБ) | записано', flush=True)
    for round_index in range(repeats):
        offset = round_index % len(WORKERS)
        for workers in WORKERS[offset:] + WORKERS[:offset]:
            with tempfile.TemporaryDirectory(prefix='b', dir=temp_base) as directory:
                temp = Path(directory)
                root = temp / source.name
                stage(source, root)
                out = root / OUT
                if out.exists():
                    raise ValueError(f'Выходная папка должна отсутствовать перед чистым прогоном: {out}')
                for phase in ('clean', 'repeat'):
                    seconds, peak, writes = measure(root, workers, temp / 'cli.log', psutil)
                    if phase == 'clean':
                        manifest = json.loads((out / 'manifest.json').read_text(encoding='utf-8'))
                        count = (len(manifest), writes)
                        if not writes or writes != sum(map(len, manifest.values())):
                            raise ValueError('Чистый прогон не создал ожидаемые Markdown: замер непоказателен')
                        if expected is None:
                            expected = count
                        elif count != expected:
                            raise ValueError(f'Разный объём работы: {count} вместо {expected}')
                    elif writes:
                        raise ValueError(f'Повторный прогон с workers={workers} записал {writes} файлов')
                    mib = peak / (1024 ** 2)
                    groups[workers, phase].append((seconds, mib))
                    print(f'{round_index + 1:5} | {workers:7} | {phase:6} | {seconds:7.3f} | {mib:13.1f} | {writes}', flush=True)
    print(f'Исходников: {expected[0]}, Markdown: {expected[1]}')
    print('workers | прогон | медиана, с [мин–макс] | ускорение к 1 | макс. пик RSS, МиБ')
    for (workers, phase), samples in groups.items():
        times, peaks = zip(*samples)
        middle = median(times)
        speedup = median(t for t, _ in groups[1, phase]) / middle
        print(f'{workers:7} | {phase:6} | {middle:.3f} [{min(times):.3f}–{max(times):.3f}]'
              f' | {speedup:.2f}x | {max(peaks):.1f}')


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--corpus', type=Path, required=True, help='отдельная папка исходников')
    parser.add_argument('--temp-dir', type=Path, help='существующая короткая папка вне корпуса')
    parser.add_argument('--repeats', type=int, default=3, help='раундов (по умолчанию 3)')
    args = parser.parse_args()
    if args.repeats < 1:
        parser.error('--repeats должен быть не меньше 1')
    try:
        import psutil
    except ImportError:
        parser.error('Для замера установите psutil в ту же .venv: python -m pip install psutil')
    try:
        source = args.corpus.resolve(strict=True)
        base = (args.temp_dir or Path(tempfile.gettempdir())).resolve(strict=True)
        if not source.is_dir() or PROJECT.is_relative_to(source):
            raise ValueError('--corpus должен указывать на отдельную папку исходников')
        if not base.is_dir() or base.is_relative_to(source):
            raise ValueError('--temp-dir должен указывать на существующую папку вне корпуса')
        bench(source, base, args.repeats, psutil)
        return 0
    except (OSError, ValueError, psutil.Error) as exc:
        print(f'Ошибка замера: {exc}', file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
