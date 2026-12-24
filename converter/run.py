"""Точка запуска конвертера: python -m converter.run."""

import argparse
import logging
import re
from collections import deque
from collections.abc import Iterator
from concurrent.futures import ProcessPoolExecutor
from dataclasses import dataclass, replace
from itertools import islice
from pathlib import Path

from .config import DEFAULT_LOG_LEVEL, DOCX_EXT, EXCEL_EXTS, SUPPORTED, TEMP_PREFIX, UNSUPPORTED_LEGACY_EXTS, Config, default_config
from .docx_conv import convert_docx
from .excel_conv import SheetResult, convert_excel
from .meta import build_frontmatter, strip_ext
from .paths import _dir_listing, iter_files
from .txt_conv import convert_txt
from .writer import PlannedOutput, load_manifest, plan_outputs, prune_stale, save_manifest, write_md

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ProcessResult:
    source: Path
    is_excel: bool
    results: list[SheetResult]
    # Пустой список без ошибки — успешная конвертация без выходов.
    error: str | None = None


@dataclass(frozen=True)
class PlannedSource:
    source: Path
    # Готовый текст включает frontmatter: исполнение не пересчитывает метаданные.
    outputs: tuple[tuple[PlannedOutput, str], ...]
    current: tuple[str, ...]
    removals: tuple[str, ...] = ()


@dataclass(frozen=True)
class RunPlan:
    sources: tuple[PlannedSource, ...]
    skipped: tuple[Path, ...]
    failed: tuple[tuple[Path, str], ...]
    manifest: dict[str, list[str]]

    @property
    def output_count(self) -> int:
        return sum(len(source.outputs) for source in self.sources)


def discover_sources(cfg: Config) -> list[Path]:
    files = []
    for source in iter_files(cfg.root, cfg):
        if source.name in cfg.skip_filenames:
            continue
        suffix = source.suffix.lower()
        if suffix in UNSUPPORTED_LEGACY_EXTS:
            logger.warning('Пропускаю %s: старый бинарный .doc, python-docx не читает', source.relative_to(cfg.root))
        if suffix in SUPPORTED and not (cfg.skip_temp and source.name.startswith(TEMP_PREFIX)):
            files.append(source)
    return sorted(files)


def _manifest_path(cfg: Config) -> Path:
    return cfg.manifest_path or (cfg.root / '.converter' / 'manifest-alongside.json' if cfg.output_alongside else cfg.output_dir / 'manifest.json')


def _relative(path: Path, root: Path) -> str:
    return path.resolve().relative_to(root.resolve()).as_posix()


def _normalize(text: str) -> str:
    # Не используем YAML для определения владельца. Сравнение содержимого
    # позволяет обнаружить добавление/удаление фильтра без расширения manifest.
    text = text.replace('\r\n', '\n')
    if not text.startswith('---\n'):
        return text
    header, delimiter, body = text[4:].partition('\n---\n')
    if not delimiter:
        return text
    header = re.sub(r'^converted:.*$', 'converted: IGNORED', header, flags=re.MULTILINE)
    return '---\n' + header + delimiter + body


def _process_one(src: Path, cfg: Config) -> ProcessResult:
    """Прочитать и конвертировать один исходник, не планируя и не записывая выходы."""
    suffix = src.suffix.lower()
    is_excel = suffix in EXCEL_EXTS
    try:
        if is_excel:
            results = convert_excel(src, cfg)
        elif suffix == DOCX_EXT:
            results = [SheetResult(None, strip_ext(src.name), convert_docx(src, cfg), False)]
        else:
            results = [SheetResult(None, strip_ext(src.name), convert_txt(src, cfg), False)]
        if results is None:
            raise ValueError('Конвертер не вернул результаты')
        return ProcessResult(src, is_excel, results)
    except Exception as exc:
        return ProcessResult(src, is_excel, [], error=str(exc))


def _process_sources(sources: list[Path], cfg: Config) -> Iterator[ProcessResult]:
    if cfg.workers < 1:
        raise ValueError('workers должен быть положительным целым числом')
    if cfg.workers == 1 or not sources:
        for src in sources:
            yield _process_one(src, cfg)
        return
    workers = min(cfg.workers, len(sources))
    remaining = iter(sources)
    try:
        with ProcessPoolExecutor(max_workers=workers) as pool:
            pending = deque(pool.submit(_process_one, src, cfg) for src in islice(remaining, workers))
            while pending:
                # Ждём первый исходник, даже если более поздняя задача уже готова.
                yield pending.popleft().result()
                # Пополняем окно только после обработки результата родителем.
                src = next(remaining, None)
                if src is not None:
                    pending.append(pool.submit(_process_one, src, cfg))
    except Exception as exc:
        # Ошибки чтения представлены в ProcessResult. Сбой пула прерывает весь план.
        raise RuntimeError(f'сбой пула конвертации: {exc}') from exc


def plan_run(cfg: Config) -> RunPlan:
    """Прочитать источники и составить окончательный план без операций записи.

    Первая версия повторно рендерит Excel для проверки зависимостей (включая
    удалённый filter_*). Это дороже mtime, но не требует второго формата учёта.
    """
    old_manifest = load_manifest(_manifest_path(cfg), cfg.root, cfg.output_dir, alongside=cfg.output_alongside)
    _dir_listing.cache_clear()
    sources, skipped, failed = [], [], []
    reserved: set[str] = set()
    for processed in _process_sources(discover_sources(cfg), cfg):
        source = processed.source
        source_key = _relative(source, cfg.root)
        previous = old_manifest.get(source_key, [])
        if processed.error is not None:
            logger.error('Ошибка подготовки %s: %s', source.relative_to(cfg.root), processed.error)
            failed.append((source, processed.error))
            continue
        try:
            active = [result for result in processed.results
                      if not (processed.is_excel and cfg.skip_empty_sheets and result.is_empty)]
            # Резервирование коммитится только после успешной подготовки источника.
            local_reserved = set(reserved)
            outputs = plan_outputs(source, active, cfg, old_manifest, local_reserved)
            expected = {_relative(item.out, cfg.root) for item in outputs}
            writes = []
            for result, item in zip(active, outputs):
                text = build_frontmatter(source, cfg, sheet=result.sheet_name,
                                         content=result.content, empty=result.is_empty) + result.content
                if not item.out.exists():
                    writes.append((item, text))
                elif cfg.resync:
                    if _normalize(item.out.read_text(encoding='utf-8')) != _normalize(text):
                        writes.append((item, text))
            # no-resync не должен запускать чистку, даже если состав листов изменён.
            allow_cleanup = cfg.overwrite and cfg.resync
            current = expected if allow_cleanup else expected | set(previous)
            removals = sorted(set(previous) - expected) if allow_cleanup else []
            sources.append(PlannedSource(source, tuple(writes), tuple(sorted(current)), tuple(removals)))
            if not writes:
                skipped.append(source)
            reserved = local_reserved
        except Exception as exc:
            logger.error('Ошибка подготовки %s: %s', source.relative_to(cfg.root), exc)
            failed.append((source, str(exc)))
    return RunPlan(tuple(sources), tuple(skipped), tuple(failed), old_manifest)


def execute_plan(plan: RunPlan, cfg: Config, *, dry_run: bool = False) -> tuple[int, int]:
    if dry_run or cfg.dry_run:
        for source in plan.sources:
            for item, _ in source.outputs:
                logger.info('DRY-RUN: %s %s', 'обновить' if item.out.exists() else 'создать', item.out)
            for path in source.removals:
                logger.info('DRY-RUN: удалить %s', path)
            if not source.outputs and not source.removals:
                logger.info('DRY-RUN: пропустить %s', source.source)
        logger.info('DRY-RUN: манифест %s (без записи)', _manifest_path(cfg))
        return 0, len(plan.failed)

    manifest = {key: list(value) for key, value in plan.manifest.items()}
    written, failed = 0, len(plan.failed)
    for source in plan.sources:
        try:
            for item, text in source.outputs:
                write_md(item, '', text, cfg)
                written += 1
            # Только после всех записей данного источника. При сбое прежняя
            # запись сохраняется. Набор Markdown не является общей транзакцией.
            if source.removals:
                prune_stale(source.removals, set(source.current), cfg.root)
            manifest[_relative(source.source, cfg.root)] = list(source.current)
        except (OSError, ValueError) as exc:
            logger.error('Ошибка исполнения %s: %s. Прежняя запись манифеста сохранена.', source.source, exc)
            failed += 1
    try:
        save_manifest(_manifest_path(cfg), manifest)
    except (OSError, ValueError) as exc:
        logger.error('Ошибка сохранения манифеста: %s', exc)
        failed += 1
    return written, failed


def run(cfg: Config) -> int:
    logger.info('Главная папка: %s', cfg.root)
    logger.info('Выходная папка: %s', 'рядом с исходниками' if cfg.output_alongside else cfg.output_dir)
    try:
        plan = plan_run(cfg)
        written, failed = execute_plan(plan, cfg)
    except (OSError, ValueError, RuntimeError) as exc:
        logger.error('Запуск остановлен: %s', exc)
        return 1
    logger.info('Готово: записано %d .md, пропущено %d (актуальны), ошибок %d', written, len(plan.skipped), failed)
    return int(bool(failed))


def _positive_int(value: str) -> int:
    try:
        number = int(value)
    except ValueError:
        number = 0
    if number < 1:
        raise argparse.ArgumentTypeError('ожидается положительное целое число')
    return number


def parse_config(argv: list[str] | None = None) -> tuple[Config, str]:
    defaults = default_config()
    level = logging.getLevelName(DEFAULT_LOG_LEVEL)
    parser = argparse.ArgumentParser(description='Конвертация Excel, TXT и DOCX в Markdown.')
    parser.add_argument('--root', type=Path, metavar='PATH', default=defaults.root,
                        help='папка исходников (по умолчанию: корень проекта, не текущая папка)')
    group = parser.add_mutually_exclusive_group()
    group.add_argument('--out', type=Path, metavar='PATH', help='отдельная папка внутри --root; относительный путь от --root (по умолчанию: md_output)')
    group.add_argument('--alongside', action='store_const', const=True, default=None, help='писать рядом с исходниками; несовместим с --out')
    parser.add_argument('--dry-run', action='store_true', default=defaults.dry_run, help='показать план; не создавать папки и не записывать/удалять файлы')
    parser.add_argument('--no-calamine', action='store_const', const=False, dest='use_calamine', default=None,
                        help='для .xlsx использовать openpyxl; движок .xls не менять')
    parser.add_argument('--overwrite', action='store_true', default=defaults.overwrite,
                        help='чистить только устаревшие выходы из манифеста; не перегенерировать всё и не перезаписывать чужие Markdown')
    sync = parser.add_mutually_exclusive_group()
    sync.add_argument('--resync', dest='resync', action='store_true', help='обновлять отслеживаемый результат при изменении входа')
    sync.add_argument('--no-resync', dest='resync', action='store_false', help='не обновлять существующие выходы; новые/отсутствующие создавать; не чистить')
    parser.set_defaults(resync=None)
    parser.add_argument('--workers', type=_positive_int, metavar='N', default=defaults.workers,
                        help=f'число процессов чтения и конвертации (по умолчанию: {defaults.workers}, без пула)')
    parser.add_argument('--log-level', type=str.upper, choices=('DEBUG', 'INFO', 'WARNING', 'ERROR'), default=level,
                        help=f'уровень логирования (по умолчанию: {level})')
    args = parser.parse_args(argv)
    try:
        root = args.root.resolve(strict=True)
        if not root.is_dir():
            parser.error(f'--root должен указывать на папку: {root}')
        cfg = default_config(root)
        alongside = cfg.output_alongside if args.alongside is None else args.alongside
        if args.out is not None:
            alongside = False
        out = cfg.output_dir if args.out is None else (root / args.out).resolve()
        if not alongside:
            if out == root or root not in out.parents:
                parser.error(f'--out должен быть отдельной папкой внутри --root: {out}')
            directory = out
            while directory != root:
                if directory.exists() and not directory.is_dir():
                    parser.error(f'--out проходит через файл: {directory}')
                directory = directory.parent
    except (OSError, ValueError, RuntimeError) as exc:
        parser.error(f'не удалось открыть путь: {exc}')
    manifest_path = root / '.converter' / 'manifest-alongside.json' if alongside else out / 'manifest.json'
    updates = {'output_dir': out, 'output_alongside': alongside, 'manifest_path': manifest_path,
               'dry_run': args.dry_run, 'overwrite': args.overwrite, 'workers': args.workers}
    if args.use_calamine is not None:
        updates['use_calamine'] = args.use_calamine
    if args.resync is not None:
        updates['resync'] = args.resync
    return replace(cfg, **updates), args.log_level


def main(argv: list[str] | None = None) -> int:
    cfg, level = parse_config(argv)
    logging.basicConfig(level=level, format='%(asctime)s %(levelname)s %(message)s')
    return run(cfg)


if __name__ == '__main__':
    # В режиме -m задачи должны ссылаться на импортируемый converter.run,
    # а не на __main__; это важно при запуске воркеров через spawn.
    from .run import main as cli_main

    raise SystemExit(cli_main())
