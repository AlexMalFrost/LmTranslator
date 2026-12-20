"""Точка запуска конвертера: python -m converter.run."""

import logging
from pathlib import Path

from .config import EXCEL_EXTS, MD_EXT, SUPPORTED, TEMP_PREFIX, UNSUPPORTED_LEGACY_EXTS, Config, default_config
from .excel_conv import SheetPlan, SheetResult, convert_excel
from .meta import build_frontmatter, strip_ext
from .paths import iter_files
from .txt_conv import convert_txt
from .writer import is_stale, plan_outputs, prune_stale, write_md

logger = logging.getLogger(__name__)


def run(cfg: Config) -> int:
    logger.info('Главная папка: %s', cfg.root)
    if not cfg.output_alongside:
        logger.info('Выходная папка: %s', cfg.output_dir.name)
        cfg.output_dir.mkdir(parents=True, exist_ok=True)
    logger.info('')

    files = []
    for source in iter_files(cfg.root, cfg):
        if source.name in cfg.skip_filenames:
            continue
        suffix = source.suffix.lower()
        if suffix in UNSUPPORTED_LEGACY_EXTS:
            logger.warning('Пропускаю %s: старый бинарный .doc, python-docx не читает', source.relative_to(cfg.root))
        if (suffix in SUPPORTED and not (cfg.skip_temp and source.name.startswith(TEMP_PREFIX))
                and (cfg.output_alongside or cfg.output_dir not in source.parents)):
            files.append(source)
    logger.info('Найдено файлов: %d', len(files))

    written = skipped = failed = 0
    for source in files:
        relative = source.relative_to(cfg.root)
        is_excel = source.suffix.lower() in EXCEL_EXTS

        def should_convert(sheets: list[SheetPlan]) -> bool:
            needed = any(is_stale(source, item.out, cfg) for item in plan_outputs(source, sheets, cfg))
            if needed:
                logger.info('-> %s', relative)
            return needed

        try:
            if is_excel:
                results = convert_excel(source, cfg, should_convert=should_convert)
            else:
                txt_plan = SheetPlan(None, strip_ext(source.name))
                results = [SheetResult(None, txt_plan.safe_base, convert_txt(source, cfg), False)] if should_convert([txt_plan]) else None
        except Exception as exc:
            logger.error('Ошибка конвертации %s: %s', relative, exc)
            failed += 1
            continue

        if results is None:
            skipped += 1
            continue

        expected: set[Path] = set()
        try:
            for result, output in zip(results, plan_outputs(source, results, cfg)):
                if is_excel and cfg.skip_empty_sheets and result.is_empty:
                    # Лист существует: пропуск записи не должен превращаться в удаление.
                    expected.add(output.out.resolve())
                    continue
                frontmatter = build_frontmatter(source, cfg, sheet=result.sheet_name,
                                               content=result.content, empty=result.is_empty)
                actual = write_md(output, frontmatter, result.content, cfg)
                expected.add(actual.resolve())
                written += 1
            if is_excel:
                prune_stale(source, expected, cfg)
                legacy = source.with_name(source.name + MD_EXT)
                if legacy.exists():
                    logger.warning('Устаревший legacy %s — удалите вручную (теперь пишутся файлы по листам)', legacy.name)
        except OSError as exc:
            logger.error('Ошибка записи %s: %s', source.name, exc)
            failed += 1

    logger.info('Готово: записано %d .md, пропущено %d (актуальны), ошибок %d', written, skipped, failed)
    return int(bool(failed))


def main() -> int:
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
    return run(default_config())


if __name__ == '__main__':
    raise SystemExit(main())
