"""Регрессии планирования и манифеста; только временные каталоги."""
import json
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

import yaml
from openpyxl import Workbook

from converter.config import default_config
from converter.excel_conv import SheetResult
from converter.run import _process_one, execute_plan, plan_run, run
from converter.writer import write_md


class Stage3Tests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name).resolve()
        self.cfg = default_config(self.root)

    def manifest(self):
        return json.loads(self.cfg.manifest_path.read_text(encoding='utf-8'))

    def test_repeat_and_restore(self):
        (self.root / 'a.txt').write_text('hello', encoding='utf-8')
        self.assertEqual(run(self.cfg), 0)
        out = self.cfg.output_dir / 'a.txt.md'
        before = (out.stat().st_mtime_ns, self.cfg.manifest_path.stat().st_mtime_ns)
        plan = plan_run(self.cfg)
        self.assertEqual(plan.output_count, 0)
        self.assertEqual(execute_plan(plan, self.cfg), (0, 0))
        self.assertEqual(before, (out.stat().st_mtime_ns, self.cfg.manifest_path.stat().st_mtime_ns))
        out.unlink()
        self.assertEqual(plan_run(self.cfg).output_count, 1)
        self.assertEqual(run(self.cfg), 0)
        self.assertTrue(out.exists())

    def test_dry_run_no_directories(self):
        (self.root / 'a.txt').write_text('hello', encoding='utf-8')
        self.assertEqual(run(replace(self.cfg, dry_run=True)), 0)
        self.assertFalse(self.cfg.output_dir.exists())

    def test_foreign_collision_reuses_assigned_name(self):
        (self.root / 'a.txt').write_text('hello', encoding='utf-8')
        self.cfg.output_dir.mkdir()
        foreign = self.cfg.output_dir / 'a.txt.md'
        foreign.write_text('manual', encoding='utf-8')
        self.assertEqual(run(self.cfg), 0)
        self.assertEqual(foreign.read_text(), 'manual')
        self.assertEqual(plan_run(self.cfg).output_count, 0)
        self.assertEqual(len(list(self.cfg.output_dir.glob('*.md'))), 2)

    def make_book(self, path, value, *, include_second=True):
        book = Workbook()
        try:
            book.active.title = 'One'
            book.active.append(['Key', 'Value'])
            book.active.append(['row', value])
            if include_second:
                sheet = book.create_sheet('Two')
                sheet.append(['Key', 'Value'])
                sheet.append(['row', 'stage3-second'])
            book.create_sheet('Empty')
            book.save(path)
        finally:
            book.close()

    def snapshot(self, *paths):
        return [(path.read_bytes(), path.stat().st_mtime_ns) for path in paths]

    def global_filter(self, markdown):
        header = markdown.read_text(encoding='utf-8').split('---\n', 2)[1]
        return yaml.safe_load(header).get('globalfilter')

    def test_resync_updates_excel_and_txt_but_no_resync_keeps_both(self):
        book = self.root / 'report.xlsx'
        note = self.root / 'note.txt'
        self.make_book(book, 'stage3-xlsx-old')
        note.write_text('stage3-txt-old', encoding='utf-8')
        self.assertEqual(run(self.cfg), 0)
        excel_md = self.cfg.output_dir / 'report.xlsx.One.md'
        txt_md = self.cfg.output_dir / 'note.txt.md'
        before = self.snapshot(excel_md, txt_md)
        self.make_book(book, 'stage3-xlsx-new')
        note.write_text('stage3-txt-new', encoding='utf-8')
        self.assertEqual(run(replace(self.cfg, resync=False)), 0)
        self.assertEqual(self.snapshot(excel_md, txt_md), before)
        sync = replace(self.cfg, resync=True)
        before_preview = self.snapshot(excel_md, txt_md, self.cfg.manifest_path)
        with self.assertLogs('converter.run', level='INFO') as logs:
            self.assertEqual(run(replace(sync, dry_run=True)), 0)
        actions = [record.getMessage() for record in logs.records]
        self.assertCountEqual([action for action in actions if action.startswith('DRY-RUN: обновить ')],
                              [f'DRY-RUN: обновить {excel_md}', f'DRY-RUN: обновить {txt_md}'])
        self.assertEqual(self.snapshot(excel_md, txt_md, self.cfg.manifest_path), before_preview)
        self.assertEqual(run(sync), 0)
        self.assertIn('stage3-xlsx-new', excel_md.read_text(encoding='utf-8'))
        self.assertIn('stage3-txt-new', txt_md.read_text(encoding='utf-8'))

    def test_filter_add_edit_replace_and_remove(self):
        self.make_book(self.root / 'report.xlsx', 'stage3-cell')
        sync = replace(self.cfg, resync=True)
        frozen = replace(self.cfg, resync=False)
        excel_md = self.cfg.output_dir / 'report.xlsx.One.md'
        filter_txt = self.root / 'filter_report.txt'
        filter_md = self.cfg.output_dir / 'filter_report.txt.md'
        replacement = self.root / 'filter_replacement.txt'

        self.assertEqual(run(sync), 0)
        self.assertIsNone(self.global_filter(excel_md))
        before = self.snapshot(excel_md)
        filter_txt.write_text('stage3-filter-old', encoding='utf-8')
        self.assertEqual(run(frozen), 0)
        self.assertEqual(self.snapshot(excel_md), before)
        self.assertIn('stage3-filter-old', filter_md.read_text(encoding='utf-8'))
        self.assertEqual(run(sync), 0)
        self.assertEqual(self.global_filter(excel_md), '[[filter_report]]')

        before = self.snapshot(excel_md)
        old_filter = self.snapshot(filter_md)
        filter_txt.write_text('stage3-filter-new', encoding='utf-8')
        self.assertEqual(run(frozen), 0)
        self.assertEqual(self.snapshot(filter_md), old_filter)
        self.assertEqual(run(sync), 0)
        self.assertIn('stage3-filter-new', filter_md.read_text(encoding='utf-8'))
        # Excel хранит ссылку на имя, а не содержимое фильтра.
        self.assertEqual(self.snapshot(excel_md), before)

        filter_txt.rename(replacement)
        self.assertEqual(run(frozen), 0)
        self.assertEqual(self.snapshot(excel_md), before)
        self.assertEqual(run(sync), 0)
        self.assertEqual(self.global_filter(excel_md), '[[filter_replacement]]')

        before = self.snapshot(excel_md)
        replacement.unlink()
        self.assertEqual(run(frozen), 0)
        self.assertEqual(self.snapshot(excel_md), before)
        self.assertEqual(run(sync), 0)
        self.assertIsNone(self.global_filter(excel_md))

    def test_real_book_cleanup_matches_preview(self):
        book = self.root / 'report.xlsx'
        self.make_book(book, 'stage3-cell')
        self.assertEqual(run(self.cfg), 0)
        first = self.cfg.output_dir / 'report.xlsx.One.md'
        stale = self.cfg.output_dir / 'report.xlsx.Two.md'
        manual = self.cfg.output_dir / 'manual.md'
        manual.write_text('manual', encoding='utf-8')
        self.make_book(book, 'stage3-cell', include_second=False)
        self.assertEqual(run(self.cfg), 0)
        self.assertTrue(stale.exists())
        self.assertIn(stale.relative_to(self.root).as_posix(), self.manifest()['report.xlsx'])
        before = self.snapshot(first, stale, manual, self.cfg.manifest_path)
        cleanup = replace(self.cfg, overwrite=True)
        with self.assertLogs('converter.run', level='INFO') as logs:
            self.assertEqual(run(replace(cleanup, dry_run=True)), 0)
        removals = [message.removeprefix('DRY-RUN: удалить ') for record in logs.records
                    if (message := record.getMessage()).startswith('DRY-RUN: удалить ')]
        self.assertEqual(removals, [stale.relative_to(self.root).as_posix()])
        self.assertEqual(self.snapshot(first, stale, manual, self.cfg.manifest_path), before)
        self.assertEqual(run(cleanup), 0)
        self.assertFalse(stale.exists())
        self.assertEqual(self.snapshot(first, manual), [before[0], before[2]])
        self.assertEqual(self.manifest()['report.xlsx'], [first.relative_to(self.root).as_posix()])

    def test_excel_read_failure_does_not_clean_previous_outputs(self):
        book = self.root / 'report.xlsx'
        self.make_book(book, 'stage3-cell')
        self.assertEqual(run(self.cfg), 0)
        paths = [*sorted(self.cfg.output_dir.glob('*.md')), self.cfg.manifest_path]
        before = self.snapshot(*paths)
        book.write_bytes(b'not an Excel workbook')
        self.assertEqual(run(replace(self.cfg, overwrite=True)), 1)
        self.assertEqual(self.snapshot(*paths), before)

    def test_partial_excel_write_failure_preserves_manifest_and_stale_file(self):
        book = self.root / 'report.xlsx'
        book.touch()
        initial = [SheetResult(name, name, f'old-{name}', False) for name in ('One', 'Two', 'Stale')]
        updated = [SheetResult(name, name, f'new-{name}', False) for name in ('One', 'Two')]
        with patch('converter.run.convert_excel', return_value=initial):
            self.assertEqual(run(self.cfg), 0)
        first = self.cfg.output_dir / 'report.xlsx.One.md'
        second = self.cfg.output_dir / 'report.xlsx.Two.md'
        stale = self.cfg.output_dir / 'report.xlsx.Stale.md'
        before = self.snapshot(second, stale, self.cfg.manifest_path)

        def fail_second(item, *args):
            if item.out == second:
                raise OSError('simulated second write failure')
            return write_md(item, *args)

        with patch('converter.run.convert_excel', return_value=updated), \
                patch('converter.run.write_md', side_effect=fail_second):
            self.assertEqual(run(replace(self.cfg, overwrite=True)), 1)
        self.assertIn('new-One', first.read_text(encoding='utf-8'))
        self.assertEqual(self.snapshot(second, stale, self.cfg.manifest_path), before)

    def test_empty_sheets_and_cleanup(self):
        (self.root / 'book.xlsx').touch()
        full = SheetResult('One', 'One', 'content', False)
        other = SheetResult('Two', 'Two', 'other', False)
        empty = SheetResult('Empty', 'Empty', '', True)
        with patch('converter.run.convert_excel', return_value=[full, other, empty]):
            self.assertEqual(run(self.cfg), 0)
            self.assertEqual(plan_run(self.cfg).output_count, 0)
        old = self.cfg.output_dir / 'book.xlsx.Two.md'
        manual = self.cfg.output_dir / 'manual.md'
        manual.write_text('manual')
        with patch('converter.run.convert_excel', return_value=[full, empty]):
            self.assertEqual(run(self.cfg), 0)
            self.assertTrue(old.exists())
            cfg = replace(self.cfg, overwrite=True)
            self.assertEqual(run(replace(cfg, dry_run=True)), 0)
            self.assertTrue(old.exists())
            self.assertEqual(run(cfg), 0)
            self.assertFalse(old.exists())
            self.assertTrue(manual.exists())

    def test_process_one_distinguishes_empty_result_from_read_failure(self):
        book = self.root / 'book.xlsx'
        with patch('converter.run.convert_excel', return_value=[]) as convert:
            empty = _process_one(book, self.cfg)
        convert.assert_called_once_with(book, self.cfg)
        self.assertEqual(empty.source, book)
        self.assertTrue(empty.is_excel)
        self.assertEqual(empty.results, [])
        self.assertIsNone(empty.error)

        with patch('converter.run.convert_excel', side_effect=OSError()):
            failed = _process_one(book, self.cfg)
        self.assertEqual(failed.results, [])
        self.assertEqual(failed.error, '')  # Пустое сообщение всё равно означает ошибку.

        with patch('converter.run.convert_excel', return_value=None):
            missing = _process_one(book, self.cfg)
        self.assertEqual(missing.error, 'Конвертер не вернул результаты')
        self.assertFalse(self.cfg.output_dir.exists())

    def test_empty_workbook_tracked(self):
        (self.root / 'book.xlsx').touch()
        with patch('converter.run.convert_excel', return_value=[SheetResult('E', 'E', '', True)]):
            self.assertEqual(run(self.cfg), 0)
            self.assertEqual(self.manifest(), {'book.xlsx': []})
            before = self.cfg.manifest_path.stat().st_mtime_ns
            self.assertEqual(run(self.cfg), 0)
            self.assertEqual(before, self.cfg.manifest_path.stat().st_mtime_ns)

    def test_no_resync_and_missing_output(self):
        source = self.root / 'a.txt'
        source.write_text('one')
        self.assertEqual(run(self.cfg), 0)
        source.write_text('two')
        cfg = replace(self.cfg, resync=False, overwrite=True)
        self.assertEqual(plan_run(cfg).output_count, 0)
        out = self.cfg.output_dir / 'a.txt.md'
        out.unlink()
        self.assertEqual(run(cfg), 0)
        self.assertIn('two', out.read_text(encoding='utf-8'))

    def test_corrupt_manifest_stops_without_writes(self):
        (self.root / 'a.txt').write_text('source')
        self.cfg.output_dir.mkdir()
        self.cfg.manifest_path.write_text('{broken')
        self.assertEqual(run(self.cfg), 1)
        self.assertEqual(list(self.cfg.output_dir.glob('*.md')), [])

    def test_write_failure_preserves_record(self):
        source = self.root / 'a.txt'
        source.write_text('one')
        self.assertEqual(run(self.cfg), 0)
        previous = self.cfg.manifest_path.read_bytes()
        source.write_text('two')
        with patch('converter.run.write_md', side_effect=OSError('test failure')):
            self.assertEqual(run(self.cfg), 1)
        self.assertEqual(self.cfg.manifest_path.read_bytes(), previous)

    def test_alongside(self):
        (self.root / 'a.txt').write_text('hello')
        cfg = replace(self.cfg, output_alongside=True,
                      manifest_path=self.root / '.converter' / 'manifest-alongside.json')
        self.assertEqual(run(cfg), 0)
        markdown = self.root / 'a.txt.md'
        self.assertTrue(markdown.exists())
        self.assertTrue(cfg.manifest_path.exists())
        before = self.snapshot(markdown, cfg.manifest_path)
        plan = plan_run(cfg)
        self.assertEqual(plan.output_count, 0)
        self.assertEqual(execute_plan(plan, cfg), (0, 0))
        self.assertEqual(self.snapshot(markdown, cfg.manifest_path), before)


if __name__ == '__main__':
    unittest.main()
