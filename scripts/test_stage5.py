"""Регрессии записи, назначения путей и сбоев при параллельной конвертации."""

import json
import tempfile
import unittest
from concurrent.futures import Future
from concurrent.futures.process import BrokenProcessPool
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

import yaml
from openpyxl import Workbook

from converter.run import _process_one, parse_config, run
from converter.writer import write_md
from accept_stage3 import snapshot


class Stage5Tests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()

    def config(self, root, *flags):
        return parse_config(['--root', str(root), '--workers', '4', '--no-calamine',
                             '--overwrite', *flags])[0]

    @staticmethod
    def book(path, value, *, two='remove', stale=False):
        book = Workbook()
        try:
            book.active.title = 'One'
            book.active.append(['Key', 'Value'])
            book.active.append(['row', value])
            sheet = book.create_sheet('Two')
            if two is not None:
                sheet.append(['Key', 'Value'])
                sheet.append(['row', two])
            if stale:
                sheet = book.create_sheet('Stale')
                sheet.append(['Key', 'Value'])
                sheet.append(['row', 'stale-previous'])
            book.save(path)
        finally:
            book.close()

    @staticmethod
    def manifest(cfg):
        return json.loads(cfg.manifest_path.read_text(encoding='utf-8'))

    @staticmethod
    def global_filter(path):
        return yaml.safe_load(path.read_text(encoding='utf-8').split('---\n', 2)[1]).get('globalfilter')

    def test_collision_keeps_discovery_order_when_second_finishes_first(self):
        first, second = (self.root / folder / 'note.txt' for folder in ('a', 'b'))
        for path, body in ((first, 'first-body'), (second, 'second-body')):
            path.parent.mkdir()
            path.write_text(body, encoding='utf-8')
        cfg = self.config(self.root, '--out', 'md_output')
        cfg.output_dir.mkdir()
        manual = cfg.output_dir / 'note.txt.md'
        manual.write_text('manual', encoding='utf-8')
        futures = {}
        completed = []

        def submit(func, src, config):
            future = futures[src] = Future()
            if src == second:
                for path in (second, first):
                    futures[path].set_result(func(path, config))
                    completed.append(path)
            return future

        with patch('converter.run.ProcessPoolExecutor') as executor:
            executor.return_value.__enter__.return_value.submit.side_effect = submit
            self.assertEqual(run(cfg), 0)
        self.assertEqual(completed, [second, first])
        self.assertEqual(self.manifest(cfg), {'a/note.txt': ['md_output/note.txt_2.md'],
                                             'b/note.txt': ['md_output/note.txt_3.md']})
        self.assertIn('first-body', (cfg.output_dir / 'note.txt_2.md').read_text(encoding='utf-8'))
        self.assertIn('second-body', (cfg.output_dir / 'note.txt_3.md').read_text(encoding='utf-8'))
        self.assertEqual(manual.read_text(encoding='utf-8'), 'manual')

    def test_filter_changes_and_empty_sheet_cleanup_in_both_modes(self):
        for label, flags in (('out', ('--out', 'generated')), ('alongside', ('--alongside',))):
            with self.subTest(mode=label):
                root = self.root / label
                root.mkdir()
                cfg = self.config(root, *flags)
                out = root if cfg.output_alongside else cfg.output_dir
                book = root / 'report.xlsx'
                note = root / 'note.txt'
                note.write_text('keeps the real pool active', encoding='utf-8')
                old_filter = root / 'filter_report.txt'
                old_filter.write_text('old-filter', encoding='utf-8')
                self.book(book, 'old-cell')
                self.assertEqual(run(cfg), 0)
                first = out / 'report.xlsx.One.md'
                stale = out / 'report.xlsx.Two.md'
                manual = out / 'manual.md'
                manual.write_text('manual', encoding='utf-8')
                manual_before = manual.stat().st_mtime_ns
                self.assertEqual(self.global_filter(first), '[[filter_report]]')
                self.assertTrue(stale.is_file())
                new_filter = old_filter.with_name('filter_new.txt')
                old_filter.rename(new_filter)
                new_filter.write_text('new-filter', encoding='utf-8')
                self.book(book, 'new-cell', two=None)
                before = snapshot(root)
                with self.assertLogs('converter.run', level='INFO') as logs:
                    self.assertEqual(run(replace(cfg, dry_run=True)), 0)
                self.assertEqual(snapshot(root), before)
                actions = [record.getMessage() for record in logs.records]
                self.assertCountEqual([action for action in actions if action.startswith(
                    ('DRY-RUN: создать ', 'DRY-RUN: обновить ', 'DRY-RUN: удалить '))], [
                        f'DRY-RUN: создать {out / "filter_new.txt.md"}',
                        f'DRY-RUN: обновить {first}',
                        f'DRY-RUN: удалить {stale.relative_to(root).as_posix()}',
                    ])
                self.assertEqual(run(cfg), 0)
                self.assertEqual(self.global_filter(first), '[[filter_new]]')
                self.assertIn('new-cell', first.read_text(encoding='utf-8'))
                self.assertIn('new-filter', (out / 'filter_new.txt.md').read_text(encoding='utf-8'))
                self.assertFalse(stale.exists())
                self.assertEqual(self.manifest(cfg)['report.xlsx'], [first.relative_to(root).as_posix()])
                new_filter.unlink()
                self.assertEqual(run(cfg), 0)
                self.assertIsNone(self.global_filter(first))
                self.assertEqual(manual.read_text(encoding='utf-8'), 'manual')
                self.assertEqual(manual.stat().st_mtime_ns, manual_before)

    def test_read_and_partial_write_failures_preserve_previous_records(self):
        cfg = self.config(self.root, '--out', 'md_output')
        bad = self.root / 'bad.xlsx'
        report = self.root / 'report.xlsx'
        self.book(bad, 'bad-previous')
        self.book(report, 'one-previous', two='two-previous', stale=True)
        self.assertEqual(run(cfg), 0)
        previous = self.manifest(cfg)
        bad_outputs = [self.root / name for name in previous['bad.xlsx']]
        failed_output = cfg.output_dir / 'report.xlsx.Two.md'
        stale = cfg.output_dir / 'report.xlsx.Stale.md'
        preserved = [*bad_outputs, failed_output, stale]
        before = [(p.read_bytes(), p.stat().st_mtime_ns) for p in preserved]
        bad.write_bytes(b'not an Excel workbook')
        self.book(report, 'one-updated', two='two-updated')
        (self.root / 'valid.txt').write_text('healthy neighbor', encoding='utf-8')

        def fail_second(item, *args):
            if item.out == failed_output:
                raise OSError('injected second write failure')
            return write_md(item, *args)

        with patch('converter.run.write_md', side_effect=fail_second), \
                self.assertLogs('converter.run', level='INFO') as logs:
            self.assertEqual(run(cfg), 1)
        self.assertIn('ошибок 2', logs.records[-1].getMessage())
        self.assertEqual([(p.read_bytes(), p.stat().st_mtime_ns) for p in preserved], before)
        after = self.manifest(cfg)
        for source in ('bad.xlsx', 'report.xlsx'):
            self.assertEqual(after[source], previous[source])
        self.assertIn('one-updated', (cfg.output_dir / 'report.xlsx.One.md').read_text(encoding='utf-8'))
        self.assertEqual(after['valid.txt'], ['md_output/valid.txt.md'])
        self.assertIn('healthy neighbor', (cfg.output_dir / 'valid.txt.md').read_text(encoding='utf-8'))

    def test_broken_pool_after_first_result_never_executes_partial_plan(self):
        cfg = self.config(self.root, '--out', 'md_output')
        report = self.root / 'a.xlsx'
        self.book(report, 'old-cell')
        note = self.root / 'z.txt'
        note.write_text('old-note', encoding='utf-8')
        self.assertEqual(run(cfg), 0)
        self.book(report, 'new-cell', two=None)
        note.write_text('new-note', encoding='utf-8')
        before = snapshot(self.root)

        def submit(_func, src, config):
            future = Future()
            if src == report:
                future.set_result(_process_one(src, config))
            else:
                future.set_exception(BrokenProcessPool('injected pool failure'))
            return future

        with patch('converter.run.ProcessPoolExecutor') as executor, \
                patch('converter.run.execute_plan') as execute, \
                self.assertLogs('converter.run', level='ERROR') as logs:
            executor.return_value.__enter__.return_value.submit.side_effect = submit
            self.assertEqual(run(cfg), 1)
        execute.assert_not_called()
        self.assertIn('сбой пула конвертации', logs.output[0])
        self.assertEqual(snapshot(self.root), before)


if __name__ == '__main__':
    unittest.main()
