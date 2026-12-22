"""Проверка исключения служебного manifest.json из Markdown-эталона."""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from accept_stage3 import check_preview
from verify_converter import collect, compare


class VerifyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        root = Path(self.temp.name)
        self.actual = root / 'actual'
        self.expected = root / 'expected'
        self.actual.mkdir()
        self.expected.mkdir()
        for directory in (self.actual, self.expected):
            (directory / 'report.md').write_text('same Markdown', encoding='utf-8')

    def check_compare(self):
        with contextlib.redirect_stdout(io.StringIO()):
            return compare(self.actual, self.expected, 'Test')

    def test_root_manifest_is_not_baseline_content(self):
        (self.actual / 'manifest.json').write_text('{}', encoding='utf-8')
        self.assertTrue(self.check_compare())
        self.assertEqual(set(collect(self.actual)), {'report.md'})

    def test_extra_markdown_is_still_an_error(self):
        (self.actual / 'extra.md').write_text('extra', encoding='utf-8')
        self.assertFalse(self.check_compare())

    def test_other_json_is_still_an_error(self):
        (self.actual / 'unexpected.json').write_text('{}', encoding='utf-8')
        self.assertFalse(self.check_compare())

    def test_nested_manifest_is_not_silently_ignored(self):
        nested = self.actual / 'nested'
        nested.mkdir()
        (nested / 'manifest.json').write_text('{}', encoding='utf-8')
        self.assertFalse(self.check_compare())


class PreviewTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.output = Path(temp.name).resolve()
        self.report = self.output / 'Отчёт с пробелами.md'
        self.report.touch()
        (self.output / 'manifest.json').write_text('{}', encoding='utf-8')

    def log(self, path):
        return f'2026-12-22 20:17:23,988 INFO DRY-RUN: создать {path}\n'

    def test_preview_matches_exact_markdown_paths(self):
        with contextlib.redirect_stdout(io.StringIO()):
            check_preview(self.log(self.report), self.output)

    def test_preview_reports_missing_and_extra_paths_even_if_count_matches(self):
        with self.assertRaisesRegex(ValueError, 'Не показаны:.*Отчёт.*не созданы:.*Другой'):
            check_preview(self.log(self.output / 'Другой.md'), self.output)

    def test_preview_rejects_duplicates(self):
        with self.assertRaisesRegex(ValueError, 'Повторное создание'):
            check_preview(self.log(self.report) * 2, self.output)


if __name__ == '__main__':
    unittest.main()
