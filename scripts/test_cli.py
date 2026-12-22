"""Проверка CLI без конвертации рабочего корпуса."""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from converter.config import default_config, xlsx_engine
from converter.paths import iter_files
from converter.run import main, parse_config


class CliTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name).resolve()

    def parse(self, *args):
        return parse_config(['--root', str(self.root), *args])[0]

    def assert_rejected(self, *args):
        with contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as error:
                self.parse(*args)
        self.assertEqual(error.exception.code, 2)

    def test_defaults(self):
        cfg = self.parse()
        self.assertEqual(cfg, default_config(self.root))
        self.assertFalse(cfg.output_dir.exists())

    def test_default_root_is_project_not_cwd(self):
        with patch('os.getcwd', return_value=str(self.root)):
            cfg, _ = parse_config([])
        self.assertEqual(cfg.root, default_config().root)

    def test_relative_out_and_no_creation(self):
        cfg = self.parse('--out', 'nested/output')
        self.assertEqual(cfg.output_dir, self.root / 'nested' / 'output')
        self.assertFalse((self.root / 'nested').exists())

    def test_alongside_and_service_exclusion(self):
        (self.root / '.converter').mkdir()
        (self.root / '.converter' / 'internal.txt').write_text('internal')
        (self.root / 'input.txt').write_text('source')
        cfg = self.parse('--alongside')
        self.assertTrue(cfg.output_alongside)
        self.assertEqual([p.name for p in iter_files(self.root, cfg)], ['input.txt'])

    def test_custom_output_and_tests_excluded(self):
        for name in ('custom', 'tests', 'reports'):
            (self.root / name).mkdir()
            (self.root / name / 'input.txt').write_text('source')
        cfg = self.parse('--out', 'custom')
        self.assertEqual(list(iter_files(self.root, cfg)), [self.root / 'reports' / 'input.txt'])

    def test_flags(self):
        cfg = self.parse('--no-calamine', '--no-resync')
        self.assertFalse(cfg.use_calamine)
        self.assertFalse(cfg.resync)
        self.assertEqual(xlsx_engine(cfg), 'openpyxl')
        self.assertTrue(self.parse('--resync').resync)

    def test_log_level(self):
        _, level = parse_config(['--root', str(self.root), '--log-level', 'debug'])
        self.assertEqual(level, 'DEBUG')

    def test_conflicting_flags(self):
        self.assert_rejected('--out', 'output', '--alongside')
        self.assert_rejected('--resync', '--no-resync')

    def test_invalid_paths(self):
        self.assert_rejected('--root', str(self.root / 'missing'))
        file = self.root / 'file.txt'
        file.write_text('source')
        self.assert_rejected('--root', str(file))
        self.assert_rejected('--out', '.')
        self.assert_rejected('--out', '..')
        self.assert_rejected('--out', 'file.txt/nested')

    def test_dry_run_does_not_write(self):
        (self.root / 'source.txt').write_text('content', encoding='utf-8')
        cfg = self.parse('--out', 'output', '--dry-run')
        from converter.run import run
        self.assertEqual(run(cfg), 0)
        self.assertFalse((self.root / 'output').exists())
        self.assertFalse((self.root / '.converter').exists())


if __name__ == '__main__':
    unittest.main()
