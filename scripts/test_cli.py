"""Проверка CLI без конвертации рабочего корпуса."""

import contextlib
import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import yaml
from docx import Document

from converter.config import default_config, xlsx_engine
from converter.paths import iter_files
from converter.run import main, parse_config, plan_run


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

    def make_docx(self, path, text):
        document = Document()
        document.add_paragraph(text)
        document.save(path)

    def test_docx_cli_dry_run_metadata_and_repeat(self):
        source = self.root / 'Report.DOCX'
        self.make_docx(source, '%%uqo("Start",Const,"DateTime")%%')
        (self.root / 'filter_Report.txt').write_text('filter', encoding='utf-8')
        (self.root / '~$report.docx').touch()
        (self.root / 'old.doc').touch()
        cfg = self.parse()
        args = ['--root', str(self.root)]
        out = cfg.output_dir / 'Report.DOCX.md'
        with self.assertLogs('converter.run', level='INFO') as logs:
            self.assertEqual(main([*args, '--dry-run']), 0)
        self.assertTrue(any('DRY-RUN: создать' in msg and out.name in msg for msg in logs.output))
        self.assertTrue(any('старый бинарный .doc' in msg and 'old.doc' in msg for msg in logs.output))
        self.assertFalse(cfg.output_dir.exists())

        self.assertEqual(main(args), 0)
        header, body = out.read_text(encoding='utf-8')[4:].split('\n---\n\n', 1)
        meta = yaml.safe_load(header)
        self.assertEqual(meta['file_type'], 'docx')
        self.assertEqual(meta['title'], 'Report')
        self.assertEqual(meta['parameters'], ['Start'])
        self.assertNotIn('sheet', meta)
        self.assertNotIn('globalfilter', meta)
        self.assertEqual(body, '%%uqo("Start",Const,"DateTime")%%')
        manifest = json.loads(cfg.manifest_path.read_text(encoding='utf-8'))
        self.assertEqual(manifest, {
            'Report.DOCX': ['md_output/Report.DOCX.md'],
            'filter_Report.txt': ['md_output/filter_Report.txt.md'],
        })
        paths = (out, cfg.manifest_path)
        before = [(p.read_bytes(), p.stat().st_mtime_ns) for p in paths]
        self.assertEqual(plan_run(cfg).output_count, 0)
        self.assertEqual(main(args), 0)
        self.assertEqual([(p.read_bytes(), p.stat().st_mtime_ns) for p in paths], before)

    def test_corrupt_docx_keeps_previous_output_and_manifest(self):
        source = self.root / 'report.docx'
        self.make_docx(source, 'before')
        cfg = self.parse()
        args = ['--root', str(self.root), '--overwrite']
        self.assertEqual(main(args), 0)
        paths = (cfg.output_dir / 'report.docx.md', cfg.manifest_path)
        before = [(p.read_bytes(), p.stat().st_mtime_ns) for p in paths]
        source.write_bytes(b'not a docx')
        with self.assertLogs('converter.run', level='ERROR'):
            self.assertEqual(main(args), 1)
        self.assertEqual([(p.read_bytes(), p.stat().st_mtime_ns) for p in paths], before)

    def test_resync_detects_converted_line_in_docx_body(self):
        source = self.root / 'report.docx'
        args = ['--root', str(self.root)]
        self.make_docx(source, 'converted: original')
        self.assertEqual(main(args), 0)
        self.make_docx(source, 'converted: revised')
        self.assertEqual(main(args), 0)
        out = self.parse().output_dir / 'report.docx.md'
        self.assertTrue(out.read_text(encoding='utf-8').endswith('converted: revised'))


if __name__ == '__main__':
    unittest.main()
