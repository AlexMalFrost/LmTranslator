"""Проверка последовательной ветки и реального запуска пула через -m."""

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook

from converter.run import _normalize, parse_config, plan_run


PROJECT = Path(__file__).resolve().parent.parent


class WorkersTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.args = ['--root', str(self.root)]

    def test_workers_cli_validation(self):
        self.assertEqual(parse_config(self.args)[0].workers, 1)
        self.assertEqual(parse_config([*self.args, '--workers', '4'])[0].workers, 4)
        for bad in ('0', '-1', '1.5', 'abc'):
            with self.subTest(value=bad), contextlib.redirect_stderr(io.StringIO()):
                with self.assertRaises(SystemExit) as error:
                    parse_config([*self.args, '--workers', bad])
                self.assertEqual(error.exception.code, 2)

    def test_one_worker_does_not_start_pool(self):
        (self.root / 'a.txt').write_text('TXT', encoding='utf-8')
        cfg, _ = parse_config([*self.args, '--workers', '1'])
        with patch('converter.run.ProcessPoolExecutor') as pool:
            self.assertEqual(plan_run(cfg).output_count, 1)
        pool.assert_not_called()

    def test_module_cli_converts_mixed_inputs_with_processes(self):
        (self.root / 'note.txt').write_text('TXT body', encoding='utf-8')
        document = Document()
        document.add_paragraph('DOCX body')
        document.save(self.root / 'report.docx')
        book = Workbook()
        book.active.title = 'One'
        book.active.append(['Field', 'Value'])
        book.active.append(['Row', 5])
        book.save(self.root / 'book.xlsx')
        book.close()

        def convert(workers):
            out = self.root / f'md_output_{workers}'
            proc = subprocess.run(
                [sys.executable, '-m', 'converter.run', *self.args,
                 '--out', str(out), '--workers', str(workers), '--no-calamine'],
                cwd=PROJECT, capture_output=True, timeout=60,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr.decode(errors='replace'))
            markdown = {p.relative_to(out).as_posix(): _normalize(p.read_text(encoding='utf-8'))
                        for p in out.rglob('*.md')}
            manifest = json.loads((out / 'manifest.json').read_text(encoding='utf-8'))
            relative_manifest = {src: [Path(path).relative_to(out.name).as_posix() for path in paths]
                                 for src, paths in manifest.items()}
            return markdown, relative_manifest

        sequential = convert(1)
        self.assertEqual(convert(2), sequential)
        self.assertEqual(set(sequential[1]), {'note.txt', 'report.docx', 'book.xlsx'})
        self.assertEqual(len(sequential[0]), 3)


if __name__ == '__main__':
    unittest.main()
