"""Проверка последовательной ветки, окна задач и реального запуска пула через -m."""

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from concurrent.futures import Future
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook

from converter.run import ProcessResult, _normalize, _process_sources, parse_config, plan_run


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

    def test_pool_window_is_bounded_and_results_keep_source_order(self):
        cfg, _ = parse_config([*self.args, '--workers', '2'])
        sources = [self.root / f'{index}.txt' for index in range(5)]
        submitted = []
        futures = {}
        completed = []

        def finish(src):
            futures[src].set_result(ProcessResult(src, False, []))
            completed.append(src)

        def submit(_func, src, _cfg):
            submitted.append(src)
            future = futures[src] = Future()
            if src == sources[1]:
                finish(src)
                finish(sources[0])
            elif src != sources[0]:
                finish(src)
            return future

        with patch('converter.run.ProcessPoolExecutor') as executor:
            pool = executor.return_value.__enter__.return_value
            pool.submit.side_effect = submit
            with contextlib.closing(_process_sources(sources, cfg)) as results:
                for index, src in enumerate(sources):
                    self.assertEqual(next(results).source, src)
                    # К моменту выдачи результата окно ещё не пополнено.
                    self.assertEqual(submitted, sources[:index + cfg.workers])
                with self.assertRaises(StopIteration):
                    next(results)
            executor.assert_called_once_with(max_workers=2)
        self.assertEqual(completed[:2], [sources[1], sources[0]])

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
