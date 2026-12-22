"""Проверки схемы и атомарной записи manifest.json."""

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from converter.writer import load_manifest, save_manifest


class ManifestTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name).resolve()
        self.output = self.root / 'md_output'
        self.manifest_path = self.output / 'manifest.json'

    def write_json(self, value):
        self.manifest_path.parent.mkdir(parents=True, exist_ok=True)
        self.manifest_path.write_text(json.dumps(value), encoding='utf-8')

    def test_missing_manifest_is_empty(self):
        self.assertEqual(load_manifest(self.manifest_path, self.root, self.output), {})

    def test_load_valid_manifest(self):
        value = {'reports/Book.xlsx': ['md_output/Book.xlsx.Sheet.md'], 'reports/Empty.xlsx': []}
        self.write_json(value)
        self.assertEqual(load_manifest(self.manifest_path, self.root, self.output), value)

    def test_reject_bad_document_and_source_paths(self):
        for value in ([], {'../escape.txt': []}, {'C:/escape.txt': []}, {'bad\\path.txt': []}, {'source.txt': 'not-list'}):
            with self.subTest(value=value):
                self.write_json(value)
                with self.assertRaises(ValueError):
                    load_manifest(self.manifest_path, self.root, self.output)

    def test_reject_output_outside_selected_directory(self):
        self.write_json({'source.txt': ['elsewhere/result.md']})
        with self.assertRaises(ValueError):
            load_manifest(self.manifest_path, self.root, self.output)

    def test_reject_duplicate_output_owners(self):
        self.write_json({'a.txt': ['md_output/shared.md'], 'b.txt': ['md_output/shared.md']})
        with self.assertRaisesRegex(ValueError, 'двух источников'):
            load_manifest(self.manifest_path, self.root, self.output)

    def test_alongside_output_must_be_next_to_source(self):
        value = {'reports/source.txt': ['md_output/result.md']}
        self.write_json(value)
        with self.assertRaises(ValueError):
            load_manifest(self.manifest_path, self.root, self.output, alongside=True)

    def test_save_is_atomic_and_unchanged_manifest_is_not_rewritten(self):
        value = {'source.txt': ['md_output/source.txt.md']}
        self.assertTrue(save_manifest(self.manifest_path, value))
        first_stat = self.manifest_path.stat()
        self.assertFalse(save_manifest(self.manifest_path, value))
        self.assertEqual(self.manifest_path.stat().st_mtime_ns, first_stat.st_mtime_ns)
        self.assertEqual(json.loads(self.manifest_path.read_text(encoding='utf-8')), value)
        self.assertEqual(list(self.output.glob('*.tmp')), [])

    def test_replace_failure_preserves_previous_manifest(self):
        original = {'source.txt': []}
        save_manifest(self.manifest_path, original)
        with patch('converter.writer.os.replace', side_effect=OSError('replace failed')):
            with self.assertRaises(OSError):
                save_manifest(self.manifest_path, {'source.txt': ['md_output/source.txt.md']})
        self.assertEqual(json.loads(self.manifest_path.read_text(encoding='utf-8')), original)
        self.assertEqual(list(self.output.glob('*.tmp')), [])


if __name__ == '__main__':
    unittest.main()
