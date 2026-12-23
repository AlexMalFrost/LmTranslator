"""Изолированные тесты DOCX: без CLI, YAML и манифеста."""

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.style import WD_STYLE_TYPE

from converter.config import Config
from converter.docx_conv import convert_docx


class DocxConverterTests(unittest.TestCase):
    def test_block_order_styles_and_table_rows(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "fixture.docx"
            doc = Document()
            for level in range(1, 5):
                doc.add_heading(f"Раздел {level}", level=level)
            # Искусственная проверка fallback по русскому имени, не замена теста Word.
            style = doc.styles.add_style("Заголовок 2", WD_STYLE_TYPE.PARAGRAPH)
            doc.add_paragraph("Русское имя стиля", style=style)
            doc.add_paragraph("Первый", style="List Bullet")
            doc.add_paragraph("Второй", style="List Number")
            doc.add_paragraph("Перед таблицей")
            table = doc.add_table(rows=0, cols=2)
            for values in (
                ("Поле", "Значение"),
                ("", ""),
                ("Шаблон", "%%a|b\nc%%"),
                ("Шаблон", "%%a|b\nc%%"),
                ("Другое", "Обычный текст"),
                ("Шаблон", "%%a|b\nc%%"),
            ):
                for cell, value in zip(table.add_row().cells, values):
                    cell.text = value
            doc.add_paragraph("После таблицы")
            doc.save(source)

            # wide_limit=1 намеренно: Word не должен переходить в Excel-режим.
            cfg = Config(root=root, output_dir=root / "out", wide_limit=1)
            expected = (
                "# Раздел 1\n\n"
                "## Раздел 2\n\n"
                "### Раздел 3\n\n"
                "#### Раздел 4\n\n"
                "## Русское имя стиля\n\n"
                "- Первый\n- Второй\n\n"
                "Перед таблицей\n\n"
                "| Поле | Значение |\n"
                "|  --- |  --- |\n"  # Формат общего minimal_table().
                "| Шаблон | %%a\\|b; c%% |\n"
                "| Другое | Обычный текст |\n"
                "| Шаблон | %%a\\|b; c%% |\n\n"
                "После таблицы"
            )
            self.assertEqual(convert_docx(source, cfg), expected)
            self.assertEqual(set(root.iterdir()), {source})

    def test_merged_cells_keep_grid_without_repeating_text(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "merged.docx"
            doc = Document()
            table = doc.add_table(rows=3, cols=4)
            table.cell(0, 0).merge(table.cell(0, 1)).text = "Шапка"
            table.cell(0, 2).text = "Код"
            table.cell(0, 3).text = "Код"
            table.cell(1, 0).merge(table.cell(2, 1)).text = "Группа"
            table.cell(1, 2).text = "А"
            table.cell(1, 3).text = "Б"
            table.cell(2, 2).text = "В"
            table.cell(2, 3).text = "Г"
            # Одинаковый текст в разных таблицах также нельзя удалять.
            doc.add_table(rows=1, cols=1).cell(0, 0).text = "Шапка"
            doc.save(source)

            cfg = Config(root=root, output_dir=root / "out")
            expected = (
                "| Шапка |  | Код | Код |\n"
                "|  --- |  --- |  --- |  --- |\n"
                "| Группа |  | А | Б |\n"
                "|  |  | В | Г |\n\n"
                "| Шапка |\n"
                "|  --- |"
            )
            self.assertEqual(convert_docx(source, cfg), expected)


if __name__ == "__main__":
    unittest.main()
