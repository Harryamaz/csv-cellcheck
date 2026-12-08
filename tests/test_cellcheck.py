from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook
from cellcheck import run


class CellCheckTests(unittest.TestCase):
    def test_export_and_overwrite_protection(self):
        with TemporaryDirectory() as tmp:
            source = Path(tmp) / "sample.csv"
            target = source.with_suffix(".xlsx")
            source.write_text('\ufeff00123;123456789012345678;03/04/2026;=1+2;"one\ntwo"\n', encoding="utf-8")
            output = StringIO()
            with redirect_stdout(output):
                run(source, ";", target)
            self.assertIn("4 flagged field(s)", output.getvalue())
            book = load_workbook(target)
            try:
                cells = book.active[1]
                self.assertEqual([c.value for c in cells], ["00123", "123456789012345678", "03/04/2026", "=1+2", "one\ntwo"])
                self.assertTrue(all(c.data_type == "s" for c in cells))
            finally:
                book.close()
            before = target.read_bytes()
            with self.assertRaises(FileExistsError), redirect_stdout(StringIO()):
                run(source, ";", target)
            self.assertEqual(target.read_bytes(), before)

    def test_rejects_oversize_cell(self):
        with TemporaryDirectory() as tmp:
            source = Path(tmp) / "sample.csv"
            target = source.with_suffix(".xlsx")
            source.write_text("header\n" + "x" * 32768)
            with self.assertRaises(ValueError):
                run(source, ",", target)
            self.assertFalse(target.exists())

    def test_rejects_xml_noncharacters_before_publishing_workbook(self):
        with TemporaryDirectory() as tmp:
            source = Path(tmp) / "input.csv"
            target = source.with_suffix(".xlsx")
            for character in ("\ufffe", "\uffff"):
                with self.subTest(character=repr(character)):
                    source.write_text(f"header,ref\nok,ID{character}42\n", encoding="utf-8")
                    with self.assertRaisesRegex(ValueError, "row 2, column 2"):
                        run(source, ",", target)
                    self.assertFalse(target.exists())
