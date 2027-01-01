import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from lsr2p6 import convert, demo, number, units


class Conversion(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.src = Path(tmp.name) / "in.xlsx"
        self.dst = self.src.with_name("out.xlsx")
        demo(self.src)

    def change(self, address, value):
        book = load_workbook(self.src)
        book.active[address] = value
        book.save(self.src)

    def test_subtotals_and_units(self):
        count, skipped, hours, stated = convert(self.src, self.dst)
        self.assertEqual((count, skipped), (2, 1))
        self.assertEqual(hours, stated)
        book = load_workbook(self.dst)
        self.assertEqual(book["Plan"]["D3"].value, 25)
        self.assertEqual(book["Plan"]["D4"].value, 4)
        self.assertEqual(book["Plan"]["G4"].value, 4.8)
        self.assertEqual(book["Audit"]["C4"].value, "Без часов")

    def test_all_rows(self):
        self.assertEqual(convert(self.src, self.dst, include_zero=True)[:2], (3, 0))

    def test_no_overwrite(self):
        original = self.src.read_bytes()
        with self.assertRaises(FileExistsError):
            convert(self.src, self.src)
        self.assertEqual(original, self.src.read_bytes())

    def test_missing_cache(self):
        self.change("G3", "=1+2")
        with self.assertRaisesRegex(ValueError, "G3"):
            convert(self.src, self.dst)
        self.assertFalse(self.dst.exists())

    def test_discrepancy(self):
        self.change("G7", 7)
        convert(self.src, self.dst)
        self.assertEqual(load_workbook(self.dst)["Audit"]["F7"].value, -0.5)

    def test_text_safety(self):
        book = load_workbook(self.src)
        book.active["C3"] = "=1+2"
        book.active["C3"].data_type = "s"
        book.save(self.src)
        convert(self.src, self.dst)
        self.assertEqual(load_workbook(self.dst)["Plan"]["B3"].data_type, "s")

    def test_bad_number(self):
        self.change("G3", "неизвестно")
        with self.assertRaisesRegex(ValueError, "G3"):
            convert(self.src, self.dst)

    def test_unmatched_row(self):
        self.change("A3", None)
        with self.assertRaisesRegex(ValueError, "Строка 3"):
            convert(self.src, self.dst)

    def test_multiline(self):
        self.assertEqual(units("100 м", number("1 002,5\nignored", "E3")), ("м", 100250))

    def test_missing_column(self):
        self.change("G1", "Всего")
        with self.assertRaises(ValueError):
            convert(self.src, self.dst)


if __name__ == "__main__":
    unittest.main()
