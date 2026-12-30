"""The binding: conversions, errors and the way from a file through the operations and back."""

import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import sheetrs

CSV = b"a,1\nb,2.5\n"


class BookTest(unittest.TestCase):
    def test_values_have_python_types(self):
        book = sheetrs.Book(b"a,1,2.5\n")
        self.assertEqual(book.format, "csv")
        rows = book.values("Sheet1!A1:D1")
        self.assertEqual(rows, [["a", 1, 2.5, None]])
        self.assertIsInstance(rows[0][1], int)

    def test_operations_wait_until_they_run(self):
        book = sheetrs.Book(b"1\n2\n3\n")
        book.delete_rows("Sheet1!2:2")
        self.assertEqual(book.pending, 1)
        with self.assertRaises(sheetrs.PendingOperationsError):
            book.values("Sheet1!A1")
        stats = book.apply()
        self.assertEqual((stats.operations, stats.unchanged), (1, []))
        self.assertEqual(book.values("Sheet1!A:A"), [[1], [3]])

    def test_a_workbook_is_saved_in_its_format_and_opened_again(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "Data.csv"
            source.write_bytes(CSV)
            out = Path(folder) / "out.csv"
            stats = sheetrs.Book(source).delete_rows("Data!2:2").save(out, now=45000.0)
            self.assertEqual(stats.operations, 1)
            self.assertEqual(sheetrs.Book(out, csv_sheet="Data").values("Data!A1"), [["a"]])
            with self.assertRaises(ValueError):
                sheetrs.Book(source).save(Path(folder) / "out.xlsx")

    def test_calculated_values_and_cell_errors(self):
        # Delimited text holds no formulas: a replacement types them.
        book = sheetrs.Book(b"2,x,y\n")
        book.select("Sheet1!B1").replace("x", "=A1*3")
        book.select("Sheet1!C1").replace("y", "=1/0")
        book.calculate_all(now=45000.0).apply()
        number, triple, failed = book.values("Sheet1!A1:C1")[0]
        self.assertEqual((number, triple), (2, 6))
        self.assertEqual(failed, sheetrs.CellError("#DIV/0!"))

    def test_a_selection_is_narrowed_before_it_acts(self):
        book = sheetrs.Book(b"a,b\nc,a\n")
        book.select("Sheet1!A1").used().find("a", entire_cells=True).clear().apply()
        self.assertEqual(book.values("Sheet1!A1:B2"), [[None, "b"], ["c", None]])
        book.select("Sheet1!A1").offset(1, 0).clear().apply()
        self.assertEqual(book.values("Sheet1!A2"), [[None]])

    def test_an_address_that_cannot_be_read_raises_where_it_is_written(self):
        book = sheetrs.Book(b"1\n")
        with self.assertRaises(sheetrs.Error):
            book.delete_rows("Sheet1!D:B:1")
        self.assertEqual(book.values("Sheet1!A1"), [[1]])

    def test_a_book_is_used_from_another_thread(self):
        book = sheetrs.Book(b"1\n")
        with ThreadPoolExecutor() as pool:
            rows = pool.submit(book.values, "Sheet1!A1").result()
        self.assertEqual(rows, [[1]])

    def test_a_selection_replaces_what_it_finds(self):
        book = sheetrs.Book(b"Total,x\ntotal,y\n")
        book.select("Sheet1!A:A").replace("Total", "Sum", match_case=True).apply()
        self.assertEqual(book.values("Sheet1!A:A"), [["Sum"], ["total"]])

    def test_an_option_that_a_search_does_not_have_is_an_error(self):
        selection = sheetrs.Book(b"a\n").select("Sheet1!A:A")
        with self.assertRaises(TypeError):
            selection.replace("a", "b", case=True)
        with self.assertRaises(ValueError):
            selection.find("a", regex=True, wildcards=True)

    def test_to_bytes_keeps_the_format(self):
        self.assertEqual(sheetrs.Book(b"1,2\n").to_bytes(), b"1,2\n")

    def test_a_failed_run_leaves_the_book_closed(self):
        book = sheetrs.Book(b"1\n").delete_rows("Missing!1:1")
        with self.assertRaises(sheetrs.Error):
            book.apply()
        with self.assertRaisesRegex(sheetrs.Error, "open it again"):
            book.values("Sheet1!A1")

    def test_a_file_that_is_not_there_is_an_os_error(self):
        with self.assertRaises(OSError):
            sheetrs.Book("/nonexistent/book.xlsx")


if __name__ == "__main__":
    unittest.main()
