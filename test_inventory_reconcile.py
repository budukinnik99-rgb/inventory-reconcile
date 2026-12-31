import csv
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SCRIPT = Path(__file__).with_name("inventory_reconcile.py")
HEADER = "sku,name,quantity,unit\n"


class CLITests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.book = self.root / "book.csv"
        self.counted = self.root / "counted.csv"
        self.output = self.root / "result.csv"

    def tearDown(self):
        self.temp.cleanup()

    def cli(self, *args, code=0):
        proc = subprocess.run([sys.executable, str(SCRIPT), *map(str, args)],
                              capture_output=True, text=True)
        self.assertEqual(proc.returncode, code, proc.stdout + proc.stderr)
        return proc

    def inputs(self, book, counted):
        self.book.write_text(HEADER + book, encoding="utf-8")
        self.counted.write_text(HEADER + counted, encoding="utf-8")

    def report(self, *options, code=0):
        self.cli("reconcile", self.book, self.counted, self.output, *options, code=code)
        with self.output.open(encoding="utf-8-sig", newline="") as stream:
            return list(csv.DictReader(stream))

    def test_exact_decimal_totals(self):
        self.inputs("0001,A,0.3,kg\n0002,B,5,kg\n0003,C,8,kg\n",
                    "0001,A,0.1,kg\n0002,B,5.25,kg\n0003,C,8,kg\n")
        rows = self.report()
        self.assertEqual(rows[0]["shortage_kg"], "0.2")
        self.assertEqual(rows[0]["surplus_kg"], "0.25")
        self.assertEqual(rows[1]["sku"], "0001")
        self.assertEqual(rows[1]["delta_kg"], "-0.2")
        self.assertEqual(rows[3]["status"], "MATCH")

    def test_invalid_missing_duplicates(self):
        self.inputs("A,Alpha,1,kg\nA,Alpha,2,kg\nB,Beta,3,kg\nC,Gamma,abc,kg\nD,Delta,5,l\nE,Epsilon,,kg\n,No identifier,4,kg\n",
                    "A,Alpha,1,kg\nC,Gamma,4,kg\nD,Delta,4,kg\nE,Epsilon,3,kg\nF,Zeta,4,kg\n")
        rows = self.report(code=2)
        self.assertEqual(rows[0]["shortage_kg"], "0")
        self.assertEqual(rows[0]["surplus_kg"], "0")
        self.assertTrue(all(r["delta_kg"] == "" for r in rows[1:] if r["record_type"] == "ITEM"))
        details = " ".join(r["detail"] for r in rows)
        for word in ("duplicate", "missing from", "non-negative", "unit must", "missing sku"):
            self.assertIn(word, details)

    def test_name_ambiguity(self):
        self.inputs("A,Blue tiles,2,kg\n, Paper Discs ,3,kg\n",
                    "B,BLUE TILES,1,kg\n,paper   discs,5,кг\n")
        rows = self.report("--match", "name", code=2)
        self.assertEqual(rows[1]["status"], "REVIEW")
        self.assertEqual(rows[2]["surplus_kg"], "2")
        self.assertTrue(any("ambiguous name" in r["detail"] for r in rows))

    def test_sku_explicit_no_name_fallback(self):
        self.inputs("A,Same,2,kg\n", "B,Same,1,kg\n")
        rows = self.report(code=2)
        self.assertEqual([r["status"] for r in rows if r["record_type"] == "ITEM"], ["REVIEW", "REVIEW"])

    def test_name_difference_same_sku(self):
        self.inputs("A,Old,2,kg\n", "A,New,1,kg\n")
        rows = self.report(code=2)
        self.assertEqual(rows[1]["shortage_kg"], "1")
        self.assertTrue(any("different names" in r["detail"] for r in rows))

    def test_bad_values_and_csv_formula_protection(self):
        self.inputs("A,=1+1,-1,kg\nB,B,NaN,kg\nC,C,1e2,kg\nD,D,Infinity,kg\n", 
                    "A,=1+1,1,kg\nB,B,1,kg\nC,C,1,kg\nD,D,1,kg\n")
        rows = self.report(code=2)
        self.assertEqual(rows[1]["name"], "'=1+1")
        self.assertEqual(sum(r["record_type"] == "ISSUE" for r in rows), 4)

    def test_blank_template_and_no_overwrite(self):
        self.cli("template", self.output)
        before = self.output.read_bytes()
        self.assertEqual(self.output.read_text(encoding="utf-8-sig").strip(), HEADER.strip())
        self.cli("template", self.output, code=1)
        self.assertEqual(self.output.read_bytes(), before)

    def test_semicolon_decimal_comma(self):
        for path, number in ((self.book, "1,23"), (self.counted, "0,12")):
            path.write_text(f"sku;name;quantity;unit\nA;Item;{number};kg\n")
        self.cli("reconcile", self.book, self.counted, self.output, "--delimiter", ";")
        with self.output.open(encoding="utf-8-sig") as file:
            rows = list(csv.DictReader(file, delimiter=";"))
        self.assertEqual(rows[0]["shortage_kg"], "1.11")

    def test_empty_and_malformed_inputs(self):
        self.inputs("", "A,Item,2,kg\n")
        self.cli("reconcile", self.book, self.counted, self.output, code=1)
        self.book.write_text("invalid,header\nA,2\n")
        self.cli("reconcile", self.book, self.counted, self.output, code=1)
        self.assertFalse(self.output.exists())

    def test_same_file_rejected(self):
        self.inputs("A,Item,2,kg\n", "A,Item,2,kg\n")
        self.cli("reconcile", self.book, self.book, self.output, code=1)
        self.assertFalse(self.output.exists())

    def test_xlsx_roundtrip(self):
        try:
            import openpyxl as ox
        except ImportError:
            self.skipTest("openpyxl unavailable")
        self.book = self.root / "book.xlsx"
        self.counted = self.root / "counted.xlsx"
        self.output = self.root / "result.xlsx"
        for path, amount in ((self.book, "123456789012345678901234.123456789012"),
                             (self.counted, "123456789012345678901234.123456789011")):
            self.cli("template", path)
            wb = ox.load_workbook(path)
            wb.active.title = "Stock"
            wb.active.append(["0001", "=literal", amount, "kg"])
            wb.active["B2"].data_type = "s"
            wb.save(path)
            wb.close()
        self.cli("reconcile", self.book, self.counted, self.output, "--book-sheet", "Stock", "--counted-sheet", "Stock")
        wb = ox.load_workbook(self.output)
        self.assertEqual(wb.sheetnames, ["Summary", "Items", "Shortages", "Surpluses", "Issues"])
        self.assertEqual(wb["Items"]["D2"].value, "=literal")
        self.assertEqual(wb["Items"]["D2"].data_type, "s")
        self.assertEqual(wb["Shortages"]["I2"].value, "0.000000000001")
        wb.close()

    def test_xlsx_formula_and_numeric_sku_rejected(self):
        try:
            import openpyxl as ox
        except ImportError:
            self.skipTest("openpyxl unavailable")
        self.inputs("A,Item,2,kg\n", "A,Item,2,kg\n")
        self.book = self.root / "book.xlsx"
        self.cli("template", self.book)
        wb = ox.load_workbook(self.book)
        wb.active.append(["A", "Item", "=1+1", "kg"])
        wb.active.append([1, "Item", 1, "kg"])
        wb.save(self.book)
        wb.close()
        rows = self.report(code=2)
        details = " ".join(r["detail"] for r in rows)
        self.assertIn("formulas", details)
        self.assertIn("SKU must be text", details)

    def test_bad_xlsx(self):
        self.inputs("A,Item,2,kg\n", "A,Item,2,kg\n")
        self.book = self.root / "book.xlsx"
        self.book.write_text("not a workbook")
        self.cli("reconcile", self.book, self.counted, self.output, code=1)
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
