"""Run with python -B -m unittest discover -s tests -v from the project folder."""

import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from decimal import Decimal as D

import main
import pymupdf
import t2
import tax
from openpyxl import load_workbook
from PIL import Image


class Checks(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.path = ROOT / "Inputs.xlsx"
        cls.d = t2.build(cls.path)
        cls.data = cls.d["data"]

    def test_source_and_accounts(self):
        wb = load_workbook(self.path)
        self.assertEqual(len(wb.sheetnames), 4)
        self.assertTrue(all(not sheet.sheet_view.showGridLines for sheet in wb))
        self.assertEqual(self.d["total"], self.d["debt"] + self.d["re"] + self.d["stock"])
        self.assertEqual(self.d["ni"] + self.d["tax"], self.d["pre"])
        self.assertEqual(self.d["dv"]["refund"], 0)
        self.assertEqual(self.d["dv"]["part_iii_1"], 0)

    def test_independent_calculation(self):
        wb = load_workbook(self.path)
        fs, fa, tx = wb.worksheets[1:]
        value = lambda c: D(str(fs[c].value))
        book_dep = sum(fa[f"I{j}"].value for j in (6, 7, 8))
        pre = value("B6") - sum(value("B" + str(r)) for r in range(7, 16) if r != 12) - book_dep
        pools = fa["C11"].value * D(".20") + fa["C12"].value * D(".55")
        new = sum(D(str(fa[f"F{j}"].value)) for j in (6, 8)) * D(".30")
        taxable = (
            pre
            + book_dep
            + tax.cash(value("B11") / 2)
            + value("B13")
            - tax.cash(pools + new)
            - tx["B7"].value
        )
        expected = tax.cash(taxable * D(".09")) + tax.cash(taxable * D(".032"))
        self.assertEqual(expected, self.d["tax"])
        self.assertEqual(expected - tx["B8"].value, self.d["pay"])

    def test_saved_report_matches_inputs(self):
        folder = ROOT / "reports"
        main.verify(self.d, folder)
        wb = load_workbook(folder / main.EXCEL, data_only=True)
        self.assertEqual(wb.worksheets[1]["A39"].value, "Income tax payable")
        self.assertEqual(wb.worksheets[1]["A40"].value, "Current income tax expense")
        with pymupdf.open(folder / main.PDF) as pdf:
            for p in pdf:
                for x, y, x1, y1, *_ in p.get_text("blocks"):
                    self.assertTrue(x >= 0 and y >= 0 and x1 <= 613 and y1 <= 793)
        with Image.open(folder / main.PNG) as im:
            self.assertGreater(im.width, 2000)

    def test_invalid_claims(self):
        for x in (-1, self.d["inc"]["prior_losses"] + 1):
            with self.assertRaises(ValueError):
                tax.calculate(self.data, x)
        with self.assertRaises(ValueError):
            tax.calculate(self.data, choices={"8": -5})

    def test_bad_inputs(self):
        for tab, cell, bad in [
            ("Financial Statements", "F6", -100),
            ("Financial Statements", "F6", 1),
            ("Tax Information", "E9", 1),
            ("Fixed Assets", "D8", None),
            ("Tax Information", "B6", 1998),
            ("Corporate Information", "B8", "Alberta"),
            ("Fixed Assets", "D11", 0.5),
        ]:
            with self.subTest(tab=tab, cell=cell), tempfile.TemporaryDirectory() as tmp:
                wb = load_workbook(self.path)
                wb[tab][cell].value = bad
                file = Path(tmp) / "bad.xlsx"
                wb.save(file)
                with self.assertRaises(ValueError):
                    t2.build(file)

    def test_limit_reductions(self):
        for jurisdiction, expected in [("federal", 125000), ("ontario", 250000)]:
            result = tax.jurisdiction(jurisdiction, D(30000000), D(125000), D(600000), D(600000))
            self.assertEqual(result["available_limit"], expected)

    def test_loss_change(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb = load_workbook(self.path)
            wb["Tax Information"]["B7"].value -= 1000
            file = Path(tmp) / "changed.xlsx"
            wb.save(file)
            self.assertEqual(t2.build(file)["tax"] - self.d["tax"], 122)

    def test_baseline(self):
        amounts = [self.d[k] for k in ("pre", "net", "ti", "tax", "pay")]
        amounts += [self.d[k]["tax"] for k in ("f", "o")]
        self.assertEqual(amounts, list(map(D, ["360000", "371133", "353133", "43082.23",
                                             "3082.23", "31781.97", "11300.26"])))

    def test_end_to_end(self):
        """Rebuild both reports and the PNG from six separate balanced edits."""
        cases = [
            ("Revenue", 1, "B6", 10000, 10000, "44302.23", "E6", 370000),
            ("Fines", 1, "B13", 1000, -1000, "43082.23", "D9", 2500),
            ("Meals", 1, "B11", 2000, -2000, "42960.23", "D8", 10000),
            ("Furniture", 2, "F8", 1000, -1000, "43045.63", "D10", -17667),
            ("Instalments", 3, "B8", 1000, -1000, "43082.23", "E33", "2082.23"),
            ("Loss", 3, "B7", -1000, 0, "43204.23", "D14", -17000),
        ]
        for name, index, address, change, cash, tax_due, cell, amount in cases:
            with self.subTest(name=name), tempfile.TemporaryDirectory() as tmp:
                temp = Path(tmp)
                wb = load_workbook(self.path)
                wb.worksheets[index][address].value += change
                wb.worksheets[1]["F6"].value += cash
                wb.save(temp / "Inputs.xlsx")
                main.refresh(temp)
                folder = temp / "reports"
                summary, paper = load_workbook(folder / main.EXCEL, data_only=True).worksheets[:2]
                self.assertEqual(tax.cash(summary["A8"].value), D(tax_due))
                self.assertEqual(tax.cash(paper["E31"].value), D(tax_due))
                self.assertEqual(tax.cash(paper[cell].value), D(amount))
                with pymupdf.open(folder / main.PDF) as pdf:
                    self.assertIn(t2.money(D(tax_due)), pdf[0].get_text())
                    self.assertIn(t2.money(abs(D(amount))), pdf[{"Revenue": 10, "Loss": 5,
                                  "Instalments": 0}.get(name, 4)].get_text())
                self.assertNotEqual((folder / main.PNG).read_bytes(),
                                    (ROOT / "reports" / main.PNG).read_bytes())


if __name__ == "__main__":
    unittest.main()

