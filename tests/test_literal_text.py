import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook
from report_automator.pipeline import run


class LiteralTextTest(unittest.TestCase):
    def test_imported_text_never_creates_formula(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)
            (path/"source.csv").write_text("Date;Customer;Category;Product;Amount\n2026-01-01;=1+1;=2+2;=3+3;25\n", encoding="utf-8")
            target=path/"report.xlsx"
            run(path,target)
            workbook=load_workbook(target)
            self.assertEqual(workbook["Data"]["C2"].value,"=1+1")
            self.assertEqual(workbook["Data"]["C2"].data_type,"s")
            self.assertEqual(workbook["Data"]["D2"].data_type,"s")
            self.assertEqual(workbook["Summary"]["A14"].data_type,"s")
            self.assertEqual(workbook["Summary"]["B14"].data_type,"f")
