from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook

from automations.conciliacao_receita_diarias import analyze, read_rules


class DailyRevenueRulesTest(TestCase):
    def test_counts_1002_as_daily_even_without_a_rule(self):
        with TemporaryDirectory() as directory:
            codes_path = Path(directory) / "codigos.xlsx"
            journal_path = Path(directory) / "journal.xlsx"
            codes = Workbook()
            codes.active.title = "Cumbuco"
            codes.active.append(["TRX_CODE", "D3", "DIÁRIA", "DIÁRIA MÉDIA"])
            codes.save(codes_path)
            journal = Workbook()
            journal.active.append(["TRX_CODE", "CASHIER_DEBIT"])
            journal.active.append([1002, 200])
            journal.active.append(["1002", -30])
            journal.active.append([1011, 500])
            journal.save(journal_path)

            result = analyze([codes_path, journal_path], "Cumbuco")
            self.assertEqual([row.trx_code for row in result.rows], ["1002"])
            self.assertEqual(result.rows[0].transactions, 2)
            self.assertEqual(result.daily_total, Decimal("170"))
            self.assertEqual(result.average_daily_total, Decimal("0"))

            codes.active.append(["1002", "Diária", "NÃO", "SIM"])
            codes.save(codes_path)
            result = analyze([codes_path, journal_path], "Cumbuco")
            self.assertEqual(result.daily_total, Decimal("170"))
            self.assertEqual(result.average_daily_total, Decimal("170"))

    def test_includes_codes_1011_and_1111_only_for_taiba(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "codigos.xlsx"
            workbook = Workbook()
            workbook.remove(workbook.active)
            for hotel in ("Charme", "Cumbuco", "Magna", "Taiba"):
                sheet = workbook.create_sheet(hotel)
                sheet.append(["TRX_CODE", "D3", "DIÁRIA", "DIÁRIA MÉDIA"])
                sheet.append(["1000", "Diária", "SIM", "SIM"])
                sheet.append(["1011", "Código especial", None, None])
                sheet.append(["1111", "Ajuste especial", "SIM", None])
            workbook.save(path)

            for hotel in ("Cumbuco", "Magna", "Charme"):
                rules = read_rules(path, hotel)
                self.assertNotIn("1011", rules)
                self.assertNotIn("1111", rules)
                self.assertIn("1000", rules)

            taiba = read_rules(path, "Taiba")
            self.assertIn("1011", taiba)
            self.assertIn("1111", taiba)
            self.assertTrue(taiba["1011"][1])
            self.assertTrue(taiba["1111"][1])
