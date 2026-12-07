import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from validate_table import is_valid_ean13, main, read_table, validate_rows


class ValidateTableTests(unittest.TestCase):
    def test_ean13_and_errors(self) -> None:
        self.assertTrue(is_valid_ean13('4607001234562'))
        self.assertFalse(is_valid_ean13('4607001234560'))

        header_map = {
            'sku': 0,
            'barcode': 1,
            'price': 2,
            'old_price': 3,
            'length': 4,
            'width': 5,
            'height': 6,
            'weight': 7,
        }
        rows = [
            (2, ('SKU-1', '4607001234562', 1000, 1500, 20, 10, 5, 0.4)),
            # Дубликат SKU и баркода, old_price < price, height = 0
            (3, ('SKU-1', '4607001234562', 1000, 900, 20, 10, 0, 0.4)),
            # Экспоненциальный формат баркода, габарит в мм (>300), цена ниже min_price
            (4, ('SKU-2', '4.60E+12', 150, 1000, 350, 10, 5, -1)),
        ]
        issues, summary = validate_rows(header_map, rows, min_price=300.0, max_discount_pct=70.0)
        self.assertEqual(summary['rows_checked'], 3)
        self.assertEqual(summary['errors'], 6)
        self.assertEqual(summary['warnings'], 3)

        fields = {(i.row_number, i.field, i.level) for i in issues}
        self.assertIn((3, 'sku', 'ERROR'), fields)
        self.assertIn((3, 'barcode', 'ERROR'), fields)
        self.assertIn((3, 'height', 'ERROR'), fields)
        self.assertIn((3, 'old_price', 'WARNING'), fields)
        self.assertIn((4, 'barcode', 'ERROR'), fields)
        self.assertIn((4, 'price', 'ERROR'), fields)
        self.assertIn((4, 'length', 'WARNING'), fields)
        self.assertIn((4, 'weight', 'ERROR'), fields)
        self.assertIn((4, 'old_price', 'WARNING'), fields)

    def test_csv_clean_and_xlsx_report(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            clean_csv = tmp_dir / 'clean.csv'
            bad_xlsx = tmp_dir / 'bad.xlsx'
            report_xlsx = tmp_dir / 'report.xlsx'

            with clean_csv.open('w', encoding='utf-8-sig', newline='') as f:
                w = csv.writer(f, delimiter=';')
                w.writerow(['offer_id', 'barcode', 'price', 'length', 'width', 'height'])
                w.writerow(['ITEM-1', '4607001234562', '1250,00', '20', '15', '10'])

            self.assertEqual(main([str(clean_csv)]), 0)

            wb = Workbook()
            ws = wb.active
            ws.append(['Артикул поставщика', 'Баркод', 'Цена', 'Длина', 'Ширина', 'Высота'])
            ws.append(['ITEM-ERR', '4607001234560', 0, 20, '', 10])
            wb.save(bad_xlsx)

            self.assertEqual(main([str(bad_xlsx), '--report', str(report_xlsx)]), 1)
            self.assertTrue(report_xlsx.exists())
            out = load_workbook(report_xlsx, data_only=True)
            self.assertEqual(out.sheetnames, ['Ошибки_и_предупреждения', 'Сводка'])
            self.assertGreaterEqual(out['Ошибки_и_предупреждения'].max_row, 4)
            out.close()

    def test_samples_parse_cleanly(self) -> None:
        clean_sample = Path(__file__).resolve().parent / 'examples' / 'sample_cards_clean.csv'
        if not clean_sample.exists():
            self.skipTest('sample_cards_clean.csv not generated yet')
        hmap, rows = read_table(clean_sample)
        issues, summary = validate_rows(hmap, rows)
        self.assertEqual(summary['errors'], 0)
        self.assertEqual(len(issues), 0)


if __name__ == '__main__':
    unittest.main()
