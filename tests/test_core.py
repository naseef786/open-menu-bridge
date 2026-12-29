import json
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from open_menu_bridge.core import HEADERS, read_csv, read_jsonld_html, write_workbook


class ConversionTests(unittest.TestCase):
    def test_csv_to_xlsx_preserves_schema_and_price(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "menu.csv"
            source.write_text("title,category,price,currency\nGarden Wrap,Wraps,24.50,AED\n", encoding="utf-8")
            items = read_csv(source)
            target = root / "menu.xlsx"
            write_workbook(items, "Sample Kitchen", target)
            workbook = load_workbook(target)
            sheet = workbook["Products"]
            self.assertEqual([cell.value for cell in sheet[1]], HEADERS)
            self.assertEqual(sheet["A2"].value, "Garden Wrap")
            self.assertEqual(sheet["C2"].value, "Sample Kitchen")
            self.assertEqual(sheet["D2"].value, 24.5)
            self.assertIsNone(sheet["E2"].value)
            self.assertEqual(sheet["F2"].value, "Wraps")
            self.assertEqual(workbook["Source Review"]["B2"].value, "menu.csv:row 2")

    def test_jsonld_skips_non_aed_and_incomplete_items(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "menu.html"
            data = {"@type": "Restaurant", "hasMenu": {"@type": "Menu", "hasMenuSection": {
                "@type": "MenuSection", "name": "Mains", "hasMenuItem": [
                    {"@type": "MenuItem", "name": "Rice Bowl", "offers": {"price": "18", "priceCurrency": "AED"}},
                    {"@type": "MenuItem", "name": "Other", "offers": {"price": "6", "priceCurrency": "USD"}},
                    {"@type": "MenuItem", "name": "No Price", "offers": {"priceCurrency": "AED"}},
                ]}}}
            source.write_text('<script type="application/ld+json">' + json.dumps(data) + '</script>', encoding="utf-8")
            items, issues = read_jsonld_html(source)
            self.assertEqual([(item.title, item.category, str(item.price)) for item in items],
                             [("Rice Bowl", "Mains", "18")])
            self.assertEqual(len(issues), 2)

    def test_csv_rejects_missing_currency(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "menu.csv"
            source.write_text("title,category,price\nTea,Drinks,8\n", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "currency"):
                read_csv(source)


if __name__ == "__main__":
    unittest.main()
