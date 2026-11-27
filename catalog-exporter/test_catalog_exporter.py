import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(__file__))
import catalog_exporter as exporter

class CatalogExporterTests(unittest.TestCase):
    def test_price_locale_normalization(self):
        self.assertEqual(exporter.parse_price("1.234,56 EUR"), 1234.56)
        self.assertEqual(exporter.parse_price("1,234.56 USD"), 1234.56)

    def test_stable_product_id(self):
        self.assertEqual(exporter.stable_id("P", "https://example.test/item"), exporter.stable_id("P", "https://example.test/item"))
        self.assertNotEqual(exporter.stable_id("P", "https://example.test/item"), exporter.stable_id("P", "https://example.test/other"))

    def test_options_are_flagged_as_unverified(self):
        p = {
            "product_id": "P-TEST", "source_url": "https://example.test/rug", "name": "Test rug",
            "sku": "PARENT", "price": 100.0, "currency": "EUR", "stock_status": "in stock",
            "option_groups": [{"name": "Size", "values": [{"value": "a", "label": "80 x 150"}, {"value": "b", "label": "120 x 170"}]}],
            "jsonld": {}, "attributes": [], "images": [], "description": "Description",
            "short_description": "Short", "brand": "", "manufacturer": "", "category_path": ""
        }
        variants = exporter.make_variants(p)
        self.assertEqual(len(variants), 2)
        self.assertTrue(all(v["confidence"] == "review-inferred" for v in variants))
        self.assertTrue(all(v["sku"] == "" and v["price"] == "" for v in variants))

    def test_explicit_jsonld_variants(self):
        p = {
            "product_id": "P-TEST", "source_url": "https://example.test/rug", "name": "Test rug",
            "currency": "EUR", "jsonld": {"hasVariant": [
                {"name": "Small", "sku": "SM-1", "offers": {"price": "25", "priceCurrency": "EUR"}, "additionalProperty": [{"name": "Size", "value": "Small"}]},
                {"name": "Large", "sku": "LG-1", "offers": {"price": "50", "priceCurrency": "EUR"}, "additionalProperty": [{"name": "Size", "value": "Large"}]}
            ]}, "option_groups": []
        }
        variants = exporter.make_variants(p)
        self.assertEqual([v["sku"] for v in variants], ["SM-1", "LG-1"])
        self.assertTrue(all(v["confidence"] == "explicit" for v in variants))

    def test_workbook_contains_separate_sheets_and_no_inferred_wc_children(self):
        p = {
            "product_id": "P-TEST", "source_url": "https://example.test/rug", "name": "Test rug",
            "sku": "PARENT", "brand": "", "manufacturer": "", "description": "Description",
            "short_description": "Short", "category_path": "Rugs > Modern", "price": 100.0,
            "currency": "EUR", "stock_status": "In stock", "images": ["https://example.test/rug.jpg"],
            "attributes": [("Material", "Polyester")],
            "option_groups": [{"name": "Size", "values": [{"value": "a", "label": "Small"}, {"value": "b", "label": "Large"}]}],
            "jsonld": {}
        }
        with tempfile.TemporaryDirectory() as d:
            out = os.path.join(d, "test.xlsx")
            exporter.workbook_export([p], [], [], 1, 0, out, "https://example.test", "sample", 10)
            from openpyxl import load_workbook
            wb = load_workbook(out, read_only=True)
            self.assertEqual(wb.sheetnames, ["Products", "Variations", "Images", "Attributes", "Categories", "WooCommerce", "Quality Control", "Run Summary"])
            wc_rows = list(wb["WooCommerce"].values)
            # Header and variable parent only; inferred children must not be import-ready.
            self.assertEqual(len(wc_rows), 2)
            qc_rows = list(wb["Quality Control"].values)
            self.assertTrue(any("inferred" in str(row).lower() for row in qc_rows))
            wb.close()

if __name__ == "__main__":
    unittest.main()
