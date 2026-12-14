import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
import requests
from openpyxl import load_workbook

from reconcile import export, load_inventory, reconcile


class BatchTests(unittest.TestCase):
    def setUp(self):
        self.orders = pd.read_csv("sample/orders.csv", dtype=str)
        self.stock = load_inventory("sample/inventory.json")
        self.tables = reconcile(self.orders, self.stock)

    def test_allocation(self):
        self.assertEqual(self.tables["Orders"].decision.tolist(), [
            "Ready", "Short stock", "Review duplicate", "Review duplicate",
            "Ready", "Skip", "Skip", "Unknown SKU", "Skip", "Short stock",
            "Ready", "Ready", "Ready"])
        self.assertEqual(self.tables["Inventory"].after_allocation.tolist(), [1, 7, 0, 1, 0])

        holds = self.tables["Exceptions"]
        self.assertEqual(holds.units_short.dropna().tolist(), [2, 1])
        self.assertEqual(holds.stock_before.iloc[0], 1)
        self.assertEqual(holds.next_step.iloc[3], "Verify SKU mapping")

    def test_price_ceiling_and_stock_gap(self):
        table = self.tables["Inventory"]
        self.assertEqual(table.floor_cents.tolist(), [2286, 1143, 1429, 1715, 2143])
        self.assertEqual(table.stock_gap.tolist(), [3, 0, 1, 0, 0])
        self.assertEqual(table.cost_cut_cents.tolist(), [130, 0, 55, 80, 0])
        self.assertEqual(table.stock_action.iloc[0], "Reduce listing")
        self.stock.loc[0, "price_cents"] = 2286
        self.assertEqual(reconcile(self.orders, self.stock)["Inventory"].price_action.iloc[0], "Keep")

    def test_bad_feed(self):
        for col, value in [("units","0"), ("units","1.5"), ("status","other"), ("sku"," ")]:
            with self.subTest(value=value), self.assertRaises(ValueError):
                reconcile(self.orders.assign(**{col:value}), self.stock)
        with self.assertRaises(ValueError):
            reconcile(self.orders, pd.concat([self.stock, self.stock]))

    @patch("reconcile.requests.get")
    def test_api_failure(self, get):
        get.return_value.raise_for_status.side_effect = requests.HTTPError()
        with self.assertRaises(requests.HTTPError):
            load_inventory("https://example.invalid/inventory")

    def test_workbook(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "test.xlsx"
            self.tables["Orders"].loc[0, "line_id"] = "=1+1"
            export(self.tables, path)
            book = load_workbook(path)
            self.assertEqual(book.sheetnames, ["Summary","Exceptions","Orders","Inventory"])
            self.assertEqual([book["Summary"][f"B{i}"].value for i in range(3,9)], [13,5,5,3,2,3])
            self.assertEqual(book["Orders"]["A2"].data_type, "s")
            self.assertEqual(book["Orders"]["A3"].value, "002")
            self.assertEqual([book["Summary"][f"B{i}"].value for i in range(11,14)], [2,2,1])
            self.assertEqual(book["Exceptions"]["G2"].value, 2)
            book.close()

    def test_clean_batch(self):
        self.assertTrue(reconcile(self.orders.iloc[:1], self.stock)["Exceptions"].empty)
