import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from report_builder import build_summaries, clean_sales, normalize_column  # noqa: E402


class ReportBuilderTests(unittest.TestCase):
    def test_normalize_column(self):
        self.assertEqual(normalize_column(" Unit Price "), "unit_price")

    def test_revenue_and_missing_price(self):
        df = pd.DataFrame(
            {
                "Order Date": ["2026-11-01", "11/02/2026"],
                "Product": ["Mouse", "Cable"],
                "Category": ["Electronics", "Electronics"],
                "Quantity": ["2", "5"],
                "Unit Price": ["10.00", "N/A"],
                "Customer": ["Acme", ""],
                "Region": ["South", "West"],
            }
        )
        cleaned = clean_sales(df)
        self.assertEqual(float(cleaned.loc[0, "revenue"]), 20.0)
        self.assertTrue(pd.isna(cleaned.loc[1, "revenue"]))

        sheets = build_summaries(cleaned)
        summary = dict(zip(sheets["Summary"]["metric"], sheets["Summary"]["value"]))
        self.assertEqual(summary["total_revenue"], 20.0)
        self.assertEqual(summary["missing_prices"], 1)
        self.assertEqual(summary["missing_customers"], 1)


if __name__ == "__main__":
    unittest.main()
