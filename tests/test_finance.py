"""Regression tests for the annual cash flow model using synthetic inputs."""

from math import fsum
from pathlib import Path
import sys
import unittest

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "project-finance-case" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import finance  # noqa: E402


# A small mine sells 20,000 tonnes of product each year.
MINE = {
    "years": 5,
    "capex": 800_000,
    "annual_units": 20_000,
    "unit_price": 25,
    "fixed_opex": 50_000,
    "variable_cost": 2.5,
    "opex_growth": 0.05,
    "collection_days": 73,
    "debt_share": 0.50,
    "rate": 0.05,
    "tenor": 2,
    "tax_rate": 0.20,
    "depreciation_years": 5,
}

# A two-year solar contract delivers 1,000 MWh per year.
SOLAR = {
    "years": 2,
    "capex": 100_000,
    "annual_units": 1_000,
    "unit_price": 68,
    "fixed_opex": 3_000,
    "variable_cost": 5,
    "opex_growth": 0,
    "collection_days": 0,
    "debt_share": 0,
    "rate": 0,
    "tenor": 0,
    "tax_rate": 0,
    "depreciation_years": 2,
}


class FinanceTests(unittest.TestCase):
    def test_construction_and_first_year_waterfall(self):
        result = finance.evaluate(MINE)
        rows = result["rows"]
        self.assertEqual([r["year"] for r in rows], list(range(6)))
        self.assertEqual(rows[0]["project_cf"], -800_000)
        self.assertEqual(rows[0]["equity_cf"], -400_000)
        self.assertEqual(rows[0]["draw"], 400_000)
        self.assertEqual(rows[0]["interest"], 0)
        self.assertEqual(rows[0]["support"], 0)
        self.assertIsNone(rows[0]["dscr"])
        expected = {
            "revenue": 500_000, "opex": 100_000, "ebitda": 400_000,
            "depreciation": 160_000, "interest": 20_000, "principal": 200_000,
            "tax": 44_000, "unlevered_tax": 48_000, "delta_ar": 100_000,
            "cfads": 256_000, "debt_service": 220_000, "dscr": 256 / 220,
            "project_cf": 252_000, "equity_cf": 36_000,
        }
        for field, amount in expected.items():
            with self.subTest(field=field):
                self.assertAlmostEqual(rows[1][field], amount)
        self.assertTrue(result["checks"])
        self.assertTrue(all(result["checks"].values()), result["checks"])

    def test_interest_cost_growth_and_maturity(self):
        result = finance.evaluate(MINE)
        rows = result["rows"]
        self.assertAlmostEqual(rows[3]["opex"], 110_250)
        self.assertEqual([r["principal"] for r in rows], [0, 200_000, 200_000, 0, 0, 0])
        self.assertEqual([r["interest"] for r in rows], [0, 20_000, 10_000, 0, 0, 0])
        self.assertEqual(rows[2]["closing_debt"], 0)
        self.assertTrue(all(r["dscr"] is None for r in rows[3:]))
        self.assertAlmostEqual(result["metrics"]["min_dscr"], 256 / 220)
        self.assertAlmostEqual(result["metrics"]["avg_dscr"], (256 / 220 + 350 / 210) / 2)

    def test_receivables_only_charge_the_change_and_unwind_at_exit(self):
        rows = finance.evaluate(MINE)["rows"]
        self.assertEqual([r["delta_ar"] for r in rows], [0, 100_000, 0, 0, 0, -100_000])
        self.assertEqual(rows[-1]["closing_ar"], 0)
        self.assertAlmostEqual(rows[-1]["cfads"], rows[-1]["ebitda"] - rows[-1]["tax"] + 100_000)

    def test_sponsor_support_enters_cash_flow_and_moic_denominator(self):
        result = finance.evaluate(dict(MINE, collection_days=146))
        first = result["rows"][1]
        metrics = result["metrics"]
        self.assertEqual(first["equity_cf"], -64_000)
        self.assertEqual(first["support"], 64_000)
        self.assertEqual(first["distribution"], 0)
        self.assertEqual(metrics["first_year_gap"], 64_000)
        self.assertEqual(metrics["total_support"], 64_000)
        payouts = fsum(row["distribution"] for row in result["rows"])
        self.assertAlmostEqual(metrics["equity_moic"], payouts / 464_000)
        self.assertLess(metrics["min_dscr"], 1)

    def test_irr_reprices_each_cash_flow_stream_including_year_zero(self):
        result = finance.evaluate(MINE)
        for stream in ("project", "equity"):
            with self.subTest(stream=stream):
                rate = result["metrics"][stream + "_irr"]
                npv = fsum(row[stream + "_cf"] / (1 + rate) ** row["year"]
                           for row in result["rows"])
                self.assertAlmostEqual(npv, 0, places=6)

    def test_unlevered_solar_contract_has_no_coverage_ratio(self):
        result = finance.evaluate(SOLAR)
        metrics = result["metrics"]
        self.assertIsNone(metrics["min_dscr"])
        self.assertIsNone(metrics["avg_dscr"])
        self.assertTrue(all(r["dscr"] is None for r in result["rows"]))
        self.assertEqual(metrics["project_irr"], metrics["equity_irr"])
        self.assertAlmostEqual(metrics["equity_moic"], 1.2)
        self.assertAlmostEqual(metrics["project_payback"], 1 + 40 / 60)
        self.assertAlmostEqual(metrics["equity_payback"], 1 + 40 / 60)

    def test_negative_irr_and_no_payback_are_distinct(self):
        result = finance.evaluate(dict(SOLAR, years=1, collection_days=120))
        self.assertAlmostEqual(result["metrics"]["project_irr"], -0.4)
        self.assertIsNone(result["metrics"]["project_payback"])
        self.assertEqual(result["rows"][1]["closing_ar"], 0)

    def test_multiple_roots_are_flagged(self):
        # Cash flows of -100,000, +230,000 and -132,000 give 10% and 20% IRRs.
        case = dict(SOLAR, fixed_opex=200_000, variable_cost=0,
                    unit_price=430, opex_growth=1.81)
        result = finance.evaluate(case)
        self.assertEqual([r["project_cf"] for r in result["rows"]],
                         [-100_000, 230_000, -132_000])
        self.assertIsNone(result["metrics"]["project_irr"])
        self.assertIsNone(result["metrics"]["equity_irr"])
        self.assertTrue(result["warnings"])

    def test_loss_gives_no_tax_credit_or_irr(self):
        result = finance.evaluate(dict(MINE, annual_units=0))
        self.assertTrue(all(r["tax"] == r["unlevered_tax"] == 0 for r in result["rows"]))
        self.assertIsNone(result["metrics"]["project_irr"])
        self.assertIsNone(result["metrics"]["equity_irr"])
        self.assertEqual(result["metrics"]["equity_moic"], 0)

    def test_invalid_inputs_are_rejected(self):
        for key, bad_value in [
            ("years", True), ("tenor", 0), ("tenor", 6), ("years", 1.5),
            ("depreciation_years", 0), ("annual_units", -1), ("rate", float("inf")),
            ("tax_rate", float("nan")), ("debt_share", 1.01), ("collection_days", 366),
        ]:
            with self.subTest(key=key, value=bad_value), self.assertRaises(ValueError):
                finance.evaluate({**MINE, key: bad_value})


if __name__ == "__main__":
    unittest.main()
