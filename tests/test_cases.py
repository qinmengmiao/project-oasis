"""Integration tests for ore, power, hydrogen and reproducible model exports."""

import csv
from copy import deepcopy
import importlib.util
import json
from pathlib import Path
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skills" / "project-finance-case" / "scripts"))
from run_case import run_scenarios, save  # noqa: E402


def load_case(name):
    folder = ROOT / ("cases/project-oasis" if name == "oasis" else "examples")
    return json.loads((folder / f"{name}.json").read_text(encoding="utf-8-sig"))


class IndustryTests(unittest.TestCase):
    def test_copper_material_balance_and_revenue(self):
        results = run_scenarios(load_case("copper"))
        base = results["base"]
        self.assertEqual(base["balance"]["remaining_ore_t"], 3_000_000)
        self.assertAlmostEqual(base["balance"]["contained_t"], 16_000)
        self.assertAlmostEqual(base["balance"]["recovered_t"], 14_400)
        self.assertAlmostEqual(base["case"]["annual_units"], 13_824)
        self.assertAlmostEqual(base["rows"][1]["revenue"], 110_592_000)
        self.assertAlmostEqual(results["lower_grade"]["case"]["annual_units"], 11_750.4)

    def test_solar_generation_and_payment_timing(self):
        results = run_scenarios(load_case("solar"))
        base = results["base"]["rows"][1]
        late = results["late_payment"]["rows"][1]
        self.assertAlmostEqual(base["units"], 149_550.72)
        self.assertAlmostEqual(results["grid_limit"]["rows"][1]["units"], 126_424.32)
        self.assertEqual(base["revenue"], late["revenue"])
        self.assertAlmostEqual(base["cfads"] - late["cfads"], base["revenue"] * 80 / 365)
        self.assertLess(late["dscr"], 1)
        self.assertGreater(base["dscr"], 1)

    def test_hydrogen_scenarios_against_case_benchmarks(self):
        expected = {
            "base": (350_400, 24.40, 51.53, 2.07),
            "daylight": (219_000, 13.66, 23.05, 1.22),
            "peak": (175_200, 9.57, 13.62, 0.94),
        }
        results = run_scenarios(load_case("oasis"))
        for name, (mwh, project, equity, cover) in expected.items():
            with self.subTest(scenario=name):
                r = results[name]
                self.assertAlmostEqual(r["balance"]["used_mwh"], mwh)
                self.assertAlmostEqual(r["balance"]["curtailed_mwh"], 350_400 - mwh)
                self.assertAlmostEqual(r["case"]["annual_units"], mwh * 1000 / 55)
                self.assertAlmostEqual(100 * r["metrics"]["project_irr"], project, places=2)
                self.assertAlmostEqual(100 * r["metrics"]["equity_irr"], equity, places=2)
                self.assertAlmostEqual(r["metrics"]["min_dscr"], cover, places=2)
        self.assertAlmostEqual(results["peak"]["metrics"]["first_year_gap"], 498_954.55, places=2)

    def test_overrides_are_independent_and_leave_input_intact(self):
        spec = load_case("copper")
        original = deepcopy(spec)
        runs = run_scenarios(spec)
        self.assertEqual(spec, original)
        self.assertEqual(runs["price_down"]["asset"], runs["base"]["asset"])
        self.assertEqual(runs["lower_grade"]["case"]["unit_price"], 8000)
        spec["scenarios"] = dict(reversed(list(spec["scenarios"].items())))
        self.assertEqual(run_scenarios(spec), runs)

    def test_invalid_physical_assumptions(self):
        for name, key, value in [
            ("copper", "reserve_tonnes", 23_999_999),
            ("copper", "recovery", 90),
            ("solar", "curtailment", -0.01),
            ("solar", "capacity_mw", float("inf")),
            ("solar", "capacity_mw", True),
            ("oasis", "hours_per_day", 9.59),
            ("oasis", "kwh_per_kg", 0),
        ]:
            with self.subTest(case=name, field=key, value=value):
                spec = load_case(name)
                spec["asset"][key] = value
                with self.assertRaises(ValueError):
                    run_scenarios(spec)

    def test_unknown_fields_and_manual_volume_are_rejected(self):
        for section, key in [("asset", "typo"), ("finance", "annual_units")]:
            spec = load_case("copper")
            spec["scenarios"]["test"] = {section: {key: 2}}
            with self.assertRaises(ValueError):
                run_scenarios(spec)

    def test_reserved_names_and_unsafe_paths_are_rejected(self):
        for name in ["base", "summary", "aux", "lpt1", "../export", "folder/file"]:
            with self.subTest(name=name):
                spec = load_case("solar")
                spec["scenarios"] = {name: {}}
                with self.assertRaises(ValueError):
                    run_scenarios(spec)


class ExportTests(unittest.TestCase):
    def test_csv_and_audit_round_trip_and_overwrite_guard(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp) / "run"
            runs = save(load_case("solar"), folder)
            self.assertEqual(json.loads((folder / "audit.json").read_text(encoding="utf-8")), runs)
            with (folder / "summary.csv").open(encoding="utf-8-sig", newline="") as f:
                summary = list(csv.DictReader(f))
            self.assertEqual([row["scenario"] for row in summary], list(runs))
            for row in summary:
                name = row["scenario"]
                with (folder / f"{name}.csv").open(encoding="utf-8-sig", newline="") as f:
                    annual = list(csv.DictReader(f))
                self.assertEqual(len(annual), 21)
                self.assertEqual(annual[1]["revenue"], row["revenue_y1"])
                self.assertEqual(float(annual[-1]["closing_ar"]), 0)
            before = (folder / "summary.csv").read_bytes()
            with self.assertRaises(ValueError):
                save(load_case("copper"), folder)
            self.assertEqual((folder / "summary.csv").read_bytes(), before)

    @unittest.skipUnless(importlib.util.find_spec("xlsxwriter"), "Optional dependency XlsxWriter")
    def test_excel_cached_values_and_live_formulas(self):
        with tempfile.TemporaryDirectory() as temp:
            runs = save(load_case("oasis"), temp, excel=True)
            for name, run in runs.items():
                with self.subTest(scenario=name), ZipFile(Path(temp) / f"{name}.xlsx") as book:
                    self.assertIsNone(book.testzip())
                    summary = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
                    annual = ET.fromstring(book.read("xl/worksheets/sheet3.xml"))
                    for sheet, address, expected in [
                        (summary, "C5", run["metrics"]["project_irr"]),
                        (summary, "C6", run["metrics"]["equity_irr"]),
                        (summary, "C10", run["metrics"]["min_dscr"]),
                        (annual, "D27", run["rows"][1]["cfads"]),
                        (annual, "D30", run["rows"][1]["equity_cf"]),
                    ]:
                        cell = sheet.find(f".//{{*}}c[@r='{address}']")
                        self.assertTrue(cell.findtext("{*}f"))
                        self.assertAlmostEqual(float(cell.findtext("{*}v")), expected, places=6)
                    self.assertEqual(summary.find(".//{*}c[@r='C25']").findtext("{*}v"), "Balanced")


if __name__ == "__main__":
    unittest.main()
