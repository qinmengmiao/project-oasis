"""Turn a sector-specific JSON file into a scenario table and annual models."""
import argparse
import csv
import json
import math
from pathlib import Path
import re
import sys

from finance import evaluate

FIELDS = {
    "mining": ("ore_tonnes", "grade", "recovery", "payability", "reserve_tonnes"),
    "power": ("capacity_mw", "net_capacity_factor", "curtailment"),
    "hydrogen": ("solar_mw", "solar_cf", "electrolyzer_mw", "hours_per_day", "kwh_per_kg"),
}
UNITS = {"mining": "payable tonnes", "power": "MWh", "hydrogen": "kg H2"}


def physical_output(sector, values, years):
    """Return saleable units and a short, auditable physical balance."""
    if sector not in FIELDS or not isinstance(values, dict):
        raise ValueError("Expected mining, power or hydrogen and an asset object.")
    if set(values) != set(FIELDS[sector]):
        raise ValueError(f"{sector} requires exactly {', '.join(FIELDS[sector])}")
    for key, value in values.items():
        if type(value) not in (int, float) or not math.isfinite(value) or value < 0:
            raise ValueError(f"Invalid {key}")
        if key in ("grade", "recovery", "payability", "net_capacity_factor",
                   "curtailment", "solar_cf") and value > 1:
            raise ValueError(f"{key} must be a fraction from 0 to 1")
    v = values
    if sector == "mining":
        mined = v["ore_tonnes"] * years
        if mined > v["reserve_tonnes"] + 1e-8:
            raise ValueError("Lifetime ore exceeds reserves. Revisit throughput or mine life.")
        metal = v["ore_tonnes"] * v["grade"]
        recovered = metal * v["recovery"]
        return recovered * v["payability"], {
            "contained_t": metal, "recovered_t": recovered,
            "remaining_ore_t": v["reserve_tonnes"] - mined,
        }
    if sector == "power":
        gross = v["capacity_mw"] * 8760 * v["net_capacity_factor"]
        lost = gross * v["curtailment"]
        return gross - lost, {"before_curtailment_mwh": gross, "curtailed_mwh": lost}
    h = v["hours_per_day"]
    if not 0 < h <= 24 or h + 1e-10 < v["solar_cf"] * 24:
        raise ValueError("Infeasible generation window for the assumed capacity factor.")
    if v["kwh_per_kg"] <= 0:
        raise ValueError("kwh_per_kg must be positive")
    generation = v["solar_mw"] * 8760 * v["solar_cf"]
    used = min(generation, v["electrolyzer_mw"] * h * 365)
    return 1000 * used / v["kwh_per_kg"], {
        "solar_mwh": generation, "used_mwh": used, "curtailed_mwh": generation - used,
    }


def run_scenarios(spec):
    """Apply independent overlays to the same base, never to preceding variants."""
    required = {"sector", "asset", "finance"}
    if not isinstance(spec, dict) or not required <= spec.keys() or set(spec) - required - {"scenarios"}:
        raise ValueError("Use sector, asset, finance, and optionally scenarios.")
    if not all(isinstance(spec.get(k, {}), dict) for k in ("asset", "finance", "scenarios")):
        raise ValueError("asset, finance and scenarios must be objects")
    # summary.csv is the cross-scenario report, never an annual detail file.
    seen, runs = {"summary"}, {}
    variants = [("base", {})] + list(spec.get("scenarios", {}).items())
    for name, changes in variants:
        if (not re.fullmatch("[a-z][a-z0-9_-]{0,39}", name) or name in seen
                or re.fullmatch("con|prn|aux|nul|com[0-9]|lpt[0-9]", name)):
            raise ValueError("Use a unique lowercase scenario identifier. 'base' and 'summary' are reserved.")
        seen.add(name)
        if not isinstance(changes, dict) or set(changes) - {"asset", "finance"}:
            raise ValueError(f"{name} must contain asset or finance overrides")
        if not all(isinstance(changes.get(k, {}), dict) for k in ("asset", "finance")):
            raise ValueError("Each override must be an object")
        v = {**spec["asset"], **changes.get("asset", {})}
        c = {**spec["finance"], **changes.get("finance", {})}
        if "annual_units" in c:
            raise ValueError("annual_units is calculated from the asset")
        if type(c.get("years")) is not int or not 1 <= c["years"] <= 150:
            raise ValueError("Use an integer operating life of 1 to 150 years for this annual template")
        units, balance = physical_output(spec["sector"], v, c["years"])
        c["annual_units"] = units
        result = evaluate(c)
        if not all(result["checks"].values()):
            raise ArithmeticError(f"Failed checks for {name}: {result['checks']}")
        runs[name] = dict(asset=v, case=c, balance=balance, **result)
    return runs


def write_csv(path, records):
    with path.open("w", encoding="utf-8-sig", newline="") as file:
        out = csv.DictWriter(file, fieldnames=records[0].keys())
        out.writeheader()
        out.writerows(records)


def save(spec, folder, excel=False):
    runs = run_scenarios(spec)
    if excel:
        import xlsxwriter  # check optional dependency before writing any outputs
        from workbook import export_workbook
    folder = Path(folder)
    if folder.exists() and any(folder.iterdir()):
        raise ValueError("Choose a new or empty output folder to preserve earlier runs.")
    folder.mkdir(parents=True, exist_ok=True)
    summary = []
    for name, result in runs.items():
        case = result["case"]
        row = dict(scenario=name, unit=UNITS[spec["sector"]], annual_units=case["annual_units"],
                   revenue_y1=result["rows"][1]["revenue"], **result["metrics"])
        summary.append(row)
        write_csv(folder / f"{name}.csv", result["rows"])
        if excel:
            export_workbook(str(folder / f"{name}.xlsx"), case, result)
        for warning in result["warnings"]:
            print(f"{name}: {warning}", file=sys.stderr)
    write_csv(folder / "summary.csv", summary)
    (folder / "audit.json").write_text(
        json.dumps(runs, ensure_ascii=False, indent=2, allow_nan=False) + "\n", encoding="utf-8")
    return runs


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--xlsx", action="store_true", help="also write Excel files (requires XlsxWriter)")
    args = parser.parse_args()
    try:
        data = json.loads(args.input.read_text(encoding="utf-8-sig"))
        results = save(data, args.out, args.xlsx)
    except (OSError, ValueError, ImportError, ArithmeticError, TypeError) as exc:
        parser.error(str(exc))
    for name, result in results.items():
        m = result["metrics"]
        print(name, "IRR", m["project_irr"], "Equity IRR", m["equity_irr"], "Min DSCR", m["min_dscr"])
    print(f"Saved {len(results)} scenario(s) in {args.out}")


if __name__ == "__main__":
    main()
