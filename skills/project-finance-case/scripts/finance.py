"""Annual project finance model using nominal currency amounts and decimal rates.

The model assumes a single construction outlay, level sales, equal principal,
straight-line depreciation, immediate taxes with no loss carryforward, and
full receivables collection at exit. It assigns no terminal asset value.
"""

from math import exp, expm1, fsum, isclose, isfinite

_FIELDS = {
    "years", "capex", "annual_units", "unit_price", "fixed_opex",
    "variable_cost", "opex_growth", "collection_days", "debt_share",
    "rate", "tenor", "tax_rate", "depreciation_years",
}


def _validate(case: dict) -> dict:
    if not isinstance(case, dict):
        raise ValueError("Expected a dictionary of model inputs")
    missing = _FIELDS - case.keys()
    extra = case.keys() - _FIELDS
    if missing:
        raise ValueError("Missing inputs: " + ", ".join(sorted(missing)))
    if extra:
        raise ValueError("Unexpected inputs: " + ", ".join(sorted(map(str, extra))))
    result = {}
    for key, value in case.items():
        if type(value) not in (float, int):
            raise ValueError(f"{key} must be a number")
        try:
            value = float(value)
        except OverflowError as err:
            raise ValueError(f"{key} exceeds the numeric range") from err
        if not isfinite(value):
            raise ValueError(f"{key} must be finite")
        if key in ("years", "tenor", "depreciation_years"):
            if not value.is_integer():
                raise ValueError(f"{key} must be an integer")
            value = int(value)
        if key != "opex_growth" and value < 0:
            raise ValueError(f"{key} must be nonnegative")
        result[key] = value

    for key in ("years", "depreciation_years", "capex"):
        if result[key] <= 0:
            raise ValueError(f"{key} must be positive")
    for key in ("debt_share", "tax_rate"):
        if result[key] > 1:
            raise ValueError(f"{key} must be a fraction between 0 and 1")
    if result["collection_days"] > 365:
        raise ValueError("collection_days must be at most 365")
    if result["opex_growth"] <= -1:
        raise ValueError("opex_growth must exceed -1")
    if result["tenor"] > result["years"] or (result["debt_share"] and not result["tenor"]):
        raise ValueError("tenor must fit the operating life and be positive for debt")
    return result


def _irr(flows: list[float], label: str, warnings: list[str]) -> float | None:
    """Solve a conventional investment IRR in log-rate space.

    Multiple cash flow sign changes can produce ambiguous roots. Leave those
    cases for a separate NPV analysis instead of choosing an arbitrary root.
    """
    nonzero = [x for x in flows if x]
    if not nonzero or nonzero[0] >= 0 or not any(x > 0 for x in nonzero):
        warnings.append(f"{label} IRR requires an outflow followed by an inflow.")
        return None
    if any(x > 0 and y < 0 for x, y in zip(nonzero, nonzero[1:])):
        warnings.append(f"{label} IRR withheld for multiple sign changes. Review NPV.")
        return None

    scale = max(map(abs, flows))
    normalized = [x / scale for x in flows]

    def balance(log_rate: float) -> float:
        # Accumulate to the end for negative rates and discount for positive
        # rates. This preserves the NPV sign without growing an exponential.
        factor = exp(-abs(log_rate))
        total = 0.0
        for cash in normalized if log_rate < 0 else reversed(normalized):
            total = total * factor + cash
        return total

    lower, upper = -37.0, 709.0
    if balance(lower) < 0 or balance(upper) > 0:
        warnings.append(f"{label} IRR is outside the supported numeric range.")
        return None
    for _ in range(100):
        mid = (lower + upper) / 2
        if balance(mid) > 0:
            lower = mid
        else:
            upper = mid
    return expm1((lower + upper) / 2)


def _payback(flows: list[float]) -> float | None:
    """First undiscounted recovery assuming uniform cash flow within a year."""
    if flows[0] >= 0:
        return None
    cumulative = flows[0]
    for year, cash in enumerate(flows[1:], 1):
        if cumulative + cash >= 0:
            return year - 1 - cumulative / cash
        cumulative += cash
    return None


def evaluate(case: dict) -> dict:
    """Return annual rows including year zero, metrics, checks and warnings.

    Costs, taxes, interest, principal and support are positive amounts.
    A positive delta_ar absorbs cash. Negative equity_cf means a sponsor call.
    Missing ratios and unrecovered investments use None for JSON null.
    """
    c = _validate(case)
    years, tenor, capex = c["years"], c["tenor"], c["capex"]
    loan = capex * c["debt_share"]
    equity = capex - loan
    installment = loan / tenor if tenor else 0.0
    life = c["depreciation_years"]
    units = c["annual_units"]
    sales = units * c["unit_price"]
    annual_cost = c["fixed_opex"] + units * c["variable_cost"]
    if not all(map(isfinite, (annual_cost, sales))):
        raise ValueError("Sales or operating costs exceed the numeric range")

    rows = []
    balance = receivables = 0.0
    for year in range(years + 1):
        investment = capex if year == 0 else 0.0
        draw = loan if year == 0 else 0.0
        opening = balance
        principal = 0.0
        if 0 < year <= tenor:
            principal = opening if year == tenor else installment
        balance = opening + draw - principal
        interest = opening * c["rate"]
        service = principal + interest

        revenue = sales if year else 0.0
        if year > 1:
            annual_cost *= 1 + c["opex_growth"]
        opex = annual_cost if year else 0.0
        ebitda = revenue - opex
        depreciation = capex / life if 0 < year <= life else 0.0
        ebit = ebitda - depreciation
        tax = max(0.0, ebit - interest) * c["tax_rate"]
        unlevered_tax = max(0.0, ebit) * c["tax_rate"]
        opening_ar = receivables
        receivables = revenue * (c["collection_days"] / 365) if year < years else 0.0
        delta_ar = receivables - opening_ar
        cfads = ebitda - tax - delta_ar
        project_cf = ebitda - unlevered_tax - delta_ar - investment
        equity_cf = cfads - service - investment + draw
        row = {
            "year": year, "units": units if year else 0.0,
            "capex": investment, "revenue": revenue, "opex": opex,
            "ebitda": ebitda, "depreciation": depreciation, "ebit": ebit,
            "opening_debt": opening, "draw": draw, "principal": principal,
            "interest": interest, "closing_debt": balance,
            "tax": tax, "unlevered_tax": unlevered_tax,
            "opening_ar": opening_ar, "closing_ar": receivables, "delta_ar": delta_ar,
            "cfads": cfads, "debt_service": service,
            "dscr": cfads / service if service else None,
            "project_cf": project_cf, "equity_cf": equity_cf,
            "support": max(0.0, -equity_cf) if year else 0.0,
            "distribution": max(0.0, equity_cf),
        }
        if any(v is not None and not isfinite(v) for v in row.values()):
            raise ValueError(f"Numeric overflow in year {year}")
        rows.append(row)

    project = [r["project_cf"] for r in rows]
    sponsor = [r["equity_cf"] for r in rows]
    coverage = [r["dscr"] for r in rows if r["dscr"] is not None]
    support = fsum(r["support"] for r in rows)
    paid_in = equity + support
    distributions = fsum(r["distribution"] for r in rows)
    warnings = []
    metrics = {
        "project_irr": _irr(project, "Project", warnings),
        "equity_irr": _irr(sponsor, "Equity", warnings),
        "equity_moic": distributions / paid_in if paid_in else None,
        "project_payback": _payback(project),
        "equity_payback": _payback(sponsor),
        "min_dscr": min(coverage, default=None),
        "avg_dscr": fsum(coverage) / len(coverage) if coverage else None,
        "first_year_gap": rows[1]["support"],
        "total_support": support,
        "initial_equity": equity,
        "initial_debt": loan,
    }
    if any(v is not None and not isfinite(v) for v in metrics.values()):
        raise ValueError("Summary exceeds the numeric range")

    def same(a: float, b: float) -> bool:
        return isclose(a, b, rel_tol=1e-9, abs_tol=capex * 1e-10)

    checks = {
        "sources_and_uses": same(-sponsor[0] + loan, capex),
        "principal_repaid": same(fsum(r["principal"] for r in rows), loan),
        "debt_cleared": same(rows[tenor]["closing_debt"], 0.0),
        "depreciation": same(fsum(r["depreciation"] for r in rows),
                             capex * (min(years, life) / life)),
        "receivables_cleared": same(fsum(r["delta_ar"] for r in rows), 0.0),
        "coverage_years": len(coverage) == (tenor if loan else 0),
        "equity_bridge": all(
            same(r["equity_cf"], r["project_cf"] + r["draw"] - r["debt_service"]
                 + r["unlevered_tax"] - r["tax"]) for r in rows
        ),
        "sponsor_cash": same(fsum(sponsor), distributions - paid_in),
    }
    return {"rows": rows, "metrics": metrics, "checks": checks, "warnings": warnings}
