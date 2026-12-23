"""Export the annual case to an editable Excel file with cached formula values.

XlsxWriter is optional. The calculation-only path in finance.py has no dependency
on this module. Pass the result of evaluate(case) for the same input dictionary.
"""

# Each driver appears once in the workbook. The forecast references these cells.
_DRIVERS = [
    ("years", "Operating life", "years", "Re-export the case to change the number of columns."),
    ("capex", "Construction investment", "amount", "One cash outlay in year zero."),
    ("annual_units", "Annual sales volume", "units", "Use deliverable units after any production limits."),
    ("unit_price", "Selling price", "per unit", "Held constant during operations."),
    ("fixed_opex", "Fixed operating cost", "amount", "First year, before escalation."),
    ("variable_cost", "Variable operating cost", "per unit", "First year, before escalation."),
    ("opex_growth", "Annual cost escalation", "rate", "Both cost components escalate from year two."),
    ("collection_days", "Collection period", "days", "Uniform sales over a 365-day year. Full collection at exit."),
    ("debt_share", "Debt share of cost", "rate", "Drawn in year zero. Equity funds the balance."),
    ("rate", "Annual interest rate", "rate", "Charged on the opening loan balance."),
    ("tenor", "Loan term", "years", "Equal principal. A positive loan needs a positive term."),
    ("tax_rate", "Income tax rate", "rate", "Tax only positive earnings. No loss carryforward."),
    ("depreciation_years", "Depreciation period", "years", "Straight line. No terminal proceeds."),
]

# The current year is {c}, the prior year is {p}, and C is always year zero.
# The first expression applies only in the construction period.
_LINES = {
    6: ("capex", "Construction spend", "Inputs!$C$6", "0"),
    7: ("units", "Units sold", "0", "Inputs!$C$7"),
    8: ("revenue", "Revenue", "0", "{c}7*Inputs!$C$8"),
    9: ("opex", "Operating costs", "0",
        "IF({c}4=1,Inputs!$C$9+{c}7*Inputs!$C$10,{p}9*(1+Inputs!$C$11))"),
    10: ("ebitda", "EBITDA", "{c}8-{c}9", "{c}8-{c}9"),
    11: ("depreciation", "Depreciation", "0",
         "IF({c}4<=Inputs!$C$17,$C$6/Inputs!$C$17,0)"),
    12: ("ebit", "Operating profit (EBIT)", "{c}10-{c}11", "{c}10-{c}11"),
    14: ("opening_debt", "Opening debt", "0", "{p}17"),
    15: ("draw", "Loan draw", "{c}6*Inputs!$C$13", "0"),
    16: ("principal", "Principal repayment", "0",
         "IF({c}4>Inputs!$C$15,0,IF({c}4=Inputs!$C$15,{c}14,$C$15/Inputs!$C$15))"),
    17: ("closing_debt", "Closing debt", "{c}14+{c}15-{c}16", "{c}14+{c}15-{c}16"),
    18: ("interest", "Interest", "0", "{c}14*Inputs!$C$14"),
    19: ("debt_service", "Debt service", "0", "{c}16+{c}18"),
    21: ("tax", "Cash tax after interest", "0", "MAX(0,{c}12-{c}18)*Inputs!$C$16"),
    22: ("unlevered_tax", "Tax on EBIT", "0", "MAX(0,{c}12)*Inputs!$C$16"),
    23: ("opening_ar", "Opening receivables", "0", "{p}24"),
    24: ("closing_ar", "Closing receivables", "0",
         "IF({c}4<Inputs!$C$5,{c}8*Inputs!$C$12/365,0)"),
    25: ("delta_ar", "Increase in receivables", "0", "{c}24-{c}23"),
    27: ("cfads", "Cash available for debt", "0", "{c}10-{c}21-{c}25"),
    28: ("dscr", "Debt service coverage", '"n.a."', 'IF({c}19>0,{c}27/{c}19,"n.a.")'),
    29: ("project_cf", "Project cash flow", "-{c}6", "{c}10-{c}22-{c}25-{c}6"),
    30: ("equity_cf", "Equity cash flow", "{c}15-{c}6", "{c}27-{c}19-{c}6+{c}15"),
    31: ("support", "Additional equity", "0", "MAX(0,-{c}30)"),
    32: ("distribution", "Distributions", "0", "MAX(0,{c}30)"),
}

_AMOUNT = '#,##0.00;(#,##0.00);"-"'
_MULTIPLE = '0.00"x";(0.00"x");0.00"x"'
_RATE = '0.00%;(0.00%);0.00%'
_YEAR = '0.00" yr"'


def _irr_formula(span, reversal):
    """Withhold IRR when an outflow follows a positive cash flow."""
    return (
        f'IF(OR({reversal}>0,MIN({span})>=0,MAX({span})<=0),"n.a.",'
        f'IFERROR(IRR({span}),IFERROR(IRR({span},-0.5),"n.a.")))'
    )


def export_workbook(path, case, result):
    """Write a formula-driven workbook to a path or binary stream."""
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name

    rows, metrics = result["rows"], result["metrics"]
    years = int(case["years"])
    if len(rows) != years + 1 or not 1 <= years <= 16381:
        raise ValueError("Check forecast length and Excel column capacity")
    end = xl_col_to_name(years + 2)
    with xlsxwriter.Workbook(path) as book:
        summary, inputs, annual = [book.add_worksheet(n) for n in ("Summary", "Inputs", "Annual")]

        def style(**props):
            return book.add_format({"font_name": "Calibri", "font_size": 11,
                                    "valign": "vcenter", **props})

        title = style(bold=True, font_size=15, bg_color="#181818", font_color="#FFFFFF")
        band = style(bold=True, bg_color="#DFDFDF")
        label = style()
        total = style(bold=True, top=1)
        note = style(font_color="#505050", text_wrap=True)
        formats = {fmt: style(num_format=fmt) for fmt in (_AMOUNT, _RATE, _MULTIPLE, _YEAR, "0")}
        key_amount = style(bold=True, top=1, num_format=_AMOUNT)
        driver = {fmt: style(bold=True, bg_color="#EEEEEE", num_format=fmt)
                  for fmt in (_RATE, _AMOUNT, "0")}
        status = style(bold=True, align="center")
        year_header = style(bold=True, num_format='"Y"0', align="right", bg_color="#DFDFDF")

        for sheet, heading, guide in [
            (summary, "Investment returns and funding",
             "Review inputs first. Ratios without a valid denominator and ambiguous IRRs show n.a."),
            (inputs, "Case inputs",
             "Edit shaded values in column C. Regenerate the file when the operating life changes."),
            (annual, "Annual cash flows",
             "Costs and debt service are positive. Positive increases in receivables absorb cash."),
        ]:
            sheet.hide_gridlines(2)
            sheet.set_landscape()
            sheet.fit_to_pages(1, 1)
            sheet.set_column("A:A", 2)
            sheet.set_column("B:B", 33)
            sheet.set_column("C:C", 20)
            sheet.set_column("D:D", 70)
            sheet.set_default_row(21 if sheet == annual else 30)
            sheet.set_row(0, 35)
            sheet.set_row(1, 32)
            last = max(6, years + 2) if sheet == annual else 3
            sheet.merge_range(0, 1, 0, last, heading, title)
            sheet.merge_range(1, 1, 1, last, guide, note)
            sheet.freeze_panes(4, 2)
        inputs.write_row("B4", ["Driver", "Value", "Basis"], band)
        for i, (key, name, unit, hint) in enumerate(_DRIVERS, 5):
            fmt = _RATE if unit == "rate" else "0" if unit == "years" else _AMOUNT
            inputs.write(f"B{i}", name, label)
            inputs.write(f"D{i}", hint, note)
            if key == "years":
                inputs.write_formula(f"C{i}", f"=COLUMNS(Annual!D4:{end}4)", formats[fmt], years)
                continue
            inputs.write_number(f"C{i}", case[key], driver[fmt])
            rule = "integer" if unit == "years" else "decimal"
            minimum = {6: 0, 11: -1, 15: "=IF(C13>0,1,0)", 17: 1}.get(i, 0)
            maximum = {12: 365, 13: 1, 15: "=$C$5", 16: 1}.get(i)
            validation = {"validate": rule, "ignore_blank": False,
                          "criteria": ">" if i in (6, 11) else ">=", "value": minimum}
            if maximum is not None:
                validation.update(criteria="between", maximum=maximum)
            inputs.data_validation(f"C{i}", validation)

        annual.set_column(2, max(years + 2, 6), 18)
        annual.write("B4", "Project year", band)
        for idx, name in [(5, "Operating profit"), (13, "Financing"), (20, "Tax and working capital"),
                          (26, "Cash flow waterfall"), (33, "Payback and IRR checks")]:
            annual.merge_range(idx - 1, 1, idx - 1, max(years + 2, 6), name, band)
        totals = {10, 12, 17, 19, 27, 29, 30}
        for idx, (_, name, _, _) in _LINES.items():
            annual.write(f"B{idx}", name, total if idx in totals else label)
        annual.write_column("B34", ["Cumulative project cash", "Cumulative equity cash",
                                    "Project recovery year", "Equity recovery year",
                                    "Project sign reversal", "Equity sign reversal"], label)
        cumulative, positive = [0.0, 0.0], [False, False]
        for t, row in enumerate(rows):
            c, p = xl_col_to_name(t + 2), xl_col_to_name(t + 1)
            annual.write_formula(c + "4", f"={p}4+1" if t else "=0", year_header, t)
            for idx, (key, _, opening, operating) in _LINES.items():
                expr = (operating if t else opening).format(c=c, p=p)
                fmt = formats[_MULTIPLE if idx == 28 else _AMOUNT]
                if idx in totals:
                    fmt = key_amount
                value = row[key] if row[key] is not None else "n.a."
                annual.write_formula(f"{c}{idx}", "=" + expr, fmt, value)
            for k, key in enumerate(("project_cf", "equity_cf")):
                cf, acc = 29 + k, 34 + k
                previous = cumulative[k]
                cumulative[k] += row[key]
                annual.write_formula(f"{c}{acc}", f"=SUM($C{cf}:{c}{cf})",
                                     formats[_AMOUNT], cumulative[k])
                if not t:
                    continue
                recovered = rows[0][key] < 0 and previous < 0 <= cumulative[k]
                payback = t - 1 - previous / row[key] if recovered else ""
                expr = (f'=IF(AND($C{cf}<0,{p}{acc}<0,{c}{acc}>=0),'
                        f'{c}4-1-{p}{acc}/{c}{cf},"")')
                annual.write_formula(f"{c}{36+k}", expr, formats[_YEAR], payback)
                reversal = int(positive[k] and row[key] < 0)
                expr = f"=--AND(MAX($C{cf}:{p}{cf})>0,{c}{cf}<0)"
                annual.write_formula(f"{c}{38+k}", expr, formats["0"], reversal)
                positive[k] |= row[key] > 0

        def span(r):
            return f"Annual!C{r}:{end}{r}"

        def recovery(r):
            return f'IF(COUNT({span(r)}),MIN({span(r)}),"n.a.")'

        items = [
            ("project_irr", "Project IRR", _RATE, _irr_formula(span(29), f"SUM({span(38)})"),
             "Cash flow before financing, with tax on EBIT."),
            ("equity_irr", "Equity IRR", _RATE, _irr_formula(span(30), f"SUM({span(39)})"),
             "After debt service and all sponsor contributions."),
            ("equity_moic", "Equity MOIC", _MULTIPLE,
             f'IF(C14+C13>0,SUM({span(32)})/(C14+C13),"n.a.")',
             "Distributions divided by initial and additional equity."),
            ("project_payback", "Project payback", _YEAR, recovery(36),
             "First recovery of the original project investment."),
            ("equity_payback", "Equity payback", _YEAR, recovery(37),
             "First recovery of initial equity. Cash accrues evenly within each year."),
            ("min_dscr", "Minimum DSCR", _MULTIPLE,
             f'IF(COUNT({span(28)}),MIN({span(28)}),"n.a.")',
             "A value below 1.00x signals a funding gap during repayment."),
            ("avg_dscr", "Average DSCR", _MULTIPLE,
             f'IF(COUNT({span(28)}),AVERAGE({span(28)}),"n.a.")',
             "Arithmetic mean for periods with debt service."),
            ("first_year_gap", "Year 1 funding gap", _AMOUNT, "Annual!D31",
             "Equity needed to cover the first operating year."),
            ("total_support", "Additional equity", _AMOUNT, f"SUM({span(31)})",
             "Total sponsor contributions during operations."),
            ("initial_equity", "Initial equity", _AMOUNT, "-Annual!C30",
             "Equity invested in year zero."),
            ("initial_debt", "Initial debt", _AMOUNT, "Annual!C15",
             "Debt drawn in year zero."),
        ]
        summary.write_row("B4", ["Metric", "Result", "Interpretation"], band)
        for i, (key, name, fmt, expr, hint) in enumerate(items, 5):
            summary.write(f"B{i}", name, label)
            value = metrics[key] if metrics[key] is not None else "n.a."
            summary.write_formula(f"C{i}", "=" + expr, formats[fmt], value)
            summary.write(f"D{i}", hint, note)
        summary.write_row("B17", ["Check", "Status", "Expected result"], band)
        tests = [
            ("Sources and uses", "C14+C15-Inputs!C6", "Initial equity and debt cover construction."),
            ("Principal repaid", f"SUM({span(16)})-C15", "Principal repayments equal the loan draw."),
            ("Final debt", f"Annual!{end}17", "No loan remains after the final year."),
            ("Receivables", f"SUM({span(25)})", "All invoices are collected by exit."),
            ("Depreciation", f"SUM({span(11)})-Inputs!C6*MIN(1,Inputs!C5/Inputs!C17)",
             "Cumulative expense reflects the shorter of project and asset life."),
            ("Sponsor cash", f"SUM({span(30)})-SUM({span(32)})+C13+C14",
             "Net equity cash equals distributions less all contributions."),
        ]
        check_names = ("sources_and_uses", "principal_repaid", "debt_cleared",
                       "receivables_cleared", "depreciation", "sponsor_cash")
        checks = result["checks"]
        for i, (name, expr, hint) in enumerate(tests, 18):
            summary.write(f"B{i}", name, label)
            summary.write_formula(f"C{i}", f'=IF(ABS({expr})<=Inputs!C6*1E-9,"OK","Review")',
                                  status, "OK" if checks[check_names[i-18]] else "Review")
            summary.write(f"D{i}", hint, note)
        summary.write("B24", "Loan term", label)
        summary.write_formula("C24", '=IF(AND(Inputs!C15<=Inputs!C5,OR(C15=0,Inputs!C15>0)),'
                              '"OK","Review")', status, "OK")
        summary.write("D24", "Repayment fits within the operating period.", note)
        summary.write("B25", "Overall status", total)
        summary.write_formula("C25", '=IF(COUNTIF(C18:C24,"OK")=7,"Balanced","Review")',
                              status, "Balanced" if all(checks[k] for k in check_names) else "Review")
        summary.write("D25", "Review assumptions separately from these accounting checks.", note)
