"""Builds the sample files for the IAS 29 tool.

Run:  python3 tools/make_samples.py <repo folder>

Writes
  samples/ias29-sample.xlsx           sample workbook (made-up company, made-up index)
  samples/ias29-blank-template.xlsx   the same layout with no figures
  js/sample-data.js                   the same sample, so the page works offline

Every figure here is invented for illustration. The price index is NOT real
CPI data for any country.
"""
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

root = Path(sys.argv[1])

# ---------------- illustrative price index ----------------
# Jan 2023 = 100, then a fixed monthly rate per year.
RATES = {2023: 0.06, 2024: 0.05, 2025: 0.04, 2026: 0.03}
index = []
value = 100.0
for year in range(2023, 2027):
    for month in range(1, 13):
        if not (year == 2023 and month == 1):
            value *= 1 + RATES[year]
        index.append((f"{year}-{month:02d}", round(value, 2)))
idx = dict(index)
months_2026 = [f"2026-{m:02d}" for m in range(1, 13)]

# ---------------- balance sheet (SDG thousands) ----------------
# Line, Section, Kind, Origin, Opening (31 Dec 2025), Closing (31 Dec 2026)
balance_sheet = [
    ["Land", "Asset", "Non-monetary", "2023-03", 50000, 50000],
    ["Buildings - cost", "Asset", "Non-monetary", "2023-03", 120000, 120000],
    ["Buildings - accumulated depreciation", "Asset", "Non-monetary", "2023-03", -13200, -18000],
    ["Vehicles - cost", "Asset", "Non-monetary", "2024-06", 30000, 30000],
    ["Vehicles - accumulated depreciation", "Asset", "Non-monetary", "2024-06", -9000, -15000],
    ["Equipment - cost", "Asset", "Non-monetary", "2026-04", 0, 24000],
    ["Equipment - accumulated depreciation", "Asset", "Non-monetary", "2026-04", 0, -1800],
    ["Inventory (bought Nov 2025)", "Asset", "Non-monetary", "2025-11", 18000, 0],
    ["Inventory (bought Nov 2026)", "Asset", "Non-monetary", "2026-11", 0, 26000],
    ["Trade receivables", "Asset", "Monetary", "", 21000, 34000],
    ["Cash and bank", "Asset", "Monetary", "", 9000, 15500],
    ["Trade payables", "Liability", "Monetary", "", 16000, 22000],
    ["Bank loan", "Liability", "Monetary", "", 40000, 32000],
    ["Income tax payable", "Liability", "Monetary", "", 3000, 5000],
    ["Share capital", "Equity", "Equity", "2023-01", 100000, 100000],
    ["Retained earnings", "Equity", "Retained earnings", "", 66800, 105700],
]


# ---------------- income statement for 2026 (SDG thousands) ----------------
def spread(total, weights):
    """Splits a yearly total over the months in proportion to weights, exact to the unit."""
    s = sum(weights)
    parts = [round(total * w / s) for w in weights]
    parts[-1] += total - sum(parts)
    return parts


by_index = [idx[m] for m in months_2026]  # prices rise every month, so do sales and costs
even = [1] * 12
from_april = [0, 0, 0] + [1] * 9

income_statement = [
    # Line, Type, Basis, Origin, 12 months
    ["Revenue", "Income", "Monthly", "", spread(255000, by_index)],
    ["Cost of sales", "Expense", "Inventory", "", spread(150000, by_index)],
    ["Salaries", "Expense", "Monthly", "", spread(20000, by_index)],
    ["Rent and admin", "Expense", "Monthly", "", spread(9000, by_index)],
    ["Depreciation - buildings", "Expense", "Origin", "2023-03", spread(4800, even)],
    ["Depreciation - vehicles", "Expense", "Origin", "2024-06", spread(6000, even)],
    ["Depreciation - equipment", "Expense", "Origin", "2026-04", spread(1800, from_april)],
    ["Finance cost", "Expense", "Monthly", "", spread(4200, even)],
    ["Income tax", "Tax", "Monthly", "", spread(14300, by_index)],
    ["Dividend paid", "Dividend", "Monthly", "", [0, 0, 0, 0, 0, 6000, 0, 0, 0, 0, 0, 0]],
]

# sanity check: the historical figures tie
profit = sum(sum(r[4]) * (1 if r[1] == "Income" else -1) for r in income_statement if r[1] != "Dividend")
assert profit == 44900, profit
assert 66800 + profit - 6000 == 105700

# ---------------- write the workbooks ----------------
HEAD = Font(bold=True, color="FFFFFF")
FILL = PatternFill("solid", fgColor="1F4E79")
NOTE = Font(italic=True, color="5C6773")


def header(ws, row, values):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font = HEAD
        cell.fill = FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build(path, with_figures):
    wb = Workbook()
    ws = wb.active
    ws.title = "Read me"
    lines = [
        ("IAS 29 restatement tool - input workbook", Font(bold=True, size=14)),
        ("Fill in the three sheets, then load this file into the tool.", None),
        ("", None),
        ("Price index: one row per month, oldest first. Month as 2026-12 (or a real date).", None),
        ("Balance sheet: one row per line. Kind = Monetary, Non-monetary, Current value, Equity or Retained earnings.", None),
        ("   Origin = the month the item was bought or the capital was paid in. Needed for Non-monetary and Equity lines.", None),
        ("   Items bought at different times: one row per purchase date. Accumulated depreciation: enter as a minus figure, same origin as the asset.", None),
        ("   Retained earnings is worked out by the tool as the balancing figure.", None),
        ("Income statement: one column per month of the year. Type = Income, Expense, Tax or Dividend. Enter amounts as positive numbers.", None),
        ("   Basis = Monthly (restated month by month), Origin (restated from the origin date, used for depreciation)\n      or Inventory (cost of sales rebuilt from restated opening inventory + purchases - closing inventory).", None),
        ("", None),
    ]
    if with_figures:
        lines.append(("SAMPLE DATA: the company, the figures and the price index are made up for illustration. The index is not real CPI data.", Font(bold=True, color="B3261E")))
    for r, (text, font) in enumerate(lines, 1):
        c = ws.cell(row=r, column=1, value=text)
        if font:
            c.font = font
    ws.column_dimensions["A"].width = 120

    # price index
    ws = wb.create_sheet("Price index")
    header(ws, 1, ["Month", "Index"])
    if with_figures:
        for r, (m, v) in enumerate(index, 2):
            ws.cell(row=r, column=1, value=m)
            ws.cell(row=r, column=2, value=v).number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 12
    ws.freeze_panes = "A2"

    # balance sheet
    ws = wb.create_sheet("Balance sheet")
    header(ws, 1, ["Line", "Section", "Kind", "Origin", "Opening", "Closing"])
    rows = balance_sheet if with_figures else []
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=(v if v != "" else None))
            if c >= 5:
                cell.number_format = "#,##0;(#,##0)"
    for col, w in zip("ABCDEF", [40, 12, 18, 10, 14, 14]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    dv = DataValidation(type="list", formula1='"Asset,Liability,Equity"', allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"Monetary,Non-monetary,Current value,Equity,Retained earnings"', allow_blank=True)
    ws.add_data_validation(dv)
    ws.add_data_validation(dv2)
    dv.add("B2:B200")
    dv2.add("C2:C200")

    # income statement
    ws = wb.create_sheet("Income statement")
    header(ws, 1, ["Line", "Type", "Basis", "Origin"] + months_2026)
    rows = income_statement if with_figures else []
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row[:4], 1):
            ws.cell(row=r, column=c, value=(v if v != "" else None))
        for k, v in enumerate(row[4], 5):
            ws.cell(row=r, column=k, value=v).number_format = "#,##0"
    ws.column_dimensions["A"].width = 34
    for col in "BCD":
        ws.column_dimensions[col].width = 10
    for k in range(5, 17):
        ws.column_dimensions[ws.cell(row=1, column=k).column_letter].width = 10
    ws.freeze_panes = "E2"
    dv3 = DataValidation(type="list", formula1='"Income,Expense,Tax,Dividend"', allow_blank=True)
    dv4 = DataValidation(type="list", formula1='"Monthly,Origin,Inventory"', allow_blank=True)
    ws.add_data_validation(dv3)
    ws.add_data_validation(dv4)
    dv3.add("B2:B200")
    dv4.add("C2:C200")

    wb.save(path)


(root / "samples").mkdir(exist_ok=True)
build(root / "samples" / "ias29-sample.xlsx", True)
build(root / "samples" / "ias29-blank-template.xlsx", False)

# ---------------- the same sample for the page ----------------
sheets = [
    {"name": "Price index", "rows": [["Month", "Index"]] + [[m, v] for m, v in index]},
    {"name": "Balance sheet", "rows": [["Line", "Section", "Kind", "Origin", "Opening", "Closing"]] + balance_sheet},
    {"name": "Income statement", "rows": [["Line", "Type", "Basis", "Origin"] + months_2026] + [r[:4] + r[4] for r in income_statement]},
]
js = (
    "/* Sample data: a made-up company and a made-up price index, for illustration only.\n"
    "   Built by tools/make_samples.py. The index is NOT real CPI data. */\n"
    "window.IAS29_SAMPLE = " + json.dumps({"company": "Sample Trading Co. (illustrative)", "currency": "SDG thousands", "sheets": sheets}) + ";\n"
)
(root / "js" / "sample-data.js").write_text(js)
print("done")
