from __future__ import annotations

from copy import copy
from datetime import datetime, timezone
import math
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
OUTPUT = ROOT / "PEP_MNST_Hypothetical_Merger_Model.xlsx"
TICKERS = ["PEP", "MNST"]
NAMES = {"PEP": "PepsiCo, Inc.", "MNST": "Monster Beverage Corporation"}
YEARS = ["FY2026E", "FY2027E", "FY2028E"]
NAVY = "122B49"
SECTION = "16365C"
ACCENT = "1F6E8C"
LIGHT_BLUE = "DCE6F1"
PALE_BLUE = "EDF3F8"
LIGHT_GRAY = "F2F2F2"
MID_GRAY = "7F7F7F"
WHITE = "FFFFFF"
DARK = "1F1F1F"
BLUE = "0000FF"
GREEN = "008000"
RED = "C00000"
YELLOW = "FFF2CC"
PALE_GREEN = "E2F0D9"
PALE_RED = "FCE4D6"
THIN = Side(style="thin", color="D9E1F2")
FMT_MN = '#,##0.0,,;(#,##0.0,,);-'
FMT_MN0 = '#,##0,,;(#,##0,,);-'
FMT_PRICE = '$0.00'
FMT_EPS = '$0.00'
FMT_PCT = '0.0%;(0.0%);-'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'

URLS = {
    "PEP Yahoo Financials": "https://finance.yahoo.com/quote/PEP/financials/",
    "PEP Yahoo Balance Sheet": "https://finance.yahoo.com/quote/PEP/balance-sheet/",
    "PEP Yahoo Market Data": "https://finance.yahoo.com/quote/PEP/",
    "MNST Yahoo Financials": "https://finance.yahoo.com/quote/MNST/financials/",
    "MNST Yahoo Balance Sheet": "https://finance.yahoo.com/quote/MNST/balance-sheet/",
    "MNST Yahoo Market Data": "https://finance.yahoo.com/quote/MNST/",
    "PEP 2026 Guidance": "https://www.pepsico.com/docs/pepsico-5v9wci20/media/Files/investors/q3-2026-earnings-release.pdf",
    "MNST FY2025 Results": "https://investors.monsterbevcorp.com/news-releases/news-release-details/monster-beverage-reports-2025-fourth-quarter-and-full-year",
    "MNST Q3 2026 Results": "https://investors.monsterbevcorp.com/news-releases/news-release-details/monster-beverage-reports-2026-third-quarter-financial-results",
    "WSP Merger Model Guide": "https://www.wallstreetprep.com/knowledge/merger-model/",
    "Macabacus PPA Guide": "https://macabacus.com/merger-model/purchase-price-allocation",
    "Macabacus Merger Template": "https://macabacus.com/excel/templates/merger-model",
}


def load_company(ticker: str) -> dict:
    income = pd.read_csv(DATA / f"{ticker}_yahoo_income.csv")
    income.columns = income.columns.str.replace(" ", "", regex=False)
    balance = pd.read_csv(DATA / f"{ticker}_yahoo_balance.csv")
    balance.columns = balance.columns.str.replace(" ", "", regex=False)
    stock = pd.read_csv(DATA / f"{ticker}_yahoo_stock_info.csv").iloc[0]
    current, prior = income.iloc[0], income.iloc[1]
    bs = balance.iloc[0]
    assert str(current["date"]).startswith("2025") and str(prior["date"]).startswith("2024")
    debt = bs.get("TotalDebt")
    if pd.isna(debt):
        assert all(pd.isna(bs.get(field)) for field in ["LongTermDebt", "LongTermDebtAndCapitalLeaseObligation", "CurrentDebt"])
        debt = 0.0
    shares = stock.get("impliedSharesOutstanding")
    if pd.isna(shares):
        shares = stock["sharesOutstanding"]
    result = {
        "name": NAMES[ticker],
        "revenue": float(current["TotalRevenue"]),
        "prior_revenue": float(prior["TotalRevenue"]),
        "ebitda": float(current["EBITDA"]),
        "ebit": float(current["EBIT"]),
        "pretax": float(current["PretaxIncome"]),
        "tax": float(current["TaxProvision"]),
        "net_income": float(current["NetIncome"]),
        "diluted_avg_shares": float(current["DilutedAverageShares"]),
        "debt": float(debt),
        "cash": float(bs["CashCashEquivalentsAndShortTermInvestments"]),
        "book_equity": float(bs["StockholdersEquity"]),
        "goodwill": float(bs["Goodwill"]),
        "intangibles": float(bs["OtherIntangibleAssets"]),
        "price": float(stock["regularMarketPrice"]),
        "shares": float(shares),
        "market_cap": float(stock["marketCap"]),
        "market_time": datetime.fromtimestamp(int(stock["regularMarketTime"]), timezone.utc).isoformat(),
        "income_date": str(current["date"]),
        "balance_date": str(bs["date"]),
    }
    assert all(math.isfinite(value) for value in result.values() if isinstance(value, float))
    assert abs(result["price"] * result["shares"] - result["market_cap"]) < 1_000_000
    return result


def base_sheet(ws, zoom=90):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.oddFooter.center.text = "Hypothetical PEP / MNST Merger Model | Educational work sample"
    ws.oddFooter.right.text = "Page &P of &N"


def title(ws, cell_range, text, subtitle=None):
    ws.merge_cells(cell_range)
    start = cell_range.split(":")[0]
    cell = ws[start]
    cell.value = text
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(name="Arial", size=17, bold=True, color=WHITE)
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[cell.row].height = 31
    if subtitle:
        row = cell.row + 1
        left = ''.join(filter(str.isalpha, start))
        right = ''.join(filter(str.isalpha, cell_range.split(":")[1]))
        ws.merge_cells(f"{left}{row}:{right}{row}")
        ws[f"{left}{row}"] = subtitle
        ws[f"{left}{row}"].font = Font(name="Arial", size=9, italic=True, color="595959")


def section(ws, row, start_col, end_col, text):
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    cell = ws.cell(row, start_col, text)
    cell.fill = PatternFill("solid", fgColor=SECTION)
    cell.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 20


def header(cell):
    cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    cell.font = Font(name="Arial", size=9, bold=True, color=NAVY)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(bottom=Side(style="thin", color=NAVY))


def body(cell, align="right", wrap=False, bold=False, italic=False):
    cell.font = Font(name="Arial", size=9, color=DARK, bold=bold, italic=italic)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    cell.border = Border(bottom=Side(style="hair", color="E7E6E6"))


def input_cell(cell, value, fmt=None, align="right", wrap=False):
    cell.value = value
    body(cell, align, wrap)
    cell.font = Font(name="Arial", size=9, color=BLUE)
    if fmt:
        cell.number_format = fmt


def formula(cell, expression, fmt=None, cross=False, align="right", bold=False, italic=False):
    cell.value = expression
    body(cell, align, bold=bold, italic=italic)
    cell.font = Font(name="Arial", size=9, color=GREEN if cross else DARK, bold=bold, italic=italic)
    if fmt:
        cell.number_format = fmt


def label(ws, row, text, col=3, bold=False, italic=False, indent=0):
    cell = ws.cell(row, col, text)
    body(cell, "left", bold=bold, italic=italic)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def subtotal(ws, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.font = copy(cell.font)
        cell.font = Font(name="Arial", size=9, bold=True, color=cell.font.color)
        cell.border = Border(top=Side(style="thin", color=DARK))


def widths(ws, mapping):
    for col, width in mapping.items():
        ws.column_dimensions[col].width = width


def q(sheet):
    return f"'{sheet}'"


def main():
    companies = {ticker: load_company(ticker) for ticker in TICKERS}
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    assumptions = wb.create_sheet("Assumptions")
    raw = wb.create_sheet("Raw Data")
    operating = wb.create_sheet("Operating")
    transaction = wb.create_sheet("Transaction")
    ppa = wb.create_sheet("PPA")
    debt = wb.create_sheet("Debt Schedule")
    proforma = wb.create_sheet("Pro Forma")
    accretion = wb.create_sheet("Accretion")
    sensitivity = wb.create_sheet("Sensitivity")
    sources = wb.create_sheet("Sources")
    checks = wb.create_sheet("Checks")
    wb.properties.title = "Hypothetical PepsiCo / Monster Beverage Merger Model"
    wb.properties.subject = "Professional-style merger consequences analysis"
    wb.properties.creator = "Public-data educational work sample"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    R = {"raw": {}, "scenario": {}, "deal": {}, "operating": {}, "transaction": {}, "ppa": {}, "debt": {}, "pf": {}, "accretion": {}}

    # RAW DATA — sourced historical inputs only, stored in full USD.
    base_sheet(raw, 85)
    title(raw, "B2:G2", "Raw Data — FY2025A and Market Snapshot", "Blue font = hardcoded public-source inputs | Full USD and actual share counts | No forecast data on this sheet")
    for col, value in enumerate(["Metric", "Unit", "PEP", "MNST", "Source Key"], 2):
        raw.cell(5, col, value)
        header(raw.cell(5, col))
    raw_rows = [
        ("revenue", "Revenue FY2025A", "USD", "income"),
        ("prior_revenue", "Revenue FY2024A", "USD", "income"),
        ("ebitda", "EBITDA FY2025A", "USD", "income"),
        ("ebit", "EBIT FY2025A", "USD", "income"),
        ("pretax", "Pre-tax Income FY2025A", "USD", "income"),
        ("tax", "Tax Provision FY2025A", "USD", "income"),
        ("net_income", "Net Income FY2025A", "USD", "income"),
        ("diluted_avg_shares", "Diluted Average Shares FY2025A", "Shares", "income"),
        ("debt", "Total Debt FY2025A", "USD", "balance"),
        ("cash", "Cash & Short-Term Investments FY2025A", "USD", "balance"),
        ("book_equity", "Stockholders' Equity FY2025A", "USD", "balance"),
        ("goodwill", "Existing Goodwill FY2025A", "USD", "balance"),
        ("intangibles", "Existing Other Intangibles FY2025A", "USD", "balance"),
        ("price", "Share Price — 2026-11-25", "USD / share", "market"),
        ("shares", "Implied Shares Outstanding — 2026-11-25", "Shares", "market"),
        ("market_cap", "Provider Market Capitalization", "USD", "market"),
    ]
    for row, (key, metric, unit, category) in enumerate(raw_rows, 6):
        R["raw"][key] = row
        label(raw, row, metric, 2)
        raw.cell(row, 3, unit)
        body(raw.cell(row, 3), "left")
        for col, ticker in [(4, "PEP"), (5, "MNST")]:
            fmt = FMT_PRICE if key == "price" else FMT_MN
            input_cell(raw.cell(row, col), companies[ticker][key], fmt)
        input_cell(raw.cell(row, 6), f"{ticker if False else 'Yahoo'} — {category}", align="left")
    raw["B23"] = "Reporting periods"
    header(raw["B23"])
    raw["C23"] = "PEP"
    header(raw["C23"])
    raw["D23"] = "MNST"
    header(raw["D23"])
    for row, key, text in [(24, "income_date", "Income statement period"), (25, "balance_date", "Balance sheet period"), (26, "market_time", "Market timestamp UTC")]:
        label(raw, row, text, 2)
        for col, ticker in [(3, "PEP"), (4, "MNST")]:
            input_cell(raw.cell(row, col), companies[ticker][key], align="left")
    raw.merge_cells("B28:F30")
    raw["B28"] = "MNST TotalDebt, LongTermDebt, and CurrentDebt are absent in the parsed FY2025 balance sheet and are set to zero. The separate lease field is not treated as borrowings. Market capitalization reconciles to price × implied shares within $1mn for both companies."
    raw["B28"].alignment = Alignment(wrap_text=True, vertical="top")
    raw["B28"].font = Font(name="Arial", size=9, italic=True, color="595959")
    raw.freeze_panes = "D6"
    widths(raw, {"B": 42, "C": 18, "D": 22, "E": 22, "F": 24, "G": 3})
    raw.print_area = "B2:F30"

    def rr(ticker, key):
        return f"{q('Raw Data')}!${'D' if ticker == 'PEP' else 'E'}${R['raw'][key]}"

    # ASSUMPTIONS — scenario manager, active drivers, and transaction inputs.
    base_sheet(assumptions, 80)
    title(assumptions, "B2:Q2", "Assumptions & Scenario Manager — Select Downside / Base / Upside")
    label(assumptions, 3, "Active Scenario", 2, bold=True)
    input_cell(assumptions["C3"], "Base", align="left")
    assumptions["C3"].fill = PatternFill("solid", fgColor=YELLOW)
    scenario_validation = DataValidation(type="list", formula1='"Downside,Base,Upside"', allow_blank=False)
    assumptions.add_data_validation(scenario_validation)
    scenario_validation.add(assumptions["C3"])
    assumptions["E4"] = "Downside"
    assumptions["F4"] = "Downside"
    assumptions["G4"] = "Downside"
    assumptions["H4"] = "Base"
    assumptions["I4"] = "Base"
    assumptions["J4"] = "Base"
    assumptions["K4"] = "Upside"
    assumptions["L4"] = "Upside"
    assumptions["M4"] = "Upside"
    for col in range(5, 14):
        header(assumptions.cell(4, col))
    for col, year in zip(range(5, 14), YEARS * 3):
        assumptions.cell(5, col, year)
        header(assumptions.cell(5, col))
    label(assumptions, 4, "Scenario", 2, bold=True)
    label(assumptions, 5, "Driver / Unit", 2, bold=True)
    assumptions["C5"] = "Unit"
    header(assumptions["C5"])
    for col, year in zip(range(14, 17), YEARS):
        assumptions.cell(4, col, "Active")
        header(assumptions.cell(4, col))
        assumptions.cell(5, col, year)
        header(assumptions.cell(5, col))
    assumptions["Q5"] = "Source / Rationale"
    header(assumptions["Q5"])
    scenario_rows = [
        ("pep_growth", "PEP Reported Revenue Growth", "%", [0.04, 0.03, 0.025], [0.06, 0.045, 0.04], [0.07, 0.055, 0.05], "PEP Q3 2026 guidance: approximately +6% FY2026 reported revenue; later years are illustrative normalization."),
        ("pep_margin", "PEP EBITDA Margin", "%", [0.1625, 0.1625, 0.1625], [0.17, 0.173, 0.176], [0.175, 0.18, 0.185], "FY2025A margin anchors the forecast; base case assumes gradual productivity improvement. Illustrative, not company EBITDA guidance."),
        ("mnst_growth", "MNST Revenue Growth", "%", [0.12, 0.08, 0.06], [0.18, 0.12, 0.10], [0.22, 0.15, 0.12], "MNST 9M 2026 net sales grew approximately 20.9%; base FY2026 assumes a slower Q4, followed by normalization."),
        ("mnst_margin", "MNST EBITDA Margin", "%", [0.295, 0.295, 0.295], [0.31, 0.315, 0.32], [0.32, 0.33, 0.34], "FY2025A EBITDA margin and 2026 operating trends inform the base case; forecast margins are illustrative."),
        ("synergy_runrate", "Run-rate Pre-tax Cost Synergies", "USD", [500_000_000] * 3, [1_000_000_000] * 3, [1_500_000_000] * 3, "Hypothetical transaction assumption; not company guidance or an announced synergy target."),
        ("synergy_phase", "Synergy Realization", "%", [0.20, 0.50, 0.80], [0.30, 0.70, 1.00], [0.40, 0.80, 1.00], "Illustrative integration ramp; applied to run-rate cost synergies."),
        ("integration_cost", "Pre-tax Integration Costs", "USD", [600_000_000, 400_000_000, 150_000_000], [400_000_000, 250_000_000, 100_000_000], [300_000_000, 150_000_000, 0], "Hypothetical one-time costs; included in GAAP EPS and excluded from adjusted EPS."),
        ("pf_tax", "Pro Forma Effective Tax Rate", "%", [0.23] * 3, [0.22] * 3, [0.21] * 3, "Normalized assumption informed by PEP's public core effective-tax-rate guidance; not a tax opinion."),
        ("new_debt_rate", "Acquisition Debt Cash Interest Rate", "%", [0.065] * 3, [0.055] * 3, [0.0475] * 3, "Illustrative financing assumption; no committed debt terms are represented."),
    ]
    for row, (key, text, unit, down, base, up, rationale) in enumerate(scenario_rows, 6):
        R["scenario"][key] = row
        label(assumptions, row, text, 2)
        assumptions.cell(row, 3, unit)
        body(assumptions.cell(row, 3), "left")
        for col, value in zip(range(5, 14), down + base + up):
            fmt = FMT_PCT if unit == "%" else FMT_MN0
            input_cell(assumptions.cell(row, col), value, fmt)
        for offset, col in enumerate(range(14, 17)):
            choices = [(5 + offset, 8 + offset, 11 + offset)[i] for i in range(3)]
            expression = f"=CHOOSE((MATCH($C$3,$E$4:$M$4,0)+2)/3,{','.join(f'{chr(64+c)}{row}' for c in choices)})"
            formula(assumptions.cell(row, col), expression, FMT_PCT if unit == "%" else FMT_MN0)
        input_cell(assumptions.cell(row, 17), rationale, align="left", wrap=True)
        assumptions.row_dimensions[row].height = 34
    section(assumptions, 18, 2, 17, "Transaction, Financing, and Purchase Accounting Assumptions")
    deal_rows = [
        ("premium", "Offer Premium to Unaffected Share Price", 0.30, FMT_PCT, "Illustrative premium; no pending transaction is implied."),
        ("stock_pct", "Stock Consideration / Common Equity Purchase", 0.70, FMT_PCT, "Fixed-value stock consideration; new shares issued at PEP's snapshot share price."),
        ("debt_pct_cash_need", "New Debt / Cash Funding Requirement After Stock", 0.75, FMT_PCT, "Debt share of the funding requirement after stock consideration; buyer cash is the residual."),
        ("advisory_fee_pct", "Advisory & Transaction Fees / Common Equity Purchase", 0.005, FMT_PCT, "Illustrative fee assumption; expensed in GAAP Year 1 and excluded from adjusted EPS and PPA consideration."),
        ("financing_fee_pct", "Financing Fees / New Acquisition Debt", 0.02, FMT_PCT, "Capitalized financing fee assumption; amortized through acquisition-related interest expense."),
        ("financing_fee_life", "Financing Fee Amortization Period", 5, FMT_INT, "Years; illustrative straight-line amortization."),
        ("mandatory_amort", "Annual Mandatory Repayment / Original Acquisition Debt", 0.10, FMT_PCT, "No optional cash sweep; mandatory repayment is capped at the outstanding balance."),
        ("cash_yield", "Pre-tax Yield on Buyer Cash Used", 0.02, FMT_PCT, "Used only to calculate foregone interest on buyer cash funding."),
        ("ppe_writeup_pct", "PP&E Write-up / Purchase Premium", 0.10, FMT_PCT, "Simplified PPA allocation informed by published merger-model methodology."),
        ("ppe_life", "PP&E Write-up Useful Life", 10, FMT_INT, "Years; illustrative straight-line incremental depreciation."),
        ("intangible_writeup_pct", "Intangible Write-up / Purchase Premium", 0.25, FMT_PCT, "Simplified PPA allocation; residual premium becomes goodwill after write-ups and DTL."),
        ("intangible_life", "Intangible Write-up Useful Life", 15, FMT_INT, "Years; illustrative straight-line amortization."),
        ("dtl_rate", "Deferred Tax Liability Rate on Write-ups", 0.22, FMT_PCT, "Simplified stock-acquisition PPA; book write-ups create a DTL."),
        ("pep_tax", "PEP Standalone Forecast Tax Rate", 0.22, FMT_PCT, "Normalized standalone assumption informed by public guidance."),
        ("mnst_tax", "MNST Standalone Forecast Tax Rate", 0.2325, FMT_PCT, "Normalized assumption close to FY2025A effective tax rate."),
        ("target_debt_refi", "Target Debt Refinanced at Close", 1.00, FMT_PCT, "MNST parsed borrowings are zero; shown for a complete transaction structure."),
    ]
    for row, (key, text, value, fmt, rationale) in enumerate(deal_rows, 19):
        R["deal"][key] = row
        label(assumptions, row, text, 2)
        input_cell(assumptions.cell(row, 3), value, fmt)
        assumptions.merge_cells(start_row=row, start_column=5, end_row=row, end_column=17)
        input_cell(assumptions.cell(row, 5), rationale, align="left", wrap=True)
        assumptions.row_dimensions[row].height = 27
    R["deal"]["cash_pct_cash_need"] = 35
    label(assumptions, 35, "Buyer Cash / Cash Funding Requirement After Stock", 2)
    formula(assumptions["C35"], f"=1-C{R['deal']['debt_pct_cash_need']}", FMT_PCT)
    assumptions.merge_cells("E35:Q35")
    input_cell(assumptions["E35"], "Residual cash funding share; must be non-negative and buyer cash used must not exceed available cash.", align="left", wrap=True)
    R["deal"]["available_cash"] = 36
    label(assumptions, 36, "Buyer Cash & ST Investments Available", 2)
    formula(assumptions["C36"], f"={rr('PEP', 'cash')}", FMT_MN, cross=True)
    assumptions.merge_cells("E36:Q36")
    input_cell(assumptions["E36"], "FY2025A cash balance used as the conservative funding ceiling; no future cash generation is assumed available at close.", align="left", wrap=True)
    assumptions.freeze_panes = "E6"
    widths(assumptions, {"B": 43, "C": 16, "D": 3, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13, "J": 13, "K": 13, "L": 13, "M": 13, "N": 14, "O": 14, "P": 14, "Q": 70})
    assumptions.print_area = "B2:Q36"

    def ar(key, year_index):
        return f"{q('Assumptions')}!${chr(78 + year_index)}${R['scenario'][key]}"

    def dr(key):
        return f"{q('Assumptions')}!$C${R['deal'][key]}"

    # OPERATING — standalone buyer and target forecasts.
    base_sheet(operating, 90)
    title(operating, "B2:G2", "Standalone Operating Models", "FY2025A + three forecast years | USD values displayed in $mn except per-share data")
    for col, value in enumerate(["Metric", "FY2025A"] + YEARS, 3):
        operating.cell(5, col, value)
        header(operating.cell(5, col))
    for ticker, start, growth_key, margin_key, tax_key in [("PEP", 6, "pep_growth", "pep_margin", "pep_tax"), ("MNST", 25, "mnst_growth", "mnst_margin", "mnst_tax")]:
        section(operating, start, 2, 7, f"{NAMES[ticker]} ({ticker}) — Standalone")
        rows = {}
        row_labels = [
            ("revenue", "Revenue"), ("growth", "Revenue Growth"), ("ebitda", "EBITDA"),
            ("margin", "EBITDA Margin"), ("da", "Depreciation & Amortization"), ("da_pct", "D&A / Revenue"),
            ("ebit", "EBIT"), ("net_interest", "Net Interest Expense / (Income)"), ("ebt", "Pre-tax Income"),
            ("tax_rate", "Effective Tax Rate"), ("taxes", "Income Taxes"), ("net_income", "Net Income"),
            ("shares", "Diluted Shares"), ("eps", "Diluted EPS"), ("net_debt", "Net Debt / (Net Cash)"),
        ]
        for offset, (key, text) in enumerate(row_labels, start + 1):
            rows[key] = offset
            label(operating, offset, text, 3, italic=key in ["growth", "margin", "da_pct", "tax_rate"])
        R["operating"][ticker] = rows
        for year_index, col in enumerate(range(4, 8)):
            letter = chr(64 + col)
            if col == 4:
                formula(operating.cell(rows["revenue"], col), f"={rr(ticker, 'revenue')}", FMT_MN, cross=True)
                formula(operating.cell(rows["growth"], col), f"={letter}{rows['revenue']}/{rr(ticker, 'prior_revenue')}-1", FMT_PCT)
                formula(operating.cell(rows["ebitda"], col), f"={rr(ticker, 'ebitda')}", FMT_MN, cross=True)
                formula(operating.cell(rows["da"], col), f"={rr(ticker, 'ebitda')}-{rr(ticker, 'ebit')}", FMT_MN)
                formula(operating.cell(rows["net_interest"], col), f"={rr(ticker, 'ebit')}-{rr(ticker, 'pretax')}", FMT_MN)
                formula(operating.cell(rows["ebt"], col), f"={rr(ticker, 'pretax')}", FMT_MN, cross=True)
                formula(operating.cell(rows["tax_rate"], col), f"={rr(ticker, 'tax')}/{rr(ticker, 'pretax')}", FMT_PCT)
                formula(operating.cell(rows["shares"], col), f"={rr(ticker, 'diluted_avg_shares')}", FMT_MN, cross=True)
            else:
                active_index = col - 5
                formula(operating.cell(rows["growth"], col), f"={ar(growth_key, active_index)}", FMT_PCT, cross=True)
                formula(operating.cell(rows["revenue"], col), f"={chr(64+col-1)}{rows['revenue']}*(1+{letter}{rows['growth']})", FMT_MN)
                formula(operating.cell(rows["margin"], col), f"={ar(margin_key, active_index)}", FMT_PCT, cross=True)
                formula(operating.cell(rows["ebitda"], col), f"={letter}{rows['revenue']}*{letter}{rows['margin']}", FMT_MN)
                formula(operating.cell(rows["da_pct"], col), f"=$D${rows['da_pct']}", FMT_PCT)
                formula(operating.cell(rows["da"], col), f"={letter}{rows['revenue']}*{letter}{rows['da_pct']}", FMT_MN)
                formula(operating.cell(rows["net_interest"], col), f"={chr(64+col-1)}{rows['net_interest']}", FMT_MN)
                formula(operating.cell(rows["tax_rate"], col), f"={dr(tax_key)}", FMT_PCT, cross=True)
                formula(operating.cell(rows["shares"], col), f"={rr(ticker, 'shares')}", FMT_MN, cross=True)
            if col == 4:
                formula(operating.cell(rows["margin"], col), f"={letter}{rows['ebitda']}/{letter}{rows['revenue']}", FMT_PCT)
                formula(operating.cell(rows["da_pct"], col), f"={letter}{rows['da']}/{letter}{rows['revenue']}", FMT_PCT)
            formula(operating.cell(rows["ebit"], col), f"={letter}{rows['ebitda']}-{letter}{rows['da']}", FMT_MN, bold=True)
            formula(operating.cell(rows["ebt"], col), f"={letter}{rows['ebit']}-{letter}{rows['net_interest']}", FMT_MN) if col > 4 else None
            formula(operating.cell(rows["taxes"], col), f"=MAX(0,{letter}{rows['ebt']}*{letter}{rows['tax_rate']})", FMT_MN)
            formula(operating.cell(rows["net_income"], col), f"={letter}{rows['ebt']}-{letter}{rows['taxes']}", FMT_MN, bold=True)
            formula(operating.cell(rows["eps"], col), f"={letter}{rows['net_income']}/{letter}{rows['shares']}", FMT_EPS, bold=True)
            formula(operating.cell(rows["net_debt"], col), f"={rr(ticker, 'debt')}-{rr(ticker, 'cash')}", FMT_MN)
        for key in ["revenue", "ebitda", "ebit", "ebt", "net_income", "eps"]:
            subtotal(operating, rows[key], 3, 7)
    operating.merge_cells("B42:G44")
    operating["B42"] = "Existing net interest expense/(income) is held flat after FY2025A; acquisition financing is modeled separately. Existing debt and cash are held constant in the standalone forecasts. Forecasts are scenario-driven illustrations, not management guidance or consensus estimates."
    operating["B42"].alignment = Alignment(wrap_text=True, vertical="top")
    operating["B42"].font = Font(name="Arial", size=9, italic=True, color="595959")
    operating.freeze_panes = "D6"
    widths(operating, {"B": 3, "C": 37, "D": 18, "E": 18, "F": 18, "G": 18})
    operating.print_area = "B2:G44"

    def orf(ticker, key, year_index):
        return f"{q('Operating')}!${chr(69 + year_index)}${R['operating'][ticker][key]}"

    # TRANSACTION — offer, sources & uses, issuance, and transaction multiples.
    base_sheet(transaction, 90)
    title(transaction, "B2:F2", "Transaction Structure & Sources / Uses", "Hypothetical acquisition of MNST by PEP | USD values displayed in $mn except per-share data")
    transaction_rows = [
        ("target_price", "MNST Current Share Price", f"={rr('MNST', 'price')}", FMT_PRICE),
        ("target_shares", "MNST Implied Shares", f"={rr('MNST', 'shares')}", FMT_MN),
        ("target_equity", "MNST Current Equity Value", None, FMT_MN),
        ("premium", "Offer Premium", f"={dr('premium')}", FMT_PCT),
        ("offer_price", "Offer Price per MNST Share", None, FMT_PRICE),
        ("common_purchase", "Common Equity Purchase Price", None, FMT_MN),
        ("premium_value", "Premium Paid Over Current Equity Value", None, FMT_MN),
        ("target_cash", "Less: MNST Cash & ST Investments", f"=-{rr('MNST', 'cash')}", FMT_MN),
        ("target_debt", "Plus: MNST Debt", f"={rr('MNST', 'debt')}", FMT_MN),
        ("transaction_ev", "Transaction Enterprise Value", None, FMT_MN),
        ("ev_ebitda_25", "Transaction EV / FY2025A EBITDA", None, FMT_MULT),
        ("ev_ebitda_26", "Transaction EV / FY2026E EBITDA", None, FMT_MULT),
        ("buyer_price", "PEP Share Price Used for Stock Issuance", f"={rr('PEP', 'price')}", FMT_PRICE),
        ("stock_pct", "Stock Consideration / Common Equity Purchase", f"={dr('stock_pct')}", FMT_PCT),
        ("stock_consideration", "Stock Consideration", None, FMT_MN),
        ("new_shares", "New PEP Shares Issued", None, FMT_MN),
        ("exchange_ratio", "Stock-portion Exchange Ratio", None, '0.0000"x"'),
        ("advisory_fees", "Advisory & Transaction Fees", None, FMT_MN),
        ("debt_repayment", "MNST Debt Repayment at Close", None, FMT_MN),
        ("base_uses", "Uses Before Financing Fees", None, FMT_MN),
        ("new_debt", "New Acquisition Debt", None, FMT_MN),
        ("financing_fees", "Capitalized Financing Fees", None, FMT_MN),
        ("total_uses", "Total Uses", None, FMT_MN),
        ("cash_used", "Buyer Cash Used — Residual", None, FMT_MN),
        ("cash_available", "Buyer Cash Available", f"={dr('available_cash')}", FMT_MN),
        ("cash_remaining", "Buyer Cash Remaining After Close", None, FMT_MN),
        ("total_sources", "Total Sources", None, FMT_MN),
        ("sources_check", "Sources Less Uses", None, FMT_MN),
    ]
    for row, (key, text, expression, fmt) in enumerate(transaction_rows, 6):
        R["transaction"][key] = row
        label(transaction, row, text, 3, bold=key in ["common_purchase", "transaction_ev", "total_uses", "total_sources", "sources_check"])
        if expression:
            formula(transaction.cell(row, 4), expression, fmt, cross=True)
    tr = R["transaction"]
    def tcell(key):
        return f"$D${tr[key]}"
    calculations = {
        "target_equity": f"={tcell('target_price')}*{tcell('target_shares')}",
        "offer_price": f"={tcell('target_price')}*(1+{tcell('premium')})",
        "common_purchase": f"={tcell('offer_price')}*{tcell('target_shares')}",
        "premium_value": f"={tcell('common_purchase')}-{tcell('target_equity')}",
        "transaction_ev": f"={tcell('common_purchase')}+{tcell('target_cash')}+{tcell('target_debt')}",
        "ev_ebitda_25": f"={tcell('transaction_ev')}/{rr('MNST', 'ebitda')}",
        "ev_ebitda_26": f"={tcell('transaction_ev')}/{orf('MNST', 'ebitda', 0)}",
        "stock_consideration": f"={tcell('common_purchase')}*{tcell('stock_pct')}",
        "new_shares": f"={tcell('stock_consideration')}/{tcell('buyer_price')}",
        "exchange_ratio": f"={tcell('offer_price')}*{tcell('stock_pct')}/{tcell('buyer_price')}",
        "advisory_fees": f"={tcell('common_purchase')}*{dr('advisory_fee_pct')}",
        "debt_repayment": f"={rr('MNST', 'debt')}*{dr('target_debt_refi')}",
        "base_uses": f"={tcell('common_purchase')}+{tcell('advisory_fees')}+{tcell('debt_repayment')}",
        "new_debt": f"={dr('debt_pct_cash_need')}*({tcell('base_uses')}-{tcell('stock_consideration')})/(1-{dr('debt_pct_cash_need')}*{dr('financing_fee_pct')})",
        "financing_fees": f"={tcell('new_debt')}*{dr('financing_fee_pct')}",
        "total_uses": f"={tcell('base_uses')}+{tcell('financing_fees')}",
        "cash_used": f"={tcell('total_uses')}-{tcell('stock_consideration')}-{tcell('new_debt')}",
        "cash_remaining": f"={tcell('cash_available')}-{tcell('cash_used')}",
        "total_sources": f"={tcell('stock_consideration')}+{tcell('new_debt')}+{tcell('cash_used')}",
        "sources_check": f"={tcell('total_sources')}-{tcell('total_uses')}",
    }
    for key, expression in calculations.items():
        fmt = next(item[3] for item in transaction_rows if item[0] == key)
        formula(transaction.cell(tr[key], 4), expression, fmt, bold=key in ["common_purchase", "transaction_ev", "total_uses", "total_sources", "sources_check"])
    section(transaction, 36, 2, 6, "Funding Structure as % of Total Sources")
    for row, key, text in [(37, "stock_consideration", "Stock"), (38, "new_debt", "New Debt"), (39, "cash_used", "Buyer Cash")]:
        label(transaction, row, text, 3)
        formula(transaction.cell(row, 4), f"={tcell(key)}/{tcell('total_sources')}", FMT_PCT)
    transaction.merge_cells("B41:F44")
    transaction["B41"] = "Stock consideration is a percentage of common equity purchase price. New debt funds 75% of the remaining cash requirement; buyer cash is the residual. Financing fees are grossed up algebraically, avoiding circular references. The model assumes a beginning-of-FY2026 close with no stub-year adjustment."
    transaction["B41"].alignment = Alignment(wrap_text=True, vertical="top")
    transaction["B41"].font = Font(name="Arial", size=9, italic=True, color="595959")
    widths(transaction, {"B": 3, "C": 48, "D": 23, "E": 3, "F": 3})
    transaction.print_area = "B2:F44"

    def trf(key):
        return f"{q('Transaction')}!$D${tr[key]}"

    # PPA — simplified stock-acquisition purchase accounting and DTL roll-forward.
    base_sheet(ppa, 90)
    title(ppa, "B2:F2", "Purchase Price Allocation", "Simplified illustrative PPA | Transaction and advisory fees excluded from consideration | USD values displayed in $mn")
    ppa_rows = [
        ("consideration", "Common Equity Purchase Consideration", f"={trf('common_purchase')}"),
        ("book_equity", "MNST Stockholders' Equity", f"={rr('MNST', 'book_equity')}"),
        ("existing_goodwill", "Less: Existing Goodwill", f"=-{rr('MNST', 'goodwill')}"),
        ("existing_intangibles", "Less: Existing Other Intangibles", f"=-{rr('MNST', 'intangibles')}"),
        ("ntbv", "Net Tangible Book Value", None),
        ("purchase_premium", "Purchase Premium", None),
        ("ppe_writeup", "PP&E Write-up", None),
        ("intangible_writeup", "Intangible Write-up", None),
        ("dtl", "Deferred Tax Liability on Write-ups", None),
        ("goodwill_created", "Goodwill Created", None),
        ("incremental_depreciation", "Annual Incremental Depreciation", None),
        ("incremental_amortization", "Annual Incremental Amortization", None),
        ("incremental_da", "Total Incremental D&A", None),
    ]
    for row, (key, text, expression) in enumerate(ppa_rows, 6):
        R["ppa"][key] = row
        label(ppa, row, text, 3, bold=key in ["ntbv", "purchase_premium", "goodwill_created", "incremental_da"])
        if expression:
            formula(ppa.cell(row, 4), expression, FMT_MN, cross=True)
    pr = R["ppa"]
    def pc(key):
        return f"$D${pr[key]}"
    ppa_calcs = {
        "ntbv": f"=SUM({pc('book_equity')}:{pc('existing_intangibles')})",
        "purchase_premium": f"={pc('consideration')}-{pc('ntbv')}",
        "ppe_writeup": f"=MAX(0,{pc('purchase_premium')})*{dr('ppe_writeup_pct')}",
        "intangible_writeup": f"=MAX(0,{pc('purchase_premium')})*{dr('intangible_writeup_pct')}",
        "dtl": f"=({pc('ppe_writeup')}+{pc('intangible_writeup')})*{dr('dtl_rate')}",
        "goodwill_created": f"={pc('purchase_premium')}-{pc('ppe_writeup')}-{pc('intangible_writeup')}+{pc('dtl')}",
        "incremental_depreciation": f"={pc('ppe_writeup')}/{dr('ppe_life')}",
        "incremental_amortization": f"={pc('intangible_writeup')}/{dr('intangible_life')}",
        "incremental_da": f"={pc('incremental_depreciation')}+{pc('incremental_amortization')}",
    }
    for key, expression in ppa_calcs.items():
        formula(ppa.cell(pr[key], 4), expression, FMT_MN, bold=key in ["ntbv", "purchase_premium", "goodwill_created", "incremental_da"])
    section(ppa, 21, 2, 6, "Deferred Tax Liability Roll-forward")
    for col, year in zip(range(4, 7), YEARS):
        ppa.cell(22, col, year)
        header(ppa.cell(22, col))
    for row, key, text in [(23, "dtl_open", "Opening DTL"), (24, "dtl_ppe_reverse", "PP&E-related Reversal"), (25, "dtl_int_reverse", "Intangible-related Reversal"), (26, "dtl_close", "Closing DTL")]:
        R["ppa"][key] = row
        label(ppa, row, text, 3, bold=key == "dtl_close")
    for index, col in enumerate(range(4, 7)):
        letter = chr(64 + col)
        opening = pc("dtl") if index == 0 else f"{chr(64+col-1)}{pr['dtl_close']}"
        formula(ppa.cell(pr["dtl_open"], col), f"={opening}", FMT_MN, cross=index == 0)
        formula(ppa.cell(pr["dtl_ppe_reverse"], col), f"={pc('ppe_writeup')}*{dr('dtl_rate')}/{dr('ppe_life')}", FMT_MN)
        formula(ppa.cell(pr["dtl_int_reverse"], col), f"={pc('intangible_writeup')}*{dr('dtl_rate')}/{dr('intangible_life')}", FMT_MN)
        formula(ppa.cell(pr["dtl_close"], col), f"={letter}{pr['dtl_open']}-{letter}{pr['dtl_ppe_reverse']}-{letter}{pr['dtl_int_reverse']}", FMT_MN, bold=True)
    ppa.merge_cells("B29:F32")
    ppa["B29"] = "Simplified educational PPA: purchase premium = consideration − net tangible book value; goodwill = premium − PP&E write-up − intangible write-up + DTL. This is not a fair-value appraisal, tax structuring analysis, or full pro forma balance sheet. DTL reversals are shown for transparency; book tax expense remains EBT × the active pro forma tax rate."
    ppa["B29"].alignment = Alignment(wrap_text=True, vertical="top")
    ppa["B29"].font = Font(name="Arial", size=9, italic=True, color="595959")
    widths(ppa, {"B": 3, "C": 43, "D": 20, "E": 20, "F": 20})
    ppa.print_area = "B2:F32"

    def pfpa(key, year_index=0):
        return f"{q('PPA')}!${chr(68 + year_index)}${R['ppa'][key]}" if key.startswith("dtl_") else f"{q('PPA')}!$D${R['ppa'][key]}"

    # DEBT SCHEDULE — acquisition debt roll-forward and credit metrics.
    base_sheet(debt, 90)
    title(debt, "B2:F2", "Acquisition Debt & Credit Metrics", "Mandatory amortization only; no optional cash sweep or circular interest calculation | USD values displayed in $mn")
    for col, year in zip(range(4, 7), YEARS):
        debt.cell(5, col, year)
        header(debt.cell(5, col))
    debt_rows = [
        ("beginning", "Beginning Acquisition Debt"), ("repayment", "Mandatory Debt Repayment"),
        ("ending", "Ending Acquisition Debt"), ("average", "Average Acquisition Debt"),
        ("rate", "Cash Interest Rate"), ("cash_interest", "Acquisition Debt Cash Interest"),
        ("fee_amort", "Financing Fee Amortization"), ("total_interest", "Total Acquisition Interest Expense"),
        ("existing_debt", "PEP Existing Debt"), ("target_debt", "MNST Debt After Close"),
        ("total_debt", "Total Pro Forma Debt"), ("buyer_cash", "PEP Cash After Close"),
        ("target_cash", "MNST Cash Acquired"), ("total_cash", "Total Pro Forma Cash"),
        ("net_debt", "Pro Forma Net Debt"), ("adj_ebitda", "Pro Forma Adjusted EBITDA"),
        ("leverage", "Net Debt / Adjusted EBITDA"), ("coverage", "Adjusted EBITDA / Net Cash Interest"),
    ]
    for row, (key, text) in enumerate(debt_rows, 6):
        R["debt"][key] = row
        label(debt, row, text, 3, bold=key in ["ending", "total_interest", "total_debt", "net_debt", "leverage"])
    drw = R["debt"]
    for index, col in enumerate(range(4, 7)):
        letter = chr(64 + col)
        beginning = trf("new_debt") if index == 0 else f"{chr(64+col-1)}{drw['ending']}"
        formula(debt.cell(drw["beginning"], col), f"={beginning}", FMT_MN, cross=index == 0)
        formula(debt.cell(drw["repayment"], col), f"=MIN({letter}{drw['beginning']},{trf('new_debt')}*{dr('mandatory_amort')})", FMT_MN)
        formula(debt.cell(drw["ending"], col), f"={letter}{drw['beginning']}-{letter}{drw['repayment']}", FMT_MN, bold=True)
        formula(debt.cell(drw["average"], col), f"=AVERAGE({letter}{drw['beginning']},{letter}{drw['ending']})", FMT_MN)
        formula(debt.cell(drw["rate"], col), f"={ar('new_debt_rate', index)}", FMT_PCT, cross=True)
        formula(debt.cell(drw["cash_interest"], col), f"={letter}{drw['average']}*{letter}{drw['rate']}", FMT_MN)
        formula(debt.cell(drw["fee_amort"], col), f"={trf('financing_fees')}/{dr('financing_fee_life')}", FMT_MN)
        formula(debt.cell(drw["total_interest"], col), f"={letter}{drw['cash_interest']}+{letter}{drw['fee_amort']}", FMT_MN, bold=True)
        formula(debt.cell(drw["existing_debt"], col), f"={rr('PEP', 'debt')}", FMT_MN, cross=True)
        formula(debt.cell(drw["target_debt"], col), f"={rr('MNST', 'debt')}*(1-{dr('target_debt_refi')})", FMT_MN)
        formula(debt.cell(drw["total_debt"], col), f"={letter}{drw['existing_debt']}+{letter}{drw['target_debt']}+{letter}{drw['ending']}", FMT_MN, bold=True)
        formula(debt.cell(drw["buyer_cash"], col), f"={trf('cash_remaining')}", FMT_MN, cross=True)
        formula(debt.cell(drw["target_cash"], col), f"={rr('MNST', 'cash')}", FMT_MN, cross=True)
        formula(debt.cell(drw["total_cash"], col), f"={letter}{drw['buyer_cash']}+{letter}{drw['target_cash']}", FMT_MN)
        formula(debt.cell(drw["net_debt"], col), f"={letter}{drw['total_debt']}-{letter}{drw['total_cash']}", FMT_MN, bold=True)
        # Pro Forma row is populated below; row reference is fixed by the known layout.
        formula(debt.cell(drw["adj_ebitda"], col), f"={q('Pro Forma')}!{letter}$9", FMT_MN, cross=True)
        formula(debt.cell(drw["leverage"], col), f"={letter}{drw['net_debt']}/{letter}{drw['adj_ebitda']}", FMT_MULT, bold=True)
        formula(debt.cell(drw["coverage"], col), f"={letter}{drw['adj_ebitda']}/({orf('PEP', 'net_interest', index)}+{orf('MNST', 'net_interest', index)}+{letter}{drw['cash_interest']})", FMT_MULT)
    debt.merge_cells("B26:F29")
    debt["B26"] = "Existing debt and cash are held constant. Acquisition debt interest uses average beginning/ending balances; mandatory repayment avoids circularity. Leverage and coverage are analytical proxies, not covenant calculations. No optional cash sweep, refinancing, or revolver is modeled."
    debt["B26"].alignment = Alignment(wrap_text=True, vertical="top")
    debt["B26"].font = Font(name="Arial", size=9, italic=True, color="595959")
    debt.freeze_panes = "D6"
    widths(debt, {"B": 3, "C": 43, "D": 20, "E": 20, "F": 20})
    debt.print_area = "B2:F29"

    def dbt(key, year_index):
        return f"{q('Debt Schedule')}!${chr(68 + year_index)}${drw[key]}"

    # PRO FORMA — combined P&L, GAAP / adjusted / cash EPS, and breakeven synergies.
    base_sheet(proforma, 90)
    title(proforma, "B2:F2", "Pro Forma Merger Consequences", "Beginning-of-year close | GAAP, adjusted, and adjusted cash earnings | USD values displayed in $mn except per-share data")
    for col, year in zip(range(4, 7), YEARS):
        proforma.cell(5, col, year)
        header(proforma.cell(5, col))
    pf_rows = [
        ("revenue", "Combined Revenue"),
        ("standalone_ebitda", "Combined Standalone EBITDA"),
        ("synergies", "Realized Pre-tax Cost Synergies"),
        ("adjusted_ebitda", "Pro Forma Adjusted EBITDA"),
        ("standalone_da", "Combined Standalone D&A"),
        ("incremental_depreciation", "Incremental PP&E Depreciation"),
        ("incremental_amortization", "Incremental Intangible Amortization"),
        ("ebit_before_costs", "EBIT Before One-time Costs"),
        ("advisory_fees", "Advisory & Transaction Fees"),
        ("integration_costs", "Integration Costs"),
        ("gaap_ebit", "GAAP EBIT"),
        ("standalone_interest", "Combined Standalone Net Interest Expense"),
        ("new_cash_interest", "New Acquisition Debt Cash Interest"),
        ("financing_fee_amort", "Financing Fee Amortization"),
        ("forgone_interest", "Forgone Interest on Buyer Cash Used"),
        ("gaap_ebt", "GAAP Pre-tax Income"),
        ("tax_rate", "Pro Forma Effective Tax Rate"),
        ("taxes", "Income Taxes"),
        ("gaap_ni", "GAAP Net Income"),
        ("advisory_addback", "After-tax Advisory Fee Add-back"),
        ("integration_addback", "After-tax Integration Cost Add-back"),
        ("adjusted_ni", "Adjusted Net Income"),
        ("intangible_addback", "After-tax Intangible Amortization Add-back"),
        ("adjusted_cash_ni", "Adjusted Cash Net Income"),
        ("standalone_ni", "PEP Standalone Net Income"),
        ("standalone_shares", "PEP Standalone Diluted Shares"),
        ("new_shares", "New PEP Shares Issued"),
        ("pf_shares", "Pro Forma Diluted Shares"),
        ("standalone_eps", "PEP Standalone EPS"),
        ("gaap_eps", "Pro Forma GAAP EPS"),
        ("adjusted_eps", "Pro Forma Adjusted EPS"),
        ("adjusted_cash_eps", "Pro Forma Adjusted Cash EPS"),
        ("gaap_accretion", "GAAP EPS Accretion / (Dilution)"),
        ("adjusted_accretion", "Adjusted EPS Accretion / (Dilution)"),
        ("cash_accretion", "Adjusted Cash EPS Accretion / (Dilution)"),
        ("adjusted_ni_ex_syn", "Adjusted Net Income Excluding Synergies"),
        ("required_ni", "Net Income Required for Adjusted EPS Neutrality"),
        ("breakeven_realized_syn", "Breakeven Realized Pre-tax Synergies"),
        ("breakeven_runrate", "Breakeven Run-rate Pre-tax Synergies"),
    ]
    for row, (key, text) in enumerate(pf_rows, 6):
        R["pf"][key] = row
        label(proforma, row, text, 3, bold=key in ["adjusted_ebitda", "gaap_ebt", "gaap_ni", "adjusted_ni", "gaap_eps", "adjusted_eps", "adjusted_accretion", "breakeven_runrate"], italic=key in ["tax_rate", "gaap_accretion", "adjusted_accretion", "cash_accretion"])
    pfr = R["pf"]
    assert pfr["adjusted_ebitda"] == 9  # Debt Schedule link above intentionally points here.
    for index, col in enumerate(range(4, 7)):
        L = chr(64 + col)
        expressions = {
            "revenue": f"={orf('PEP', 'revenue', index)}+{orf('MNST', 'revenue', index)}",
            "standalone_ebitda": f"={orf('PEP', 'ebitda', index)}+{orf('MNST', 'ebitda', index)}",
            "synergies": f"={ar('synergy_runrate', index)}*{ar('synergy_phase', index)}",
            "adjusted_ebitda": f"={L}{pfr['standalone_ebitda']}+{L}{pfr['synergies']}",
            "standalone_da": f"={orf('PEP', 'da', index)}+{orf('MNST', 'da', index)}",
            "incremental_depreciation": f"={pfpa('incremental_depreciation')}",
            "incremental_amortization": f"={pfpa('incremental_amortization')}",
            "ebit_before_costs": f"={L}{pfr['adjusted_ebitda']}-{L}{pfr['standalone_da']}-{L}{pfr['incremental_depreciation']}-{L}{pfr['incremental_amortization']}",
            "advisory_fees": f"={trf('advisory_fees')}" if index == 0 else "=0",
            "integration_costs": f"={ar('integration_cost', index)}",
            "gaap_ebit": f"={L}{pfr['ebit_before_costs']}-{L}{pfr['advisory_fees']}-{L}{pfr['integration_costs']}",
            "standalone_interest": f"={orf('PEP', 'net_interest', index)}+{orf('MNST', 'net_interest', index)}",
            "new_cash_interest": f"={dbt('cash_interest', index)}",
            "financing_fee_amort": f"={dbt('fee_amort', index)}",
            "forgone_interest": f"={trf('cash_used')}*{dr('cash_yield')}",
            "gaap_ebt": f"={L}{pfr['gaap_ebit']}-{L}{pfr['standalone_interest']}-{L}{pfr['new_cash_interest']}-{L}{pfr['financing_fee_amort']}-{L}{pfr['forgone_interest']}",
            "tax_rate": f"={ar('pf_tax', index)}",
            "taxes": f"=MAX(0,{L}{pfr['gaap_ebt']}*{L}{pfr['tax_rate']})",
            "gaap_ni": f"={L}{pfr['gaap_ebt']}-{L}{pfr['taxes']}",
            "advisory_addback": f"={L}{pfr['advisory_fees']}*(1-{L}{pfr['tax_rate']})",
            "integration_addback": f"={L}{pfr['integration_costs']}*(1-{L}{pfr['tax_rate']})",
            "adjusted_ni": f"={L}{pfr['gaap_ni']}+{L}{pfr['advisory_addback']}+{L}{pfr['integration_addback']}",
            "intangible_addback": f"={L}{pfr['incremental_amortization']}*(1-{L}{pfr['tax_rate']})",
            "adjusted_cash_ni": f"={L}{pfr['adjusted_ni']}+{L}{pfr['intangible_addback']}",
            "standalone_ni": f"={orf('PEP', 'net_income', index)}",
            "standalone_shares": f"={orf('PEP', 'shares', index)}",
            "new_shares": f"={trf('new_shares')}",
            "pf_shares": f"={L}{pfr['standalone_shares']}+{L}{pfr['new_shares']}",
            "standalone_eps": f"={orf('PEP', 'eps', index)}",
            "gaap_eps": f"={L}{pfr['gaap_ni']}/{L}{pfr['pf_shares']}",
            "adjusted_eps": f"={L}{pfr['adjusted_ni']}/{L}{pfr['pf_shares']}",
            "adjusted_cash_eps": f"={L}{pfr['adjusted_cash_ni']}/{L}{pfr['pf_shares']}",
            "gaap_accretion": f"={L}{pfr['gaap_eps']}/{L}{pfr['standalone_eps']}-1",
            "adjusted_accretion": f"={L}{pfr['adjusted_eps']}/{L}{pfr['standalone_eps']}-1",
            "cash_accretion": f"={L}{pfr['adjusted_cash_eps']}/{L}{pfr['standalone_eps']}-1",
            "adjusted_ni_ex_syn": f"={L}{pfr['adjusted_ni']}-{L}{pfr['synergies']}*(1-{L}{pfr['tax_rate']})",
            "required_ni": f"={L}{pfr['standalone_eps']}*{L}{pfr['pf_shares']}",
            "breakeven_realized_syn": f"=({L}{pfr['required_ni']}-{L}{pfr['adjusted_ni_ex_syn']})/(1-{L}{pfr['tax_rate']})",
            "breakeven_runrate": f"={L}{pfr['breakeven_realized_syn']}/{ar('synergy_phase', index)}",
        }
        for key, expression in expressions.items():
            fmt = FMT_PCT if key in ["tax_rate", "gaap_accretion", "adjusted_accretion", "cash_accretion"] else FMT_EPS if "eps" in key else FMT_MN
            formula(proforma.cell(pfr[key], col), expression, fmt, bold=key in ["adjusted_ebitda", "gaap_ebt", "gaap_ni", "adjusted_ni", "gaap_eps", "adjusted_eps", "adjusted_accretion", "breakeven_runrate"], italic=key in ["tax_rate", "gaap_accretion", "adjusted_accretion", "cash_accretion"])
    proforma.conditional_formatting.add(f"D{pfr['gaap_accretion']}:F{pfr['cash_accretion']}", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=PALE_RED)))
    proforma.conditional_formatting.add(f"D{pfr['gaap_accretion']}:F{pfr['cash_accretion']}", CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=PatternFill("solid", fgColor=PALE_GREEN)))
    proforma.merge_cells("B47:F50")
    proforma["B47"] = "Adjusted EPS excludes advisory and integration costs but includes synergies, acquisition financing, foregone cash interest, and incremental PPA D&A. Adjusted cash EPS additionally excludes intangible amortization. Negative breakeven synergies indicate an adjusted-EPS cushion; positive values indicate synergies required to reach neutrality."
    proforma["B47"].alignment = Alignment(wrap_text=True, vertical="top")
    proforma["B47"].font = Font(name="Arial", size=9, italic=True, color="595959")
    proforma.freeze_panes = "D6"
    widths(proforma, {"B": 3, "C": 46, "D": 20, "E": 20, "F": 20})
    proforma.print_area = "B2:F50"

    def pff(key, year_index):
        return f"{q('Pro Forma')}!${chr(68 + year_index)}${pfr[key]}"

    # ACCRETION — concise EPS comparison and a fully tied after-tax bridge.
    base_sheet(accretion, 90)
    title(accretion, "B2:F2", "EPS Accretion / (Dilution) & Net Income Bridge", "Standalone PEP versus pro forma combined company | USD values displayed in $mn except per-share data")
    for col, year in zip(range(4, 7), YEARS):
        accretion.cell(5, col, year)
        header(accretion.cell(5, col))
    acc_rows = [
        ("standalone_eps", "PEP Standalone EPS", "standalone_eps", FMT_EPS),
        ("gaap_eps", "Pro Forma GAAP EPS", "gaap_eps", FMT_EPS),
        ("adjusted_eps", "Pro Forma Adjusted EPS", "adjusted_eps", FMT_EPS),
        ("cash_eps", "Pro Forma Adjusted Cash EPS", "adjusted_cash_eps", FMT_EPS),
        ("gaap_acc", "GAAP EPS Accretion / (Dilution)", "gaap_accretion", FMT_PCT),
        ("adjusted_acc", "Adjusted EPS Accretion / (Dilution)", "adjusted_accretion", FMT_PCT),
        ("cash_acc", "Adjusted Cash EPS Accretion / (Dilution)", "cash_accretion", FMT_PCT),
    ]
    for row, (key, text, pfkey, fmt) in enumerate(acc_rows, 6):
        R["accretion"][key] = row
        label(accretion, row, text, 3, bold="acc" in key)
        for index, col in enumerate(range(4, 7)):
            formula(accretion.cell(row, col), f"={pff(pfkey, index)}", fmt, cross=True, bold="acc" in key)
    section(accretion, 15, 2, 6, "After-tax GAAP Net Income Bridge")
    bridge_rows = [
        ("buyer_ni", "PEP Standalone Net Income"),
        ("target_ni", "MNST Standalone Net Income"),
        ("tax_alignment", "Unified Pro Forma Tax-rate Adjustment"),
        ("syn_after_tax", "After-tax Realized Synergies"),
        ("ppa_after_tax", "After-tax Incremental PPA D&A"),
        ("interest_after_tax", "After-tax Acquisition Interest & Fee Amortization"),
        ("cash_interest_after_tax", "After-tax Forgone Cash Interest"),
        ("one_time_after_tax", "After-tax Advisory & Integration Costs"),
        ("bridge_ni", "Pro Forma GAAP Net Income"),
        ("bridge_check", "Bridge Check vs. Pro Forma"),
    ]
    for row, (key, text) in enumerate(bridge_rows, 16):
        R["accretion"][key] = row
        label(accretion, row, text, 3, bold=key in ["bridge_ni", "bridge_check"])
    acr = R["accretion"]
    for index, col in enumerate(range(4, 7)):
        L = chr(64 + col)
        expressions = {
            "buyer_ni": f"={orf('PEP', 'net_income', index)}",
            "target_ni": f"={orf('MNST', 'net_income', index)}",
            "tax_alignment": f"=({orf('PEP', 'ebt', index)}+{orf('MNST', 'ebt', index)})*(1-{pff('tax_rate', index)})-{L}{acr['buyer_ni']}-{L}{acr['target_ni']}",
            "syn_after_tax": f"={pff('synergies', index)}*(1-{pff('tax_rate', index)})",
            "ppa_after_tax": f"=-({pff('incremental_depreciation', index)}+{pff('incremental_amortization', index)})*(1-{pff('tax_rate', index)})",
            "interest_after_tax": f"=-({pff('new_cash_interest', index)}+{pff('financing_fee_amort', index)})*(1-{pff('tax_rate', index)})",
            "cash_interest_after_tax": f"=-{pff('forgone_interest', index)}*(1-{pff('tax_rate', index)})",
            "one_time_after_tax": f"=-({pff('advisory_fees', index)}+{pff('integration_costs', index)})*(1-{pff('tax_rate', index)})",
            "bridge_ni": f"=SUM({L}{acr['buyer_ni']}:{L}{acr['one_time_after_tax']})",
            "bridge_check": f"={L}{acr['bridge_ni']}-{pff('gaap_ni', index)}",
        }
        for key, expression in expressions.items():
            formula(accretion.cell(acr[key], col), expression, FMT_MN, bold=key in ["bridge_ni", "bridge_check"])
    accretion.conditional_formatting.add("D10:F12", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num", mid_value=0, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    accretion.freeze_panes = "D6"
    widths(accretion, {"B": 3, "C": 49, "D": 20, "E": 20, "F": 20})
    accretion.print_area = "B2:F26"

    # SENSITIVITY — explicit formulas, not unsupported Excel data-table objects.
    base_sheet(sensitivity, 85)
    title(sensitivity, "B2:K2", "Sensitivity Analysis", "Formula-driven sensitivities | Other active-scenario assumptions held constant | N/A = buyer cash funding exceeds available cash")
    section(sensitivity, 5, 2, 8, "FY2026E Adjusted EPS Accretion — Run-rate Synergies vs. Acquisition Debt Rate")
    sensitivity["C7"] = "Synergies / Debt Rate"
    header(sensitivity["C7"])
    rates = [0.045, 0.05, 0.055, 0.06, 0.065]
    synergies = [0, 500_000_000, 1_000_000_000, 1_500_000_000, 2_000_000_000]
    for col, value in enumerate(rates, 4):
        input_cell(sensitivity.cell(7, col), value, FMT_PCT)
        header(sensitivity.cell(7, col))
    for row, value in enumerate(synergies, 8):
        input_cell(sensitivity.cell(row, 3), value, FMT_MN0)
        for col in range(4, 9):
            L = chr(64 + col)
            adjusted_ni = f"({pff('adjusted_ni', 0)}+($C{row}-{ar('synergy_runrate', 0)})*{ar('synergy_phase', 0)}*(1-{pff('tax_rate', 0)})-({L}$7-{ar('new_debt_rate', 0)})*{dbt('average', 0)}*(1-{pff('tax_rate', 0)}))"
            expression = f"={adjusted_ni}/{pff('pf_shares', 0)}/{pff('standalone_eps', 0)}-1"
            formula(sensitivity.cell(row, col), expression, FMT_PCT)
    sensitivity.conditional_formatting.add("D8:H12", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num", mid_value=0, mid_color="FFEB84", end_type="max", end_color="63BE7B"))

    section(sensitivity, 15, 2, 8, "FY2026E Adjusted EPS Accretion — Offer Premium vs. Stock Consideration")
    sensitivity["C17"] = "Stock % / Premium"
    header(sensitivity["C17"])
    premiums = [0.10, 0.20, 0.30, 0.40, 0.50]
    stock_pcts = [0.50, 0.60, 0.70, 0.80, 0.90]
    for col, value in enumerate(premiums, 4):
        input_cell(sensitivity.cell(17, col), value, FMT_PCT)
        header(sensitivity.cell(17, col))
    for row, value in enumerate(stock_pcts, 18):
        input_cell(sensitivity.cell(row, 3), value, FMT_PCT)
        for col in range(4, 9):
            L = chr(64 + col)
            purchase = f"({rr('MNST', 'price')}*(1+{L}$17)*{rr('MNST', 'shares')})"
            stock = f"({purchase}*$C{row})"
            base_uses = f"({purchase}+{purchase}*{dr('advisory_fee_pct')}+{rr('MNST', 'debt')}*{dr('target_debt_refi')})"
            new_debt = f"({dr('debt_pct_cash_need')}*({base_uses}-{stock})/(1-{dr('debt_pct_cash_need')}*{dr('financing_fee_pct')}))"
            total_uses = f"({base_uses}+{new_debt}*{dr('financing_fee_pct')})"
            cash_used = f"({total_uses}-{stock}-{new_debt})"
            ending_debt = f"({new_debt}-MIN({new_debt},{new_debt}*{dr('mandatory_amort')}))"
            avg_debt = f"(({new_debt}+{ending_debt})/2)"
            premium_over_ntbv = f"MAX(0,{purchase}-{pfpa('ntbv')})"
            incremental_da = f"({premium_over_ntbv}*{dr('ppe_writeup_pct')}/{dr('ppe_life')}+{premium_over_ntbv}*{dr('intangible_writeup_pct')}/{dr('intangible_life')})"
            adjusted_ebt = f"({orf('PEP', 'ebt', 0)}+{orf('MNST', 'ebt', 0)}+{pff('synergies', 0)}-{incremental_da}-{avg_debt}*{ar('new_debt_rate', 0)}-{new_debt}*{dr('financing_fee_pct')}/{dr('financing_fee_life')}-{cash_used}*{dr('cash_yield')})"
            adjusted_ni = f"({adjusted_ebt}*(1-{pff('tax_rate', 0)}))"
            pf_shares = f"({orf('PEP', 'shares', 0)}+{stock}/{rr('PEP', 'price')})"
            result = f"{adjusted_ni}/{pf_shares}/{pff('standalone_eps', 0)}-1"
            expression = f"=IF(OR({cash_used}<0,{cash_used}>{dr('available_cash')}),\"N/A\",{result})"
            formula(sensitivity.cell(row, col), expression, FMT_PCT)
    sensitivity.conditional_formatting.add("D18:H22", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num", mid_value=0, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    sensitivity.merge_cells("B25:H28")
    sensitivity["B25"] = "The premium/stock table recalculates Year 1 purchase price, financing fees, debt interest, foregone cash interest, PPA D&A, and new shares for each combination. N/A indicates an infeasible funding mix under the FY2025A buyer-cash ceiling. These are deterministic formula grids rather than Excel What-If Data Tables, improving portability."
    sensitivity["B25"].alignment = Alignment(wrap_text=True, vertical="top")
    sensitivity["B25"].font = Font(name="Arial", size=9, italic=True, color="595959")
    sensitivity.freeze_panes = "D7"
    widths(sensitivity, {"B": 3, "C": 25, "D": 17, "E": 17, "F": 17, "G": 17, "H": 17, "I": 3, "J": 3, "K": 3})
    sensitivity.print_area = "B2:H28"

    # SOURCES — public data, forecast evidence, and methodology references.
    base_sheet(sources, 85)
    title(sources, "B2:I2", "Sources & Model Conventions", "Plain-text citations for public inputs, forecast evidence, and published merger-model methodology")
    for col, value in enumerate(["Category", "Entity / Topic", "Source Name", "Source URL", "Period / As-of", "Use in Model", "Notes", "Prepared UTC"], 2):
        sources.cell(5, col, value)
        header(sources.cell(5, col))
    prepared = datetime.now(timezone.utc).isoformat()
    source_entries = []
    for ticker in TICKERS:
        for category, source_name, period, use in [
            ("Annual Income Statement", f"{ticker} Yahoo Financials", companies[ticker]["income_date"], "FY2025A and FY2024A income-statement anchors"),
            ("Annual Balance Sheet", f"{ticker} Yahoo Balance Sheet", companies[ticker]["balance_date"], "Debt, cash, book equity, goodwill, and intangibles"),
            ("Market Data", f"{ticker} Yahoo Market Data", companies[ticker]["market_time"], "Share price, implied shares, and market capitalization"),
        ]:
            source_entries.append((category, NAMES[ticker], source_name, URLS[source_name], period, use, "Public parsed data; delayed market snapshot", prepared))
    source_entries += [
        ("Guidance", "PepsiCo", "PEP 2026 Guidance", URLS["PEP 2026 Guidance"], "Q3 2026 publication", "FY2026 reported revenue anchor and tax-rate context", "Later forecast years and EBITDA margins are illustrative", prepared),
        ("Company Results", "Monster Beverage", "MNST FY2025 Results", URLS["MNST FY2025 Results"], "FY2025", "Historical operating context", "Company-reported results", prepared),
        ("Company Results", "Monster Beverage", "MNST Q3 2026 Results", URLS["MNST Q3 2026 Results"], "Nine months ended 2026-09-30", "FY2026 revenue-growth anchor", "Later forecast years and margins are illustrative", prepared),
        ("Methodology", "Merger model", "WSP Merger Model Guide", URLS["WSP Merger Model Guide"], "Accessed 2026-12-09", "Offer, financing, PPA, pro forma EPS workflow", "Independent implementation; no proprietary formulas copied", prepared),
        ("Methodology", "Purchase accounting", "Macabacus PPA Guide", URLS["Macabacus PPA Guide"], "Accessed 2026-12-09", "Goodwill residual and treatment of advisory fees", "Simplified PPA; not a fair-value appraisal", prepared),
        ("Methodology", "Merger model", "Macabacus Merger Template", URLS["Macabacus Merger Template"], "Accessed 2026-12-09", "Pro forma financials, synergies, financing, and scenarios", "Structural reference only", prepared),
    ]
    for row, entry in enumerate(source_entries, 6):
        for col, value in enumerate(entry, 2):
            input_cell(sources.cell(row, col), value, align="left", wrap=col in [3, 5, 7, 8])
        sources.row_dimensions[row].height = 35
    notes_row = 6 + len(source_entries) + 2
    section(sources, notes_row, 2, 9, "Scope and Limitations")
    notes = [
        "This is a hypothetical transaction for education. It does not represent an announced deal, management guidance, a fairness opinion, or investment advice.",
        "FY2025A financial statements are paired with a 2026-11-25 market snapshot and public 2026 operating information. Forecasts are explicit scenario assumptions, not consensus estimates.",
        "This is a professional-style core merger-consequences model, not a fully integrated three-statement merger model. It does not contain a complete pro forma balance sheet, cash-flow statement, revolver, covenant package, or stub-year close.",
        "MNST parsed borrowings are zero; the separate lease field is not treated as acquisition debt. Existing net interest is held flat and incremental acquisition financing is modeled separately.",
        "PPA allocations, synergies, integration costs, fees, and financing terms are hypothetical inputs. EPS accretion does not prove economic value creation or transaction feasibility.",
    ]
    for offset, text in enumerate(notes, 1):
        row = notes_row + offset
        sources.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        sources.cell(row, 2, "• " + text)
        sources.cell(row, 2).font = Font(name="Arial", size=9, color=DARK)
        sources.cell(row, 2).alignment = Alignment(wrap_text=True, vertical="top")
        sources.row_dimensions[row].height = 32
    sources.freeze_panes = "B6"
    widths(sources, {"B": 24, "C": 25, "D": 29, "E": 65, "F": 27, "G": 43, "H": 45, "I": 26})
    sources.print_area = f"B2:I{notes_row + len(notes)}"

    # CHECKS — model integrity and feasibility checks.
    base_sheet(checks, 90)
    title(checks, "B2:H2", "Model Audit Checks", "All checks must pass before delivery | Dollar tolerances are in full USD")
    for col, value in enumerate(["Check", "Period", "Calculated", "Reference", "Difference", "Status"], 2):
        checks.cell(5, col, value)
        header(checks.cell(5, col))
    check_items = []
    check_items.append(("Sources = Uses", "Close", f"={trf('total_sources')}", f"={trf('total_uses')}", "dollar"))
    check_items.append(("Financing Mix Non-negative", "Close", f"={dr('cash_pct_cash_need')}", "=0", "nonnegative"))
    check_items.append(("Buyer Cash Feasibility", "Close", f"={trf('cash_used')}", f"={trf('cash_available')}", "lte"))
    check_items.append(("Buyer Cash Remaining Non-negative", "Close", f"={trf('cash_remaining')}", "=0", "nonnegative"))
    check_items.append(("Goodwill Non-negative", "Close", f"={pfpa('goodwill_created')}", "=0", "nonnegative"))
    check_items.append(("Market Cap Reconciliation — PEP", "Snapshot", f"={rr('PEP', 'price')}*{rr('PEP', 'shares')}", f"={rr('PEP', 'market_cap')}", "dollar"))
    check_items.append(("Market Cap Reconciliation — MNST", "Snapshot", f"={rr('MNST', 'price')}*{rr('MNST', 'shares')}", f"={rr('MNST', 'market_cap')}", "dollar"))
    check_items.append(("Valid Scenario", "Active", f'=IF(OR(Assumptions!C3="Downside",Assumptions!C3="Base",Assumptions!C3="Upside"),1,0)', "=1", "exact"))
    for index, year in enumerate(YEARS):
        check_items.append((f"Debt Roll-forward — {year}", year, f"={dbt('beginning', index)}-{dbt('repayment', index)}", f"={dbt('ending', index)}", "exact"))
        check_items.append((f"EPS Bridge — {year}", year, f"={pff('gaap_ni', index)}+{pff('advisory_addback', index)}+{pff('integration_addback', index)}", f"={pff('adjusted_ni', index)}", "exact"))
        check_items.append((f"Net Income Bridge — {year}", year, f"={q('Accretion')}!{chr(68+index)}{acr['bridge_check']}", "=0", "exact"))
        check_items.append((f"Positive EBITDA — {year}", year, f"={pff('adjusted_ebitda', index)}", "=0", "positive"))
        check_items.append((f"Share Roll-forward — {year}", year, f"={pff('standalone_shares', index)}+{pff('new_shares', index)}", f"={pff('pf_shares', index)}", "exact"))
    check_row = {}
    for row, (name, period, calculated, reference, kind) in enumerate(check_items, 6):
        check_row[f"{name}-{period}"] = row
        label(checks, row, name, 2)
        checks.cell(row, 3, period)
        body(checks.cell(row, 3), "center")
        formula(checks.cell(row, 4), calculated, FMT_MN)
        formula(checks.cell(row, 5), reference, FMT_MN)
        formula(checks.cell(row, 6), f"=D{row}-E{row}", FMT_MN)
        if kind == "dollar":
            expression = f'=IF(ABS(F{row})<1000000,"PASS","FAIL")'
        elif kind == "lte":
            expression = f'=IF(D{row}<=E{row}+1,"PASS","FAIL")'
        elif kind == "nonnegative":
            expression = f'=IF(D{row}>=-1,"PASS","FAIL")'
        elif kind == "positive":
            expression = f'=IF(D{row}>0,"PASS","FAIL")'
        else:
            expression = f'=IF(ABS(F{row})<0.01,"PASS","FAIL")'
        formula(checks.cell(row, 7), expression, align="center", bold=True)
    overall_row = 6 + len(check_items) + 2
    section(checks, overall_row, 2, 7, "Overall Model Status")
    checks.cell(overall_row + 1, 2, "All checks")
    body(checks.cell(overall_row + 1, 2), "left", bold=True)
    formula(checks.cell(overall_row + 1, 7), f'=IF(COUNTIF(G6:G{overall_row-2},"FAIL")=0,"PASS","FAIL")', align="center", bold=True)
    checks.cell(overall_row + 1, 7).fill = PatternFill("solid", fgColor=YELLOW)
    checks.merge_cells(start_row=overall_row + 3, start_column=2, end_row=overall_row + 5, end_column=7)
    checks.cell(overall_row + 3, 2, "These checks validate internal arithmetic and selected feasibility constraints. They do not validate forecast accuracy, accounting completeness, tax treatment, strategic rationale, or investment merit.")
    checks.cell(overall_row + 3, 2).alignment = Alignment(wrap_text=True, vertical="top")
    checks.cell(overall_row + 3, 2).font = Font(name="Arial", size=9, italic=True, color="595959")
    checks.freeze_panes = "D6"
    widths(checks, {"B": 43, "C": 14, "D": 23, "E": 23, "F": 21, "G": 13, "H": 3})
    checks.print_area = f"B2:G{overall_row + 5}"

    # SUMMARY — decision-oriented front page and real EPS chart.
    base_sheet(summary, 90)
    title(summary, "B2:N2", "Hypothetical Merger Consequences Analysis", "PepsiCo, Inc. (PEP) / Monster Beverage Corporation (MNST) | Professional-style public-data work sample")
    summary.merge_cells("B4:N4")
    summary["B4"] = "Hypothetical transaction | Beginning-of-FY2026 close | USD values displayed in $mn except per-share data | Not an announced transaction"
    summary["B4"].font = Font(name="Arial", size=10, color="595959")
    section(summary, 6, 2, 5, "Transaction Overview")
    section(summary, 6, 7, 10, "FY2026E EPS Impact")
    section(summary, 6, 12, 14, "Model Status")
    summary_items = [
        (7, "Active Scenario", "=Assumptions!C3", None),
        (8, "Offer Price / MNST Share", f"={trf('offer_price')}", FMT_PRICE),
        (9, "Common Equity Purchase", f"={trf('common_purchase')}", FMT_MN),
        (10, "Transaction Enterprise Value", f"={trf('transaction_ev')}", FMT_MN),
        (11, "New Acquisition Debt", f"={trf('new_debt')}", FMT_MN),
        (12, "Buyer Cash Used", f"={trf('cash_used')}", FMT_MN),
        (13, "New PEP Shares Issued", f"={trf('new_shares')}", FMT_MN),
        (14, "Transaction EV / FY2026E EBITDA", f"={trf('ev_ebitda_26')}", FMT_MULT),
    ]
    for row, text, expression, fmt in summary_items:
        label(summary, row, text, 2)
        summary.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
        formula(summary.cell(row, 4), expression, fmt, cross=True, align="right")
    eps_items = [
        (7, "PEP Standalone EPS", pff("standalone_eps", 0), FMT_EPS),
        (8, "Pro Forma GAAP EPS", pff("gaap_eps", 0), FMT_EPS),
        (9, "GAAP Accretion / (Dilution)", pff("gaap_accretion", 0), FMT_PCT),
        (10, "Pro Forma Adjusted EPS", pff("adjusted_eps", 0), FMT_EPS),
        (11, "Adjusted Accretion / (Dilution)", pff("adjusted_accretion", 0), FMT_PCT),
        (12, "Pro Forma Adjusted Cash EPS", pff("adjusted_cash_eps", 0), FMT_EPS),
        (13, "Cash EPS Accretion / (Dilution)", pff("cash_accretion", 0), FMT_PCT),
        (14, "FY2028E Adjusted Accretion", pff("adjusted_accretion", 2), FMT_PCT),
    ]
    for row, text, reference, fmt in eps_items:
        label(summary, row, text, 7)
        summary.merge_cells(start_row=row, start_column=9, end_row=row, end_column=10)
        formula(summary.cell(row, 9), f"={reference}", fmt, cross=True)
    status_items = [
        (7, "Model Checks", f"=Checks!G{overall_row + 1}", None),
        (8, "Sources Less Uses", f"={trf('sources_check')}", FMT_MN),
        (9, "Buyer Cash Remaining", f"={trf('cash_remaining')}", FMT_MN),
        (10, "FY2026E Net Debt / EBITDA", f"={dbt('leverage', 0)}", FMT_MULT),
        (11, "FY2028E Net Debt / EBITDA", f"={dbt('leverage', 2)}", FMT_MULT),
        (12, "FY2026E Breakeven Run-rate Synergies", f"={pff('breakeven_runrate', 0)}", FMT_MN),
        (13, "FY2026E Adjusted Result", f'=IF({pff("adjusted_accretion", 0)}>=0,"ACCRETIVE","DILUTIVE")', None),
        (14, "FY2028E Adjusted Result", f'=IF({pff("adjusted_accretion", 2)}>=0,"ACCRETIVE","DILUTIVE")', None),
    ]
    for row, text, expression, fmt in status_items:
        label(summary, row, text, 12)
        formula(summary.cell(row, 14), expression, fmt, cross=not expression.startswith("=IF"))
    section(summary, 17, 2, 6, "Workbook Guide")
    guide = [
        ("Assumptions", "Scenario manager and transaction inputs"),
        ("Raw Data", "Sourced FY2025A and market inputs"),
        ("Operating", "Standalone buyer and target forecasts"),
        ("Transaction", "Offer, financing, and sources / uses"),
        ("PPA", "Goodwill, write-ups, DTL, and incremental D&A"),
        ("Debt Schedule", "Acquisition debt and credit metrics"),
        ("Pro Forma", "Combined earnings and EPS calculations"),
        ("Accretion", "EPS comparison and net income bridge"),
        ("Sensitivity", "Synergy, rate, premium, and stock-mix grids"),
        ("Sources / Checks", "Citations, conventions, and audit tests"),
    ]
    for row, (sheet, description) in enumerate(guide, 18):
        summary.cell(row, 2, sheet)
        summary.cell(row, 2).font = Font(name="Arial", size=9, bold=True, color=ACCENT)
        summary.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)
        summary.cell(row, 3, description)
        summary.cell(row, 3).font = Font(name="Arial", size=9, color=DARK)
    section(summary, 17, 8, 14, "Interpretation & Limitations")
    interpretations = [
        "Adjusted EPS includes financing and PPA effects but excludes advisory and integration costs.",
        "Adjusted cash EPS additionally excludes intangible amortization; it is not free cash flow.",
        "A positive accretion result does not prove value creation or that the acquisition is feasible.",
        "The premium/stock sensitivity marks funding mixes N/A when buyer cash is insufficient.",
        "This is a core merger model, not a full three-statement integration or fairness opinion.",
        "All transaction terms and forecasts are illustrative; no live deal is implied.",
    ]
    for row, text in enumerate(interpretations, 18):
        summary.merge_cells(start_row=row, start_column=8, end_row=row, end_column=14)
        summary.cell(row, 8, "• " + text)
        summary.cell(row, 8).font = Font(name="Arial", size=9, color=DARK)
        summary.cell(row, 8).alignment = Alignment(wrap_text=True, vertical="top")
        summary.row_dimensions[row].height = 29
    section(summary, 30, 2, 14, "Standalone vs. Pro Forma EPS")
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.style = 10
    chart.title = "EPS Comparison by Forecast Year"
    chart.y_axis.title = "USD per Share"
    chart.x_axis.title = "Forecast Year"
    data = Reference(accretion, min_col=3, max_col=6, min_row=6, max_row=9)
    categories = Reference(accretion, min_col=4, max_col=6, min_row=5, max_row=5)
    chart.add_data(data, titles_from_data=True, from_rows=True)
    chart.set_categories(categories)
    chart.height = 9
    chart.width = 22
    chart.legend.position = "b"
    summary.add_chart(chart, "B32")
    summary.print_area = "B2:N51"
    widths(summary, {"B": 28, "C": 3, "D": 17, "E": 14, "F": 3, "G": 30, "H": 3, "I": 17, "J": 14, "K": 3, "L": 34, "M": 3, "N": 18})

    # Consistent default font and tab colors.
    tab_colors = [NAVY, ACCENT, MID_GRAY, ACCENT, ACCENT, ACCENT, ACCENT, ACCENT, ACCENT, ACCENT, MID_GRAY, NAVY]
    for ws, color in zip(wb.worksheets, tab_colors):
        ws.sheet_properties.tabColor = color
        for row_cells in ws.iter_rows():
            for cell in row_cells:
                if cell.value is not None and cell.font.name != "Arial":
                    cell.font = Font(name="Arial", size=cell.font.sz or 9, bold=cell.font.bold, italic=cell.font.italic, color=cell.font.color)
    wb.save(OUTPUT)
    check = load_workbook(OUTPUT, data_only=False)
    chart_count = sum(len(ws._charts) for ws in check.worksheets)
    series_count = sum(len(chart.series) for ws in check.worksheets for chart in ws._charts)
    formula_count = sum(1 for ws in check for row in ws.iter_rows() for cell in row if cell.data_type == "f")
    assert chart_count == 1 and series_count == 4, (chart_count, series_count)
    assert formula_count > 500, formula_count
    print(f"Workbook: {OUTPUT}")
    print(f"Sheets: {len(check.sheetnames)} — {', '.join(check.sheetnames)}")
    print(f"Formula cells: {formula_count}")
    print(f"Charts: {chart_count}; chart series: {series_count}")
    print(f"Overall checks row: {overall_row + 1}")


if __name__ == "__main__":
    main()
