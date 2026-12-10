from __future__ import annotations

import csv
import json
import math
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
ORIGINAL = ROOT / "PEP_MNST_Hypothetical_Merger_Model.xlsx"
CALCULATED = ORIGINAL  # Audit the cached values in the actual delivery workbook.
DATA = ROOT / "data"
WORK = ROOT / "work"
ERRORS = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
YEARS = ["FY2026E", "FY2027E", "FY2028E"]
BASE = {
    "pep_growth": [0.06, 0.045, 0.04],
    "pep_margin": [0.17, 0.173, 0.176],
    "mnst_growth": [0.18, 0.12, 0.10],
    "mnst_margin": [0.31, 0.315, 0.32],
    "synergy_runrate": [1_000_000_000] * 3,
    "synergy_phase": [0.30, 0.70, 1.00],
    "integration": [400_000_000, 250_000_000, 100_000_000],
    "pf_tax": [0.22] * 3,
    "new_debt_rate": [0.055] * 3,
}


def read_csv(name):
    with (DATA / name).open(newline="", encoding="utf-8") as handle:
        return [{key.replace(" ", ""): value for key, value in row.items()} for row in csv.DictReader(handle)]


def num(row, field, default=None):
    value = row.get(field, "")
    if value is None or value == "":
        if default is not None:
            return default
        raise ValueError(field)
    return float(value)


def load_company(ticker):
    inc = read_csv(f"{ticker}_yahoo_income.csv")
    bal = read_csv(f"{ticker}_yahoo_balance.csv")[0]
    stock = read_csv(f"{ticker}_yahoo_stock_info.csv")[0]
    current, prior = inc[:2]
    shares = num(stock, "impliedSharesOutstanding", num(stock, "sharesOutstanding"))
    return {
        "revenue": num(current, "TotalRevenue"), "prior_revenue": num(prior, "TotalRevenue"),
        "ebitda": num(current, "EBITDA"), "ebit": num(current, "EBIT"),
        "pretax": num(current, "PretaxIncome"), "tax": num(current, "TaxProvision"),
        "ni": num(current, "NetIncome"), "avg_shares": num(current, "DilutedAverageShares"),
        "debt": num(bal, "TotalDebt", 0.0), "cash": num(bal, "CashCashEquivalentsAndShortTermInvestments"),
        "book_equity": num(bal, "StockholdersEquity"), "goodwill": num(bal, "Goodwill"),
        "intangibles": num(bal, "OtherIntangibleAssets"), "price": num(stock, "regularMarketPrice"),
        "shares": shares, "market_cap": num(stock, "marketCap"),
    }


def close(actual, expected, label):
    assert isinstance(actual, (int, float)), f"{label}: non-numeric {actual!r}"
    assert math.isfinite(actual), f"{label}: non-finite"
    assert math.isclose(actual, expected, rel_tol=2e-9, abs_tol=0.02), f"{label}: {actual} != {expected}"


def row_map(ws):
    return {ws.cell(row, 3).value: row for row in range(1, ws.max_row + 1) if ws.cell(row, 3).value is not None}


def standalone(raw, ticker):
    growth = BASE[f"{ticker.lower()}_growth"]
    margin = BASE[f"{ticker.lower()}_margin"]
    tax_rate = 0.22 if ticker == "PEP" else 0.2325
    da_pct = (raw["ebitda"] - raw["ebit"]) / raw["revenue"]
    net_interest = raw["ebit"] - raw["pretax"]
    result = []
    revenue = raw["revenue"]
    for i in range(3):
        revenue *= 1 + growth[i]
        ebitda = revenue * margin[i]
        da = revenue * da_pct
        ebit = ebitda - da
        ebt = ebit - net_interest
        taxes = max(0, ebt * tax_rate)
        ni = ebt - taxes
        result.append({"revenue": revenue, "ebitda": ebitda, "da": da, "ebit": ebit, "net_interest": net_interest, "ebt": ebt, "taxes": taxes, "ni": ni, "shares": raw["shares"], "eps": ni / raw["shares"]})
    return result


def calculate_model(raw):
    op = {ticker: standalone(raw[ticker], ticker) for ticker in ["PEP", "MNST"]}
    target = raw["MNST"]
    buyer = raw["PEP"]
    premium, stock_pct, debt_pct = 0.30, 0.70, 0.75
    advisory_pct, financing_pct = 0.005, 0.02
    offer_price = target["price"] * (1 + premium)
    purchase = offer_price * target["shares"]
    stock = purchase * stock_pct
    advisory = purchase * advisory_pct
    debt_repayment = target["debt"]
    base_uses = purchase + advisory + debt_repayment
    new_debt = debt_pct * (base_uses - stock) / (1 - debt_pct * financing_pct)
    financing_fees = new_debt * financing_pct
    total_uses = base_uses + financing_fees
    cash_used = total_uses - stock - new_debt
    transaction = {
        "offer_price": offer_price, "purchase": purchase, "stock": stock, "advisory": advisory,
        "base_uses": base_uses, "new_debt": new_debt, "financing_fees": financing_fees,
        "total_uses": total_uses, "cash_used": cash_used, "cash_remaining": buyer["cash"] - cash_used,
        "new_shares": stock / buyer["price"], "transaction_ev": purchase - target["cash"] + target["debt"],
        "total_sources": stock + new_debt + cash_used,
    }
    ntbv = target["book_equity"] - target["goodwill"] - target["intangibles"]
    purchase_premium = purchase - ntbv
    ppe_writeup = max(0, purchase_premium) * 0.10
    intangible_writeup = max(0, purchase_premium) * 0.25
    dtl = (ppe_writeup + intangible_writeup) * 0.22
    ppa = {
        "ntbv": ntbv, "purchase_premium": purchase_premium, "ppe_writeup": ppe_writeup,
        "intangible_writeup": intangible_writeup, "dtl": dtl,
        "goodwill": purchase_premium - ppe_writeup - intangible_writeup + dtl,
        "depreciation": ppe_writeup / 10, "amortization": intangible_writeup / 15,
    }
    years = []
    beginning = new_debt
    dtl_open = dtl
    for i in range(3):
        repayment = min(beginning, new_debt * 0.10)
        ending = beginning - repayment
        average = (beginning + ending) / 2
        cash_interest = average * BASE["new_debt_rate"][i]
        fee_amort = financing_fees / 5
        synergies = BASE["synergy_runrate"][i] * BASE["synergy_phase"][i]
        standalone_ebitda = op["PEP"][i]["ebitda"] + op["MNST"][i]["ebitda"]
        adjusted_ebitda = standalone_ebitda + synergies
        standalone_da = op["PEP"][i]["da"] + op["MNST"][i]["da"]
        ebit_before_costs = adjusted_ebitda - standalone_da - ppa["depreciation"] - ppa["amortization"]
        advisory_year = advisory if i == 0 else 0.0
        gaap_ebit = ebit_before_costs - advisory_year - BASE["integration"][i]
        standalone_interest = op["PEP"][i]["net_interest"] + op["MNST"][i]["net_interest"]
        forgone_interest = cash_used * 0.02
        gaap_ebt = gaap_ebit - standalone_interest - cash_interest - fee_amort - forgone_interest
        tax_rate = BASE["pf_tax"][i]
        taxes = max(0, gaap_ebt * tax_rate)
        gaap_ni = gaap_ebt - taxes
        adjusted_ni = gaap_ni + (advisory_year + BASE["integration"][i]) * (1 - tax_rate)
        adjusted_cash_ni = adjusted_ni + ppa["amortization"] * (1 - tax_rate)
        pf_shares = op["PEP"][i]["shares"] + transaction["new_shares"]
        standalone_eps = op["PEP"][i]["eps"]
        gaap_eps = gaap_ni / pf_shares
        adjusted_eps = adjusted_ni / pf_shares
        adjusted_cash_eps = adjusted_cash_ni / pf_shares
        adjusted_ni_ex_syn = adjusted_ni - synergies * (1 - tax_rate)
        required_ni = standalone_eps * pf_shares
        breakeven_realized = (required_ni - adjusted_ni_ex_syn) / (1 - tax_rate)
        total_debt = buyer["debt"] + ending
        total_cash = transaction["cash_remaining"] + target["cash"]
        net_debt = total_debt - total_cash
        dtl_close = dtl_open - ppe_writeup * 0.22 / 10 - intangible_writeup * 0.22 / 15
        years.append({
            "beginning_debt": beginning, "repayment": repayment, "ending_debt": ending,
            "average_debt": average, "cash_interest": cash_interest, "fee_amort": fee_amort,
            "synergies": synergies, "adjusted_ebitda": adjusted_ebitda, "gaap_ebt": gaap_ebt,
            "gaap_ni": gaap_ni, "adjusted_ni": adjusted_ni, "adjusted_cash_ni": adjusted_cash_ni,
            "pf_shares": pf_shares, "standalone_eps": standalone_eps, "gaap_eps": gaap_eps,
            "adjusted_eps": adjusted_eps, "adjusted_cash_eps": adjusted_cash_eps,
            "gaap_accretion": gaap_eps / standalone_eps - 1,
            "adjusted_accretion": adjusted_eps / standalone_eps - 1,
            "cash_accretion": adjusted_cash_eps / standalone_eps - 1,
            "breakeven_runrate": breakeven_realized / BASE["synergy_phase"][i],
            "net_debt": net_debt, "leverage": net_debt / adjusted_ebitda,
            "coverage": adjusted_ebitda / (standalone_interest + cash_interest),
            "dtl_close": dtl_close,
        })
        beginning = ending
        dtl_open = dtl_close
    return {"op": op, "transaction": transaction, "ppa": ppa, "years": years}


def main():
    original = load_workbook(ORIGINAL, data_only=False)
    calculated_book = load_workbook(CALCULATED, data_only=True)
    calculated = {name.upper(): calculated_book[name] for name in calculated_book.sheetnames}
    formula_count, missing, errors = 0, [], []
    for ws in original.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formula_count += 1
                    value = calculated[ws.title.upper()][cell.coordinate].value
                    if value is None:
                        missing.append(f"{ws.title}!{cell.coordinate}")
                    if isinstance(value, str) and value in ERRORS:
                        errors.append(f"{ws.title}!{cell.coordinate}: {value}")
    assert formula_count == 594, formula_count
    assert not missing, missing
    assert not errors, errors
    charts = sum(len(ws._charts) for ws in original.worksheets)
    series = sum(len(chart.series) for ws in original.worksheets for chart in ws._charts)
    assert (charts, series) == (1, 4)

    raw = {ticker: load_company(ticker) for ticker in ["PEP", "MNST"]}
    expected = calculate_model(raw)
    transaction_labels = {
        "Offer Price per MNST Share": "offer_price", "Common Equity Purchase Price": "purchase",
        "Stock Consideration": "stock", "Advisory & Transaction Fees": "advisory",
        "Uses Before Financing Fees": "base_uses", "New Acquisition Debt": "new_debt",
        "Capitalized Financing Fees": "financing_fees", "Total Uses": "total_uses",
        "Buyer Cash Used — Residual": "cash_used", "Buyer Cash Remaining After Close": "cash_remaining",
        "New PEP Shares Issued": "new_shares", "Transaction Enterprise Value": "transaction_ev",
        "Total Sources": "total_sources",
    }
    tx_ws = calculated["TRANSACTION"]
    tx_rows = row_map(tx_ws)
    for label, key in transaction_labels.items():
        close(tx_ws.cell(tx_rows[label], 4).value, expected["transaction"][key], f"Transaction {label}")

    ppa_labels = {
        "Net Tangible Book Value": "ntbv", "Purchase Premium": "purchase_premium",
        "PP&E Write-up": "ppe_writeup", "Intangible Write-up": "intangible_writeup",
        "Deferred Tax Liability on Write-ups": "dtl", "Goodwill Created": "goodwill",
        "Annual Incremental Depreciation": "depreciation", "Annual Incremental Amortization": "amortization",
    }
    ppa_ws = calculated["PPA"]
    ppa_rows = row_map(ppa_ws)
    for label, key in ppa_labels.items():
        close(ppa_ws.cell(ppa_rows[label], 4).value, expected["ppa"][key], f"PPA {label}")

    pf_ws = calculated["PRO FORMA"]
    pf_rows = row_map(pf_ws)
    pf_labels = {
        "Realized Pre-tax Cost Synergies": "synergies", "Pro Forma Adjusted EBITDA": "adjusted_ebitda",
        "GAAP Pre-tax Income": "gaap_ebt", "GAAP Net Income": "gaap_ni",
        "Adjusted Net Income": "adjusted_ni", "Adjusted Cash Net Income": "adjusted_cash_ni",
        "Pro Forma Diluted Shares": "pf_shares", "PEP Standalone EPS": "standalone_eps",
        "Pro Forma GAAP EPS": "gaap_eps", "Pro Forma Adjusted EPS": "adjusted_eps",
        "Pro Forma Adjusted Cash EPS": "adjusted_cash_eps", "GAAP EPS Accretion / (Dilution)": "gaap_accretion",
        "Adjusted EPS Accretion / (Dilution)": "adjusted_accretion",
        "Adjusted Cash EPS Accretion / (Dilution)": "cash_accretion",
        "Breakeven Run-rate Pre-tax Synergies": "breakeven_runrate",
    }
    for i in range(3):
        for label, key in pf_labels.items():
            close(pf_ws.cell(pf_rows[label], 4 + i).value, expected["years"][i][key], f"{YEARS[i]} {label}")
    debt_ws = calculated["DEBT SCHEDULE"]
    debt_rows = row_map(debt_ws)
    debt_labels = {
        "Beginning Acquisition Debt": "beginning_debt", "Mandatory Debt Repayment": "repayment",
        "Ending Acquisition Debt": "ending_debt", "Average Acquisition Debt": "average_debt",
        "Acquisition Debt Cash Interest": "cash_interest", "Financing Fee Amortization": "fee_amort",
        "Pro Forma Net Debt": "net_debt", "Net Debt / Adjusted EBITDA": "leverage",
        "Adjusted EBITDA / Net Cash Interest": "coverage",
    }
    for i in range(3):
        for label, key in debt_labels.items():
            close(debt_ws.cell(debt_rows[label], 4 + i).value, expected["years"][i][key], f"{YEARS[i]} {label}")

    checks_ws = calculated["CHECKS"]
    statuses = {f"G{row}": checks_ws[f"G{row}"].value for row in list(range(6, 29)) + [32]}
    assert all(value == "PASS" for value in statuses.values()), statuses
    sensitivity = calculated["SENSITIVITY"]
    close(sensitivity["F10"].value, expected["years"][0]["adjusted_accretion"], "Base synergy/rate sensitivity")
    close(sensitivity["F20"].value, expected["years"][0]["adjusted_accretion"], "Base premium/stock sensitivity")
    # Independent off-base sensitivity: $2bn synergies and a 6.5% acquisition-debt rate.
    y0 = expected["years"][0]
    adjusted_ni = y0["adjusted_ni"] + (2_000_000_000 - 1_000_000_000) * 0.30 * 0.78 - (0.065 - 0.055) * y0["average_debt"] * 0.78
    off_base = adjusted_ni / y0["pf_shares"] / y0["standalone_eps"] - 1
    close(sensitivity["H12"].value, off_base, "Off-base synergy/rate sensitivity")

    y1, y3 = expected["years"][0], expected["years"][2]
    report = {
        "status": "PASS", "formula_count": formula_count, "formula_errors": errors,
        "charts": charts, "chart_series": series,
        "transaction": {key: expected["transaction"][key] for key in ["offer_price", "purchase", "transaction_ev", "new_debt", "cash_used", "new_shares", "total_sources"]},
        "FY2026E": {key: y1[key] for key in ["standalone_eps", "gaap_eps", "adjusted_eps", "adjusted_cash_eps", "gaap_accretion", "adjusted_accretion", "cash_accretion", "breakeven_runrate", "leverage"]},
        "FY2028E": {key: y3[key] for key in ["standalone_eps", "gaap_eps", "adjusted_eps", "adjusted_accretion", "leverage"]},
        "checks_passed": len(statuses),
        "validation": "Independent reconstruction from raw CSVs plus formula-engine verification",
    }
    WORK.mkdir(exist_ok=True)
    (WORK / "audit_results.json").write_text(json.dumps(report, indent=2) + "\n")
    print(json.dumps(report, indent=2))


if __name__ == "__main__":
    main()
