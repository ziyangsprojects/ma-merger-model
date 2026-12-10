from pathlib import Path
import json

from openpyxl import load_workbook

from audit_merger_model import BASE, CALCULATED, calculate_model, close, load_company


ROOT = Path(__file__).resolve().parents[1]


def main():
    raw = {ticker: load_company(ticker) for ticker in ["PEP", "MNST"]}
    expected = calculate_model(raw)
    y0 = expected["years"][0]
    book = load_workbook(CALCULATED, data_only=True)
    sheet_names = {name.upper(): name for name in book.sheetnames}
    ws = book[sheet_names["SENSITIVITY"]]
    comparisons = 0
    rates = [0.045, 0.05, 0.055, 0.06, 0.065]
    synergies = [0, 500_000_000, 1_000_000_000, 1_500_000_000, 2_000_000_000]
    for row, synergy in enumerate(synergies, 8):
        for col, rate in enumerate(rates, 4):
            adjusted_ni = y0["adjusted_ni"] + (synergy - 1_000_000_000) * 0.30 * 0.78 - (rate - 0.055) * y0["average_debt"] * 0.78
            result = adjusted_ni / y0["pf_shares"] / y0["standalone_eps"] - 1
            close(ws.cell(row, col).value, result, f"Synergy/rate sensitivity {row},{col}")
            comparisons += 1

    target = raw["MNST"]
    buyer = raw["PEP"]
    premiums = [0.10, 0.20, 0.30, 0.40, 0.50]
    stock_pcts = [0.50, 0.60, 0.70, 0.80, 0.90]
    ntbv = expected["ppa"]["ntbv"]
    feasible = 0
    for row, stock_pct in enumerate(stock_pcts, 18):
        for col, premium in enumerate(premiums, 4):
            purchase = target["price"] * (1 + premium) * target["shares"]
            stock = purchase * stock_pct
            base_uses = purchase * (1 + 0.005) + target["debt"]
            new_debt = 0.75 * (base_uses - stock) / (1 - 0.75 * 0.02)
            total_uses = base_uses + new_debt * 0.02
            cash_used = total_uses - stock - new_debt
            actual = ws.cell(row, col).value
            if cash_used < 0 or cash_used > buyer["cash"]:
                assert actual == "N/A", (row, col, actual, cash_used)
            else:
                ending_debt = new_debt - min(new_debt, new_debt * 0.10)
                average_debt = (new_debt + ending_debt) / 2
                premium_over_ntbv = max(0, purchase - ntbv)
                incremental_da = premium_over_ntbv * 0.10 / 10 + premium_over_ntbv * 0.25 / 15
                standalone_ebt = expected["op"]["PEP"][0]["ebt"] + expected["op"]["MNST"][0]["ebt"]
                adjusted_ebt = standalone_ebt + y0["synergies"] - incremental_da - average_debt * 0.055 - new_debt * 0.02 / 5 - cash_used * 0.02
                adjusted_ni = adjusted_ebt * 0.78
                pf_shares = buyer["shares"] + stock / buyer["price"]
                result = adjusted_ni / pf_shares / y0["standalone_eps"] - 1
                close(actual, result, f"Premium/stock sensitivity {row},{col}")
                feasible += 1
            comparisons += 1
    report = {"status": "PASS", "sensitivity_cells_checked": comparisons, "feasible_premium_stock_cases": feasible, "infeasible_cases_marked_NA": 25 - feasible}
    (ROOT / "work" / "sensitivity_audit_results.json").write_text(json.dumps(report, indent=2) + "\n")
    print(json.dumps(report, indent=2))


if __name__ == "__main__":
    main()
