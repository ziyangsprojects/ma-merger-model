# Hypothetical Merger Model — PepsiCo / Monster Beverage

A formula-driven merger-consequences workbook analyzing a hypothetical acquisition of Monster Beverage Corporation (NASDAQ: MNST) by PepsiCo, Inc. (NASDAQ: PEP). The model connects operating forecasts, transaction financing, purchase accounting, acquisition debt, and pro forma earnings to assess EPS accretion/(dilution) and leverage.

> **Work-sample status:** This is an educational analysis of a hypothetical transaction—not an announced deal, investment advice, management guidance, or a fairness opinion.

**Main deliverable:** [PEP_MNST_Hypothetical_Merger_Model.xlsx](PEP_MNST_Hypothetical_Merger_Model.xlsx)

![Standalone versus pro forma EPS](docs/eps-comparison.png)

## Objective

The workbook addresses four questions:

- What purchase price and financing mix are implied by the selected offer premium and stock consideration?
- How do synergies, integration costs, acquisition financing, and purchase accounting affect combined earnings?
- Is the transaction accretive or dilutive to PEP's GAAP, adjusted, and adjusted cash EPS?
- How do the results change across operating scenarios and key transaction sensitivities?

EPS accretion is a mechanical consequence of the assumptions, not evidence of economic value creation or transaction feasibility.

## Base transaction assumptions

The model assumes a beginning-of-FY2026 close and the following illustrative terms:

| Assumption | Base case |
|---|---:|
| Offer premium to unaffected MNST price | 30.0% |
| Stock consideration / common equity purchase | 70.0% |
| New debt / funding requirement after stock | 75.0% |
| Buyer cash / funding requirement after stock | 25.0% |
| Run-rate pre-tax cost synergies | $1,000mn |
| Synergy realization, FY2026E–FY2028E | 30% / 70% / 100% |
| Acquisition-debt cash interest rate | 5.5% |
| Annual mandatory acquisition-debt repayment | 10.0% of original principal |

The resulting offer is **$55.38 per MNST share**, implying **$108,407.0mn** of common equity purchase and **$105,641.8mn** of transaction enterprise value. Total sources are **$109,452.6mn**, including **$25,175.7mn** of new acquisition debt, **$8,391.9mn** of buyer cash, and **527.235mn** new PEP shares.

## Base-case outputs

| Metric | FY2026E | FY2028E |
|---|---:|---:|
| PEP standalone EPS | $6.51 | $7.50 |
| Pro forma GAAP EPS | $3.87 | $5.66 |
| GAAP accretion / (dilution) | (40.6%) | — |
| Pro forma adjusted EPS | $4.26 | $5.70 |
| Adjusted accretion / (dilution) | (34.6%) | (24.0%) |
| Pro forma adjusted cash EPS | $4.96 | $6.41 |
| Adjusted cash EPS accretion / (dilution) | (23.8%) | — |
| Net debt / EBITDA | 3.39x | 2.66x |

The base case is therefore **dilutive** under all three EPS measures in FY2026E. Improved FY2028E adjusted EPS still remains below standalone EPS. These results describe the selected assumptions; they do not independently make the transaction attractive or unattractive.

## Scenario comparison

Use the dropdown in `Assumptions!C3` to select Downside, Base, or Upside. Each scenario changes revenue growth, EBITDA margins, synergies and their phase-in, integration costs, tax rates, and acquisition-debt pricing.

| Scenario | FY2026E adjusted EPS impact | FY2028E adjusted EPS impact |
|---|---:|---:|
| Downside | (41.1%) | (33.9%) |
| Base | (34.6%) | (24.0%) |
| Upside | (29.3%) | (17.4%) |

## Workbook structure

| Sheet | Purpose |
|---|---|
| `Summary` | Transaction overview, EPS impact, leverage, model status, and EPS chart |
| `Assumptions` | Scenario manager, operating drivers, transaction terms, financing, and PPA inputs |
| `Raw Data` | Sourced FY2025A financial statements and market-data inputs |
| `Operating` | Standalone PEP and MNST forecasts through FY2028E |
| `Transaction` | Offer price, consideration, financing fees, and sources/uses |
| `PPA` | Purchase premium, asset write-ups, deferred tax liability, goodwill, and incremental D&A |
| `Debt Schedule` | Acquisition-debt balance, interest, mandatory repayment, and leverage |
| `Pro Forma` | Combined net income, share count, EPS definitions, and breakeven synergies |
| `Accretion` | Standalone/pro forma EPS comparison and net-income bridge |
| `Sensitivity` | Synergy/rate and premium/stock-mix formula grids |
| `Sources` | Public-data citations, methodology references, conventions, and limitations |
| `Checks` | Internal arithmetic, reconciliation, financing-feasibility, and status tests |

## Methodology

### Operating forecasts

FY2025A financial statements anchor standalone buyer and target forecasts. Scenario-driven revenue growth and EBITDA margins feed forecast earnings, with separate standalone tax assumptions. Public FY2026 operating information informs the first forecast year; subsequent assumptions are illustrative rather than consensus estimates.

### Purchase price and financing

Common equity purchase equals offer price multiplied by MNST shares. Fixed-value stock consideration is issued at PEP's snapshot share price. The remaining funding requirement is split between acquisition debt and buyer cash, with capitalized financing fees included in total uses. Buyer cash used is constrained by the FY2025A cash balance.

### Purchase accounting and debt

The simplified PPA allocates 10% of the purchase premium to PP&E and 25% to intangibles, with 10-year and 15-year straight-line lives. A 22% deferred tax liability is applied to write-ups; residual premium becomes goodwill. Acquisition debt includes cash interest, financing-fee amortization, and mandatory repayment without an optional cash sweep.

### EPS definitions

- **GAAP EPS** includes synergies, financing, incremental PPA D&A, integration costs, and transaction-fee effects.
- **Adjusted EPS** excludes advisory and integration costs while retaining financing and PPA effects.
- **Adjusted cash EPS** additionally excludes intangible amortization; it is not free cash flow.
- Accretion/(dilution) equals pro forma EPS divided by PEP standalone EPS, minus one.

## Sensitivity analysis

Two formula-driven FY2026E adjusted-EPS grids supplement the scenario manager:

- **Synergies vs. debt rate:** run-rate synergies from $0mn to $2,000mn in $500mn steps; acquisition-debt rates from 4.5% to 6.5% in 0.5% steps.
- **Offer premium vs. stock consideration:** premiums from 10% to 50% in 10% steps; stock consideration from 50% to 90% in 10% steps.

The second grid recalculates purchase price, financing, PPA D&A, and new shares. Funding mixes requiring more buyer cash than available are marked `N/A`.

## Data conventions

- **Historical period:** FY2025A financial statements.
- **Market snapshot:** delayed regular-market data dated 2026-11-25.
- **Operating context:** PepsiCo FY2026 guidance and Monster FY2025/Q3 2026 public results.
- **Sources:** Yahoo Finance-parsed statements and market data, company releases, and WSP/Macabacus methodology references, with URLs and timestamps in `Sources`.
- **Units:** raw USD values are stored in cells and displayed in $mn; per-share amounts remain USD per share.

The historical statements and later market snapshot are not contemporaneous. Monster's parsed borrowings are zero, and its separate lease field is not treated as acquisition debt.

## Validation

The delivered workbook has been recalculated and independently audited:

- 594 formula cells checked, with zero formula errors and zero missing cached values;
- 24 internal reconciliation and feasibility checks passed;
- all three operating scenarios tested successfully;
- all 50 sensitivity cells independently reconstructed;
- 15 feasible premium/stock cases verified and 10 infeasible cases correctly marked `N/A`;
- EPS chart verified with four series across three forecast years.

These tests establish computational consistency, not the realism of transaction assumptions or investment merit.

## Rebuild and audit

The delivered workbook contains calculated values. To regenerate its formulas from the included CSV inputs:

```bash
python3 -m pip install pandas openpyxl
python3 scripts/build_merger_model.py
```

Open the regenerated workbook in Excel or WPS with automatic calculation enabled, recalculate and save it, then run:

```bash
python3 scripts/audit_merger_model.py
python3 scripts/audit_sensitivities.py
```

The audits require cached formula results in the saved workbook.

## Limitations

- This is a core merger-consequences model, not a fully integrated three-statement merger model.
- It does not include a complete pro forma balance sheet, cash-flow statement, revolver, covenant package, or stub-year close.
- Forecasts, synergies, integration costs, fees, PPA allocations, and financing terms are hypothetical.
- Existing net interest is held flat; incremental acquisition financing is modeled separately.
- EPS accretion does not establish economic value creation, financing feasibility, or a fair offer price.
