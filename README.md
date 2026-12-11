# Mattel, Inc. (NASDAQ: MAT) – Take-Private LBO Analysis

*Investment memo | Tanner Lyon, UC Berkeley | November 10, 2026 | Educational portfolio project – not investment advice*

## Recommendation: PROCEED TO DILIGENCE, bid ceiling $20.80/share – base case 15.8% IRR / 2.09x MOIC

A sponsor acquisition of Mattel at **$20.80 per share** (30.0% premium to the $16.00 close on 11/10/2026) implies an **entry enterprise value of $7.81bn**, or **10.25x LTM Sep-26 Adj. EBITDA** of $762m (the stock trades at 8.4x today). Financed with **5.0x total leverage** ($3,808m) and a **$4.48bn equity cheque** (54.1% of capitalization), the base case returns **15.8% IRR and 2.09x MOIC** over five years, exiting at the entry multiple. That clears a 15% hurdle but not a 20% one, and 60.3% of the equity gain depends on a margin recovery that has to be underwritten in diligence. Recommendation: advance, but do not pay above $20.80.

| Metric | Base case | Downside | Upside |
|---|---|---|---|
| FY2031E Adj. EBITDA | $1,048m | $801m | $1,112m |
| Exit multiple | 10.25x | 9.25x | 10.25x |
| Sponsor IRR | 15.8% | 4.2% | 17.9% |
| MOIC | 2.09x | 1.23x | 2.28x |
| Net debt / EBITDA at exit | 1.3x | 2.4x | 1.1x |

*Downside: 1% annual growth, margin flat at the LTM 13.7%, exit 1.0x below entry. Upside: margin returns to the FY2024 peak of 17.5% by FY2031. Each case is a full re-run of the Excel model.*

## Investment thesis

- **Cash generative, under-levered today.** FY2023–25 free cash flow (CFO − capex) was $784m, $665m and $483m. Net debt was only 1.4x Adj. EBITDA at FY2025, and Mattel spent $1,000m on buybacks in FY2024–25, which is debt capacity a sponsor can use.
- **Asset-light, low capex.** Capex ran 1.6–2.9% of sales over FY2023–LTM, so under the base assumptions about 45.8% of projected Adj. EBITDA turns into levered FCF after interest and tax.
- **Margin recovery is achievable but not heroic.** Adj. EBITDA margin was 17.5% in FY2024 and is 13.7% LTM, hit by higher A&P and cost pressure. The base case assumes it recovers to 16.5% by FY2031, still below the FY2024 peak, on sales growth of only 2–3% a year.
- **Durable owned IP** (Barbie, Hot Wheels, Fisher-Price, American Girl, UNO) supports licensing and entertainment optionality that the base case does not count.

## Value creation bridge

Equity grows from $4.48bn to $9.35bn. **EBITDA growth contributes $2,938m (60.3%)** and **debt paydown and cash build contribute $2,115m (43.4%)**. **Multiple expansion contributes $0m** because the exit is held at the entry multiple. Fees cost $183m. Leverage falls from 5.0x to 1.6x as the 100% cash sweep retires 92.6% of the Term Loan B.

![value_creation_bridge](charts/value_creation_bridge.png)

## Key risks & mitigants

- **Paying a control premium for a multiple the market won't pay.** Entry is 10.3x against 8.4x today. If the exit happens 1.0x lower, IRR falls to 13.1%. Mitigant: at a 9.75x entry (~$19.48/share) with a 9.75x exit, IRR is 16.6%.
- **Margin execution.** Tariffs on imported product, freight and A&P intensity could keep margins near the LTM level; the downside case returns only 4.2%. Diligence: sourcing footprint, price elasticity, cost-program run-rate.
- **Seasonality and liquidity.** About 65.5% of FY2025 sales fell in H2, and working capital peaks in Q3. The model assumes an undrawn ABL revolver and closes on the Q3 balance sheet (seasonal cash low).
- **Retailer concentration and hit-driven demand.** Sales are concentrated in a few large mass retailers, and entertainment-driven spikes (e.g., film tie-ins) are hard to repeat.
- **Rates and leverage.** Year-1 EBITDA/cash interest is 2.8x. Leverage from 4.0x to 6.0x moves IRR only between 14.7% and 17.4%, so returns come from operations, not financial engineering.
- **Shareholder approval.** The $20.80 offer is below the $22.48 52-week high, so holders may push back.

![returns_sensitivity_heatmap](charts/returns_sensitivity_heatmap.png)

## Transaction structure (assumptions)

Sources: Term Loan B $2,285m (3.0x, 7.25%, 1% amortization, 100% sweep), senior notes $1,523m (2.0x, 8.00% bullet), existing cash $541m, and sponsor equity $4,483m. Uses: equity purchase $6,014m (289.1mm diluted shares), refinancing existing debt $2,335m, fees $183m, and $300m minimum cash. The model uses a 23.0% cash tax rate. Interest is charged on beginning balances, so there are no circular references. All projections (FY2027E–FY2031E) are my assumptions, with the rationale for each on the Assumptions tab. They are not company guidance.

## Data sources

- SEC EDGAR XBRL companyfacts API, Mattel CIK 0000063276 (https://data.sec.gov/api/xbrl/companyfacts/CIK0000063276.json), fetched 11/10/2026. Filings: 10-K FY2023 (0001628280-24-011371), 10-K FY2024 (0001628280-25-007887), 10-K FY2025 (0001628280-26-010716), 10-Q Q3 2026 (0001628280-26-071218).
- LTM Sep-26 = FY2025 + 9M 2026 − 9M 2025. Shares outstanding: 285.5mm (10-Q cover, 10/26/2026). Net debt is taken from the 9/30/2026 balance sheet.
- Share price $16.00 (close 11/10/2026) and 52-week high $22.48 come from the Yahoo Finance chart API (query1.finance.yahoo.com/v8/finance/chart/MAT).
- Adj. EBITDA = reported operating income + D&A + share-based compensation. The model makes no other add-backs (restructuring, etc.), which is conservative compared with company-defined adjusted EBITDA.

## Repository

`model/Mattel_LBO_Model.xlsx` is the live-formula model (Cover, Historicals, Assumptions, Sources & Uses, Projections, Debt Schedule, Returns, Sensitivity, Leverage Calc). `charts/` holds the PNG charts, and `scripts/` rebuilds everything: `fetch_data.sh` → `extract_sec.py` → `build_model.py` → LibreOffice recalc → `run_scenarios.py` → `make_charts.py` → `write_memo.py`.
