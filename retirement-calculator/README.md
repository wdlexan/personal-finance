# BC Retirement & Estate Optimization Calculator (2026 tax rules)

A Canadian retirement and estate projection for a British Columbia resident. It comes as an Excel workbook and a browser dashboard that share one engine, plus a local importer for brokerage statements.

| File | What it is |
|---|---|
| `bc_retirement_calculator.xlsx` | Workbook built entirely from live formulas (no hard-coded results). Edit the yellow cells. |
| `index.html` | Interactive dashboard with no build step (Tailwind CSS, Chart.js, PapaParse and PDF.js from CDNs). Includes sliders, strategy switching, statement drag-and-drop and a Scenario Manager. |
| `generate_calculator.py` | Python/openpyxl script that writes the workbook. |
| `parse_statements.py` | Local pandas/pdfplumber importer. It totals `.csv`/`.pdf` exports in `statements/` by account type and writes `data/balances.json`. |
| `.gitignore` | Keeps `statements/`, `data/`, `*.csv`, `*.pdf` and `scenarios.json` out of git. |

> Planning estimates only, not tax or financial advice. Check the results against your CRA notices, your My Service Canada account and your accountant before acting.

## Quick start

```bash
pip install openpyxl pandas pdfplumber

# 1. Placeholder balances (the committed workbook)
python generate_calculator.py                       # -> bc_retirement_calculator.xlsx

# 2. Your real balances
mkdir -p statements && cp ~/Downloads/*holdings*.csv statements/
python parse_statements.py --fx 1.38 --generate     # -> data/balances.json + data/bc_retirement_calculator.xlsx
#   or: python generate_calculator.py --balances data/balances.json

# 3. Web dashboard: open the file (internet is needed for the CDNs only)
open index.html
```

When you pass a balances file, the generator writes to `data/` by default. That folder is git-ignored, so a workbook with your real numbers is never committed by accident. The committed workbook was recalculated in LibreOffice: 32,939 formulas, with zero `#REF!`, `#VALUE!` or `#NAME?` errors.

## Workbook tabs

| Tab | Contents |
|---|---|
| **Dashboard** | All inputs (blue on yellow), including the **strategy selector**, **spending target** and **meltdown ceiling**. Key results for the selected strategy, and a chart of liquid portfolio, net worth and net after-tax estate. |
| **Projection_Schedule** | One row per year from 56 to 95 for the selected strategy: Age, Year, After-Tax Spending Need, CPP, OAS, Net Rental Income, Corporate Dividends/CDA, RRSP/RRIF, Non-Reg and TFSA withdrawals, Non-Reg Dividends, TFSA contributions (including sweeps), Gross Taxable Income, Federal Tax, BC Tax, OAS Clawback, Total Tax, Effective Tax Rate, Surplus/(Shortfall), Liquid Portfolio, Real Estate Equity, Net Worth, Estate Tax at Death and **Net After-Tax Estate**. |
| **Scenario_Comparison** | **Standard vs. RRSP Meltdown vs. Custom** side by side: depletion age, lifetime taxes, lifetime OAS clawback, **clawback avoided vs. Standard**, RRSP left over, estate tax and **net after-tax estate**. Also a by-age table and chart. |
| **Tax_Rates_2026** | Brackets, credits, dividend gross-ups and credits, OAS recovery tax, estate (deemed-disposition) rates, CPP/OAS factors and the CRA RRIF table. |
| **Calc_Standard / Calc_Meltdown / Calc_Custom** | The same engine three times. Only cell A3 (the strategy number) differs. Row 3 holds each strategy's CPP/OAS ages, RRIF conversion age and priority ranks. |
| **Instructions** | How to use the workbook, plus spending-scrollbar options (a no-code Form Control or a VBA macro). |
| **Lists** (hidden) | Lists for the drop-downs. |

Every input and constant is a named range (`in_Spend`, `in_Melt_Ceiling`, `tx_OAS_Thr`, `tx_Top_Rate`, and so on).

**Spending control in Excel.** The spending cell has a $50,000 to $300,000 drop-down in $2,500 steps. For a scrollbar, Developer > Insert > Scroll Bar (Min 0, Max 100, Cell link `Lists!$C$2`) with `=Lists!C3` in the spending cell, or run the `AddSpendingScrollbar` macro on the Instructions tab.

**Meltdown ceiling.** The drop-down offers **$95,323** (OAS clawback threshold) and **$115,648** (top of BC's 10.5% bracket). You can also type any amount.

## Drawdown strategies

Mandatory RRIF minimums, CPP, OAS, net rent and non-registered dividends come first in every strategy. The strategy decides how the rest of the spending gap is filled, and from which of **five buckets**: Corporate **CDA** (tax-free capital dividends), **corporate taxable dividends** (eligible/non-eligible split), **non-registered**, **RRSP/RRIF** and **TFSA**.

| | Standard Drawdown | RRSP Meltdown | Custom |
|---|---|---|---|
| Order | Non-reg, then CDA, then corp dividends, then RRSP/RRIF, then TFSA last | Non-reg, then CDA, then RRSP/RRIF, then corp dividends, then TFSA | Your ranks 1 to 5 |
| CPP / OAS start | Sliders (60–70 / 65–70) | Deferred to **70** (toggle) | Sliders |
| RRSP to RRIF | Age 71, or at retirement if chosen | At the **meltdown start age (65)**, unlocking the $2,000 federal / $1,000 BC pension credit and 50% pension splitting | Same as Standard |
| Extra RRIF draw | None | Each year it draws up to the **ceiling**: `(ceiling × CPI index − other net income) ÷ (1 − split %)`, so your own net income lands on the ceiling. It covers spending first, and surplus after-tax cash sweeps into **TFSA room, then non-registered** | None |

**Terminal estate value (every year)** assumes death on December 31 of that year. Net after-tax estate = net worth − estate tax, where estate tax is the sum of:

* RRSP/RRIF balance × **53.50%** (33% + 20.5% top rates, no spousal rollover)
* Unrealized non-registered gain × 50% inclusion × 53.50% = **26.75%**
* Corporate equity above the CDA wound up as dividends at top rates: eligible **36.54%**, non-eligible **48.89%**, blended by your eligible share. The CDA comes out tax-free.
* Rental property gain × 26.75%. **TFSA and the principal residence are 0%.**

These rates are computed from the bracket and dividend-credit tables, not typed in.

## Web dashboard

* **Sliders:** spending ($50k to $300k by $2,500), **meltdown ceiling** (presets $95,323 and $115,648), return (2% to 10%), inflation, CPP age 60–70 and OAS age 65–70. There are toggles for real/nominal dollars, pension splitting, and meltdown deferral of CPP/OAS.
* **Return slider:** moves all accounts together: RRSP = r, TFSA = r + 0.5%, non-reg appreciation = r − yield, corporation = r − 1.5% after corporate tax. To set each account separately, use **All inputs**.
* **Strategy switch** (Standard / RRSP Meltdown / Custom with 1–5 ranks). A **strategy comparison** chart and table show all three for the current inputs, matching the Scenario_Comparison tab.
* **Import statements:** drag in CSV/PDF exports. They are parsed **in the browser** with the same rules as `parse_statements.py`, and nothing is uploaded. You can correct any bucket, then **Apply to inputs**. The USD to CAD rate is editable.
* **Scenario Manager:** name and save any number of scenarios to `localStorage`, load or delete them, **export/import `scenarios.json`**, and **overlay any two** scenarios. The overlay shows net estate and liquid portfolio by age, plus bars for **Lifetime Taxes Paid**, **OAS Clawback Avoided** and **Net After-Tax Estate**, with a B − A column.

## Statement importer

`parse_statements.py` (and the browser import) detects columns by name rather than fixed layouts:

| Source | What is read |
|---|---|
| Wealthsimple holdings CSV | Account Type, Market Value + Market Value Currency, Book Value (CAD). Activity CSVs have no balances and are skipped. |
| TD WebBroker holdings CSV | Market Value, Book Cost. The account type comes from the lines above the table or the file name (`td_tfsa_holdings.csv`), and "Total" rows are skipped. |
| IBKR activity/portfolio CSV | Account Information (type, base currency), Net Asset Value total, Open Positions cost basis. Cash counts as its own cost base. |
| Quicken net worth CSV | Account, Balance. Property goes to the principal residence or rental (by name), a rental mortgage to the rental, and a home mortgage/HELOC reduces home equity. |
| PDF statements | Account headings plus "Total market value" / "Total book cost" lines. Results are marked **review**. |

Account labels are classified as RRSP/RRIF (incl. LIRA, LIF, spousal), TFSA, Non-Registered, Corporate/HoldCo, Real Estate or Mortgage, with a warning flag when the bucket is a guess. USD is converted with `--fx`. Non-registered holdings without a book value assume ACB = market value, and the importer says so. CDA balances aren't on brokerage statements, so enter that one yourself.

## How each year is calculated

All engine maths runs in nominal dollars. Real display divides flows by the start-of-year CPI factor and balances by the end-of-year factor.

1. **Indexation:** federal thresholds and credits index with CPI after 2026. BC thresholds are frozen 2027–2030, then index from 2031.
2. **CPP:** `monthly × 12 × (1 + months from 65 × (−0.6% early / +0.7% late))`. **OAS:** `× (1 + months deferred × 0.6%)`, plus 10% from 75. Both index with CPI.
3. **RRIF minimum** on the January 1 balance: `1/(90 − age)` before 71, then the CRA table (5.28% at 71 up to 20% at 95+). The meltdown target replaces the minimum when it is larger.
4. **Discretionary withdrawal `W`** fills the gap in priority order, with each bucket giving `MIN(available, W − higher-priority availability)`. Non-registered gains (1 − ACB/MV) are 50% taxable.
5. **Gross-up solve.** Tax depends on `W` and `W` must cover the tax, so the engine finds the `W` where guaranteed cash + W − tax = spending. It uses one fixed-point step plus secant steps, **8 evaluations** laid out as columns, with no circular references. Across 85,374 test years (spending × CPP age × splitting × ceiling × strategy) the leftover gap was under $1.
6. **Tax:** progressive `SUMPRODUCT` brackets, BPA (federal phase-down to $14,829), age amounts with a 15% phase-out, pension credits, dividend gross-ups and credits, and the OAS recovery tax (15% over $95,323, deducted at line 23500). Pension splitting prices the spouse's extra tax.
7. **Surplus** goes to TFSA room, then non-registered. A **shortfall** means every bucket is empty, and the first such year is the depletion age.
8. **Real estate:** a rental sale or downsizing happens on January 1 of the trigger year. 50% of the rental gain is taxable, and proceeds go to the non-registered account.

## 2026 tax tables (Tax_Rates_2026)

| | Federal | BC |
|---|---|---|
| Brackets | 14.0% to $58,523 · 20.5% to $117,045 · 26.0% to $181,440 · 29.0% to $258,482 · 33.0% over | 5.60% to $50,363 · 7.70% to $100,728 · 10.50% to $115,648 · 12.29% to $140,430 · 14.70% to $190,405 · 16.80% to $265,545 · 20.50% over |
| Basic personal amount | $16,452 (floor $14,829 at high income, assumed) | $13,216 |
| Age amount (65+) | $9,208 (assumed), reduced above $46,432 | $5,927, reduced above $44,119 |
| Pension credit | $2,000 | $1,000 |
| Dividend tax credit (eligible / non-eligible) | 15.0198% / 9.0301% | 12.0% / 1.96% |

Gross-ups are 38% (eligible) and 15% (non-eligible). OAS clawback is 15% above $95,323 and fully clawed back at about $155,320 (ages 65–74) or $161,320 (75+).

## Verification

The JavaScript engine in `index.html` (between `ENGINE-START` and `ENGINE-END`) was checked against the LibreOffice-recalculated workbook in four scenarios. The key engine columns (income, withdrawals, tax, clawback, balances, estate) and every Scenario_Comparison metric matched to the cent in all three strategy sheets: the defaults; a $250k, retire-at-60, TFSA-first, custom case in nominal dollars; a meltdown case with a large RRSP; and a $115,648-ceiling meltdown starting at 66 with no deferral or splitting. The browser importer and `parse_statements.py` gave identical totals on the same sample Wealthsimple, TD, IBKR, Quicken and PDF files.

## Simplifications

* Before retirement, employment income is assumed to cover living costs. Taxes shown for those years ignore your salary.
* The meltdown ceiling is tested against guaranteed income plus the RRIF draw. Discretionary dividends or gains taken later that year can push income above it.
* Corporate return is entered after corporate tax. RDTOH, GRIP and the passive-income grind are not modelled, and the CDA does not grow.
* The estate calculation assumes no spousal rollover, probate fees, executor costs or capital losses. The spouse's own CPP, OAS and assets are not modelled. "Spouse other income" only sets their tax rate on split income.
* Not modelled: the BC low-income reduction, AMT, survivor benefits, TFSA carry-forward room and CCA recapture.
