# BC Retirement Calculator (2026 tax rules)

A Canadian retirement projection for a British Columbia resident, delivered two ways that share one engine:

| File | What it is |
|---|---|
| `bc_retirement_calculator.xlsx` | Excel workbook driven entirely by live formulas (no hard-coded results). Open it and edit the yellow cells. |
| `index.html` | Zero-build interactive dashboard (Tailwind CSS + Chart.js from CDN). Open it in a browser and move the sliders. |
| `generate_calculator.py` | Python/openpyxl script that writes the workbook. |

> Planning estimates only, not tax or financial advice. Check the figures against your own CRA notices, My Service Canada account and your accountant before acting.

## Quick start

```bash
# Spreadsheet: just open it
open bc_retirement_calculator.xlsx           # Excel, Numbers or LibreOffice

# Web dashboard: open the file directly (it needs internet for the two CDNs)
open index.html

# Regenerate the workbook after editing the script
pip install openpyxl
python generate_calculator.py                # writes bc_retirement_calculator.xlsx
python generate_calculator.py my_copy.xlsx   # or a custom path
```

The workbook is saved with "recalculate on open", so Excel computes every formula on load. The copy in this folder was also recalculated in LibreOffice (10,461 formulas, zero `#REF!`, `#VALUE!` or `#NAME?` errors), so previews show values too.

## Workbook tabs

| Tab | Contents |
|---|---|
| **Dashboard** | All inputs (blue text on yellow), key results (depletion age, balances, lifetime tax and clawback) and a line chart of liquid portfolio vs. net worth from age 56 to 95. |
| **Projection_Schedule** | One row per year: Age, Year, After-Tax Spending Need, CPP, OAS, Net Rental Income, Corporate Dividends/CDA, RRSP/RRIF Withdrawal, Non-Reg Withdrawal, Non-Reg Dividends, TFSA Withdrawal, Gross Taxable Income, Federal Tax, BC Tax, OAS Clawback, Total Tax, Effective Tax Rate, Surplus/(Shortfall), Total Liquid Portfolio Balance, Total Real Estate Equity, Combined Net Worth. |
| **Tax_Rates_2026** | Federal and BC brackets, credits, dividend gross-ups and tax credits, OAS recovery tax, CPP/OAS adjustment factors, RRIF minimum table. |
| **Calc_Engine** | Every intermediate step, one row per year, in nominal dollars. |
| **Instructions** | How to use it, plus the scrollbar options below. |
| **Lists** (hidden) | The $50,000 to $300,000 step list and the scrollbar helper cell. |

Every input and tax constant is a named range (`in_Spend`, `in_RRSP_Ret`, `tx_OAS_Thr`, `tx_Fed_Thr`, and so on), so formulas read like the rules they implement.

### Spending-target control in Excel

* **Step selector:** the spending cell has a Data Validation drop-down from $50,000 to $300,000 in $2,500 steps. You can also type any amount.
* **Scrollbar, no code:** Developer > Insert > Form Controls > Scroll Bar. Set Min 0, Max 100, Incremental change 1 and Cell link `Lists!$C$2`, then put `=Lists!C3` in the spending cell. A form-control scrollbar can't go past 30,000, so it drives a 0 to 100 step counter instead.
* **Scrollbar, macro:** save as `.xlsm`, open the VBA editor (Alt+F11), paste the macro from the Instructions tab and run `AddSpendingScrollbar`. Moving the bar writes `50,000 + 2,500 × step` into the spending cell, which stays a plain input.

## Inputs and defaults

| Group | Inputs (default) |
|---|---|
| Timeline | Current age **56**, retirement **65**, projection 40 years (to **95**), first year 2026, CPI **2.2%**, display **Real** (today's dollars) or **Nominal** |
| Spending | After-tax target **$120,000** in today's dollars, indexed with CPI from retirement |
| RRSP/RRIF | $950,000, **6.0%** return, $15,000/yr contributions until retirement, optional early RRIF conversion |
| TFSA | $109,000, **6.5%** return, **$7,000** new room per year (indexed) |
| Non-registered | $400,000 market value, $260,000 ACB, 2.5% eligible-dividend yield + 3.5% appreciation |
| HoldCo / Professional Corp | $1.5M retained investments, $150,000 CDA, 4.5% after-corporate-tax return, 40% eligible / 60% non-eligible dividends, optional annual draw cap |
| Real estate | Home $1.6M (+3%/yr, exempt), optional downsizing age and % released. Rental $850,000 (ACB $550,000, mortgage $250,000, $12,000/yr principal), $22,000 net rental cash flow, sold at **75** with 5% selling costs |
| Pensions | CPP **$1,433**/month at 65, start 60 to 70. OAS **$742.31**/month at 65, start 65 to 70 |
| Spouse | Pension splitting **on**, 50% of eligible RRIF income, spouse's other income $25,000 |
| Priority | Corp CDA/dividends **1**, Non-registered **2**, RRSP/RRIF **3**, TFSA **4** |

The balances, real estate and spouse defaults are placeholders. Replace them with your own numbers.

## How each year is calculated

All engine math is in nominal dollars. Real display divides flows by the start-of-year CPI factor and balances by the end-of-year factor.

1. **Indexation.** Factor `f = (1 + CPI)^year#`. Federal thresholds and credits index with CPI after 2026. BC thresholds and credits are frozen for 2027 to 2030 and index with CPI from 2031.
2. **Guaranteed cash** is taken first:
   * **CPP:** `monthly × 12 × (1 + months from 65 × (−0.6% if early, +0.7% if late)) × f`, so −36% at 60 and +42% at 70.
   * **OAS:** `monthly × 12 × (1 + months deferred × 0.6%) × f`, up to +36% at 70, plus 10% from age 75.
   * **Net rental income** (rent minus strata, property tax, insurance, maintenance and mortgage interest) is taxable. Mortgage principal is a cash outflow with no deduction.
   * **Mandatory RRIF minimum** on the January 1 balance: `1/(90 − age)` under 71 (only if you choose early conversion), then the CRA schedule from 5.28% at 71 to 20.00% at 95 and over. Conversion is automatic at 71.
   * **Non-registered dividends** (taxed as eligible dividends).
3. **Discretionary withdrawal `W`** fills the rest of the target in your priority order. Each bucket gives `MIN(available, W − what the higher-priority buckets can supply)`:
   * **Corporation:** CDA first (tax-free capital dividends), then taxable dividends split eligible / non-eligible.
   * **Non-registered:** the gain share `1 − ACB/MV` of each withdrawal is a capital gain, 50% taxable. ACB is reduced pro rata.
   * **RRSP/RRIF** above the minimum is fully taxable.
   * **TFSA** is tax-free.
4. **Gross-up solve.** Tax depends on `W` and `W` depends on tax, so the engine finds the `W` where *guaranteed cash + W − tax = spending need*. It takes one fixed-point step and then secant steps, **8 evaluations in total**. Each is laid out in its own block of columns (`Solve #1` to `#8` on Calc_Engine), so there are no circular references. Tax is piecewise linear in `W`, so the secant lands on the exact answer once two guesses fall on the same linear segment. Across 112,716 test years (every spending step × CPP/OAS ages × splitting × three priority orders) the leftover gap was under $1.
5. **Surplus** (when the minimums already cover spending) goes to the TFSA up to that year's room, and the rest to the non-registered account. **Shortfall** means every bucket is empty. The first such year is the *portfolio depletion age*.
6. **Timing:** withdrawals and deposits happen on January 1, and the remainder earns the full year's return. Before retirement, RRSP contributions and full TFSA room are added each year from employment income.
7. **Real-estate events** happen on January 1 of the trigger year. On the rental sale, the net price minus ACB is a capital gain (50% inclusion, added to that year's income), and the proceeds after mortgage go to the non-registered account as new ACB. Downsizing releases the chosen share of home equity tax-free, under the principal residence exemption.

## Tax engine (Tax_Rates_2026)

Progressive tax uses one `SUMPRODUCT` per jurisdiction:

```
=SUMPRODUCT((TI > tx_Fed_Thr*idx) * (TI - tx_Fed_Thr*idx) * tx_Fed_dRate)
```

`tx_Fed_dRate` is each bracket's step up in marginal rate and `idx` is that year's indexation factor.

| | Federal 2026 | BC 2026 |
|---|---|---|
| Brackets | 14.0% to $58,523 · 20.5% to $117,045 · 26.0% to $181,440 · 29.0% to $258,482 · 33.0% over | 5.60% to $50,363 · 7.70% to $100,728 · 10.50% to $115,648 · 12.29% to $140,430 · 14.70% to $190,405 · 16.80% to $265,545 · 20.50% over |
| Basic personal amount | $16,452 at 14%. Assumed to phase down to $14,829 between $181,440 and $258,482 | $13,216 at 5.60% |
| Age amount (65+) | $9,208 (assumed), reduced 15% above $46,432 | $5,927, reduced 15% above $44,119 |
| Pension income credit (65+, RRIF income) | $2,000 | $1,000 |
| Eligible dividends (38% gross-up) | DTC 15.0198% of grossed-up amount | 12.0% |
| Non-eligible dividends (15% gross-up) | DTC 9.0301% | 1.96% |

**OAS recovery tax:** `MIN(OAS, 15% × (net income − $95,323 × idx))`. Net income includes grossed-up dividends and taxable capital gains. The clawback is then deducted (line 23500), so taxable income = net income − clawback and the clawback is not taxed again. OAS is fully clawed back around $155k (ages 65 to 74) and $161k (75 and over).

**Pension splitting:** from 65, once the RRSP is a RRIF (age 71, or earlier if you choose early conversion), up to 50% of RRIF withdrawals move to the spouse. Household tax = your tax + clawback + (spouse's tax with the split − spouse's tax without it). Both of you claim the pension credit on your share.

The effective tax rate is total tax (including the clawback and the spouse's extra tax) divided by gross taxable income (your net income plus the split amount).

## The web dashboard

`index.html` contains a line-for-line JavaScript port of Calc_Engine (`runProjection`, between the `ENGINE-START` and `ENGINE-END` markers). It was checked against the LibreOffice-recalculated workbook in three scenarios: the defaults; a $250k, retire-at-60, TFSA-first, CPP-at-60/OAS-at-70, no-splitting, downsizing, nominal-dollar case; and a lean corp/RRSP case. Every cell in the schedule matched to the cent, and so did the depletion ages.

* **Sliders:** after-tax spending ($50,000 to $300,000 by $2,500), portfolio return, inflation, CPP start age (60 to 70) and OAS start age (65 to 70; the slider runs 60 to 70 but values under 65 are treated as 65).
* **Return slider:** moves all accounts together and keeps the default spreads: RRSP = r, TFSA = r + 0.5%, non-registered appreciation = r − dividend yield, corporation = r − 1.5% after corporate tax. To set each one separately, use **All inputs**.
* **Toggles:** today's dollars or nominal dollars, and pension splitting.
* **All inputs:** every Dashboard input from the workbook.

## Simplifications and limitations

* Before retirement the model assumes employment income pays living costs. Taxes shown for those years cover only investment, rental and pension income, without your salary's marginal rate.
* The corporate return is entered after corporate tax. RDTOH, GRIP, the small-business deduction and the passive-income grind are not modelled. Eligible dividends assume enough GRIP.
* The CDA does not grow (e.g. from future corporate capital gains). Change the input if you expect additions.
* The spouse's own CPP, OAS, assets and clawback are not modelled. "Spouse other income" only sets the spouse's marginal rate on split income.
* Not modelled: the BC low-income tax reduction, AMT, CPP enhancement detail, survivor benefits, unused TFSA carry-forward room, capital losses, CCA recapture on the rental, US-situs or foreign assets, and provincial health premiums.
* The federal BPA floor ($14,829) and the federal age amount ($9,208) are 2025 values indexed 2.0%. The other 2026 figures are the ones given in the brief.
* RRIF minimums use your age (no younger-spouse election).
