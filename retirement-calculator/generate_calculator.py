#!/usr/bin/env python3
"""
generate_calculator.py
======================

Builds ``bc_retirement_calculator.xlsx``: a British Columbia (Canada) retirement and
estate projection workbook driven entirely by live Excel formulas.

Nothing calculated is hard-coded. Python only writes *inputs*, *tax-table constants*
and *formula strings*; Excel (or LibreOffice) does the maths when the file is opened,
so every number updates as soon as an input changes.

Tabs
----
Dashboard            Inputs (blue text / yellow fill), key results for the selected
                     strategy, embedded chart.
Projection_Schedule  Year-by-year results for the selected strategy, age 56 -> 95.
Scenario_Comparison  Standard Drawdown vs. RRSP Meltdown vs. Custom, side by side:
                     lifetime tax, OAS clawback avoided, net after-tax estate by age.
Tax_Rates_2026       2026 federal + BC brackets, credits, dividend gross-ups/DTCs,
                     OAS recovery tax, estate (deemed-disposition) rates, CPP/OAS
                     factors and the CRA RRIF minimum table.
Calc_Standard        The cash-flow / tax engine, one row per year, run three times
Calc_Meltdown        (one sheet per strategy, identical formulas, only the strategy
Calc_Custom          number in cell A3 differs).
Instructions         How to use the workbook + optional spending scrollbar macro.
Lists (hidden)       Step lists for the drop-downs.

Each engine solves the "gross-up" problem (how much must I withdraw so that what is
left after tax equals my spending target?) with an eight-step secant iteration laid
out in columns, so the workbook needs no circular references.

The same engine is implemented line-for-line in ``index.html`` (``runProjection``).

Usage
-----
    pip install openpyxl
    python generate_calculator.py                       # placeholder balances -> ./bc_retirement_calculator.xlsx
    python parse_statements.py                          # reads statements/ -> data/balances.json
    python generate_calculator.py --balances data/balances.json
                                                        # your balances -> data/bc_retirement_calculator.xlsx
When a balances file is used the workbook is written to ``data/`` by default, which is
git-ignored, so a copy with your real numbers is never committed by accident.
"""

import argparse
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).resolve().parent
SNAPSHOT = HERE / "data" / "portfolio_snapshot.json"      # auto-loaded when present (git-ignored)

# --------------------------------------------------------------------------------------
# Styling helpers
# --------------------------------------------------------------------------------------
FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=16, bold=True, color="1F3864")
F_SECTION = Font(name=FONT, size=11, bold=True, color="FFFFFF")
F_INPUT = Font(name=FONT, size=10, color="0000FF")          # blue = hard-coded input
F_INPUT_BIG = Font(name=FONT, size=12, bold=True, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")            # green = link to other sheet
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")
F_HEADER = Font(name=FONT, size=10, bold=True, color="FFFFFF")

FILL_SECTION = PatternFill("solid", fgColor="1F3864")
FILL_HEADER = PatternFill("solid", fgColor="2F5597")
FILL_INPUT = PatternFill("solid", fgColor="FFFF00")          # yellow = key assumption
FILL_KPI = PatternFill("solid", fgColor="E2EFDA")
FILL_BAND = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_CUR = '$#,##0;($#,##0);"-"'
FMT_CUR2 = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%;(0.0%);"-"'
FMT_PCT2 = '0.00%'
FMT_PCT4 = '0.0000%'
FMT_INT = '0'
FMT_YEAR = '0'


def set_name(wb, name, sheet, ref):
    """Create a workbook-scoped defined name, e.g. in_CurAge -> Dashboard!$B$6."""
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{sheet}'!{ref}")


def section(ws, row, text, width=4, col=1):
    ws.cell(row=row, column=col, value=text).font = F_SECTION
    for c in range(col, col + width):
        ws.cell(row=row, column=c).fill = FILL_SECTION


def header_row(ws, row, headers, col=1, height=None):
    for j, h in enumerate(headers):
        c = ws.cell(row=row, column=col + j, value=h)
        c.font, c.fill = F_HEADER, FILL_HEADER
        c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    if height:
        ws.row_dimensions[row].height = height


# --------------------------------------------------------------------------------------
# 1. Inputs (Dashboard). Every input becomes a defined name "in_<key>".
#    (key, label, default, number format, note)
# --------------------------------------------------------------------------------------
STRATEGIES = ["Standard", "RRSP Meltdown", "Custom"]

INPUTS = [
    ("SECTION", "Demographics & Timeline"),
    ("CurAge", "Current age", 56, FMT_INT, "Projection runs 40 years from this age (56 -> 95)."),
    ("RetAge", "Target retirement age", 65, FMT_INT, "Spending target starts this year; contributions stop."),
    ("StartYear", "First projection year", 2026, FMT_YEAR, "Tax tables are 2026; later years are indexed."),
    ("Infl", "General inflation (CPI)", 0.022, FMT_PCT, "Indexes spending, CPP/OAS, rent, TFSA room, federal brackets."),
    ("DisplayMode", "Display dollars as", "Real", None, "Real = today's purchasing power; Nominal = future dollars."),
    ("SECTION", "Spending Target & Drawdown Strategy"),
    ("Spend", "Annual AFTER-TAX spending target (today's $)", 120000, FMT_CUR,
     "Drop-down $50,000-$300,000 in $2,500 steps, or link a scrollbar (Instructions tab)."),
    ("Strategy", "Drawdown strategy shown on Dashboard & schedule", "Standard", None,
     "Standard / RRSP Meltdown / Custom. Scenario_Comparison always shows all three."),
    ("SECTION", "RRSP Meltdown settings (used by the RRSP Meltdown strategy)"),
    ("Melt_Ceiling", "Meltdown target: taxable-income ceiling (2026 $)", 95323, FMT_CUR,
     "RRIF draws fill net income up to this level each year. 95,323 = OAS clawback threshold; 115,648 = top of BC 10.5% bracket. Indexed with CPI."),
    ("Melt_Start", "Meltdown start / RRIF conversion age", 65, FMT_INT,
     "Converting at 65 unlocks the pension credit and 50% pension splitting."),
    ("Melt_Defer", "Meltdown defers CPP & OAS to 70?", "Yes", None,
     "Creates a low-income window (65-69) to drain the RRSP at lower rates."),
    ("SECTION", "RRSP / RRIF"),
    ("RRSP_Bal", "RRSP starting balance", 950000, FMT_CUR, ""),
    ("RRSP_Ret", "RRSP/RRIF expected annual return", 0.06, FMT_PCT, ""),
    ("RRSP_Contrib", "Annual RRSP contribution until retirement", 15000, FMT_CUR, "Flat nominal amount, funded from employment income."),
    ("EarlyRRIF", "Standard/Custom: convert to RRIF at retirement?", "No", None,
     "Yes = RRIF minimums from retirement (1/(90-age) before 71). Otherwise conversion is automatic at 71."),
    ("SECTION", "TFSA"),
    ("TFSA_Bal", "TFSA starting balance", 109000, FMT_CUR, ""),
    ("TFSA_Ret", "TFSA expected annual return", 0.065, FMT_PCT, ""),
    ("TFSA_Room", "Annual new TFSA room (today's $, indexed)", 7000, FMT_CUR,
     "Contributed in full each working year; in retirement, surplus after-tax cash sweeps into the room first."),
    ("SECTION", "Non-Registered Account"),
    ("NR_MV", "Non-registered market value", 400000, FMT_CUR, ""),
    ("NR_ACB", "Non-registered adjusted cost base (ACB)", 260000, FMT_CUR, "Gain share of each withdrawal = 1 - ACB/MV; 50% of gain is taxable."),
    ("NR_Yield", "Dividend yield (eligible Canadian dividends)", 0.025, FMT_PCT, "Paid out as cash every year and taxed as eligible dividends."),
    ("NR_Appr", "Capital appreciation", 0.035, FMT_PCT, "Total return = yield + appreciation (default 6.0%)."),
    ("SECTION", "Medical Professional Corp / HoldCo"),
    ("Corp_Bal", "Corporate retained investment balance", 1500000, FMT_CUR, ""),
    ("Corp_CDA", "Capital Dividend Account (CDA) balance", 150000, FMT_CUR, "Tax-free capital dividends; its own bucket in the priority order."),
    ("Corp_Ret", "Corporate after-tax investment return", 0.045, FMT_PCT, "Net of corporate passive-income tax / RDTOH (simplified)."),
    ("Corp_Elig", "Share of taxable dividends that are ELIGIBLE", 0.40, FMT_PCT,
     "Eligible: 38% gross-up. Remainder is NON-ELIGIBLE: 15% gross-up. Also used for the wind-up at death."),
    ("Corp_Cap", "Max annual taxable corporate dividend (today's $; 0 = no cap)", 0, FMT_CUR,
     "Caps the taxable-dividend bucket each year so other buckets take over."),
    ("SECTION", "Real Estate"),
    ("PR_Val", "Principal residence market value (net of any home mortgage)", 1600000, FMT_CUR, "Exempt from capital gains tax."),
    ("PR_Appr", "Principal residence appreciation", 0.03, FMT_PCT, ""),
    ("PR_DownAge", "Downsizing age (0 = never)", 0, FMT_INT, "Releases equity tax-free into the non-registered account."),
    ("PR_DownPct", "Share of home value released when downsizing", 0.30, FMT_PCT, ""),
    ("Rent_Val", "Rental / investment property market value", 850000, FMT_CUR, ""),
    ("Rent_ACB", "Rental property ACB (purchase + improvements)", 550000, FMT_CUR, ""),
    ("Rent_Mort", "Rental mortgage balance", 250000, FMT_CUR, ""),
    ("Rent_Principal", "Annual mortgage PRINCIPAL repayment", 12000, FMT_CUR, "Cash outflow, not tax-deductible."),
    ("Rent_Net", "Net annual rental cash flow (today's $)", 22000, FMT_CUR,
     "Gross rent - strata - property tax - insurance - maintenance - mortgage INTEREST. Taxable."),
    ("Rent_Appr", "Rental property appreciation", 0.03, FMT_PCT, ""),
    ("Rent_SaleAge", "Rental property sale age (0 = never)", 75, FMT_INT, "Sold on Jan 1 of that year; 50% of the gain is taxable."),
    ("SellCost", "Selling costs (% of sale price)", 0.05, FMT_PCT, ""),
    ("SECTION", "Government Pensions"),
    ("CPP_Mo", "CPP monthly benefit at 65 (today's $)", 1433, FMT_CUR2, "User figure ($1,433). Use your My Service Canada estimate."),
    ("CPP_Start", "CPP start age (60-70), Standard/Custom", 65, FMT_INT, "-0.6%/month before 65 (-36% at 60), +0.7%/month after (+42% at 70)."),
    ("OAS_Mo", "OAS monthly benefit at 65 (today's $)", 742.31, FMT_CUR2, "+10% automatically from age 75."),
    ("OAS_Start", "OAS start age (65-70), Standard/Custom", 65, FMT_INT, "+0.6%/month deferral (+36% at 70)."),
    ("SECTION", "Spouse & Pension Splitting"),
    ("Split", "Split eligible RRIF income with spouse (65+)?", "Yes", None, "Requires RRIF status."),
    ("SplitPct", "Share of eligible RRIF income split to spouse (max 50%)", 0.50, FMT_PCT, ""),
    ("Spouse_Inc", "Spouse's other taxable income (today's $)", 25000, FMT_CUR,
     "Used only to price the extra tax the spouse pays on split income."),
    ("SECTION", "Custom Priority Order (1 = drawn first; used by the Custom strategy)"),
    ("Pri_CDA", "Corporate CDA (tax-free capital dividends)", 1, FMT_INT, "Each bucket needs a unique rank 1-5."),
    ("Pri_Div", "Corporate taxable dividends", 2, FMT_INT, ""),
    ("Pri_NR", "Non-registered", 3, FMT_INT, ""),
    ("Pri_RRSP", "RRSP / RRIF (above the minimum)", 4, FMT_INT, ""),
    ("Pri_TFSA", "TFSA", 5, FMT_INT, ""),
]
DEFAULTS = {i[0]: i[2] for i in INPUTS if i[0] != "SECTION"}

# Fixed priority orders for the two preset strategies (1 = drawn first).
#                 NR  CDA DIV RRSP TFSA
STANDARD_ORDER = (1, 2, 3, 4, 5)     # Non-reg -> Corp (CDA, then dividends) -> RRSP/RRIF -> TFSA last
MELTDOWN_ORDER = (1, 2, 4, 3, 5)     # Non-reg -> CDA -> RRSP/RRIF -> taxable dividends -> TFSA last

# --------------------------------------------------------------------------------------
# 2. Tax constants (Tax_Rates_2026). (key, label, value, format, source/note)
# --------------------------------------------------------------------------------------
TAX_CONSTS = [
    ("TaxYear", "Base tax year", 2026, FMT_YEAR, "Brackets below are 2026 values."),
    ("BC_Pause_End", "BC indexation paused through year", 2030, FMT_YEAR,
     "BC froze bracket/credit indexation 2027-2030; indexing resumes 2031 (assumed at CPI)."),
    ("Fed_BPA_Max", "Federal Basic Personal Amount (max)", 16452, FMT_CUR, "User-supplied 2026 figure."),
    ("Fed_BPA_Min", "Federal BPA floor for high incomes", 14829, FMT_CUR,
     "Assumption: 2025 floor $14,538 indexed 2.0%. BPA phases down between 4th and 5th bracket thresholds."),
    ("Fed_CR", "Federal non-refundable credit rate", 0.14, FMT_PCT, "Lowest federal bracket rate (2026)."),
    ("Fed_Age_Amt", "Federal Age Amount (65+)", 9208, FMT_CUR, "Assumption: 2025 $9,028 indexed 2.0%."),
    ("Fed_Age_Thr", "Federal Age Amount phase-out threshold", 46432, FMT_CUR, "User figure (~$46,432)."),
    ("Age_Phase", "Age Amount phase-out rate", 0.15, FMT_PCT, "Reduced by 15% of net income above the threshold."),
    ("Fed_Pen", "Federal pension income amount", 2000, FMT_CUR, "Not indexed."),
    ("BC_BPA", "BC Basic Personal Amount", 13216, FMT_CUR, "User-supplied 2026 figure."),
    ("BC_CR", "BC non-refundable credit rate", 0.056, FMT_PCT, "Lowest BC bracket rate (2026)."),
    ("BC_Age_Amt", "BC Age Amount (65+)", 5927, FMT_CUR, "User figure."),
    ("BC_Age_Thr", "BC Age Amount phase-out threshold", 44119, FMT_CUR, "User figure."),
    ("BC_Pen", "BC pension income amount", 1000, FMT_CUR, "Not indexed."),
    ("GU_E", "Eligible dividend gross-up", 0.38, FMT_PCT, ""),
    ("GU_N", "Non-eligible dividend gross-up", 0.15, FMT_PCT, ""),
    ("Fed_DTC_E", "Federal DTC - eligible (of grossed-up)", 0.150198, FMT_PCT4, ""),
    ("Fed_DTC_N", "Federal DTC - non-eligible (of grossed-up)", 0.090301, FMT_PCT4, ""),
    ("BC_DTC_E", "BC DTC - eligible (of grossed-up)", 0.12, FMT_PCT4, ""),
    ("BC_DTC_N", "BC DTC - non-eligible (of grossed-up)", 0.0196, FMT_PCT4, ""),
    ("OAS_Thr", "OAS recovery tax threshold (2026)", 95323, FMT_CUR, "Indexed with CPI. Full clawback ~ $155,320 (65-74) / ~ $161,320 (75+)."),
    ("OAS_Rate", "OAS recovery tax rate", 0.15, FMT_PCT, "Deducted at line 23500, so not taxed twice."),
    ("CG_Incl", "Capital gains inclusion rate", 0.50, FMT_PCT, ""),
    ("CPP_Early", "CPP early reduction per month before 65", 0.006, FMT_PCT4, ""),
    ("CPP_Late", "CPP deferral increase per month after 65", 0.007, FMT_PCT4, ""),
    ("OAS_Late", "OAS deferral increase per month after 65", 0.006, FMT_PCT4, ""),
    ("OAS_Boost75", "OAS increase at age 75+", 0.10, FMT_PCT, ""),
    ("RRIF_Age", "Mandatory RRSP -> RRIF conversion age", 71, FMT_INT, "Converted by Dec 31 of the year you turn 71; minimums from 71."),
]

FED_BRACKETS = [(0, 0.14), (58523, 0.205), (117045, 0.26), (181440, 0.29), (258482, 0.33)]
BC_BRACKETS = [(0, 0.056), (50363, 0.077), (100728, 0.105), (115648, 0.1229),
               (140430, 0.147), (190405, 0.168), (265545, 0.205)]

# CRA prescribed RRIF minimums for age 71+ (Income Tax Regulations 7308(4)); under 71: 1/(90-age).
RRIF_CRA = {71: .0528, 72: .0540, 73: .0553, 74: .0567, 75: .0582, 76: .0598, 77: .0617,
            78: .0636, 79: .0658, 80: .0682, 81: .0708, 82: .0738, 83: .0771, 84: .0808,
            85: .0851, 86: .0899, 87: .0955, 88: .1021, 89: .1099, 90: .1192, 91: .1306,
            92: .1449, 93: .1634, 94: .1879, 95: .2000}

SPEND_CELL = "Dashboard!B11"   # set when the Dashboard inputs are written
YEARS = 40                     # projection rows (age 56 -> 95 with the default current age)
N_EVAL = 8                     # secant evaluations used to solve the after-tax gross-up
ENGINE_SHEETS = ["Calc_Standard", "Calc_Meltdown", "Calc_Custom"]
BUCKETS = ["nr", "cda", "div", "rr", "tf"]     # order of the rank parameters


# ======================================================================================
# Tax_Rates_2026 and Lists
# ======================================================================================
def build_tax_rates(wb):
    ws = wb.create_sheet("Tax_Rates_2026")
    ws["A1"] = "2026 Federal & British Columbia Tax Engine Inputs"
    ws["A1"].font = F_TITLE
    ws["A2"] = ("Hard-coded statutory values (blue). Edit only to update for a new tax year. "
                "Progressive tax = SUMPRODUCT((TI > threshold x index) x (TI - threshold x index) x marginal-rate step).")
    ws["A2"].font = F_NOTE

    def bracket_table(top, title, brackets, prefix, note):
        section(ws, top, title, 5)
        header_row(ws, top + 1, ["Bracket floor (2026 $)", "Marginal rate", "Rate step (delta)", "Upper limit", "Note"])
        first = top + 2
        for k, (thr, rate) in enumerate(brackets):
            r = first + k
            ws.cell(row=r, column=1, value=thr).number_format = FMT_CUR
            ws.cell(row=r, column=2, value=rate).number_format = FMT_PCT4
            ws.cell(row=r, column=1).font = ws.cell(row=r, column=2).font = F_INPUT
            ws.cell(row=r, column=3, value=f"=B{r}" if k == 0 else f"=B{r}-B{r-1}").number_format = FMT_PCT4
            if k < len(brackets) - 1:
                ws.cell(row=r, column=4, value=f"=A{r+1}").number_format = FMT_CUR
            else:
                ws.cell(row=r, column=4, value="and over")
        last = first + len(brackets) - 1
        ws.cell(row=first, column=5, value=note).font = F_NOTE
        set_name(wb, f"tx_{prefix}_Thr", ws.title, f"$A${first}:$A${last}")
        set_name(wb, f"tx_{prefix}_Rate", ws.title, f"$B${first}:$B${last}")
        set_name(wb, f"tx_{prefix}_dRate", ws.title, f"$C${first}:$C${last}")
        return last

    end = bracket_table(4, "2026 Federal Brackets (indexed with CPI after 2026)", FED_BRACKETS, "Fed",
                        "Source: user brief (2026 federal schedule).")
    end = bracket_table(end + 2, "2026 BC Provincial Brackets (frozen 2027-2030, then CPI)", BC_BRACKETS, "BC",
                        "Source: user brief (2026 BC schedule).")

    top = end + 2
    section(ws, top, "Credits, Dividend Tax Credits, Clawbacks & Pension Rules", 5)
    header_row(ws, top + 1, ["Parameter", "Value", "", "", "Source / note"])
    r = top + 2
    for key, label, val, fmt, note in TAX_CONSTS:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=2, value=val)
        c.font, c.number_format = F_INPUT, fmt
        ws.cell(row=r, column=5, value=note).font = F_NOTE
        set_name(wb, f"tx_{key}", ws.title, f"$B${r}")
        r += 1
    derived = [
        ("Fed_BPA_Lo", "Federal BPA phase-down starts (4th bracket floor)", "=INDEX(tx_Fed_Thr,4)", FMT_CUR, ""),
        ("Fed_BPA_Hi", "Federal BPA phase-down ends (5th bracket floor)", "=INDEX(tx_Fed_Thr,5)", FMT_CUR, ""),
    ]
    r = write_derived(wb, ws, r, derived)
    r += 1

    section(ws, r, "Terminal Estate Tax (deemed disposition at death, top marginal rates)", 5)
    header_row(ws, r + 1, ["Parameter", "Value", "", "", "How it is derived"])
    r += 2
    estate = [
        ("Top_Rate", "Top combined marginal rate (ordinary income)", "=MAX(tx_Fed_Rate)+MAX(tx_BC_Rate)", FMT_PCT2,
         "33.0% + 20.5% = 53.50%. Applied to any RRSP/RRIF left at death (no spousal rollover assumed)."),
        ("Estate_CG", "Tax on unrealized capital gains", "=tx_CG_Incl*tx_Top_Rate", FMT_PCT2,
         "50% inclusion x 53.50% = 26.75% of the gain (non-registered, rental property)."),
        ("Windup_E", "Top rate on eligible dividends (corp wind-up)",
         "=(MAX(tx_Fed_Rate)-tx_Fed_DTC_E+MAX(tx_BC_Rate)-tx_BC_DTC_E)*(1+tx_GU_E)", FMT_PCT2,
         "(top rate - DTC) x 1.38 = 36.54% of the cash dividend."),
        ("Windup_N", "Top rate on non-eligible dividends (corp wind-up)",
         "=(MAX(tx_Fed_Rate)-tx_Fed_DTC_N+MAX(tx_BC_Rate)-tx_BC_DTC_N)*(1+tx_GU_N)", FMT_PCT2,
         "(top rate - DTC) x 1.15 = 48.89%. CDA balance comes out tax-free; TFSA and principal residence are 0%."),
    ]
    r = write_derived(wb, ws, r, estate)
    r += 1

    section(ws, r, "RRIF Minimum Withdrawal Factors (applied to Jan 1 balance)", 5)
    header_row(ws, r + 1, ["Age", "Minimum %", "", "", "Rule"])
    first = r + 2
    for k, age in enumerate(range(50, 96)):
        rr = first + k
        ws.cell(row=rr, column=1, value=age).font = F_BASE
        if age < 71:
            c = ws.cell(row=rr, column=2, value=f"=1/(90-A{rr})")
            c.font = F_BASE
            if k == 0:
                ws.cell(row=rr, column=5, value="Under 71: 1 / (90 - age)").font = F_NOTE
        else:
            c = ws.cell(row=rr, column=2, value=RRIF_CRA[age])
            c.font = F_INPUT
            if age == 71:
                ws.cell(row=rr, column=5, value="71+: CRA prescribed factors (Income Tax Regulations 7308(4)); 20% at 95+").font = F_NOTE
        c.number_format = '0.00%'
    set_name(wb, "tx_RRIF_Tbl", ws.title, f"$A${first}:$B${first + 45}")

    for col, w in zip("ABCDE", (50, 16, 16, 14, 90)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    return ws


def write_derived(wb, ws, r, rows):
    for key, label, formula, fmt, note in rows:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=2, value=formula)
        c.number_format, c.font = fmt, F_BASE
        if note:
            ws.cell(row=r, column=5, value=note).font = F_NOTE
        set_name(wb, f"tx_{key}", ws.title, f"$B${r}")
        r += 1
    return r


def build_lists(wb):
    ws = wb.create_sheet("Lists")
    ws["A1"] = "Spending steps"
    ws["A1"].font = F_BOLD
    for k in range(101):  # 50,000 -> 300,000 step 2,500
        c = ws.cell(row=2 + k, column=1, value=50000 + 2500 * k)
        c.number_format, c.font = FMT_CUR, F_BASE
    set_name(wb, "Spend_List", ws.title, "$A$2:$A$102")
    ws["C1"] = "Scrollbar helper (0-100), used by the optional VBA scrollbar"
    ws["C1"].font = F_BOLD
    ws["C2"] = 28  # 50,000 + 28 * 2,500 = 120,000
    ws["C2"].font = F_INPUT
    set_name(wb, "Slider_Step", ws.title, "$C$2")
    ws["C3"] = "=50000+2500*Slider_Step"
    ws["C3"].number_format = FMT_CUR
    ws["E1"] = "Meltdown ceiling presets"
    ws["E1"].font = F_BOLD
    ws["E2"], ws["E3"] = 95323, 115648
    ws["F2"], ws["F3"] = "OAS clawback threshold", "Top of BC 10.5% bracket"
    set_name(wb, "Melt_List", ws.title, "$E$2:$E$3")
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["C"].width = 60
    ws.sheet_state = "hidden"
    return ws


# ======================================================================================
# Dashboard inputs
# ======================================================================================
def build_dashboard_inputs(wb, ws, values):
    global SPEND_CELL
    ws["A1"] = "British Columbia Retirement & Estate Calculator (2026 tax rules)"
    ws["A1"].font = F_TITLE
    ws["A2"] = ("Blue text on yellow = inputs you can change. Everything else is a live formula. "
                "Scenario_Comparison compares all three drawdown strategies.")
    ws["A2"].font = F_NOTE
    row = 4
    dv = {
        "yesno": DataValidation(type="list", formula1='"Yes,No"', allow_blank=False),
        "mode": DataValidation(type="list", formula1='"Real,Nominal"', allow_blank=False),
        "strategy": DataValidation(type="list", formula1='"' + ",".join(STRATEGIES) + '"', allow_blank=False),
        "spend": DataValidation(type="list", formula1="Spend_List", allow_blank=False,
                                promptTitle="Spending target", prompt="Pick $50,000-$300,000 in $2,500 steps",
                                showInputMessage=True),
        # showErrorMessage=False: the list offers the two presets but any ceiling may be typed.
        "melt": DataValidation(type="list", formula1="Melt_List", allow_blank=False, showErrorMessage=False,
                               promptTitle="Meltdown ceiling", showInputMessage=True,
                               prompt="95,323 = OAS clawback threshold; 115,648 = BC 10.5% bracket top; or type your own"),
        "rank": DataValidation(type="whole", operator="between", formula1="1", formula2="5"),
        "cpp": DataValidation(type="whole", operator="between", formula1="60", formula2="70",
                              error="CPP can start between 60 and 70", showErrorMessage=True),
        "oas": DataValidation(type="whole", operator="between", formula1="65", formula2="70",
                              error="OAS can start between 65 and 70", showErrorMessage=True),
        "split": DataValidation(type="decimal", operator="between", formula1="0", formula2="0.5",
                                error="At most 50% of eligible pension income can be split", showErrorMessage=True),
    }
    for v in dv.values():
        ws.add_data_validation(v)
    which = {"EarlyRRIF": "yesno", "Split": "yesno", "Melt_Defer": "yesno", "DisplayMode": "mode",
             "Strategy": "strategy", "Spend": "spend", "Melt_Ceiling": "melt", "CPP_Start": "cpp",
             "OAS_Start": "oas", "SplitPct": "split"}

    for item in INPUTS:
        if item[0] == "SECTION":
            section(ws, row, item[1], 3)
            row += 1
            continue
        key, label, _default, fmt, note = item
        val = values[key]
        ws.cell(row=row, column=1, value=label).font = F_BASE
        c = ws.cell(row=row, column=2, value=val)
        c.font = F_INPUT_BIG if key in ("Spend", "Melt_Ceiling", "Strategy") else F_INPUT
        c.fill, c.border = FILL_INPUT, BOX
        c.alignment = Alignment(horizontal="right")
        if fmt:
            c.number_format = fmt
        if note:
            ws.cell(row=row, column=3, value=note).font = F_NOTE
        set_name(wb, f"in_{key}", ws.title, f"$B${row}")
        ref = f"B{row}"
        if key in which:
            dv[which[key]].add(ref)
        elif key.startswith("Pri_"):
            dv["rank"].add(ref)
        if key == "Spend":
            SPEND_CELL = f"Dashboard!B{row}"
            c.comment = Comment("Step selector: $50,000-$300,000 in $2,500 increments. "
                                "Optional scrollbar: see Instructions tab.", "Calculator")
        row += 1

    ws.cell(row=row, column=1, value="Custom priority check").font = F_BOLD
    ws.cell(row=row, column=2,
            value='=IF(AND(in_Pri_CDA+in_Pri_Div+in_Pri_NR+in_Pri_RRSP+in_Pri_TFSA=15,'
                  'in_Pri_CDA*in_Pri_Div*in_Pri_NR*in_Pri_RRSP*in_Pri_TFSA=120),"OK","Ranks must be 1-5, each once")').font = F_BOLD
    row += 1
    ws.cell(row=row, column=1, value="Selected strategy # (1-3)").font = F_BASE
    ws.cell(row=row, column=2, value='=MATCH(in_Strategy,{"Standard","RRSP Meltdown","Custom"},0)').font = F_BASE
    set_name(wb, "calc_StratIdx", ws.title, f"$B${row}")
    return row + 2


# ======================================================================================
# Engine (one sheet per strategy). Column builder lets formulas refer to columns by key.
# ======================================================================================
class Engine:
    PARAM_LABEL_ROW = 2
    PARAM_ROW = 3
    GROUP_ROW = 5
    HEAD = 6
    FIRST = 7

    def __init__(self):
        self.cols = []   # (key, header, group, fmt, first_fn, rest_fn)
        self._idx = {}

    def add(self, key, header, group, fmt, first, rest=None):
        self._idx[key] = len(self.cols)
        self.cols.append((key, header, group, fmt, first, rest or first))

    def letter(self, key):
        return get_column_letter(self._idx[key] + 1)


# Per-sheet parameters (row 3 of each engine sheet). Referenced as absolute cells.
#   (key, label, formula builder taking the strategy number cell)
PARAMS = [
    ("S", "Strategy #", None),
    ("Sname", "Strategy", '=CHOOSE($A$3,"Standard","RRSP Meltdown","Custom")'),
    ("cppS", "CPP start", '=IF(AND($A$3=2,in_Melt_Defer="Yes"),70,in_CPP_Start)'),
    ("oasS", "OAS start", '=IF(AND($A$3=2,in_Melt_Defer="Yes"),70,MAX(65,in_OAS_Start))'),
    ("convAge", "RRIF conversion age",
     '=IF($A$3=2,MIN(tx_RRIF_Age,in_Melt_Start),IF(in_EarlyRRIF="Yes",MIN(tx_RRIF_Age,in_RetAge),tx_RRIF_Age))'),
    ("r_nr", "Rank: Non-reg", f"=CHOOSE($A$3,{STANDARD_ORDER[0]},{MELTDOWN_ORDER[0]},in_Pri_NR)"),
    ("r_cda", "Rank: CDA", f"=CHOOSE($A$3,{STANDARD_ORDER[1]},{MELTDOWN_ORDER[1]},in_Pri_CDA)"),
    ("r_div", "Rank: Corp dividends", f"=CHOOSE($A$3,{STANDARD_ORDER[2]},{MELTDOWN_ORDER[2]},in_Pri_Div)"),
    ("r_rr", "Rank: RRSP/RRIF", f"=CHOOSE($A$3,{STANDARD_ORDER[3]},{MELTDOWN_ORDER[3]},in_Pri_RRSP)"),
    ("r_tf", "Rank: TFSA", f"=CHOOSE($A$3,{STANDARD_ORDER[4]},{MELTDOWN_ORDER[4]},in_Pri_TFSA)"),
]
P = {key: f"${get_column_letter(i + 1)}${Engine.PARAM_ROW}" for i, (key, _l, _f) in enumerate(PARAMS)}


def fed_tax_expr(c, ti, e, n, p, age="age", idx="idxF"):
    """Federal basic tax after non-refundable credits (never below zero)."""
    TI, IDX, AGE = c(ti), c(idx), c(age)
    bracket = f"SUMPRODUCT(({TI}>tx_Fed_Thr*{IDX})*({TI}-tx_Fed_Thr*{IDX})*tx_Fed_dRate)"
    bpa = (f"{IDX}*(tx_Fed_BPA_Max-(tx_Fed_BPA_Max-tx_Fed_BPA_Min)*"
           f"MIN(1,MAX(0,({TI}/{IDX}-tx_Fed_BPA_Lo)/(tx_Fed_BPA_Hi-tx_Fed_BPA_Lo))))")
    age_amt = f"IF({AGE}>=65,MAX(0,tx_Fed_Age_Amt*{IDX}-tx_Age_Phase*MAX(0,{TI}-tx_Fed_Age_Thr*{IDX})),0)"
    pen = f"IF({AGE}>=65,MIN({c(p)},tx_Fed_Pen),0)" if p else "0"
    dtc = ""
    if e:
        dtc += f"+tx_Fed_DTC_E*{c(e)}*(1+tx_GU_E)"
    if n:
        dtc += f"+tx_Fed_DTC_N*{c(n)}*(1+tx_GU_N)"
    return f"=MAX(0,{bracket}-(tx_Fed_CR*({bpa}+{age_amt}+{pen}){dtc}))"


def bc_tax_expr(c, ti, e, n, p, age="age", idx="idxB"):
    """BC basic tax after non-refundable credits (BC low-income reduction not modelled)."""
    TI, IDX, AGE = c(ti), c(idx), c(age)
    bracket = f"SUMPRODUCT(({TI}>tx_BC_Thr*{IDX})*({TI}-tx_BC_Thr*{IDX})*tx_BC_dRate)"
    age_amt = f"IF({AGE}>=65,MAX(0,tx_BC_Age_Amt*{IDX}-tx_Age_Phase*MAX(0,{TI}-tx_BC_Age_Thr*{IDX})),0)"
    pen = f"IF({AGE}>=65,MIN({c(p)},tx_BC_Pen),0)" if p else "0"
    dtc = ""
    if e:
        dtc += f"+tx_BC_DTC_E*{c(e)}*(1+tx_GU_E)"
    if n:
        dtc += f"+tx_BC_DTC_N*{c(n)}*(1+tx_GU_N)"
    return f"=MAX(0,{bracket}-(tx_BC_CR*(tx_BC_BPA*{IDX}+{age_amt}+{pen}){dtc}))"


def define_engine():
    E = Engine()
    A = E.add
    # Each formula function receives c(key) -> same-row ref and p(key) -> previous-row ref.
    # ---- timeline & indexation
    A("i", "Year #", "Timeline", FMT_INT, lambda c, p: "=0", lambda c, p: f"={p('i')}+1")
    A("age", "Age", "Timeline", FMT_INT, lambda c, p: f"=in_CurAge+{c('i')}")
    A("year", "Year", "Timeline", FMT_YEAR, lambda c, p: f"=in_StartYear+{c('i')}")
    A("f", "CPI factor (start of yr)", "Timeline", "0.0000", lambda c, p: f"=(1+in_Infl)^{c('i')}")
    A("fe", "CPI factor (end of yr)", "Timeline", "0.0000", lambda c, p: f"={c('f')}*(1+in_Infl)")
    A("df", "Display deflator (flows)", "Timeline", "0.0000", lambda c, p: f'=IF(in_DisplayMode="Real",{c("f")},1)')
    A("de", "Display deflator (balances)", "Timeline", "0.0000", lambda c, p: f'=IF(in_DisplayMode="Real",{c("fe")},1)')
    A("idxF", "Federal index", "Timeline", "0.0000",
      lambda c, p: f"=(1+in_Infl)^MAX(0,{c('year')}-tx_TaxYear)")
    A("idxB", "BC index", "Timeline", "0.0000",
      lambda c, p: f"=(1+in_Infl)^MAX(0,{c('year')}-MAX(tx_TaxYear,tx_BC_Pause_End))")
    A("ret", "Retired?", "Timeline", FMT_INT, lambda c, p: f"=IF({c('age')}>=in_RetAge,1,0)")
    A("spend", "After-tax spending need", "Timeline", FMT_CUR, lambda c, p: f"={c('ret')}*in_Spend*{c('f')}")
    # ---- opening balances
    A("rr_b", "RRSP/RRIF open", "Opening balances", FMT_CUR, lambda c, p: "=in_RRSP_Bal", lambda c, p: f"={p('rr_e')}")
    A("tf_b", "TFSA open", "Opening balances", FMT_CUR, lambda c, p: "=in_TFSA_Bal", lambda c, p: f"={p('tf_e')}")
    A("nr_b", "Non-reg MV open", "Opening balances", FMT_CUR, lambda c, p: "=in_NR_MV", lambda c, p: f"={p('nr_e')}")
    A("acb_b", "Non-reg ACB open", "Opening balances", FMT_CUR, lambda c, p: "=in_NR_ACB", lambda c, p: f"={p('acb_e')}")
    A("co_b", "Corp open", "Opening balances", FMT_CUR, lambda c, p: "=in_Corp_Bal", lambda c, p: f"={p('co_e')}")
    A("cda_b", "CDA open", "Opening balances", FMT_CUR, lambda c, p: "=in_Corp_CDA", lambda c, p: f"={p('cda_e')}")
    A("pr_b", "Home value open", "Opening balances", FMT_CUR, lambda c, p: "=in_PR_Val", lambda c, p: f"={p('pr_e')}")
    A("rp_b", "Rental value open", "Opening balances", FMT_CUR, lambda c, p: "=in_Rent_Val", lambda c, p: f"={p('rp_e')}")
    A("mo_b", "Mortgage open", "Opening balances", FMT_CUR, lambda c, p: "=in_Rent_Mort", lambda c, p: f"={p('mo_e')}")
    # ---- pensions (start ages come from the strategy parameters)
    A("cpp", "CPP", "Income", FMT_CUR, lambda c, p: (
        f"=IF({c('age')}>={P['cppS']},in_CPP_Mo*12*(1+({P['cppS']}-65)*12*"
        f"IF({P['cppS']}<65,tx_CPP_Early,tx_CPP_Late))*{c('f')},0)"))
    A("oas", "OAS", "Income", FMT_CUR, lambda c, p: (
        f"=IF({c('age')}>={P['oasS']},in_OAS_Mo*12*(1+MAX(0,{P['oasS']}-65)*12*tx_OAS_Late)*"
        f"IF({c('age')}>=75,1+tx_OAS_Boost75,1)*{c('f')},0)"))
    # ---- real estate events
    A("sale", "Rental sold this yr", "Real estate", FMT_INT, lambda c, p: (
        f"=IF(AND(in_Rent_SaleAge>0,{c('age')}=in_Rent_SaleAge,{c('rp_b')}>0),1,0)"))
    A("rent", "Net rental income (taxable)", "Real estate", FMT_CUR, lambda c, p: (
        f"=IF(AND({c('rp_b')}>0,{c('sale')}=0),in_Rent_Net*{c('f')},0)"))
    A("prin", "Mortgage principal paid", "Real estate", FMT_CUR, lambda c, p: (
        f"=IF(AND({c('rp_b')}>0,{c('sale')}=0),MIN({c('mo_b')},in_Rent_Principal),0)"))
    A("sale_px", "Net sale price", "Real estate", FMT_CUR, lambda c, p: f"={c('sale')}*{c('rp_b')}*(1-in_SellCost)")
    A("sale_cg", "Taxable gain on sale", "Real estate", FMT_CUR, lambda c, p: (
        f"={c('sale')}*tx_CG_Incl*MAX(0,{c('sale_px')}-in_Rent_ACB)"))
    A("sale_cash", "Sale cash to non-reg", "Real estate", FMT_CUR, lambda c, p: (
        f"={c('sale')}*MAX(0,{c('sale_px')}-{c('mo_b')})"))
    A("down_cash", "Downsizing cash to non-reg", "Real estate", FMT_CUR, lambda c, p: (
        f"=IF(AND(in_PR_DownAge>0,{c('age')}=in_PR_DownAge),{c('pr_b')}*in_PR_DownPct,0)"))
    # ---- RRIF status, splitting, meltdown
    A("conv", "RRIF status", "RRIF & meltdown", FMT_INT, lambda c, p: f"=IF({c('age')}>={P['convAge']},1,0)")
    A("rrif_min", "RRIF minimum", "RRIF & meltdown", FMT_CUR, lambda c, p: (
        f"={c('conv')}*{c('rr_b')}*VLOOKUP(MIN(95,MAX(50,{c('age')})),tx_RRIF_Tbl,2,FALSE)"))
    A("nr_div", "Non-reg dividends", "Income", FMT_CUR, lambda c, p: f"={c('nr_b')}*in_NR_Yield")
    A("pen_ok", "Pension-credit eligible", "RRIF & meltdown", FMT_INT, lambda c, p: (
        f"=IF(AND({c('age')}>=65,{c('conv')}=1),1,0)"))
    A("split_r", "Split %", "RRIF & meltdown", FMT_PCT, lambda c, p: (
        f'=IF(AND(in_Split="Yes",{c("pen_ok")}=1),MIN(0.5,in_SplitPct),0)'))
    A("melt_on", "Meltdown active", "RRIF & meltdown", FMT_INT, lambda c, p: (
        f"=IF(AND({P['S']}=2,{c('age')}>=in_Melt_Start,{c('conv')}=1),1,0)"))
    A("melt_base", "Net income before RRIF", "RRIF & meltdown", FMT_CUR, lambda c, p: (
        f"={c('cpp')}+{c('oas')}+{c('rent')}+{c('sale_cg')}+{c('nr_div')}*(1+tx_GU_E)"))
    A("melt_tgt", "Meltdown RRIF target", "RRIF & meltdown", FMT_CUR, lambda c, p: (
        f"={c('melt_on')}*MIN({c('rr_b')},MAX(0,(in_Melt_Ceiling*{c('idxF')}-{c('melt_base')})/(1-{c('split_r')})))"))
    A("rr_base", "Planned RRIF draw (min or meltdown)", "RRIF & meltdown", FMT_CUR, lambda c, p: (
        f"=MAX({c('rrif_min')},{c('melt_tgt')})"))
    # ---- guaranteed cash & available buckets
    A("nr_a", "Non-reg available", "Available", FMT_CUR, lambda c, p: (
        f"={c('nr_b')}+{c('sale_cash')}+{c('down_cash')}"))
    A("acb_a", "Non-reg ACB available", "Available", FMT_CUR, lambda c, p: (
        f"={c('acb_b')}+{c('sale_cash')}+{c('down_cash')}"))
    A("G", "Guaranteed cash", "Income", FMT_CUR, lambda c, p: (
        f"={c('cpp')}+{c('oas')}+{c('rent')}-{c('prin')}+{c('rr_base')}+{c('nr_div')}"))
    A("av_nr", "Avail: Non-reg", "Available", FMT_CUR, lambda c, p: f"={c('nr_a')}")
    A("av_cda", "Avail: CDA", "Available", FMT_CUR, lambda c, p: f"=MIN({c('cda_b')},{c('co_b')})")
    A("av_div", "Avail: Corp dividends", "Available", FMT_CUR, lambda c, p: (
        f"=IF(in_Corp_Cap>0,MIN({c('co_b')}-{c('av_cda')},in_Corp_Cap*{c('f')}),{c('co_b')}-{c('av_cda')})"))
    A("av_rr", "Avail: RRSP above plan", "Available", FMT_CUR, lambda c, p: f"={c('rr_b')}-{c('rr_base')}")
    A("av_tf", "Avail: TFSA", "Available", FMT_CUR, lambda c, p: f"={c('tf_b')}")
    A("av", "Avail: total", "Available", FMT_CUR, lambda c, p: (
        "=" + "+".join(c("av_" + b) for b in BUCKETS)))
    A("gfrac", "Gain share of NR $", "Available", "0.0000", lambda c, p: (
        f"=IF({c('nr_a')}>0,MAX(0,1-{c('acb_a')}/{c('nr_a')}),0)"))
    A("sp_inc", "Spouse other income", "Splitting", FMT_CUR, lambda c, p: f"=in_Spouse_Inc*{c('f')}")
    A("sp_fed0", "Spouse fed tax (no split)", "Splitting", FMT_CUR,
      lambda c, p: fed_tax_expr(c, "sp_inc", None, None, None))
    A("sp_bc0", "Spouse BC tax (no split)", "Splitting", FMT_CUR,
      lambda c, p: bc_tax_expr(c, "sp_inc", None, None, None))
    A("baseO", "Base ordinary income", "Splitting", FMT_CUR, lambda c, p: (
        f"={c('cpp')}+{c('oas')}+{c('rent')}+{c('sale_cg')}"))

    # ---- secant solve: N_EVAL evaluations of after-tax cash as a function of W
    for k in range(N_EVAL):
        g = f"Solve #{k + 1}"
        s = f"_{k}"
        if k == 0:
            wf = lambda c, p: f"=MIN({c('av')},MAX(0,{c('spend')}-{c('G')}))"
        elif k == 1:
            wf = lambda c, p: f"=MIN({c('av')},MAX(0,{c('W_0')}-{c('g_0')}))"
        else:
            a_, b_ = f"_{k - 1}", f"_{k - 2}"
            wf = (lambda a_, b_: lambda c, p: (
                f"=MIN({c('av')},MAX(0,IF(ABS({c('g' + a_)}-{c('g' + b_)})<0.000001,{c('W' + a_)},"
                f"{c('W' + a_)}-{c('g' + a_)}*({c('W' + a_)}-{c('W' + b_)})/({c('g' + a_)}-{c('g' + b_)}))))"))(a_, b_)
        A("W" + s, "Discretionary draw W", g, FMT_CUR, wf)

        def alloc(bucket, s=s):
            """Fill buckets in priority order: draw = MIN(avail, W - avail of higher-priority buckets)."""
            return lambda c, p: (f"=MIN({c('av_' + bucket)},MAX(0,{c('W' + s)}-("
                                 + "+".join(f"({P['r_' + o]}<{P['r_' + bucket]})*{c('av_' + o)}"
                                            for o in BUCKETS if o != bucket)
                                 + ")))")
        A("aN" + s, "Non-reg draw", g, FMT_CUR, alloc("nr"))
        A("aC" + s, "CDA draw (tax-free)", g, FMT_CUR, alloc("cda"))
        A("aD" + s, "Corp dividend draw", g, FMT_CUR, alloc("div"))
        A("aR" + s, "RRSP extra draw", g, FMT_CUR, alloc("rr"))
        A("aT" + s, "TFSA draw", g, FMT_CUR, alloc("tf"))
        A("E" + s, "Eligible divs", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('nr_div')}+{c('aD' + s)}*in_Corp_Elig"))(s))
        A("N" + s, "Non-eligible divs", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('aD' + s)}*(1-in_Corp_Elig)"))(s))
        A("rrif" + s, "RRSP/RRIF total", g, FMT_CUR, (lambda s: lambda c, p: f"={c('rr_base')}+{c('aR' + s)}")(s))
        A("spl" + s, "Split to spouse", g, FMT_CUR, (lambda s: lambda c, p: f"={c('split_r')}*{c('rrif' + s)}")(s))
        A("O" + s, "Ordinary income", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('baseO')}+{c('rrif' + s)}-{c('spl' + s)}+{c('aN' + s)}*{c('gfrac')}*tx_CG_Incl"))(s))
        A("P" + s, "Pension-eligible", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('pen_ok')}*({c('rrif' + s)}-{c('spl' + s)})"))(s))
        A("NI" + s, "Net income", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('O' + s)}+{c('E' + s)}*(1+tx_GU_E)+{c('N' + s)}*(1+tx_GU_N)"))(s))
        A("cl" + s, "OAS clawback", g, FMT_CUR, (lambda s: lambda c, p: (
            f"=MIN({c('oas')},tx_OAS_Rate*MAX(0,{c('NI' + s)}-tx_OAS_Thr*{c('idxF')}))"))(s))
        A("TI" + s, "Taxable income", g, FMT_CUR, (lambda s: lambda c, p: f"={c('NI' + s)}-{c('cl' + s)}")(s))
        A("fed" + s, "Federal tax", g, FMT_CUR, (lambda s: lambda c, p: fed_tax_expr(
            c, "TI" + s, "E" + s, "N" + s, "P" + s))(s))
        A("bc" + s, "BC tax", g, FMT_CUR, (lambda s: lambda c, p: bc_tax_expr(
            c, "TI" + s, "E" + s, "N" + s, "P" + s))(s))
        A("sTI" + s, "Spouse taxable", g, FMT_CUR, (lambda s: lambda c, p: f"={c('sp_inc')}+{c('spl' + s)}")(s))
        A("sfed" + s, "Spouse fed tax", g, FMT_CUR, (lambda s: lambda c, p: fed_tax_expr(
            c, "sTI" + s, None, None, "spl" + s))(s))
        A("sbc" + s, "Spouse BC tax", g, FMT_CUR, (lambda s: lambda c, p: bc_tax_expr(
            c, "sTI" + s, None, None, "spl" + s))(s))
        A("tax" + s, "Household tax", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('fed' + s)}+{c('bc' + s)}+{c('cl' + s)}+({c('sfed' + s)}-{c('sp_fed0')})+({c('sbc' + s)}-{c('sp_bc0')})"))(s))
        A("g" + s, "Net cash - need", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('G')}+{c('W' + s)}-{c('tax' + s)}-{c('spend')}"))(s))

    L = f"_{N_EVAL - 1}"
    # ---- results & closing balances
    A("corp", "Corp draw (CDA + dividends)", "Results", FMT_CUR, lambda c, p: f"={c('aC' + L)}+{c('aD' + L)}")
    A("fedX", "Federal tax incl. spouse delta", "Results", FMT_CUR, lambda c, p: (
        f"={c('fed' + L)}+{c('sfed' + L)}-{c('sp_fed0')}"))
    A("bcX", "BC tax incl. spouse delta", "Results", FMT_CUR, lambda c, p: (
        f"={c('bc' + L)}+{c('sbc' + L)}-{c('sp_bc0')}"))
    A("gti", "Gross taxable income (you + split)", "Results", FMT_CUR, lambda c, p: f"={c('NI' + L)}+{c('spl' + L)}")
    A("eff", "Effective tax rate", "Results", FMT_PCT, lambda c, p: (
        f"=IF({c('gti')}>0,{c('tax' + L)}/{c('gti')},0)"))
    A("surplus", "Surplus reinvested", "Results", FMT_CUR, lambda c, p: f"=MAX(0,{c('g' + L)})")
    A("short", "Shortfall", "Results", FMT_CUR, lambda c, p: f"=MAX(0,-{c('g' + L)})")
    A("tf_room", "TFSA room", "Results", FMT_CUR, lambda c, p: f"=in_TFSA_Room*{c('f')}")
    A("tf_in", "TFSA contribution", "Results", FMT_CUR, lambda c, p: (
        f"=IF({c('ret')}=0,{c('tf_room')},MIN({c('surplus')},{c('tf_room')}))"))
    A("nr_in", "Non-reg reinvestment", "Results", FMT_CUR, lambda c, p: (
        f"={c('surplus')}-IF({c('ret')}=1,{c('tf_in')},0)"))
    A("rr_e", "RRSP/RRIF close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=MAX(0,({c('rr_b')}-{c('rrif' + L)}+IF({c('ret')}=0,in_RRSP_Contrib,0))*(1+in_RRSP_Ret))"))
    A("tf_e", "TFSA close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=MAX(0,({c('tf_b')}-{c('aT' + L)}+{c('tf_in')})*(1+in_TFSA_Ret))"))
    A("nr_e", "Non-reg MV close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=MAX(0,({c('nr_a')}-{c('aN' + L)}+{c('nr_in')})*(1+in_NR_Appr))"))
    A("acb_e", "Non-reg ACB close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=MAX(0,{c('acb_a')}-IF({c('nr_a')}>0,{c('aN' + L)}*{c('acb_a')}/{c('nr_a')},0)+{c('nr_in')})"))
    A("co_e", "Corp close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=MAX(0,({c('co_b')}-{c('corp')})*(1+in_Corp_Ret))"))
    A("cda_e", "CDA close", "Closing balances", FMT_CUR, lambda c, p: f"=MAX(0,{c('cda_b')}-{c('aC' + L)})")
    A("pr_e", "Home value close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=({c('pr_b')}-{c('down_cash')})*(1+in_PR_Appr)"))
    A("rp_e", "Rental value close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=IF({c('sale')}=1,0,{c('rp_b')}*(1+in_Rent_Appr))"))
    A("mo_e", "Mortgage close", "Closing balances", FMT_CUR, lambda c, p: (
        f"=IF({c('sale')}=1,0,{c('mo_b')}-{c('prin')})"))
    A("liq", "Liquid portfolio", "Closing balances", FMT_CUR, lambda c, p: (
        f"={c('rr_e')}+{c('tf_e')}+{c('nr_e')}+{c('co_e')}"))
    A("re", "Real estate equity", "Closing balances", FMT_CUR, lambda c, p: (
        f"={c('pr_e')}+{c('rp_e')}-{c('mo_e')}"))
    A("nw", "Net worth", "Closing balances", FMT_CUR, lambda c, p: f"={c('liq')}+{c('re')}")
    # ---- terminal estate valuation (death at the end of this year)
    A("et_rr", "Estate tax: RRSP/RRIF", "Estate", FMT_CUR, lambda c, p: f"={c('rr_e')}*tx_Top_Rate")
    A("et_nr", "Estate tax: non-reg gains", "Estate", FMT_CUR, lambda c, p: (
        f"=MAX(0,{c('nr_e')}-{c('acb_e')})*tx_Estate_CG"))
    A("et_co", "Estate tax: corp wind-up", "Estate", FMT_CUR, lambda c, p: (
        f"=MAX(0,{c('co_e')}-MIN({c('cda_e')},{c('co_e')}))*(in_Corp_Elig*tx_Windup_E+(1-in_Corp_Elig)*tx_Windup_N)"))
    A("et_re", "Estate tax: rental gain", "Estate", FMT_CUR, lambda c, p: (
        f"=IF({c('rp_e')}>0,MAX(0,{c('rp_e')}-in_Rent_ACB)*tx_Estate_CG,0)"))
    A("et", "Estate tax at death", "Estate", FMT_CUR, lambda c, p: (
        f"={c('et_rr')}+{c('et_nr')}+{c('et_co')}+{c('et_re')}"))
    A("estate", "Net after-tax estate", "Estate", FMT_CUR, lambda c, p: f"={c('nw')}-{c('et')}")
    A("depl", "Depleted age flag", "Estate", FMT_INT, lambda c, p: f"=IF({c('short')}>1,{c('age')},999)")
    # ---- display-currency copies used by the comparison tab
    A("estate_d", "Net estate (display $)", "Display", FMT_CUR, lambda c, p: f"={c('estate')}/{c('de')}")
    A("liq_d", "Liquid (display $)", "Display", FMT_CUR, lambda c, p: f"={c('liq')}/{c('de')}")
    A("tax_d", "Total tax (display $)", "Display", FMT_CUR, lambda c, p: f"={c('tax' + L)}/{c('df')}")
    A("cl_d", "OAS clawback (display $)", "Display", FMT_CUR, lambda c, p: f"={c('cl' + L)}/{c('df')}")
    A("rrif_d", "RRSP/RRIF withdrawn (display $)", "Display", FMT_CUR, lambda c, p: f"={c('rrif' + L)}/{c('df')}")
    A("short_d", "Shortfall (display $)", "Display", FMT_CUR, lambda c, p: f"={c('short')}/{c('df')}")
    return E


def build_engine(wb, E, name, strategy_no):
    ws = wb.create_sheet(name)
    ws["A1"] = f"Calculation engine: {STRATEGIES[strategy_no - 1]} (all nominal dollars, one row per year)"
    ws["A1"].font = F_TITLE
    for j, (key, label, formula) in enumerate(PARAMS, 1):
        h = ws.cell(row=Engine.PARAM_LABEL_ROW, column=j, value=label)
        h.font, h.fill = F_HEADER, FILL_HEADER
        c = ws.cell(row=Engine.PARAM_ROW, column=j, value=strategy_no if formula is None else formula)
        c.font = F_INPUT if formula is None else F_BOLD
        c.fill = FILL_KPI
    ws.cell(row=4, column=1, value=(
        "Row 3 = this sheet's strategy parameters (A3: 1 Standard, 2 RRSP Meltdown, 3 Custom). "
        "W = discretionary withdrawal; 'Solve #1-#8' evaluate after-tax cash at successive guesses of W "
        "(fixed-point step, then secant steps) so net cash = spending need without circular references.")).font = F_NOTE
    last_group = None
    for j, (key, header, group, fmt, first, rest) in enumerate(E.cols, 1):
        if group != last_group:
            ws.cell(row=Engine.GROUP_ROW, column=j, value=group).font = F_BOLD
            last_group = group
        h = ws.cell(row=E.HEAD, column=j, value=header)
        h.font, h.fill = F_HEADER, FILL_HEADER
        h.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[get_column_letter(j)].width = 13
        for k in range(YEARS):
            r = E.FIRST + k
            c = lambda key, r=r: f"{E.letter(key)}{r}"
            p = lambda key, r=r: f"{E.letter(key)}{r - 1}"
            fn = first if k == 0 else rest
            cell = ws.cell(row=r, column=j, value=fn(c, p))
            cell.number_format = fmt
            cell.font = F_BASE
    ws.row_dimensions[E.HEAD].height = 42
    ws.freeze_panes = ws.cell(row=E.FIRST, column=4)
    ws.sheet_properties.tabColor = "A6A6A6"
    return ws


# ======================================================================================
# Projection_Schedule (selected strategy)
# ======================================================================================
SCHEDULE = [
    # (header, engine key, kind) kind: "id" = no deflation, "flow", "bal", "pct"
    ("Age", "age", "id"), ("Year", "year", "id"),
    ("After-Tax Spending Need", "spend", "flow"), ("CPP", "cpp", "flow"), ("OAS", "oas", "flow"),
    ("Net Rental Income", "rent", "flow"), ("Corporate Dividends/CDA", "corp", "flow"),
    ("RRSP/RRIF Withdrawal", "rrif_L", "flow"), ("Non-Reg Withdrawal", "aN_L", "flow"),
    ("Non-Reg Dividends", "nr_div", "flow"), ("TFSA Withdrawal", "aT_L", "flow"),
    ("TFSA Contribution (incl. sweep)", "tf_in", "flow"),
    ("Gross Taxable Income", "gti", "flow"), ("Federal Tax", "fedX", "flow"), ("BC Tax", "bcX", "flow"),
    ("OAS Clawback", "cl_L", "flow"), ("Total Tax", "tax_L", "flow"), ("Effective Tax Rate", "eff", "pct"),
    ("Surplus / (Shortfall)", "SURP", "flow"),
    ("Total Liquid Portfolio Balance", "liq", "bal"), ("Total Real Estate Equity", "re", "bal"),
    ("Combined Net Worth", "nw", "bal"), ("Estate Tax at Death", "et", "bal"),
    ("Net After-Tax Estate", "estate", "bal"),
]


def build_schedule(wb, E):
    ws = wb.create_sheet("Projection_Schedule")
    ws["A1"] = "Year-by-Year Projection Schedule"
    ws["A1"].font = F_TITLE
    ws["A2"] = ('="Strategy: "&in_Strategy&".  Dollars shown: "&IF(in_DisplayMode="Real",'
                '"today\'s purchasing power (real)","nominal (future) dollars")&". Balances and estate are end of year."')
    ws["A2"].font = F_NOTE
    L = f"_{N_EVAL - 1}"
    header_row(ws, 4, [h for h, _k, _t in SCHEDULE], height=44)
    for j, (hdr, key, kind) in enumerate(SCHEDULE, 1):
        ws.column_dimensions[get_column_letter(j)].width = 14
        for k in range(YEARS):
            r_e, r = E.FIRST + k, 5 + k

            def pick(kk):
                refs = ",".join(f"{s}!{E.letter(kk)}{r_e}" for s in ENGINE_SHEETS)
                return f"CHOOSE(calc_StratIdx,{refs})"
            if key == "SURP":
                expr = f"({pick('surplus')}-{pick('short')})"
            else:
                expr = pick(key.replace("_L", L))
            if kind == "flow":
                expr = f"{expr}/Calc_Standard!{E.letter('df')}{r_e}"
            elif kind == "bal":
                expr = f"{expr}/Calc_Standard!{E.letter('de')}{r_e}"
            cell = ws.cell(row=r, column=j, value=f"={expr}")
            cell.number_format = {"id": FMT_INT, "pct": FMT_PCT}.get(kind, FMT_CUR)
            cell.font = F_LINK if kind == "id" else F_BASE
            if k % 2:
                cell.fill = FILL_BAND
    ws.freeze_panes = "C5"
    return ws


# ======================================================================================
# Scenario_Comparison
# ======================================================================================
def build_comparison(wb, E):
    ws = wb.create_sheet("Scenario_Comparison")
    ws["A1"] = "Scenario Comparison: Standard Drawdown vs. RRSP Meltdown vs. Custom"
    ws["A1"].font = F_TITLE
    ws["A2"] = ('="Same inputs, three drawdown strategies. Dollars: "&IF(in_DisplayMode="Real","today\'s (real)","nominal")'
                '&". Net after-tax estate = net worth minus tax on RRSP/RRIF (53.5%), unrealized gains, corp wind-up."')
    ws["A2"].font = F_NOTE
    n0, n1 = E.FIRST, E.FIRST + YEARS - 1

    def rng(sheet, key):
        return f"{sheet}!${E.letter(key)}${n0}:${E.letter(key)}${n1}"

    def cell(sheet, key, k):
        return f"{sheet}!${E.letter(key)}${n0 + k}"

    L = f"_{N_EVAL - 1}"
    header_row(ws, 4, ["Metric", "Standard Drawdown", "RRSP Meltdown", "Custom", "Notes"], height=30)
    metrics = [
        ("CPP / OAS start ages", lambda s: f'={s}!$C$3&" / "&{s}!$D$3', None, "Meltdown defers both to 70 when enabled."),
        ("RRSP -> RRIF conversion age", lambda s: f"={s}!$E$3", FMT_INT, ""),
        ("Portfolio depletion age",
         lambda s: f'=IF(MIN({rng(s, "depl")})=999,"Not depleted",MIN({rng(s, "depl")}))', FMT_INT, ""),
        ("Lifetime taxes paid (incl. OAS clawback)", lambda s: f"=SUM({rng(s, 'tax_d')})", FMT_CUR,
         "Household income tax + OAS recovery tax + spouse's extra tax on split income."),
        ("Lifetime OAS clawback", lambda s: f"=SUM({rng(s, 'cl_d')})", FMT_CUR, ""),
        ("OAS clawback avoided vs. Standard", lambda s: f"=SUM({rng('Calc_Standard', 'cl_d')})-SUM({rng(s, 'cl_d')})",
         FMT_CUR, "Positive = less clawback than the Standard drawdown."),
        ("Lifetime RRSP/RRIF withdrawals", lambda s: f"=SUM({rng(s, 'rrif_d')})", FMT_CUR, ""),
        ("Total spending shortfall", lambda s: f"=SUM({rng(s, 'short_d')})", FMT_CUR, ""),
        ("Avg effective tax rate (retirement)",
         lambda s: f"=IFERROR(SUMPRODUCT(({rng(s, 'ret')}=1)*{rng(s, 'tax' + L)})/SUMPRODUCT(({rng(s, 'ret')}=1)*{rng(s, 'gti')}),0)",
         FMT_PCT, ""),
        ("RRSP/RRIF left at end (pre-tax)", lambda s: f"={cell(s, 'rr_e', YEARS - 1)}/{cell(s, 'de', YEARS - 1)}", FMT_CUR, ""),
        ("Liquid portfolio at end", lambda s: f"={cell(s, 'liq_d', YEARS - 1)}", FMT_CUR, ""),
        ("Combined net worth at end", lambda s: f"={cell(s, 'nw', YEARS - 1)}/{cell(s, 'de', YEARS - 1)}", FMT_CUR, ""),
        ("Estate tax at death (end)", lambda s: f"={cell(s, 'et', YEARS - 1)}/{cell(s, 'de', YEARS - 1)}", FMT_CUR, ""),
        ("Net after-tax estate at end", lambda s: f"={cell(s, 'estate_d', YEARS - 1)}", FMT_CUR,
         "What heirs receive if death occurs at the end of the projection."),
        ("Net estate gain vs. Standard",
         lambda s: f"={cell(s, 'estate_d', YEARS - 1)}-{cell('Calc_Standard', 'estate_d', YEARS - 1)}", FMT_CUR, ""),
    ]
    for m, (label, fn, fmt, note) in enumerate(metrics):
        r = 5 + m
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        for j, s in enumerate(ENGINE_SHEETS):
            c = ws.cell(row=r, column=2 + j, value=fn(s))
            c.font, c.border = F_BASE, BOX
            c.alignment = Alignment(horizontal="right")
            if fmt:
                c.number_format = fmt
            if m % 2:
                c.fill = FILL_BAND
        ws.cell(row=r, column=5, value=note).font = F_NOTE
    metric_rows = {label: 5 + m for m, (label, *_r) in enumerate(metrics)}
    set_name(wb, "cmp_Metrics", ws.title, f"$B$5:$D${4 + len(metrics)}")

    top = 6 + len(metrics)
    section(ws, top, "Net after-tax estate and liquid portfolio by age", 7)
    header_row(ws, top + 1, ["Age", "Net Estate: Standard", "Net Estate: Meltdown", "Net Estate: Custom",
                             "Liquid: Standard", "Liquid: Meltdown", "Liquid: Custom"], height=30)
    first = top + 2
    for k in range(YEARS):
        r = first + k
        ws.cell(row=r, column=1, value=f"={cell('Calc_Standard', 'age', k)}").number_format = FMT_INT
        for j, s in enumerate(ENGINE_SHEETS):
            ws.cell(row=r, column=2 + j, value=f"={cell(s, 'estate_d', k)}").number_format = FMT_CUR
            ws.cell(row=r, column=5 + j, value=f"={cell(s, 'liq_d', k)}").number_format = FMT_CUR
        for j in range(1, 8):
            ws.cell(row=r, column=j).font = F_BASE

    chart = LineChart()
    chart.title = "Net After-Tax Estate by Age"
    chart.y_axis.title = "Dollars (per display mode)"
    chart.x_axis.title = "Age"
    chart.height, chart.width = 10, 22
    chart.add_data(Reference(ws, min_col=2, max_col=4, min_row=top + 1, max_row=first + YEARS - 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=first, max_row=first + YEARS - 1))
    style_chart(chart, ["2F5597", "C55A11", "00A07A"])
    ws.add_chart(chart, "G4")

    for col, w in zip("ABCDEFG", (40, 20, 20, 20, 20, 20, 20)):
        ws.column_dimensions[col].width = w
    ws.column_dimensions["E"].width = 22
    ws.freeze_panes = "B5"
    return metric_rows


def style_chart(chart, colors):
    chart.y_axis.number_format = '$#,##0'
    for s, col in zip(chart.series, colors):
        s.graphicalProperties.line.solidFill = col
        s.graphicalProperties.line.width = 28000
        s.smooth = False
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblSkip = 2


# ======================================================================================
# Dashboard results + chart
# ======================================================================================
def build_dashboard_results(wb, ws, metric_rows):
    ps = lambda letter: f"Projection_Schedule!${letter}$5:${letter}${4 + YEARS}"
    col = {h: get_column_letter(i + 1) for i, (h, _k, _t) in enumerate(SCHEDULE)}

    def sel(label):
        r = metric_rows[label]
        return f"INDEX(Scenario_Comparison!$B${r}:$D${r},calc_StratIdx)"

    ws.cell(row=4, column=5, value="Key Results (selected strategy)").font = F_SECTION
    for cc in (5, 6):
        ws.cell(row=4, column=cc).fill = FILL_SECTION
    results = [
        ("Strategy", "=in_Strategy", None),
        ("Projection end age", f"=in_CurAge+{YEARS - 1}", FMT_INT),
        ("Portfolio depletion age", f"={sel('Portfolio depletion age')}", FMT_INT),
        ("CPP / OAS start ages", f"={sel('CPP / OAS start ages')}", None),
        ("Liquid portfolio at retirement",
         f'=IFERROR(INDEX({ps(col["Total Liquid Portfolio Balance"])},MATCH(in_RetAge-1,{ps("A")},0)),'
         f'INDEX({ps(col["Total Liquid Portfolio Balance"])},1))', FMT_CUR),
        ("Liquid portfolio at end", f"={sel('Liquid portfolio at end')}", FMT_CUR),
        ("Net worth at end", f"={sel('Combined net worth at end')}", FMT_CUR),
        ("Net after-tax estate at end", f"={sel('Net after-tax estate at end')}", FMT_CUR),
        ("Lifetime taxes incl. OAS clawback", f"={sel('Lifetime taxes paid (incl. OAS clawback)')}", FMT_CUR),
        ("Lifetime OAS clawback", f"={sel('Lifetime OAS clawback')}", FMT_CUR),
        ("OAS clawback avoided vs. Standard", f"={sel('OAS clawback avoided vs. Standard')}", FMT_CUR),
        ("Avg effective tax rate in retirement", f"={sel('Avg effective tax rate (retirement)')}", FMT_PCT),
        ("Total spending shortfall", f"={sel('Total spending shortfall')}", FMT_CUR),
    ]
    for k, (label, f, fmt) in enumerate(results):
        rr = 5 + k
        ws.cell(row=rr, column=5, value=label).font = F_BOLD
        c = ws.cell(row=rr, column=6, value=f)
        c.font, c.fill, c.border = F_BOLD, FILL_KPI, BOX
        c.alignment = Alignment(horizontal="right")
        if fmt:
            c.number_format = fmt

    sched = wb["Projection_Schedule"]
    chart = LineChart()
    chart.title = "Liquid Portfolio, Net Worth and Net After-Tax Estate"
    chart.y_axis.title = "Dollars (per display mode)"
    chart.x_axis.title = "Age"
    chart.height, chart.width = 10, 22
    for h in ("Total Liquid Portfolio Balance", "Combined Net Worth", "Net After-Tax Estate"):
        ci = [s[0] for s in SCHEDULE].index(h) + 1
        chart.add_data(Reference(sched, min_col=ci, min_row=4, max_row=4 + YEARS), titles_from_data=True)
    chart.set_categories(Reference(sched, min_col=1, min_row=5, max_row=4 + YEARS))
    style_chart(chart, ["2F5597", "C55A11", "00A07A"])
    ws.add_chart(chart, "E20")

    for colL, w in zip("ABCDEF", (52, 16, 60, 3, 40, 22)):
        ws.column_dimensions[colL].width = w
    ws.freeze_panes = "A4"


VBA_MACRO = r'''Sub AddSpendingScrollbar()
    ' Adds a Form Control scrollbar beside the spending target.
    ' The bar is linked to the hidden helper cell Lists!C2 (0-100);
    ' SyncSpending writes 50,000 + 2,500 x step into the spending input.
    Dim ws As Worksheet, tgt As Range, sb As Object
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    Set tgt = ThisWorkbook.Names("in_Spend").RefersToRange
    Set sb = ws.ScrollBars.Add(tgt.Offset(0, 1).Left + 4, tgt.Top, 220, tgt.Height)
    With sb
        .Min = 0
        .Max = 100
        .SmallChange = 1
        .LargeChange = 4
        .Value = (tgt.Value - 50000) / 2500
        .LinkedCell = "Lists!$C$2"
        .OnAction = "SyncSpending"
    End With
End Sub

Sub SyncSpending()
    ThisWorkbook.Names("in_Spend").RefersToRange.Value = _
        50000 + 2500 * ThisWorkbook.Worksheets("Lists").Range("C2").Value
End Sub'''


def build_instructions(wb):
    ws = wb.create_sheet("Instructions")
    lines = [
        ("How to use this workbook", F_TITLE),
        ("1. Edit only the blue-on-yellow cells on the Dashboard tab. Every other cell is a live formula.", F_BASE),
        ("2. Spending target: choose from the drop-down ($50,000-$300,000 in $2,500 steps), or type any amount.", F_BASE),
        ("3. Strategy picks what the Dashboard and Projection_Schedule show. Scenario_Comparison always shows all three.", F_BASE),
        ("   Standard: Non-registered -> Corp (CDA, then dividends) -> RRSP/RRIF (minimums always) -> TFSA last.", F_BASE),
        ("   RRSP Meltdown: RRIF at 65, CPP/OAS deferred to 70, RRIF draws fill net income up to the ceiling every year;", F_BASE),
        ("   surplus after-tax cash sweeps into TFSA room, then non-registered.", F_BASE),
        ("   Custom: your 1-5 ranking of CDA, corporate dividends, non-registered, RRSP/RRIF and TFSA.", F_BASE),
        ("4. Display mode 'Real' shows today's purchasing power; 'Nominal' shows future dollars. Engines run in nominal dollars.", F_BASE),
        ("5. To load balances from statements: python parse_statements.py, then python generate_calculator.py --balances data/balances.json", F_BASE),
        ("", F_BASE),
        ("Optional: spending scrollbar (Excel for Windows / Mac)", F_TITLE),
        ("A. No-code: Developer tab > Insert > Form Controls > Scroll Bar. Draw it beside the spending cell.", F_BASE),
        ("   Right-click > Format Control: Min 0, Max 100, Incremental change 1, Page change 4, Cell link =Lists!$C$2.", F_BASE),
        (f"   Then replace the spending input ({SPEND_CELL}) with the formula  =Lists!C3  (= 50,000 + 2,500 x step).", F_BASE),
        ("   (Form-control scrollbars only go to 30,000, which is why the bar drives a 0-100 step counter.)", F_NOTE),
        ("B. Macro: save as .xlsm, press Alt+F11, Insert > Module, paste the code below, then run AddSpendingScrollbar.", F_BASE),
        ("   This keeps the spending cell as a plain input: moving the bar writes the new value into it.", F_NOTE),
        ("", F_BASE),
    ]
    for k, (t, f) in enumerate(lines, 1):
        ws.cell(row=k, column=1, value=t).font = f
    r = len(lines) + 1
    for line in VBA_MACRO.splitlines():
        ws.cell(row=r, column=1, value=line).font = Font(name="Consolas", size=10, color="1F3864")
        r += 1
    r += 1
    notes = [
        "Key simplifications (see README.md for the full list):",
        "- Pre-retirement years assume employment income covers living costs; taxes shown then are on investment/pension income only.",
        "- Withdrawals happen at the start of each year; the remaining balance then earns the full year's return.",
        "- Meltdown ceiling is tested against guaranteed income + RRIF; extra discretionary dividends or gains can push income above it.",
        "- Estate value assumes death at the end of each year with no spousal rollover, probate or executor costs.",
        "- Corporate investment return is entered net of corporate tax; GRIP/RDTOH balances are not tracked.",
        "- BC low-income tax reduction and the spouse's own CPP/OAS are not modelled.",
    ]
    for t in notes:
        ws.cell(row=r, column=1, value=t).font = F_NOTE
        r += 1
    ws.column_dimensions["A"].width = 140
    return ws


# ======================================================================================
def load_balances(path):
    """Read balances JSON (parse_statements.py or import_csv_portfolio.py) and return input overrides."""
    data = json.loads(Path(path).read_text())
    totals = data.get("totals", data)
    out = {}
    for k, v in totals.items():
        if k in DEFAULTS and isinstance(v, (int, float)):
            out[k] = round(float(v), 2)
    return out


def build_workbook(out_path, overrides=None):
    values = dict(DEFAULTS)
    values.update(overrides or {})
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    build_tax_rates(wb)
    build_lists(wb)
    build_dashboard_inputs(wb, dash, values)
    E = define_engine()
    for n, name in enumerate(ENGINE_SHEETS, 1):
        build_engine(wb, E, name, n)
    build_schedule(wb, E)
    metric_rows = build_comparison(wb, E)
    build_dashboard_results(wb, dash, metric_rows)
    build_instructions(wb)
    order = ["Dashboard", "Projection_Schedule", "Scenario_Comparison", "Tax_Rates_2026",
             *ENGINE_SHEETS, "Instructions", "Lists"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    wb.calculation = CalcProperties(fullCalcOnLoad=True)   # Excel recalculates everything on open
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def main(argv=None):
    ap = argparse.ArgumentParser(description="Generate the BC retirement & estate calculator workbook.")
    ap.add_argument("output", nargs="?", help="output .xlsx path")
    ap.add_argument("--balances", help="balances JSON from parse_statements.py or import_csv_portfolio.py")
    ap.add_argument("--no-snapshot", action="store_true",
                    help="ignore data/portfolio_snapshot.json and build the placeholder workbook")
    args = ap.parse_args(argv)
    overrides = {}
    if not args.balances and not args.no_snapshot and SNAPSHOT.exists():
        args.balances = str(SNAPSHOT)              # written by import_csv_portfolio.py (git-ignored)
    if args.balances:
        overrides = load_balances(args.balances)
        print("Using balances from", args.balances)
        for k, v in overrides.items():
            print(f"  {k:<14} {v:>16,.2f}")
    if args.output:
        out = Path(args.output)
    elif args.balances:
        out = HERE / "data" / "bc_retirement_calculator.xlsx"     # git-ignored: personal numbers stay local
    else:
        out = HERE / "bc_retirement_calculator.xlsx"
    build_workbook(out, overrides)
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
