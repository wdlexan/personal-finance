#!/usr/bin/env python3
"""
generate_calculator.py
======================

Builds ``bc_retirement_calculator.xlsx``: a British Columbia (Canada) retirement
projection workbook driven entirely by live Excel formulas.

Nothing calculated is hard-coded. Python only writes *inputs*, *tax-table
constants* and *formula strings*; Excel (or LibreOffice) does the maths when the
file is opened, so every number updates as soon as an input changes.

Tabs
----
Dashboard            Inputs (blue text / yellow fill), key results, embedded chart.
Projection_Schedule  Year-by-year results, age 56 -> 95 (40 years), in nominal
                     or today's dollars (toggle on the Dashboard).
Calc_Engine          The full cash-flow / tax engine, one row per year. It solves
                     the "gross-up" problem (how much must I withdraw so that what
                     is left after tax equals my spending target?) with a
                     eight-step secant iteration laid out in columns, so the
                     workbook needs no circular references or iterative calc.
Tax_Rates_2026       2026 federal + BC brackets, credits, dividend gross-ups and
                     tax credits, OAS recovery tax, CPP/OAS adjustment factors and
                     the CRA RRIF minimum-withdrawal table.
Lists                Helper list for the spending-target step selector.
Instructions         How to use the workbook, plus an optional VBA macro that adds a
                     Form Control scrollbar for the spending target.

The same engine is implemented line-for-line in ``index.html`` (function
``runProjection``), so the web dashboard and the workbook give the same numbers.

Usage
-----
    pip install openpyxl
    python generate_calculator.py            # writes bc_retirement_calculator.xlsx
    python generate_calculator.py out.xlsx   # custom output path
"""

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
FMT_PCT4 = '0.0000%'
FMT_INT = '0'
FMT_YEAR = '0'


def set_name(wb, name, sheet, ref):
    """Create a workbook-scoped defined name, e.g. in_CurAge -> Dashboard!$B$6."""
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{sheet}'!{ref}")


def section(ws, row, text, width=4):
    ws.cell(row=row, column=1, value=text).font = F_SECTION
    for c in range(1, width + 1):
        ws.cell(row=row, column=c).fill = FILL_SECTION


# --------------------------------------------------------------------------------------
# 1. Inputs (Dashboard). Every input becomes a defined name "in_<key>" so the engine
#    formulas read like the README (e.g. =in_Spend*f).
#    (key, label, default, number format, note)
# --------------------------------------------------------------------------------------
INPUTS = [
    ("SECTION", "Demographics & Timeline"),
    ("CurAge", "Current age", 56, FMT_INT, "Projection runs 40 years from this age (56 -> 95)."),
    ("RetAge", "Target retirement age", 65, FMT_INT, "Spending target starts this year; contributions stop."),
    ("StartYear", "First projection year", 2026, FMT_YEAR, "Tax tables are 2026; later years are indexed."),
    ("Infl", "General inflation (CPI)", 0.022, FMT_PCT, "Indexes spending, CPP/OAS, rent, TFSA room, federal brackets."),
    ("DisplayMode", "Display dollars as", "Real", None, "Real = today's purchasing power; Nominal = future dollars."),
    ("SECTION", "Spending Target (drawdown control)"),
    ("Spend", "Annual AFTER-TAX spending target (today's $)", 120000, FMT_CUR,
     "Pick from the drop-down ($50,000-$300,000 in $2,500 steps) or link a scrollbar (see Instructions tab)."),
    ("SECTION", "RRSP / RRIF"),
    ("RRSP_Bal", "RRSP starting balance", 950000, FMT_CUR, ""),
    ("RRSP_Ret", "RRSP/RRIF expected annual return", 0.06, FMT_PCT, ""),
    ("RRSP_Contrib", "Annual RRSP contribution until retirement", 15000, FMT_CUR, "Flat nominal amount, funded from employment income."),
    ("EarlyRRIF", "Convert RRSP to RRIF at retirement (before 71)?", "No", None,
     "Yes = RRIF minimums (1/(90-age)) start at retirement; pension credit & splitting start at 65. Conversion is automatic at 71."),
    ("SECTION", "TFSA"),
    ("TFSA_Bal", "TFSA starting balance", 109000, FMT_CUR, ""),
    ("TFSA_Ret", "TFSA expected annual return", 0.065, FMT_PCT, ""),
    ("TFSA_Room", "Annual new TFSA room (today's $, indexed)", 7000, FMT_CUR,
     "Contributed in full each working year; in retirement, surplus cash fills the room."),
    ("SECTION", "Non-Registered Account"),
    ("NR_MV", "Non-registered market value", 400000, FMT_CUR, ""),
    ("NR_ACB", "Non-registered adjusted cost base (ACB)", 260000, FMT_CUR, "Gain share of each withdrawal = 1 - ACB/MV; 50% of gain is taxable."),
    ("NR_Yield", "Dividend yield (eligible Canadian dividends)", 0.025, FMT_PCT, "Paid out as cash every year and taxed as eligible dividends."),
    ("NR_Appr", "Capital appreciation", 0.035, FMT_PCT, "Total return = yield + appreciation (default 6.0%)."),
    ("SECTION", "Medical Professional Corp / HoldCo"),
    ("Corp_Bal", "Corporate retained investment balance", 1500000, FMT_CUR, ""),
    ("Corp_CDA", "Capital Dividend Account (CDA) balance", 150000, FMT_CUR, "Paid out first, tax-free, when the corporation is drawn."),
    ("Corp_Ret", "Corporate after-tax investment return", 0.045, FMT_PCT, "Net of corporate passive-income tax / RDTOH (simplified)."),
    ("Corp_Elig", "Share of taxable dividends that are ELIGIBLE", 0.40, FMT_PCT,
     "Eligible: 38% gross-up. Remainder is NON-ELIGIBLE: 15% gross-up."),
    ("Corp_Cap", "Max annual corporate draw (today's $; 0 = no cap)", 0, FMT_CUR,
     "Caps the corporate bucket each year so other buckets take over."),
    ("SECTION", "Real Estate"),
    ("PR_Val", "Principal residence market value", 1600000, FMT_CUR, "Capital gains exempt (principal residence exemption)."),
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
    ("CPP_Start", "CPP start age (60-70)", 65, FMT_INT, "-0.6%/month before 65 (-36% at 60), +0.7%/month after (+42% at 70)."),
    ("OAS_Mo", "OAS monthly benefit at 65 (today's $)", 742.31, FMT_CUR2, "+10% automatically from age 75."),
    ("OAS_Start", "OAS start age (65-70)", 65, FMT_INT, "+0.6%/month deferral (+36% at 70)."),
    ("SECTION", "Spouse & Pension Splitting"),
    ("Split", "Split eligible RRIF income with spouse (65+)?", "Yes", None, "Requires RRIF status (age 71+, or early conversion)."),
    ("SplitPct", "Share of eligible RRIF income split to spouse (max 50%)", 0.50, FMT_PCT, ""),
    ("Spouse_Inc", "Spouse's other taxable income (today's $)", 25000, FMT_CUR,
     "Used only to price the extra tax the spouse pays on split income."),
    ("SECTION", "Withdrawal Priority (1 = drawn first)"),
    ("Pri_Corp", "Corporate CDA / dividends", 1, FMT_INT, "Each bucket needs a unique rank 1-4."),
    ("Pri_NR", "Non-registered", 2, FMT_INT, ""),
    ("Pri_RRSP", "RRSP / RRIF (above the minimum)", 3, FMT_INT, ""),
    ("Pri_TFSA", "TFSA", 4, FMT_INT, "Last by default to preserve tax-free compounding."),
]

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
    ("OAS_Thr", "OAS recovery tax threshold (2026)", 95323, FMT_CUR, "Indexed with CPI. Full clawback ~ $155k (65-74) / ~ $161k (75+)."),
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

# CRA prescribed RRIF minimums for age 71+ (ITR 7308(4)); under 71 the formula 1/(90-age).
RRIF_CRA = {71: .0528, 72: .0540, 73: .0553, 74: .0567, 75: .0582, 76: .0598, 77: .0617,
            78: .0636, 79: .0658, 80: .0682, 81: .0708, 82: .0738, 83: .0771, 84: .0808,
            85: .0851, 86: .0899, 87: .0955, 88: .1021, 89: .1099, 90: .1192, 91: .1306,
            92: .1449, 93: .1634, 94: .1879, 95: .2000}

BUCKETS = [("Pri_Corp", "av_co"), ("Pri_NR", "av_nr"), ("Pri_RRSP", "av_rr"), ("Pri_TFSA", "av_tf")]
SPEND_CELL = "Dashboard!B11"   # set when the Dashboard inputs are written
YEARS = 40               # projection rows (age 56 -> 95 with the default current age)
N_EVAL = 8               # secant evaluations used to solve the after-tax gross-up


# ======================================================================================
# Sheet builders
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
        hdr = ["Bracket floor (2026 $)", "Marginal rate", "Rate step (delta)", "Upper limit", "Note"]
        for j, h in enumerate(hdr, 1):
            c = ws.cell(row=top + 1, column=j, value=h)
            c.font, c.fill = F_HEADER, FILL_HEADER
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
        set_name(wb, f"tx_{prefix}_dRate", ws.title, f"$C${first}:$C${last}")
        return last

    end = bracket_table(4, "2026 Federal Brackets (indexed with CPI after 2026)", FED_BRACKETS, "Fed",
                        "Source: user brief (2026 federal schedule).")
    end = bracket_table(end + 2, "2026 BC Provincial Brackets (frozen 2027-2030, then CPI)", BC_BRACKETS, "BC",
                        "Source: user brief (2026 BC schedule).")

    top = end + 2
    section(ws, top, "Credits, Dividend Tax Credits, Clawbacks & Pension Rules", 5)
    for j, h in enumerate(["Parameter", "Value", "", "", "Source / note"], 1):
        c = ws.cell(row=top + 1, column=j, value=h)
        c.font, c.fill = F_HEADER, FILL_HEADER
    r = top + 2
    for key, label, val, fmt, note in TAX_CONSTS:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=2, value=val)
        c.font, c.number_format = F_INPUT, fmt
        ws.cell(row=r, column=5, value=note).font = F_NOTE
        set_name(wb, f"tx_{key}", ws.title, f"$B${r}")
        r += 1
    # Federal BPA phase-down band = 4th and 5th federal bracket floors.
    ws.cell(row=r, column=1, value="Federal BPA phase-down starts (4th bracket floor)").font = F_BASE
    ws.cell(row=r, column=2, value="=INDEX(tx_Fed_Thr,4)").number_format = FMT_CUR
    set_name(wb, "tx_Fed_BPA_Lo", ws.title, f"$B${r}")
    r += 1
    ws.cell(row=r, column=1, value="Federal BPA phase-down ends (5th bracket floor)").font = F_BASE
    ws.cell(row=r, column=2, value="=INDEX(tx_Fed_Thr,5)").number_format = FMT_CUR
    set_name(wb, "tx_Fed_BPA_Hi", ws.title, f"$B${r}")
    r += 2

    section(ws, r, "RRIF Minimum Withdrawal Factors (applied to Jan 1 balance)", 5)
    for j, h in enumerate(["Age", "Minimum %", "", "", "Rule"], 1):
        c = ws.cell(row=r + 1, column=j, value=h)
        c.font, c.fill = F_HEADER, FILL_HEADER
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

    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 80
    ws.freeze_panes = "A4"
    return ws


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
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["C"].width = 60
    ws.sheet_state = "hidden"
    return ws


def build_dashboard_inputs(wb, ws):
    global SPEND_CELL
    ws["A1"] = "British Columbia Retirement Calculator (2026 tax rules)"
    ws["A1"].font = F_TITLE
    ws["A2"] = ("Blue text on yellow = inputs you can change. Everything else is a live formula. "
                "See the Instructions tab for the scrollbar option.")
    ws["A2"].font = F_NOTE
    row = 4
    dv_yesno = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
    dv_mode = DataValidation(type="list", formula1='"Real,Nominal"', allow_blank=False)
    dv_spend = DataValidation(type="list", formula1="Spend_List", allow_blank=False,
                              promptTitle="Spending target", prompt="Pick $50,000-$300,000 in $2,500 steps",
                              showInputMessage=True)
    dv_rank = DataValidation(type="whole", operator="between", formula1="1", formula2="4")
    dv_cpp = DataValidation(type="whole", operator="between", formula1="60", formula2="70",
                            error="CPP can start between 60 and 70", showErrorMessage=True)
    dv_oas = DataValidation(type="whole", operator="between", formula1="65", formula2="70",
                            error="OAS can start between 65 and 70", showErrorMessage=True)
    dv_split = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.5",
                              error="At most 50% of eligible pension income can be split", showErrorMessage=True)
    for dv in (dv_yesno, dv_mode, dv_spend, dv_rank, dv_cpp, dv_oas, dv_split):
        ws.add_data_validation(dv)

    for item in INPUTS:
        if item[0] == "SECTION":
            section(ws, row, item[1], 3)
            row += 1
            continue
        key, label, val, fmt, note = item
        ws.cell(row=row, column=1, value=label).font = F_BASE
        c = ws.cell(row=row, column=2, value=val)
        c.font = F_INPUT_BIG if key == "Spend" else F_INPUT
        c.fill = FILL_INPUT
        c.border = BOX
        c.alignment = Alignment(horizontal="right")
        if fmt:
            c.number_format = fmt
        if note:
            ws.cell(row=row, column=3, value=note).font = F_NOTE
        set_name(wb, f"in_{key}", ws.title, f"$B${row}")
        ref = f"B{row}"
        if key in ("EarlyRRIF", "Split"):
            dv_yesno.add(ref)
        elif key == "DisplayMode":
            dv_mode.add(ref)
        elif key == "Spend":
            dv_spend.add(ref)
            c.comment = Comment("Step selector: $50,000-$300,000 in $2,500 increments. "
                                "Optional scrollbar: see Instructions tab.", "Calculator")
        elif key.startswith("Pri_"):
            dv_rank.add(ref)
        elif key == "CPP_Start":
            dv_cpp.add(ref)
        elif key == "OAS_Start":
            dv_oas.add(ref)
        elif key == "SplitPct":
            dv_split.add(ref)
        if key == "Spend":
            SPEND_CELL = f"Dashboard!B{row}"
        row += 1

    # Priority check
    ws.cell(row=row, column=1, value="Priority check").font = F_BOLD
    ws.cell(row=row, column=2,
            value='=IF(AND(in_Pri_Corp+in_Pri_NR+in_Pri_RRSP+in_Pri_TFSA=10,'
                  'in_Pri_Corp*in_Pri_NR*in_Pri_RRSP*in_Pri_TFSA=24),"OK","Ranks must be 1,2,3,4 (each once)")')
    ws.cell(row=row, column=2).font = F_BOLD
    return row + 2


# --------------------------------------------------------------------------------------
# Calc_Engine: column-builder that lets formulas refer to other columns by key.
# --------------------------------------------------------------------------------------
class Engine:
    HEAD = 4             # header row
    FIRST = 5            # first data row

    def __init__(self):
        self.cols = []   # (key, header, group, fmt, first_fn, rest_fn)

    def add(self, key, header, group, fmt, first, rest=None):
        self.cols.append((key, header, group, fmt, first, rest or first))

    def letter(self, key):
        for i, c in enumerate(self.cols):
            if c[0] == key:
                return get_column_letter(i + 1)
        raise KeyError(key)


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
    # ---- pensions
    A("cpp", "CPP", "Income", FMT_CUR, lambda c, p: (
        f"=IF({c('age')}>=in_CPP_Start,in_CPP_Mo*12*(1+(in_CPP_Start-65)*12*"
        f"IF(in_CPP_Start<65,tx_CPP_Early,tx_CPP_Late))*{c('f')},0)"))
    A("oas", "OAS", "Income", FMT_CUR, lambda c, p: (
        f"=IF({c('age')}>=MAX(65,in_OAS_Start),in_OAS_Mo*12*(1+MAX(0,in_OAS_Start-65)*12*tx_OAS_Late)*"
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
    # ---- RRIF minimum & guaranteed cash
    A("conv", "RRIF status", "RRIF", FMT_INT, lambda c, p: (
        f'=IF(OR({c("age")}>=tx_RRIF_Age,AND(in_EarlyRRIF="Yes",{c("age")}>=in_RetAge)),1,0)'))
    A("rrif_min", "RRIF minimum", "RRIF", FMT_CUR, lambda c, p: (
        f"={c('conv')}*{c('rr_b')}*VLOOKUP(MIN(95,MAX(50,{c('age')})),tx_RRIF_Tbl,2,FALSE)"))
    A("nr_div", "Non-reg dividends", "Income", FMT_CUR, lambda c, p: f"={c('nr_b')}*in_NR_Yield")
    A("nr_a", "Non-reg available", "Available", FMT_CUR, lambda c, p: (
        f"={c('nr_b')}+{c('sale_cash')}+{c('down_cash')}"))
    A("acb_a", "Non-reg ACB available", "Available", FMT_CUR, lambda c, p: (
        f"={c('acb_b')}+{c('sale_cash')}+{c('down_cash')}"))
    A("G", "Guaranteed cash", "Income", FMT_CUR, lambda c, p: (
        f"={c('cpp')}+{c('oas')}+{c('rent')}-{c('prin')}+{c('rrif_min')}+{c('nr_div')}"))
    A("av_co", "Avail: Corp", "Available", FMT_CUR, lambda c, p: (
        f"=IF(in_Corp_Cap>0,MIN({c('co_b')},in_Corp_Cap*{c('f')}),{c('co_b')})"))
    A("av_nr", "Avail: Non-reg", "Available", FMT_CUR, lambda c, p: f"={c('nr_a')}")
    A("av_rr", "Avail: RRSP above min", "Available", FMT_CUR, lambda c, p: f"={c('rr_b')}-{c('rrif_min')}")
    A("av_tf", "Avail: TFSA", "Available", FMT_CUR, lambda c, p: f"={c('tf_b')}")
    A("av", "Avail: total", "Available", FMT_CUR, lambda c, p: (
        f"={c('av_co')}+{c('av_nr')}+{c('av_rr')}+{c('av_tf')}"))
    A("gfrac", "Gain share of NR $", "Available", "0.0000", lambda c, p: (
        f"=IF({c('nr_a')}>0,MAX(0,1-{c('acb_a')}/{c('nr_a')}),0)"))
    A("pen_ok", "Pension-credit eligible", "Splitting", FMT_INT, lambda c, p: (
        f"=IF(AND({c('age')}>=65,{c('conv')}=1),1,0)"))
    A("split_r", "Split %", "Splitting", FMT_PCT, lambda c, p: (
        f'=IF(AND(in_Split="Yes",{c("pen_ok")}=1),MIN(0.5,in_SplitPct),0)'))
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

        def alloc(bucket, avail, s=s):
            """Fill buckets in priority order: draw = MIN(avail, W - avail of higher-priority buckets)."""
            return lambda c, p: (f"=MIN({c(avail)},MAX(0,{c('W' + s)}-("
                                 + "+".join(f"(in_{pk}<in_{bucket})*{c(ak)}" for pk, ak in BUCKETS if pk != bucket)
                                 + ")))")
        A("aC" + s, "Corp draw", g, FMT_CUR, alloc("Pri_Corp", "av_co"))
        A("aN" + s, "Non-reg draw", g, FMT_CUR, alloc("Pri_NR", "av_nr"))
        A("aR" + s, "RRSP extra draw", g, FMT_CUR, alloc("Pri_RRSP", "av_rr"))
        A("aT" + s, "TFSA draw", g, FMT_CUR, alloc("Pri_TFSA", "av_tf"))
        A("cda" + s, "CDA (tax-free)", g, FMT_CUR, (lambda s: lambda c, p: f"=MIN({c('aC' + s)},{c('cda_b')})")(s))
        A("E" + s, "Eligible divs", g, FMT_CUR, (lambda s: lambda c, p: (
            f"={c('nr_div')}+({c('aC' + s)}-{c('cda' + s)})*in_Corp_Elig"))(s))
        A("N" + s, "Non-eligible divs", g, FMT_CUR, (lambda s: lambda c, p: (
            f"=({c('aC' + s)}-{c('cda' + s)})*(1-in_Corp_Elig)"))(s))
        A("rrif" + s, "RRSP/RRIF total", g, FMT_CUR, (lambda s: lambda c, p: f"={c('rrif_min')}+{c('aR' + s)}")(s))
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
        f"=MAX(0,({c('co_b')}-{c('aC' + L)})*(1+in_Corp_Ret))"))
    A("cda_e", "CDA close", "Closing balances", FMT_CUR, lambda c, p: f"=MAX(0,{c('cda_b')}-{c('cda' + L)})")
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
    A("depl", "Depleted age flag", "Closing balances", FMT_INT, lambda c, p: (
        f"=IF({c('short')}>1,{c('age')},999)"))
    return E


def build_engine(wb, E):
    ws = wb.create_sheet("Calc_Engine")
    ws["A1"] = "Calculation engine: one row per year (all nominal dollars)"
    ws["A1"].font = F_TITLE
    ws["A2"] = ("W = discretionary withdrawal. 'Solve #1-#8' evaluate after-tax cash at successive guesses of W "
                "(fixed-point step, then secant steps) so net cash = spending need without circular references.")
    ws["A2"].font = F_NOTE
    last_group = None
    for j, (key, header, group, fmt, first, rest) in enumerate(E.cols, 1):
        if group != last_group:
            ws.cell(row=3, column=j, value=group).font = F_BOLD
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
    return ws


SCHEDULE = [
    # (header, engine key or expression builder, is_money, format)
    ("Age", "age", False, FMT_INT),
    ("Year", "year", False, FMT_YEAR),
    ("After-Tax Spending Need", "spend", True, FMT_CUR),
    ("CPP", "cpp", True, FMT_CUR),
    ("OAS", "oas", True, FMT_CUR),
    ("Net Rental Income", "rent", True, FMT_CUR),
    ("Corporate Dividends/CDA", "aC_L", True, FMT_CUR),
    ("RRSP/RRIF Withdrawal", "rrif_L", True, FMT_CUR),
    ("Non-Reg Withdrawal", "aN_L", True, FMT_CUR),
    ("Non-Reg Dividends", "nr_div", True, FMT_CUR),
    ("TFSA Withdrawal", "aT_L", True, FMT_CUR),
    ("Gross Taxable Income", "GTI", True, FMT_CUR),
    ("Federal Tax", "FEDX", True, FMT_CUR),
    ("BC Tax", "BCX", True, FMT_CUR),
    ("OAS Clawback", "cl_L", True, FMT_CUR),
    ("Total Tax", "tax_L", True, FMT_CUR),
    ("Effective Tax Rate", "EFF", False, FMT_PCT),
    ("Surplus / (Shortfall)", "SURP", True, FMT_CUR),
    ("Total Liquid Portfolio Balance", "liq", True, FMT_CUR),
    ("Total Real Estate Equity", "re", True, FMT_CUR),
    ("Combined Net Worth", "nw", True, FMT_CUR),
]
# Flow columns are deflated by the start-of-year CPI factor; balances by the end-of-year one.
BALANCE_KEYS = {"liq", "re", "nw"}


def build_schedule(wb, E):
    ws = wb.create_sheet("Projection_Schedule")
    ws["A1"] = "Year-by-Year Projection Schedule"
    ws["A1"].font = F_TITLE
    ws["A2"] = '="Dollars shown: "&IF(in_DisplayMode="Real","today\'s purchasing power (real)","nominal (future) dollars")&". Balances are end of year."'
    ws["A2"].font = F_NOTE
    L = f"_{N_EVAL - 1}"
    ce = "Calc_Engine!"
    for j, (hdr, key, money, fmt) in enumerate(SCHEDULE, 1):
        h = ws.cell(row=4, column=j, value=hdr)
        h.font, h.fill = F_HEADER, FILL_HEADER
        h.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = 14
        for k in range(YEARS):
            r_e = E.FIRST + k
            r = 5 + k
            e = lambda kk: f"{ce}{E.letter(kk)}{r_e}"
            if key == "FEDX":
                expr = f"{e('fed' + L)}+{e('sfed' + L)}-{e('sp_fed0')}"
            elif key == "BCX":
                expr = f"{e('bc' + L)}+{e('sbc' + L)}-{e('sp_bc0')}"
            elif key == "EFF":
                expr = f"IF({e('NI' + L)}+{e('spl' + L)}>0,{e('tax' + L)}/({e('NI' + L)}+{e('spl' + L)}),0)"
            elif key == "GTI":
                expr = f"{e('NI' + L)}+{e('spl' + L)}"
            elif key == "SURP":
                expr = f"{e('surplus')}-{e('short')}"
            else:
                expr = e(key.replace("_L", L))
            if money:
                defl = e("fe") if key in BALANCE_KEYS else e("f")
                expr = f'({expr})/IF(in_DisplayMode="Real",{defl},1)'
            cell = ws.cell(row=r, column=j, value=f"={expr}")
            cell.number_format = fmt
            cell.font = F_LINK if not money and key in ("age", "year") else F_BASE
            if k % 2:
                cell.fill = FILL_BAND
    ws.row_dimensions[4].height = 44
    ws.freeze_panes = "C5"
    return ws


def build_dashboard_results(wb, ws, E, start_row):
    n0, n1 = E.FIRST, E.FIRST + YEARS - 1
    col = lambda k: f"Calc_Engine!${E.letter(k)}${n0}:${E.letter(k)}${n1}"
    ps = lambda letter: f"Projection_Schedule!${letter}$5:${letter}${4 + YEARS}"
    hdr_idx = {h: get_column_letter(i + 1) for i, (h, *_rest) in enumerate(SCHEDULE)}
    L = f"_{N_EVAL - 1}"

    r = start_row
    # Results are placed to the right of the inputs (columns E:F) to keep the chart beside them.
    r = 4
    ws.cell(row=r, column=5, value="Key Results").font = F_SECTION
    for cc in (5, 6):
        ws.cell(row=r, column=cc).fill = FILL_SECTION
    results = [
        ("Projection end age", "=in_CurAge+%d" % (YEARS - 1), FMT_INT),
        ("Portfolio depletion age",
         f'=IF(MIN({col("depl")})=999,"Not depleted by "&(in_CurAge+{YEARS - 1}),MIN({col("depl")}))', FMT_INT),
        ("Spending target (today's $)", "=in_Spend", FMT_CUR),
        ("Display mode", "=in_DisplayMode", None),
        ("Liquid portfolio at retirement",
         f'=IFERROR(INDEX({ps(hdr_idx["Total Liquid Portfolio Balance"])},MATCH(in_RetAge-1,{ps("A")},0)),'
         f'INDEX({ps(hdr_idx["Total Liquid Portfolio Balance"])},1))', FMT_CUR),
        ("Liquid portfolio at end", f'=INDEX({ps(hdr_idx["Total Liquid Portfolio Balance"])},{YEARS})', FMT_CUR),
        ("Net worth at end", f'=INDEX({ps(hdr_idx["Combined Net Worth"])},{YEARS})', FMT_CUR),
        ("Lifetime tax incl. OAS clawback (display $)", f'=SUM({ps(hdr_idx["Total Tax"])})', FMT_CUR),
        ("Lifetime OAS clawback (display $)", f'=SUM({ps(hdr_idx["OAS Clawback"])})', FMT_CUR),
        ("Avg effective tax rate in retirement",
         f'=IFERROR(SUMPRODUCT(({col("ret")}=1)*{col("tax" + L)})/'
         f'SUMPRODUCT(({col("ret")}=1)*({col("NI" + L)}+{col("spl" + L)})),0)', FMT_PCT),
        ("Total shortfall (display $)",
         f'=-SUMPRODUCT(({ps(hdr_idx["Surplus / (Shortfall)"])}<0)*{ps(hdr_idx["Surplus / (Shortfall)"])})', FMT_CUR),
        ("CPP annual at start age (today's $)",
         "=in_CPP_Mo*12*(1+(in_CPP_Start-65)*12*IF(in_CPP_Start<65,tx_CPP_Early,tx_CPP_Late))", FMT_CUR),
        ("OAS annual at start age (today's $)",
         "=in_OAS_Mo*12*(1+MAX(0,in_OAS_Start-65)*12*tx_OAS_Late)", FMT_CUR),
    ]
    for k, (label, f, fmt) in enumerate(results):
        rr = r + 1 + k
        ws.cell(row=rr, column=5, value=label).font = F_BOLD
        c = ws.cell(row=rr, column=6, value=f)
        c.font, c.fill, c.border = F_BOLD, FILL_KPI, BOX
        c.alignment = Alignment(horizontal="right")
        if fmt:
            c.number_format = fmt

    # Chart: liquid portfolio & net worth vs age
    sched = wb["Projection_Schedule"]
    chart = LineChart()
    chart.title = "Liquid Portfolio vs. Combined Net Worth"
    chart.y_axis.title = "Dollars (per display mode)"
    chart.x_axis.title = "Age"
    chart.height, chart.width = 10, 22
    for h in ("Total Liquid Portfolio Balance", "Combined Net Worth"):
        ci = SCHEDULE.index(next(s for s in SCHEDULE if s[0] == h)) + 1
        data = Reference(sched, min_col=ci, min_row=4, max_row=4 + YEARS)
        chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(sched, min_col=1, min_row=5, max_row=4 + YEARS))
    chart.y_axis.number_format = '$#,##0'
    chart.y_axis.majorGridlines = chart.y_axis.majorGridlines
    chart.series[0].graphicalProperties.line.solidFill = "2F5597"
    chart.series[0].graphicalProperties.line.width = 28000
    chart.series[1].graphicalProperties.line.solidFill = "C55A11"
    chart.series[1].graphicalProperties.line.width = 28000
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblSkip = 2
    ws.add_chart(chart, "E20")

    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 3
    ws.column_dimensions["E"].width = 44
    ws.column_dimensions["F"].width = 22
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
        ("3. Display mode 'Real' shows today's purchasing power; 'Nominal' shows future dollars. The engine always runs in nominal dollars.", F_BASE),
        ("4. Withdrawal priority: rank the four buckets 1-4. Mandatory RRIF minimums, CPP, OAS, net rent and non-registered dividends are always taken first.", F_BASE),
        ("5. Projection_Schedule shows the year-by-year results; Calc_Engine shows every intermediate step; Tax_Rates_2026 holds the tax tables.", F_BASE),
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
        "- Corporate investment return is entered net of corporate tax; GRIP/RDTOH balances are not tracked.",
        "- BC low-income tax reduction, Climate Action credits and the federal Canada Workers Benefit are not modelled.",
        "- The spouse's own CPP/OAS are not modelled; 'Spouse other income' sets their marginal rate for split income.",
    ]
    for t in notes:
        ws.cell(row=r, column=1, value=t).font = F_NOTE
        r += 1
    ws.column_dimensions["A"].width = 140
    return ws


def main(out_path):
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    build_tax_rates(wb)
    build_lists(wb)
    next_row = build_dashboard_inputs(wb, dash)
    E = define_engine()
    build_engine(wb, E)
    build_schedule(wb, E)
    build_dashboard_results(wb, dash, E, next_row)
    build_instructions(wb)
    # Tab order: Dashboard, Projection_Schedule, Tax_Rates_2026, Calc_Engine, Instructions, Lists
    order = ["Dashboard", "Projection_Schedule", "Tax_Rates_2026", "Calc_Engine", "Instructions", "Lists"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    # Ask Excel to recalculate everything when the file is opened.
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(out_path)
    print(f"Wrote {out_path}")


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("bc_retirement_calculator.xlsx")
    main(out)
