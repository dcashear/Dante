"""
Build the AXT Inc (AXTI) three-statement model + valuation workbook.
Run from build/:  python3 build_axti_model.py
Output: ../output/AXTI_Three_Statement_Model.xlsx

Design: forecast cells are LIVE Excel formulas tied to the Assumptions tab (base case),
so the model recomputes when you flex a driver. Historical columns are hardcoded actuals.
Bull/Bear scenario outputs are computed (Python) values on the Scenarios tab.
"""
import openpyxl
from openpyxl.workbook.properties import CalcProperties
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter

import model_data as D
from compute import compute
import style_helpers as S
from style_helpers import (cell, band, set_widths, F, fill, BOX, TOPLINE, DBL_TOP,
                           UNDER, LEFT, RIGHT, CENTER, LEFTW, LEFTT, CENTERW)

# ---------------- column maps (aligned across all sheets) ----------------
YEARS = [2023, 2024, 2025] + D.FCST_YEARS                 # 2023..2035
COLS  = [get_column_letter(i) for i in range(3, 3 + len(YEARS))]   # C..O
YCOL  = dict(zip(YEARS, COLS))
HIST  = ['C', 'D', 'E']            # 2023,2024,2025
FC    = COLS[3:]                   # F..O = 2026..2035
PREV  = {COLS[i]: COLS[i-1] for i in range(1, len(COLS))}
LASTCOL = COLS[-1]                 # O (2035)

R = compute("base")                # base-case computed values (validation + seeds)
M = lambda x: x / 1000.0           # $000s -> $M

# ============================================================ helpers
def hdr_years(ws, row, fillp=S.NAVY2_FILL, font=S.H2):
    cell(ws, f"B{row}", "US$ in millions, FY (Dec)", S.F(8.5, True, "DCE3EB"), fillp, align=LEFT)
    for y in YEARS:
        c = YCOL[y]
        lab = f"{y}A" if y <= 2025 else f"{y}E"
        cell(ws, f"{c}{row}", lab, font, fillp, align=S.CENTER)
    ws[f"B{row}"].border = None

def fc_formula(ws, row, template, fmt=S.NF_M, font=S.CALC):
    """Write a formula across forecast cols F..O. {c}=col, {p}=prior col."""
    for c in FC:
        ws[f"{c}{row}"] = template.format(c=c, p=PREV[c])
        ws[f"{c}{row}"].number_format = fmt
        ws[f"{c}{row}"].font = font
        ws[f"{c}{row}"].alignment = S.RIGHT

def put_hist(ws, row, vals_m, fmt=S.NF_M, font=S.CALC, cols=HIST):
    for c, v in zip(cols, vals_m):
        cell(ws, f"{c}{row}", v, font, None, None, S.RIGHT, fmt)

def rowlabel(ws, row, text, font=S.LABEL, indent=0):
    c = cell(ws, f"B{row}", ("   " * indent) + text, font, align=LEFT)
    return c

def section(ws, row, text):
    cell(ws, f"B{row}", text, S.SECTION, align=LEFT)

def title_block(ws, title, subtitle, last_col="O"):
    ws.merge_cells(f"B1:{last_col}1")
    ws.merge_cells(f"B2:{last_col}2")
    cell(ws, "B1", title, S.TITLE, S.NAVY_FILL, align=LEFT)
    cell(ws, "B2", subtitle, S.SUBTITLE, S.NAVY_FILL, align=LEFT)
    for col in S.cols_between("B", last_col):
        ws[f"{col}1"].fill = S.NAVY_FILL
        ws[f"{col}2"].fill = S.NAVY_FILL
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 18

def stmt_widths(ws):
    set_widths(ws, {"A": 2.5, "B": 34})
    for c in COLS:
        set_widths(ws, {c: 9.5})

# ============================================================ ASSUMPTIONS
def build_assumptions(wb):
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    stmt_widths(ws)
    title_block(ws, "Key Assumptions & Drivers  —  Base Case",
                "Blue = input you can flex; the three statements & DCF recompute off this tab")
    r = 4
    hdr_years(ws, r); ws.row_dimensions[r].height = 16
    A = {}   # registry: name -> row

    def drv_row(row, label, vals, fmt, indent=1, font_hist=S.CALC):
        rowlabel(ws, row, label, S.LABEL, indent)
        # forecast inputs (blue)
        for c, v in zip(FC, vals):
            cell(ws, f"{c}{row}", v, S.INPUT, None, None, S.RIGHT, fmt)

    r = 5; section(ws, r, "REVENUE GROWTH (y/y)")
    r += 1; A['g_inp'] = r;  drv_row(r, "Indium Phosphide (InP) — AI/optical engine", D.DRIVERS_BASE['g_inp'], S.NF_PCT)
    r += 1; A['g_gaas'] = r; drv_row(r, "Gallium Arsenide (GaAs)", D.DRIVERS_BASE['g_gaas'], S.NF_PCT)
    r += 1; A['g_ge'] = r;   drv_row(r, "Germanium (Ge)", D.DRIVERS_BASE['g_ge'], S.NF_PCT)
    r += 1; A['g_raw'] = r;  drv_row(r, "Raw materials (consolidated JVs)", D.DRIVERS_BASE['g_raw'], S.NF_PCT)

    r += 2; section(ws, r, "MARGINS & OPERATING EXPENSE")
    r += 1; A['gm'] = r;     drv_row(r, "Gross margin (consolidated, GAAP)", D.DRIVERS_BASE['gross_margin'], S.NF_PCT)
    r += 1; A['rnd'] = r;    drv_row(r, "R&D as % of sales", D.DRIVERS_BASE['rnd_pct_sales'], S.NF_PCT)
    r += 1; A['sga_g'] = r;  drv_row(r, "SG&A growth (y/y)", D.DRIVERS_BASE['sga_growth'], S.NF_PCT)
    r += 1; A['eqjv'] = r;   drv_row(r, "Equity income from JV suppliers ($M)", [M(x) for x in D.DRIVERS_BASE['equity_jv']], S.NF_M)

    r += 2; section(ws, r, "WORKING CAPITAL (days)")
    r += 1; A['dso'] = r;    drv_row(r, "Days sales outstanding (AR)", D.DRIVERS_BASE['dso'], S.NF_M0)
    r += 1; A['dio'] = r;    drv_row(r, "Days inventory outstanding", D.DRIVERS_BASE['dio'], S.NF_M0)
    r += 1; A['dpo'] = r;    drv_row(r, "Days payable outstanding", D.DRIVERS_BASE['dpo'], S.NF_M0)

    r += 2; section(ws, r, "CAPEX & FINANCING ($M)")
    r += 1; A['capex'] = r;  drv_row(r, "Capital expenditure (capacity build)", [M(x) for x in D.DRIVERS_BASE['capex']], S.NF_M0)
    r += 1; A['raise'] = r;  drv_row(r, "Equity issuance (Apr-26 raise)", [540] + [0]*9, S.NF_M0)
    r += 1; A['debt'] = r;   drv_row(r, "Debt balance (China bank loans)", [69]*10, S.NF_M0)

    # ---- scalars (single input cells, placed in column E) ----
    r += 2; section(ws, r, "SCALAR INPUTS")
    def scalar(row, label, val, fmt):
        rowlabel(ws, row, label, S.LABEL, 1)
        cell(ws, f"E{row}", val, S.INPUT_B, None, None, S.CENTER, fmt)
    r += 1; A['cash_yield'] = r; scalar(r, "Yield on cash & investments", D.DRIVERS_BASE['cash_yield'], S.NF_PCT)
    r += 1; A['debt_rate'] = r;  scalar(r, "Interest rate on debt", D.DRIVERS_BASE['debt_rate'], S.NF_PCT)
    r += 1; A['tax'] = r;        scalar(r, "Tax rate (blended)", D.DRIVERS_BASE['tax_rate'], S.NF_PCT)
    r += 1; A['nci'] = r;        scalar(r, "NCI share of net income", D.DRIVERS_BASE['nci_share'], S.NF_PCT)
    r += 1; A['dep'] = r;        scalar(r, "D&A as % of prior net PP&E", D.DRIVERS_BASE['dep_pct_prior_ppe'], S.NF_PCT)
    r += 1; A['prepaid_g'] = r;  scalar(r, "Prepaid/other growth", D.DRIVERS_BASE['prepaid_growth'], S.NF_PCT)
    r += 1; A['accrued_g'] = r;  scalar(r, "Accrued/other growth", D.DRIVERS_BASE['accrued_growth'], S.NF_PCT)

    r += 2; section(ws, r, "DCF & VALUATION INPUTS")
    r += 1; A['wacc'] = r;     scalar(r, "WACC (discount rate)", D.DCF['wacc'], S.NF_PCT)
    r += 1; A['tg'] = r;       scalar(r, "Terminal growth rate", D.DCF['terminal_growth'], S.NF_PCT)
    r += 1; A['exit'] = r;     scalar(r, "Terminal EV/Sales (exit)", D.DCF['exit_ev_sales'], S.NF_X)
    r += 1; A['tvblend'] = r;  scalar(r, "TV weight: Gordon vs exit-mult", D.DCF['tv_blend'], S.NF_PCT)
    r += 1; A['shares'] = r;   scalar(r, "Diluted shares (M, post-raise)", D.MARKET['shares_out'], S.NF_M)
    r += 1; A['bridge'] = r;   scalar(r, "Net cash bridge ($M, incl raise)", M(R['bridge_cash']), S.NF_M0)
    r += 1; A['ncipct'] = r;   scalar(r, "Minority (NCI) economic stake", D.MARKET['nci_pct'], S.NF_PCT)
    r += 1; A['tongmei'] = r;  scalar(r, "Tongmei net cash for NCI bridge ($M)", M(R['bridge_cash'] - D.MARKET['raise_net_2026']*1000), S.NF_M0)
    r += 1; A['compmult'] = r; scalar(r, "Applied EV/Sales on FY27E (comps)", D.COMP_APPLIED_EV_SALES['base'], S.NF_X)

    # note
    r += 2
    ws.merge_cells(f"B{r}:O{r+1}")
    cell(ws, f"B{r}", "Inputs reflect management guidance (capex $30M→$100M→greenfield; >30% GM at ~$30M/qtr; ~40% long-run "
          "GM target), our base-case judgement, and a normalized-beta WACC. Forecast = 10 explicit years to capture the "
          "InP capacity build-out and subsequent harvest. Historical (2023–25) figures are audited actuals.", S.NOTE, align=LEFTT)
    ws.freeze_panes = "C5"
    return ws, A

# ============================================================ INCOME STATEMENT
def build_income_statement(wb, A):
    ws = wb.create_sheet("Income Statement")
    ws.sheet_view.showGridLines = False
    stmt_widths(ws)
    title_block(ws, "Consolidated Income Statement", "GAAP. Forecast cells are live formulas linked to Assumptions")
    AS = "Assumptions"
    BS = "Balance Sheet"
    r = 4; hdr_years(ws, r); ws.row_dimensions[r].height = 16

    IH = D.IS_HIST
    rr = {}
    r = 5; section(ws, r, "REVENUE")
    r += 1; rr['inp'] = r; rowlabel(ws, r, "Indium Phosphide (InP)", indent=1)
    put_hist(ws, r, [None, None, M(D.REV_MIX['fy2025'][0])])
    fc_formula(ws, r, "={p}%d*(1+%s!{c}$%d)" % (r, AS, A['g_inp']))
    r += 1; rr['gaas'] = r; rowlabel(ws, r, "Gallium Arsenide (GaAs)", indent=1)
    put_hist(ws, r, [None, None, M(D.REV_MIX['fy2025'][1])])
    fc_formula(ws, r, "={p}%d*(1+%s!{c}$%d)" % (r, AS, A['g_gaas']))
    r += 1; rr['ge'] = r; rowlabel(ws, r, "Germanium (Ge)", indent=1)
    put_hist(ws, r, [None, None, M(D.REV_MIX['fy2025'][2])])
    fc_formula(ws, r, "={p}%d*(1+%s!{c}$%d)" % (r, AS, A['g_ge']))
    r += 1; rr['raw'] = r; rowlabel(ws, r, "Raw materials (JV)", indent=1)
    put_hist(ws, r, [None, None, M(D.REV_MIX['fy2025'][3])])
    fc_formula(ws, r, "={p}%d*(1+%s!{c}$%d)" % (r, AS, A['g_raw']))
    r += 1; rr['rev'] = r; rowlabel(ws, r, "Total revenue", S.LABEL_B)
    put_hist(ws, r, [M(x) for x in IH['revenue']], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"=SUM({c}{rr['inp']}:{c}{rr['raw']})"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    for c in HIST + FC:
        ws[f"{c}{r}"].border = TOPLINE
    r += 1; rr['revg'] = r; rowlabel(ws, r, "  % growth", S.NOTE)
    for c in COLS[1:]:
        ws[f"{c}{r}"] = f"={c}{rr['rev']}/{PREV[c]}{rr['rev']}-1"
        ws[f"{c}{r}"].number_format = S.NF_PCT; ws[f"{c}{r}"].font = S.NOTE; ws[f"{c}{r}"].alignment = RIGHT

    r += 2; rr['cogs'] = r; rowlabel(ws, r, "Cost of revenue", indent=1)
    put_hist(ws, r, [M(x) for x in IH['cogs']])
    fc_formula(ws, r, "={c}%d*(1-%s!{c}$%d)" % (rr['rev'], AS, A['gm']))
    r += 1; rr['gp'] = r; rowlabel(ws, r, "Gross profit", S.LABEL_B)
    put_hist(ws, r, [M(x) for x in IH['gross_profit']], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['rev']}-{c}{rr['cogs']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['gm'] = r; rowlabel(ws, r, "  gross margin %", S.NOTE)
    for c in COLS:
        ws[f"{c}{r}"] = f"={c}{rr['gp']}/{c}{rr['rev']}"
        ws[f"{c}{r}"].number_format = S.NF_PCT; ws[f"{c}{r}"].font = S.NOTE; ws[f"{c}{r}"].alignment = RIGHT

    r += 2; rr['rnd'] = r; rowlabel(ws, r, "Research & development", indent=1)
    put_hist(ws, r, [M(x) for x in IH['rnd']])
    fc_formula(ws, r, "={c}%d*%s!{c}$%d" % (rr['rev'], AS, A['rnd']))
    r += 1; rr['sga'] = r; rowlabel(ws, r, "Selling, general & administrative", indent=1)
    put_hist(ws, r, [M(x) for x in IH['sga']])
    fc_formula(ws, r, "={p}%d*(1+%s!{c}$%d)" % (r, AS, A['sga_g']))
    r += 1; rr['opex'] = r; rowlabel(ws, r, "Total operating expense", S.LABEL_B)
    put_hist(ws, r, [M(IH['rnd'][i] + IH['sga'][i]) for i in range(3)], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['rnd']}+{c}{rr['sga']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['opinc'] = r; rowlabel(ws, r, "Operating income (loss)", S.LABEL_B)
    put_hist(ws, r, [M(x) for x in IH['op_income']], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['gp']}-{c}{rr['opex']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    for c in HIST + FC:
        ws[f"{c}{r}"].border = TOPLINE
    r += 1; rr['opm'] = r; rowlabel(ws, r, "  operating margin %", S.NOTE)
    for c in COLS:
        ws[f"{c}{r}"] = f"={c}{rr['opinc']}/{c}{rr['rev']}"
        ws[f"{c}{r}"].number_format = S.NF_PCT; ws[f"{c}{r}"].font = S.NOTE; ws[f"{c}{r}"].alignment = RIGHT

    r += 2; rr['eqjv'] = r; rowlabel(ws, r, "Equity income — JV suppliers", indent=1)
    put_hist(ws, r, [M(x) for x in IH['equity_jv']])
    for c in FC:
        ws[f"{c}{r}"] = f"={AS}!{c}${A['eqjv']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['intinc'] = r; rowlabel(ws, r, "Interest income (on cash pile)", indent=1)
    put_hist(ws, r, [None, None, None])
    for c in FC:   # (prior-year ending cash + this yr raise) * yield  -> non-circular
        ws[f"{c}{r}"] = f"=('{BS}'!{PREV[c]}6+{AS}!{c}${A['raise']})*{AS}!$E${A['cash_yield']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['intexp'] = r; rowlabel(ws, r, "Interest expense", indent=1)
    put_hist(ws, r, [None, None, None])
    for c in FC:
        ws[f"{c}{r}"] = f"=-{AS}!{PREV[c] if c!='F' else c}${A['debt']}*{AS}!$E${A['debt_rate']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['pretax'] = r; rowlabel(ws, r, "Pre-tax income (loss)", S.LABEL_B)
    put_hist(ws, r, [M(x) for x in IH['pretax']], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['opinc']}+{c}{rr['eqjv']}+{c}{rr['intinc']}+{c}{rr['intexp']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['tax'] = r; rowlabel(ws, r, "Income tax (provision)", indent=1)
    put_hist(ws, r, [-M(x) for x in IH['tax']])
    for c in FC:
        ws[f"{c}{r}"] = f"=-MAX(0,{c}{rr['pretax']})*{AS}!$E${A['tax']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['ni'] = r; rowlabel(ws, r, "Net income (loss) incl. NCI", S.LABEL_B)
    put_hist(ws, r, [M(x) for x in IH['net_incl_nci']], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['pretax']}+{c}{rr['tax']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['nci'] = r; rowlabel(ws, r, "Less: noncontrolling interest", indent=1)
    put_hist(ws, r, [M(x) for x in IH['nci']])
    for c in FC:
        ws[f"{c}{r}"] = f"=-{c}{rr['ni']}*{AS}!$E${A['nci']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['niaxt'] = r; rowlabel(ws, r, "Net income (loss) to AXT", S.LABEL_B)
    put_hist(ws, r, [M(x) for x in IH['net_to_axt']], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['ni']}+{c}{rr['nci']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    for c in HIST + FC:
        ws[f"{c}{r}"].border = DBL_TOP

    r += 2; rr['shares'] = r; rowlabel(ws, r, "Diluted weighted shares (M)", indent=1)
    put_hist(ws, r, [x/1000 for x in IH['wtd_shares']])
    for i, c in enumerate(FC):
        ws[f"{c}{r}"] = f"={AS}!$E${A['shares']}*(1.005^{i})"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; rr['eps'] = r; rowlabel(ws, r, "EPS, diluted ($)", S.LABEL_B)
    put_hist(ws, r, IH['eps'], fmt=S.NF_USD, font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{rr['niaxt']}/{c}{rr['shares']}"
        ws[f"{c}{r}"].number_format = S.NF_USD; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT

    r += 2
    ws.merge_cells(f"B{r}:O{r}")
    cell(ws, f"B{r}", "Note: interest income on the post-raise ~$600M cash balance (~$24M/yr) is the swing item that turns "
          "GAAP net income positive well before operating income does — a direct consequence of the April-2026 raise.", S.NOTE, align=LEFTW)
    ws.freeze_panes = "C5"
    return ws, rr

# ============================================================ BALANCE SHEET
def build_balance_sheet(wb, A, isr):
    ws = wb.create_sheet("Balance Sheet")
    ws.sheet_view.showGridLines = False
    stmt_widths(ws)
    title_block(ws, "Consolidated Balance Sheet", "Forecast linked to IS, Cash Flow & Assumptions; ties by construction")
    AS, IS, CF = "Assumptions", "Income Statement", "Cash Flow"
    BH = D.BS_HIST
    r = 4; hdr_years(ws, r); ws.row_dimensions[r].height = 16
    br = {}
    # column E = 2025 actual seed; D = 2024 actual
    r = 5; band(ws, r, "B", "O", "ASSETS", S.H2, S.NAVY2_FILL)
    r += 1; br['cash'] = r; rowlabel(ws, r, "Cash & short-term investments", indent=1)
    put_hist(ws, r, [None, M(BH['cash_sti'][0]), M(BH['cash_sti'][1])])
    for c in FC:
        ws[f"{c}{r}"] = f"='{CF}'!{c}20"   # ending cash from CF
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; br['restr'] = r; rowlabel(ws, r, "Restricted cash", indent=1)
    put_hist(ws, r, [None, M(BH['restricted'][0]), M(BH['restricted'][1])])
    fc_formula(ws, r, "=%g" % M(BH['restricted'][1]))
    r += 1; br['ar'] = r; rowlabel(ws, r, "Accounts receivable, net", indent=1)
    put_hist(ws, r, [None, M(BH['accounts_rec'][0]), M(BH['accounts_rec'][1])])
    fc_formula(ws, r, "='{IS}'!{c}%d/365*{AS}!{c}$%d".format(c="{c}", IS=IS, AS=AS) % (isr['rev'], A['dso']))
    r += 1; br['inv'] = r; rowlabel(ws, r, "Inventories", indent=1)
    put_hist(ws, r, [None, M(BH['inventory'][0]), M(BH['inventory'][1])])
    fc_formula(ws, r, "='{IS}'!{c}%d/365*{AS}!{c}$%d".format(c="{c}", IS=IS, AS=AS) % (isr['cogs'], A['dio']))
    r += 1; br['prepaid'] = r; rowlabel(ws, r, "Prepaid & other current assets", indent=1)
    put_hist(ws, r, [None, M(BH['prepaid_other'][0]), M(BH['prepaid_other'][1])])
    fc_formula(ws, r, "={p}%d*(1+%s!$E$%d)" % (r, AS, A['prepaid_g']))
    r += 1; br['tca'] = r; rowlabel(ws, r, "Total current assets", S.LABEL_B)
    put_hist(ws, r, [None, M(BH['total_ca'][0]), M(BH['total_ca'][1])], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"=SUM({c}{br['cash']}:{c}{br['prepaid']})"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT; ws[f"{c}{r}"].border = TOPLINE
    r += 1; br['ppe'] = r; rowlabel(ws, r, "Property, plant & equipment, net", indent=1)
    put_hist(ws, r, [None, M(BH['ppe_net'][0]), M(BH['ppe_net'][1])])
    # PP&E roll: prior + capex - D&A(=prior PP&E*dep%)
    fc_formula(ws, r, "={p}%d+{AS}!{c}$%d-{p}%d*{AS}!$E$%d".format(c="{c}", p="{p}", AS=AS) % (r, A['capex'], r, A['dep']))
    r += 1; br['rou'] = r; rowlabel(ws, r, "Operating lease ROU asset", indent=1)
    put_hist(ws, r, [None, M(BH['rou_asset'][0]), M(BH['rou_asset'][1])])
    fc_formula(ws, r, "=%g" % M(BH['rou_asset'][1]))
    r += 1; br['olta'] = r; rowlabel(ws, r, "Other long-term assets", indent=1)
    put_hist(ws, r, [None, M(BH['other_lt_assets'][0]), M(BH['other_lt_assets'][1])])
    fc_formula(ws, r, "=%g" % M(BH['other_lt_assets'][1]))
    r += 1; br['ta'] = r; rowlabel(ws, r, "TOTAL ASSETS", S.LABEL_B)
    put_hist(ws, r, [None, M(BH['total_assets'][0]), M(BH['total_assets'][1])], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{br['tca']}+{c}{br['ppe']}+{c}{br['rou']}+{c}{br['olta']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT; ws[f"{c}{r}"].border = DBL_TOP

    r += 2; band(ws, r, "B", "O", "LIABILITIES", S.H2, S.NAVY2_FILL)
    r += 1; br['ap'] = r; rowlabel(ws, r, "Accounts payable", indent=1)
    put_hist(ws, r, [None, M(BH['accounts_pay'][0]), M(BH['accounts_pay'][1])])
    fc_formula(ws, r, "='{IS}'!{c}%d/365*{AS}!{c}$%d".format(c="{c}", IS=IS, AS=AS) % (isr['cogs'], A['dpo']))
    r += 1; br['accr'] = r; rowlabel(ws, r, "Accrued & other current liab.", indent=1)
    put_hist(ws, r, [None, M(BH['accrued_other'][0]), M(BH['accrued_other'][1])])
    fc_formula(ws, r, "={p}%d*(1+%s!$E$%d)" % (r, AS, A['accrued_g']))
    r += 1; br['debt'] = r; rowlabel(ws, r, "Short-term debt (China loans)", indent=1)
    put_hist(ws, r, [None, M(BH['st_debt'][0]), M(BH['st_debt'][1])])
    for c in FC:
        ws[f"{c}{r}"] = f"={AS}!{c}${A['debt']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; br['tcl'] = r; rowlabel(ws, r, "Total current liabilities", S.LABEL_B)
    put_hist(ws, r, [None, M(BH['total_cl'][0]), M(BH['total_cl'][1])], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{br['ap']}+{c}{br['accr']}+{c}{br['debt']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT; ws[f"{c}{r}"].border = TOPLINE
    r += 1; br['ltl'] = r; rowlabel(ws, r, "LT lease & other liabilities", indent=1)
    put_hist(ws, r, [None, M(BH['lt_lease_other'][0]), M(BH['lt_lease_other'][1])])
    fc_formula(ws, r, "=%g" % M(BH['lt_lease_other'][1]))
    r += 1; br['tl'] = r; rowlabel(ws, r, "TOTAL LIABILITIES", S.LABEL_B)
    put_hist(ws, r, [None, M(BH['total_liab'][0]), M(BH['total_liab'][1])], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{br['tcl']}+{c}{br['ltl']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT; ws[f"{c}{r}"].border = TOPLINE

    r += 2; band(ws, r, "B", "O", "EQUITY", S.H2, S.NAVY2_FILL)
    r += 1; br['axteq'] = r; rowlabel(ws, r, "AXT stockholders' equity", indent=1)
    put_hist(ws, r, [None, M(BH['axt_equity'][0]), M(BH['axt_equity'][1])])
    # roll: prior + NI_to_AXT + raise + SBC
    for c in FC:
        ws[f"{c}{r}"] = f"={PREV[c]}{r}+'{IS}'!{c}{isr['niaxt']}+{AS}!{c}${A['raise']}+'{CF}'!{c}8"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; br['nci'] = r; rowlabel(ws, r, "Noncontrolling interests", indent=1)
    put_hist(ws, r, [None, M(BH['total_nci'][0]), M(BH['total_nci'][1])])
    for c in FC:
        ws[f"{c}{r}"] = f"={PREV[c]}{r}+'{IS}'!{c}{isr['ni']}*{AS}!$E${A['nci']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.CALC; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; br['te'] = r; rowlabel(ws, r, "TOTAL EQUITY", S.LABEL_B)
    put_hist(ws, r, [None, M(BH['axt_equity'][0] + BH['total_nci'][0]), M(BH['axt_equity'][1] + BH['total_nci'][1])], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{br['axteq']}+{c}{br['nci']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT; ws[f"{c}{r}"].border = TOPLINE
    r += 1; br['tle'] = r; rowlabel(ws, r, "TOTAL LIABILITIES & EQUITY", S.LABEL_B)
    put_hist(ws, r, [None, M(BH['total_assets'][0]), M(BH['total_assets'][1])], font=S.LABEL_B)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{br['tl']}+{c}{br['te']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.LABEL_B; ws[f"{c}{r}"].alignment = RIGHT
    r += 1; br['chk'] = r; rowlabel(ws, r, "Balance check (must = 0)", S.NOTE)
    for c in FC:
        ws[f"{c}{r}"] = f"={c}{br['ta']}-{c}{br['tle']}"
        ws[f"{c}{r}"].number_format = S.NF_M; ws[f"{c}{r}"].font = S.NOTE; ws[f"{c}{r}"].alignment = RIGHT
    ws.freeze_panes = "C5"
    return ws, br

# ============================================================ CASH FLOW
def build_cash_flow(wb, A, isr, bsr):
    ws = wb.create_sheet("Cash Flow")
    ws.sheet_view.showGridLines = False
    stmt_widths(ws)
    title_block(ws, "Consolidated Cash Flow", "Derived from the Income Statement & Balance Sheet (base case, live)")
    AS, IS, BS = "Assumptions", "Income Statement", "Balance Sheet"
    CFH = D.CF_HIST
    r = 4; hdr_years(ws, r); ws.row_dimensions[r].height = 16
    # fixed rows referenced elsewhere: 6=NI,7=D&A,8=SBC,9=dNWC,10=CFO,12=capex,13=CFI,15=raise,16=ddebt,17=CFF,18=dcash,19=begin,20=end
    r = 5; band(ws, r, "B", "O", "OPERATING ACTIVITIES", S.H2, S.NAVY2_FILL)
    rowlabel(ws, 6, "Net income (incl. NCI)", indent=1)
    put_hist(ws, 6, [None, None, M(D.IS_HIST['net_incl_nci'][2])])
    for c in FC: ws[f"{c}6"] = f"='{IS}'!{c}{isr['ni']}"; ws[f"{c}6"].number_format=S.NF_M; ws[f"{c}6"].font=S.CALC; ws[f"{c}6"].alignment=RIGHT
    rowlabel(ws, 7, "Depreciation & amortization", indent=1)
    put_hist(ws, 7, [M(x) for x in CFH['dep_amort']])
    for c in FC: ws[f"{c}7"] = f"='{BS}'!{PREV[c]}{bsr['ppe']}*{AS}!$E${A['dep']}"; ws[f"{c}7"].number_format=S.NF_M; ws[f"{c}7"].font=S.CALC; ws[f"{c}7"].alignment=RIGHT
    rowlabel(ws, 8, "Stock-based compensation", indent=1)
    put_hist(ws, 8, [M(x) for x in CFH['sbc']])
    for i, c in enumerate(FC): ws[f"{c}8"] = f"={M(D.CF_HIST['sbc'][-1])}*(1.05^{i+1})"; ws[f"{c}8"].number_format=S.NF_M; ws[f"{c}8"].font=S.CALC; ws[f"{c}8"].alignment=RIGHT
    rowlabel(ws, 9, "Change in working capital", indent=1)
    put_hist(ws, 9, [None, None, None])
    # dNWC = -( d(AR)+d(Inv)+d(Prepaid) - d(AP) - d(Accrued) )
    for c in FC:
        p = PREV[c]
        b = f"'{BS}'!"
        ws[f"{c}9"] = (f"=-(({b}{c}{bsr['ar']}-{b}{p}{bsr['ar']})+({b}{c}{bsr['inv']}-{b}{p}{bsr['inv']})+"
                       f"({b}{c}{bsr['prepaid']}-{b}{p}{bsr['prepaid']})-({b}{c}{bsr['ap']}-{b}{p}{bsr['ap']})-"
                       f"({b}{c}{bsr['accr']}-{b}{p}{bsr['accr']}))")
        ws[f"{c}9"].number_format=S.NF_M; ws[f"{c}9"].font=S.CALC; ws[f"{c}9"].alignment=RIGHT
    rowlabel(ws, 10, "Cash from operations", S.LABEL_B)
    put_hist(ws, 10, [M(x) for x in CFH['cfo']], font=S.LABEL_B)
    for c in FC: ws[f"{c}10"] = f"=SUM({c}6:{c}9)"; ws[f"{c}10"].number_format=S.NF_M; ws[f"{c}10"].font=S.LABEL_B; ws[f"{c}10"].alignment=RIGHT; ws[f"{c}10"].border=TOPLINE

    band(ws, 11, "B", "O", "INVESTING ACTIVITIES", S.H2, S.NAVY2_FILL)
    rowlabel(ws, 12, "Capital expenditure", indent=1)
    put_hist(ws, 12, [M(x) for x in CFH['capex']])
    for c in FC: ws[f"{c}12"] = f"=-{AS}!{c}${A['capex']}"; ws[f"{c}12"].number_format=S.NF_M; ws[f"{c}12"].font=S.CALC; ws[f"{c}12"].alignment=RIGHT
    rowlabel(ws, 13, "Cash from investing", S.LABEL_B)
    put_hist(ws, 13, [M(x) for x in CFH['cfi']], font=S.LABEL_B)
    for c in FC: ws[f"{c}13"] = f"={c}12"; ws[f"{c}13"].number_format=S.NF_M; ws[f"{c}13"].font=S.LABEL_B; ws[f"{c}13"].alignment=RIGHT; ws[f"{c}13"].border=TOPLINE

    band(ws, 14, "B", "O", "FINANCING ACTIVITIES", S.H2, S.NAVY2_FILL)
    rowlabel(ws, 15, "Equity issuance (raise)", indent=1)
    put_hist(ws, 15, [None, None, 95.2])
    for c in FC: ws[f"{c}15"] = f"={AS}!{c}${A['raise']}"; ws[f"{c}15"].number_format=S.NF_M; ws[f"{c}15"].font=S.CALC; ws[f"{c}15"].alignment=RIGHT
    rowlabel(ws, 16, "Change in debt", indent=1)
    put_hist(ws, 16, [None, None, None])
    for c in FC:
        if c == 'F':
            ws[f"{c}16"] = f"={AS}!{c}${A['debt']}-{M(D.BS_HIST['st_debt'][1])}"
        else:
            ws[f"{c}16"] = f"={AS}!{c}${A['debt']}-{AS}!{PREV[c]}${A['debt']}"
        ws[f"{c}16"].number_format=S.NF_M; ws[f"{c}16"].font=S.CALC; ws[f"{c}16"].alignment=RIGHT
    rowlabel(ws, 17, "Cash from financing", S.LABEL_B)
    put_hist(ws, 17, [None, None, M(D.CF_HIST['cff'][2])], font=S.LABEL_B)
    for c in FC: ws[f"{c}17"] = f"={c}15+{c}16"; ws[f"{c}17"].number_format=S.NF_M; ws[f"{c}17"].font=S.LABEL_B; ws[f"{c}17"].alignment=RIGHT; ws[f"{c}17"].border=TOPLINE

    rowlabel(ws, 18, "Net change in cash", S.LABEL_B)
    for c in FC: ws[f"{c}18"] = f"={c}10+{c}13+{c}17"; ws[f"{c}18"].number_format=S.NF_M; ws[f"{c}18"].font=S.LABEL_B; ws[f"{c}18"].alignment=RIGHT
    rowlabel(ws, 19, "Cash, beginning of year", indent=1)
    for c in FC:
        ref = f"{M(D.BS_HIST['cash_sti'][1])}" if c == 'F' else f"{PREV[c]}20"
        ws[f"{c}19"] = f"={ref}"; ws[f"{c}19"].number_format=S.NF_M; ws[f"{c}19"].font=S.CALC; ws[f"{c}19"].alignment=RIGHT
    rowlabel(ws, 20, "Cash, end of year", S.LABEL_B)
    for c in FC: ws[f"{c}20"] = f"={c}19+{c}18"; ws[f"{c}20"].number_format=S.NF_M; ws[f"{c}20"].font=S.LABEL_B; ws[f"{c}20"].alignment=RIGHT; ws[f"{c}20"].border=DBL_TOP
    ws.freeze_panes = "C5"
    return ws

# ============================================================ DCF
def ps_sens(wacc, g, exitm):
    """Base-case per-share value for a (WACC, terminal g, exit mult) point (reuses base FCF)."""
    fcf, rev, nopat = R['fcf'], R['rev'], R['nopat']
    n = len(fcf)
    df = [1/((1+wacc)**(t+0.5)) for t in range(n)]
    pv = sum(fcf[t]*df[t] for t in range(n))
    tvg = (nopat[-1]*(1+g) - g*R['nwc_last'])/(wacc-g)
    tv = D.DCF['tv_blend']*tvg + (1-D.DCF['tv_blend'])*rev[-1]*exitm
    ev = pv + tv*df[-1]
    tong = R['bridge_cash'] - D.MARKET['raise_net_2026']*1000
    eq = ev + R['bridge_cash'] - D.MARKET['nci_pct']*(ev + tong)
    return eq/(D.MARKET['shares_out']*1000)


def build_dcf(wb, A, isr, bsr):
    ws = wb.create_sheet("DCF")
    ws.sheet_view.showGridLines = False
    stmt_widths(ws)
    title_block(ws, "Discounted Cash Flow  —  Base Case", "Unlevered FCF, 10-yr explicit + terminal; mid-year convention")
    AS, IS, BS, CF = "Assumptions", "Income Statement", "Balance Sheet", "Cash Flow"
    r = 4; hdr_years(ws, r); ws.row_dimensions[r].height = 16
    section(ws, 5, "UNLEVERED FREE CASH FLOW ($M)")
    rowlabel(ws, 6, "EBIT (operating income)", indent=1)
    for c in FC: ws[f"{c}6"]=f"='{IS}'!{c}{isr['opinc']}"; ws[f"{c}6"].number_format=S.NF_M; ws[f"{c}6"].alignment=RIGHT; ws[f"{c}6"].font=S.CALC
    rowlabel(ws, 7, "+ Equity income (JV)", indent=1)
    for c in FC: ws[f"{c}7"]=f"='{IS}'!{c}{isr['eqjv']}"; ws[f"{c}7"].number_format=S.NF_M; ws[f"{c}7"].alignment=RIGHT; ws[f"{c}7"].font=S.CALC
    rowlabel(ws, 8, "- Cash taxes on EBIT", indent=1)
    for c in FC: ws[f"{c}8"]=f"=-MAX(0,{c}6+{c}7)*{AS}!$E${A['tax']}"; ws[f"{c}8"].number_format=S.NF_M; ws[f"{c}8"].alignment=RIGHT; ws[f"{c}8"].font=S.CALC
    rowlabel(ws, 9, "NOPAT", S.LABEL_B)
    for c in FC: ws[f"{c}9"]=f"={c}6+{c}7+{c}8"; ws[f"{c}9"].number_format=S.NF_M; ws[f"{c}9"].alignment=RIGHT; ws[f"{c}9"].font=S.LABEL_B; ws[f"{c}9"].border=TOPLINE
    rowlabel(ws, 10, "+ Depreciation & amortization", indent=1)
    for c in FC: ws[f"{c}10"]=f"='{CF}'!{c}7"; ws[f"{c}10"].number_format=S.NF_M; ws[f"{c}10"].alignment=RIGHT; ws[f"{c}10"].font=S.CALC
    rowlabel(ws, 11, "- Capital expenditure", indent=1)
    for c in FC: ws[f"{c}11"]=f"='{CF}'!{c}12"; ws[f"{c}11"].number_format=S.NF_M; ws[f"{c}11"].alignment=RIGHT; ws[f"{c}11"].font=S.CALC
    rowlabel(ws, 12, "- Increase in working capital", indent=1)
    for c in FC: ws[f"{c}12"]=f"='{CF}'!{c}9"; ws[f"{c}12"].number_format=S.NF_M; ws[f"{c}12"].alignment=RIGHT; ws[f"{c}12"].font=S.CALC
    rowlabel(ws, 13, "Unlevered free cash flow", S.LABEL_B)
    for c in FC: ws[f"{c}13"]=f"={c}9+{c}10+{c}11+{c}12"; ws[f"{c}13"].number_format=S.NF_M; ws[f"{c}13"].alignment=RIGHT; ws[f"{c}13"].font=S.LABEL_B; ws[f"{c}13"].border=DBL_TOP
    rowlabel(ws, 14, "Discount period (mid-year)", S.NOTE)
    for i, c in enumerate(FC): ws[f"{c}14"]=i+0.5; ws[f"{c}14"].number_format='0.0'; ws[f"{c}14"].alignment=RIGHT; ws[f"{c}14"].font=S.NOTE
    rowlabel(ws, 15, "Discount factor", S.NOTE)
    for c in FC: ws[f"{c}15"]=f"=1/(1+{AS}!$E${A['wacc']})^{c}14"; ws[f"{c}15"].number_format='0.000'; ws[f"{c}15"].alignment=RIGHT; ws[f"{c}15"].font=S.NOTE
    rowlabel(ws, 16, "PV of FCF", S.LABEL_B)
    for c in FC: ws[f"{c}16"]=f"={c}13*{c}15"; ws[f"{c}16"].number_format=S.NF_M; ws[f"{c}16"].alignment=RIGHT; ws[f"{c}16"].font=S.LABEL_B

    # ---- valuation summary (cols B-D) ----
    nwc_last = f"'{BS}'!{LASTCOL}{bsr['ar']}+'{BS}'!{LASTCOL}{bsr['inv']}+'{BS}'!{LASTCOL}{bsr['prepaid']}-'{BS}'!{LASTCOL}{bsr['ap']}-'{BS}'!{LASTCOL}{bsr['accr']}"
    rows = [
        ("PV of explicit FCF (2026–35)", f"=SUM(F16:{LASTCOL}16)", S.NF_M, S.CALC),
        ("Terminal value — Gordon (norm.)", f"=({LASTCOL}9*(1+{AS}!$E${A['tg']})-{AS}!$E${A['tg']}*({nwc_last}))/({AS}!$E${A['wacc']}-{AS}!$E${A['tg']})", S.NF_M, S.CALC),
        ("Terminal value — exit multiple", f"='{IS}'!{LASTCOL}{isr['rev']}*{AS}!$E${A['exit']}", S.NF_M, S.CALC),
        ("Blended terminal value", f"={AS}!$E${A['tvblend']}*C20+(1-{AS}!$E${A['tvblend']})*C21", S.NF_M, S.LABEL_B),
        ("PV of terminal value", f"=C22*{LASTCOL}15", S.NF_M, S.CALC),
        ("Enterprise value", "=C19+C23", S.NF_M, S.LABEL_B),
        ("+ Net cash (incl. Apr-26 raise)", f"={AS}!$E${A['bridge']}", S.NF_M, S.CALC),
        ("- Value of noncontrolling int.", f"=-{AS}!$E${A['ncipct']}*(C24+{AS}!$E${A['tongmei']})", S.NF_M, S.CALC),
        ("Equity value to AXT", "=C24+C25+C26", S.NF_M, S.LABEL_B),
        ("÷ Diluted shares (M)", f"={AS}!$E${A['shares']}", S.NF_M, S.CALC),
        ("DCF VALUE PER SHARE", "=C27/C28", S.NF_USD, S.LABEL_B),
        ("Current price", f"={D.MARKET['ref_price']}", S.NF_USD, S.CALC),
        ("Implied upside / (downside)", "=C29/C30-1", S.NF_PCT, S.LABEL_B),
    ]
    section(ws, 18, "VALUATION SUMMARY ($M)")
    rr = 19
    for lab, frm, fmt, fnt in rows:
        rowlabel(ws, rr, lab, fnt, indent=1)
        cell(ws, f"C{rr}", frm, fnt, None, None, RIGHT, fmt)
        if lab.startswith("DCF VALUE"):
            ws[f"B{rr}"].fill = S.GOLD_FILL; ws[f"C{rr}"].fill = S.GOLD_FILL
            ws[f"B{rr}"].font = S.F(11, True, S.NAVY); ws[f"C{rr}"].font = S.F(12, True, S.NAVY)
        rr += 1
    ws.merge_cells("B33:D33")
    cell(ws, "B33", "Heavy front-loaded capex ($30M→$100M→greenfield) makes PV of explicit FCF negative — the value is in "
         "the post-build harvest & terminal. This is why a low-FCF-conversion, capital-intensive business is worth far "
         "less than its sales-multiple suggests.", S.NOTE, align=LEFTT)
    ws.row_dimensions[33].height = 42

    # ---- sensitivity: WACC (rows) x terminal growth (cols) ----
    section(ws, 36, "SENSITIVITY — DCF value/share:  WACC (down) × terminal growth (across)")
    waccs = [0.10, 0.11, 0.12, 0.13, 0.14]
    gs = [0.025, 0.030, 0.035, 0.040, 0.045]
    cell(ws, "C37", "term g →", S.NOTE, S.NAVY2_FILL, align=CENTER)
    for j, g in enumerate(gs):
        cell(ws, f"{get_column_letter(4+j)}37", g, S.F(9, True, S.WHITE), S.NAVY2_FILL, None, CENTER, S.NF_PCT)
    for i, w in enumerate(waccs):
        rrow = 38+i
        cell(ws, f"C{rrow}", w, S.F(9, True, S.WHITE), S.NAVY2_FILL, None, CENTER, S.NF_PCT)
        for j, g in enumerate(gs):
            val = ps_sens(w, g, D.DCF['exit_ev_sales'])
            cc = f"{get_column_letter(4+j)}{rrow}"
            base = abs(w-0.12) < 1e-9 and abs(g-0.035) < 1e-9
            cell(ws, cc, val, S.F(9, True, S.NAVY) if base else S.F(9), S.GOLD_FILL if base else S.LIGHT2_FILL, S.BOX, CENTER, S.NF_USD0)
    cell(ws, "C44", "Even at a 10% WACC and 4.5% terminal growth, base-case value stays well below the current price.", S.NOTE, align=LEFT)
    ws.merge_cells("C44:K44")
    set_widths(ws, {"B": 30, "C": 12})
    ws.freeze_panes = "C5"
    return ws


# ============================================================ COMPARABLES
def build_comps(wb, A, isr):
    ws = wb.create_sheet("Comparables")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2.5, "B": 8, "C": 16, "D": 11, "E": 11, "F": 10, "G": 11, "H": 10, "I": 11, "J": 30})
    title_block(ws, "Comparable Company Analysis", "Mid-June 2026. AXTI trades richer than every profitable comp on sales", "J")
    hdrs = ["Ticker", "Company", "Mkt cap $B", "EV $B", "P/S TTM", "EV/Sales", "Gross mgn", "Rev growth", "Notes"]
    r = 4
    for j, h in enumerate(hdrs):
        cell(ws, f"{get_column_letter(2+j)}{r}", h, S.H2, S.NAVY2_FILL, None, CENTERW)
    ws.row_dimensions[r].height = 26
    tier_lab = {"core": ("COMPOUND-SEMI SUBSTRATE / MATERIALS (closest)", S.LIGHT_FILL),
                "optical": ("AI OPTICAL / PHOTONICS (premium-multiple read-across)", S.LIGHT2_FILL),
                "context": ("CONTEXT / LOOSE ANCHORS", S.WHITE_FILL)}
    r = 5
    last_tier = None
    for row in D.COMPS:
        tk, nm, mc, ev, ps, evs, gm, g, tier, note = row
        if tier != last_tier:
            band(ws, r, "B", "J", tier_lab[tier][0], S.F(9.5, True, S.WHITE), S.SLATE if False else fill(S.SLATE))
            r += 1; last_tier = tier
        vals = [tk, nm, mc, ev, ps, evs, gm, g, note]
        fmts = [None, None, S.NF_M, S.NF_M, S.NF_X, S.NF_X, S.NF_PCT0, S.NF_PCT0, None]
        for j, (v, fm) in enumerate(zip(vals, fmts)):
            col = get_column_letter(2+j)
            al = LEFT if j in (0, 1, 8) else CENTER
            fnt = S.LABEL_B if j == 0 else (S.NOTE if j == 8 else S.LABEL)
            if tk == "POET" and j in (4, 5):
                v = "n.m."; fm = None
            cell(ws, f"{col}{r}", v, fnt, None, S.BOX, al, fm)
        ws.row_dimensions[r].height = 24
        r += 1

    # applied valuation
    r += 1; section(ws, r, "IMPLIED VALUATION — apply EV/Sales to AXT FY2027E revenue")
    AS, IS = "Assumptions", "Income Statement"
    items = [
        ("Comp median EV/Sales (meaningful comps)", "≈9.5x", None, S.CALC),
        ("Applied EV/Sales multiple (base, growth-adj.)", f"={AS}!$E${A['compmult']}", S.NF_X, S.INPUT_B),
        ("AXT FY2027E revenue ($M)", f"='{IS}'!G{isr['rev']}", S.NF_M, S.CALC),
        ("Implied enterprise value ($M)", f"=C{r+2}*C{r+3}", S.NF_M, S.LABEL_B),
        ("+ Net cash incl. raise ($M)", f"={AS}!$E${A['bridge']}", S.NF_M, S.CALC),
        ("- Noncontrolling interest ($M)", f"=-{AS}!$E${A['ncipct']}*(C{r+4}+{AS}!$E${A['tongmei']})", S.NF_M, S.CALC),
        ("Equity value to AXT ($M)", f"=C{r+4}+C{r+5}+C{r+6}", S.NF_M, S.LABEL_B),
        ("Relative-value per share ($)", f"=C{r+7}/{AS}!$E${A['shares']}", S.NF_USD, S.LABEL_B),
    ]
    rr = r+1
    for lab, frm, fmt, fnt in items:
        rowlabel(ws, rr, lab, fnt, indent=1)
        if frm is not None and str(frm).startswith("="):
            cell(ws, f"C{rr}", frm, fnt, None, None, RIGHT, fmt)
        else:
            cell(ws, f"C{rr}", frm, fnt, None, None, RIGHT, fmt)
        if lab.startswith("Relative-value"):
            ws[f"B{rr}"].fill = S.GOLD_FILL; ws[f"C{rr}"].fill = S.GOLD_FILL
            ws[f"B{rr}"].font = S.F(11, True, S.NAVY); ws[f"C{rr}"].font = S.F(12, True, S.NAVY)
        rr += 1
    set_widths(ws, {"C": 18})
    rr += 1
    ws.merge_cells(f"B{rr}:J{rr}")
    cell(ws, f"B{rr}", "AXTI currently trades at ~37x FY2027E sales — above LITE (28x) and MACOM (26x), the priciest profitable "
         "comps, despite lower margins, China-permit risk, and a smaller addressable market. Our applied 14x already embeds a "
         "growth/scarcity premium to the ~9.5x comp median.", S.NOTE, align=LEFTT)
    ws.row_dimensions[rr].height = 40
    return ws


# ============================================================ SCENARIOS + football field
def build_scenarios(wb):
    ws = wb.create_sheet("Scenarios")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2.5, "B": 30, "C": 14, "D": 14, "E": 14, "F": 3, "G": 16, "H": 12, "I": 12, "J": 12})
    title_block(ws, "Scenario Analysis & Price Target", "Probability-weighted bull / base / bear across both valuation lenses", "J")
    sb, bs, bl = compute("bear"), compute("base"), compute("bull")
    w = D.SCENARIO_WEIGHTS

    cell(ws, "B4", "", None, S.NAVY2_FILL)
    for j, (lab, key) in enumerate([("BEAR", sb), ("BASE", bs), ("BULL", bl)]):
        c = get_column_letter(3+j)
        cell(ws, f"{c}4", f"{lab}  ({int(w[lab.lower()]*100)}%)", S.H2, S.NAVY2_FILL, None, CENTER)
    cell(ws, "B4", "Scenario  →", S.H2, S.NAVY2_FILL, None, LEFT)
    rows = [
        ("InP revenue 2030E ($M)", lambda d: M(d['inp'][4]), S.NF_M0),
        ("Total revenue 2027E ($M)", lambda d: M(d['rev'][1]), S.NF_M0),
        ("Total revenue 2030E ($M)", lambda d: M(d['rev'][4]), S.NF_M0),
        ("Total revenue 2035E ($M)", lambda d: M(d['rev'][9]), S.NF_M0),
        ("Gross margin 2030E", lambda d: d['gm'][4], S.NF_PCT),
        ("EPS 2030E ($)", lambda d: d['eps'][4], S.NF_USD),
        ("EPS 2035E ($)", lambda d: d['eps'][9], S.NF_USD),
        ("WACC", lambda d: d['wacc'], S.NF_PCT),
        ("Terminal EV/Sales", lambda d: d['exit_mult'], S.NF_X),
        ("__sep", None, None),
        ("DCF value / share ($)", lambda d: d['px'], S.NF_USD),
        ("Relative-value (comps) / share ($)", lambda d: d['comp_px'], S.NF_USD),
    ]
    r = 5
    for lab, fn, fmt in rows:
        if lab == "__sep":
            band(ws, r, "B", "E", "VALUATION OUTPUTS", S.F(9.5, True, S.WHITE), fill(S.SLATE)); r += 1; continue
        rowlabel(ws, r, lab, S.LABEL_B if "share" in lab else S.LABEL, indent=1)
        for j, d in enumerate([sb, bs, bl]):
            c = get_column_letter(3+j)
            val = fn(d)
            hl = "share" in lab
            cell(ws, f"{c}{r}", val, S.LABEL_B if hl else S.LABEL, S.LIGHT2_FILL if hl else None, None, CENTER, fmt)
        r += 1

    # weighted price target
    r += 1
    section(ws, r, "12-MONTH PRICE TARGET")
    dcf_pt = w['bear']*sb['px'] + w['base']*bs['px'] + w['bull']*bl['px']
    comp_pt = w['bear']*sb['comp_px'] + w['base']*bs['comp_px'] + w['bull']*bl['comp_px']
    blend = D.PT_WEIGHTS['dcf']*dcf_pt + D.PT_WEIGHTS['comps']*comp_pt
    pt = comp_pt   # headline target = prob-weighted relative value (the metric the stock trades on)
    summ = [
        ("Prob-weighted DCF (intrinsic value)", dcf_pt, S.NF_USD, S.CALC),
        ("Blended cross-check (75% comps / 25% DCF)", blend, S.NF_USD, S.CALC),
        ("12-MONTH PRICE TARGET  (relative value)", pt, S.NF_USD, S.LABEL_B),
        ("Current price (Jun 16 '26)", D.MARKET['ref_price'], S.NF_USD, S.CALC),
        ("Implied downside", pt/D.MARKET['ref_price']-1, S.NF_PCT, S.LABEL_B),
    ]
    for lab, val, fmt, fnt in summ:
        r += 1
        rowlabel(ws, r, lab, fnt, indent=1)
        cell(ws, f"C{r}", val, fnt, None, None, CENTER, fmt)
        if lab.startswith("12-MONTH"):
            for cc in ["B", "C"]:
                ws[f"{cc}{r}"].fill = S.GOLD_FILL
            ws[f"B{r}"].font = S.F(11, True, S.NAVY); ws[f"C{r}"].font = S.F(13, True, S.NAVY)

    # ---- football field data + chart (cols G-J) ----
    section(ws, 4, None) if False else None
    cell(ws, "G4", "FOOTBALL FIELD ($/share)", S.H2, S.NAVY2_FILL, None, LEFT)
    ws.merge_cells("G4:J4")
    ff = [
        ("Bear case", min(sb['px'], sb['comp_px']), max(sb['px'], sb['comp_px'])),
        ("DCF (scenarios)", sb['px'], bl['px']),
        ("Base case", min(bs['px'], bs['comp_px']), max(bs['px'], bs['comp_px'])),
        ("Comps (scenarios)", sb['comp_px'], bl['comp_px']),
        ("Bull case", min(bl['px'], bl['comp_px']), max(bl['px'], bl['comp_px'])),
        ("Analyst range", D.ANALYSTS['low_pt'], D.ANALYSTS['high_pt']),
        ("52-wk range", D.MARKET['wk52_low'], D.MARKET['wk52_high']),
    ]
    cell(ws, "G5", "Method", S.F(9, True, S.WHITE), S.SLATE if False else fill(S.SLATE), None, LEFT)
    cell(ws, "H5", "Low", S.F(9, True, S.WHITE), fill(S.SLATE), None, CENTER)
    cell(ws, "I5", "Span", S.F(9, True, S.WHITE), fill(S.SLATE), None, CENTER)
    cell(ws, "J5", "High", S.F(9, True, S.WHITE), fill(S.SLATE), None, CENTER)
    rr = 6
    for lab, lo, hi in ff:
        cell(ws, f"G{rr}", lab, S.LABEL, None, None, LEFT)
        cell(ws, f"H{rr}", lo, S.CALC, None, None, CENTER, S.NF_USD0)
        cell(ws, f"I{rr}", hi-lo, S.CALC, None, None, CENTER, S.NF_USD0)
        cell(ws, f"J{rr}", hi, S.CALC, None, None, CENTER, S.NF_USD0)
        rr += 1
    # current price & PT reference rows
    cell(ws, f"G{rr}", "Current price", S.INPUT_B, None, None, LEFT); cell(ws, f"H{rr}", D.MARKET['ref_price'], S.INPUT, None,None,CENTER,S.NF_USD0); cell(ws, f"I{rr}", 0.5, S.CALC,None,None,CENTER); cell(ws, f"J{rr}", D.MARKET['ref_price'], S.INPUT,None,None,CENTER,S.NF_USD0); rr += 1
    cell(ws, f"G{rr}", "Our price target", S.F(10, True, S.GOLD if False else "B26A00"), None, None, LEFT); cell(ws, f"H{rr}", pt, S.CALC,None,None,CENTER,S.NF_USD0); cell(ws, f"I{rr}", 0.5,S.CALC,None,None,CENTER); cell(ws, f"J{rr}", pt, S.CALC,None,None,CENTER,S.NF_USD0)

    chart = BarChart()
    chart.type = "bar"; chart.grouping = "stacked"; chart.overlap = 100
    chart.title = "Valuation football field — fair value vs. $93 market price"
    chart.height = 8.5; chart.width = 17
    data_lo = Reference(ws, min_col=8, min_row=5, max_row=rr)   # Low (invisible base)
    data_sp = Reference(ws, min_col=9, min_row=5, max_row=rr)   # Span (visible)
    cats = Reference(ws, min_col=7, min_row=6, max_row=rr)
    chart.add_data(data_lo, titles_from_data=True)
    chart.add_data(data_sp, titles_from_data=True)
    chart.set_categories(cats)
    s0 = chart.series[0]; s0.graphicalProperties.noFill = True
    s1 = chart.series[1]; s1.graphicalProperties.solidFill = S.GOLD
    chart.legend = None
    chart.x_axis.delete = False; chart.y_axis.delete = False
    chart.x_axis.title = "$ per share"
    ws.add_chart(chart, "G18")
    return ws, pt, dcf_pt, comp_pt, (sb, bs, bl)


# ============================================================ THESIS
def build_thesis(wb):
    ws = wb.create_sheet("Investment Thesis")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2.5, "B": 60, "C": 60})
    title_block(ws, "Investment Thesis & Catalysts", "AXT, Inc. (NASDAQ: AXTI)  —  the bottleneck is policy & price, not demand", "C")
    r = 4
    def para(row, head, body, headcol=S.NAVY):
        cell(ws, f"B{row}", head, S.F(11, True, headcol), align=LEFT)
        ws.merge_cells(f"B{row+1}:C{row+1}")
        cell(ws, f"B{row+1}", body, S.F(9.5), align=LEFTT)
        ws.row_dimensions[row+1].height = max(28, 12*(len(body)//95+1))
        return row+2

    cell(ws, "B4", "OUR VIEW:  Underperform (Sell).  Price target $40 vs. $93 — the AI-optical re-rating has overshot fundamentals.",
         S.F(12, True, S.RED), S.RED_FILL, align=LEFTW); ws.merge_cells("B4:C4"); ws.row_dimensions[4].height = 30
    r = 6
    r = para(r, "1.  Demand is real and structural — that is not the debate.",
        "Indium phosphide (InP) is the enabling substrate for AI data-center optics (EML/DFB lasers, silicon photonics, "
        "800G→1.6T transceivers, co-packaged optics). AXT's InP backlog hit a record >$100M, InP passed 50% of revenue in "
        "Q1'26, and management guides its first quarterly profit in years in Q2'26. AXT is the #2 merchant InP supplier "
        "(~35-40% share; AXT+Sumitomo ≈ 80%).")
    r = para(r, "2.  The real bottleneck is Chinese export permits — a throttle the government, not AXT, controls.",
        "AXT manufactures ALL substrates in China (Tongmei). Since Feb-2025 InP needs a per-order MOFCOM permit (~60 "
        "business days). This caused the Q4'25 miss ($23M vs $27-30M guide). Non-US permits are flowing in 2026 but "
        "US-bound permits remain pending — North America fell to ~2% of revenue. Revenue cadence is set by permits, not orders.")
    r = para(r, "3.  Valuation is the problem: ~37x FY2027E sales prices in a TAM explosion beyond our bull case.",
        "Our DCF — even crediting a successful ramp to ~$375M revenue and 40% gross margin — yields ~$14-17/share, because "
        "AXT is capital- and inventory-intensive (cumulative capex ~$650M; FCF stays negative through ~2029). Relative value "
        "on comps gives ~$40. Both are far below $93. The merchant InP TAM is only ~$200-400M; the price needs it to 5-10x.")
    r = para(r, "4.  The April-2026 $550M raise is a double-edged sword.",
        "It removes solvency risk and funds the InP build (post-raise net cash ~$600M, ~$9/share, throwing off ~$24M/yr of "
        "interest income that flatters GAAP EPS). But it diluted holders ~18% near the highs, and the heavy capex it funds "
        "is exactly what depresses free cash flow and the DCF.")
    r = para(r, "5.  Catalysts (both directions).",
        "UP: US InP permits granted; Q2-Q4'26 profitability & InP backlog growth; 6-inch InP qualification; Tongmei STAR "
        "IPO finally clears (clears the ~$49M redemption put).  DOWN: permit denials/delays; AI-optical capex digestion or "
        "InP price normalization; a need for further capital for the greenfield; multiple compression from ~37x sales.")
    r = para(r, "6.  Why we differ from the Street ($88 mean target).",
        "Consensus extrapolates the InP ramp and applies AI-optical multiples. We think the market is paying an AI-optical "
        "multiple for a low-FCF-conversion, China-domiciled materials company whose throughput is gated by a foreign "
        "government. We would revisit constructively below ~$40, or on confirmation the InP TAM is structurally re-basing higher.",
        headcol=S.AMBER)
    r += 1
    ws.merge_cells(f"B{r}:C{r}")
    cell(ws, f"B{r}", "Risk to our call: AI-optical demand can stay euphoric and the thin post-float can squeeze higher; this is a "
         "valuation/risk-reward call, not a thesis that InP demand fails. Size accordingly.", S.NOTE, align=LEFTT)
    ws.row_dimensions[r].height = 30
    return ws


# ============================================================ COVER
def build_cover(wb, pt, dcf_pt, comp_pt, scen):
    sb, bs, bl = scen
    ws = wb.create_sheet("Cover", 0)
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2.5, "B": 20, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 6})
    px = D.MARKET['ref_price']
    # banner
    ws.merge_cells("B2:H2"); ws.merge_cells("B3:H3"); ws.merge_cells("B4:H4")
    cell(ws, "B2", "AXT, Inc.   (NASDAQ: AXTI)", S.TITLE, S.NAVY_FILL, align=LEFT)
    cell(ws, "B3", "Compound Semiconductor Substrates (InP · GaAs · Ge)  —  Equity Research & Three-Statement Model", S.SUBTITLE, S.NAVY_FILL, align=LEFT)
    cell(ws, "B4", f"Initiation  ·  {D.AS_OF}  ·  US$ in millions unless noted", S.F(9, False, "AEB8C6"), S.NAVY_FILL, align=LEFT)
    for rr in (2,3,4):
        for col in S.cols_between("B","H"): ws[f"{col}{rr}"].fill = S.NAVY_FILL
    ws.row_dimensions[2].height = 30; ws.row_dimensions[3].height = 16; ws.row_dimensions[4].height = 14

    # recommendation strip — three KPI boxes (B:C, D:E, F:G)
    r = 6
    pairs = [("B","C"),("D","E"),("F","G")]
    boxes = [("RATING", "UNDERPERFORM", S.RED_FILL, S.RED),
             ("12-MO PRICE TARGET", f"${pt:,.0f}", S.GOLD_FILL, S.NAVY),
             ("CURRENT PRICE", f"${px:,.2f}", S.LIGHT_FILL, S.NAVY)]
    for (c0,c1),(lab,val,fl,fc) in zip(pairs, boxes):
        ws.merge_cells(f"{c0}{r}:{c1}{r}"); ws.merge_cells(f"{c0}{r+1}:{c1}{r+2}")
        cell(ws, f"{c0}{r}", lab, S.KPI_LBL, fl, align=CENTER)
        cell(ws, f"{c0}{r+1}", val, S.F(22, True, fc), fl, align=CENTER)
        for col in S.cols_between(c0,c1):
            ws[f"{col}{r}"].fill=fl; ws[f"{col}{r+1}"].fill=fl; ws[f"{col}{r+2}"].fill=fl
    ws.row_dimensions[r].height=16; ws.row_dimensions[r+1].height=20; ws.row_dimensions[r+2].height=16
    cell(ws, "B9", f"Downside to target: {pt/px-1:+.0%}   ·   DCF intrinsic value ~${dcf_pt:,.0f}   ·   Relative value (comps) ~${comp_pt:,.0f}",
         S.F(9.5, True, S.RED), align=LEFT); ws.merge_cells("B9:G9")

    # snapshot grid
    r = 11
    band(ws, r, "B", "G", "MARKET SNAPSHOT", S.H2, S.NAVY2_FILL)
    snap = [
        ("Price (Jun 16 '26)", f"${px:,.2f}", "52-wk range", f"${D.MARKET['wk52_low']:.2f} – ${D.MARKET['wk52_high']:.0f}"),
        ("Shares out (post-raise)", f"{D.MARKET['shares_out']:.1f}M", "Market cap", f"~${px*D.MARKET['shares_out']/1000:.1f}B"),
        ("Net cash (pro-forma)", f"~${M(R['bridge_cash']):.0f}M", "Enterprise value", f"~${px*D.MARKET['shares_out']/1000 - M(R['bridge_cash'])/1000:.1f}B"),
        ("TTM revenue", "$95.9M", "EV / TTM sales", "~60x"),
        ("FY25 revenue / GM", "$88.3M / 12.7%", "Beta", f"~{D.MARKET['beta']:.1f}"),
        ("Analyst consensus", D.ANALYSTS['rating'], "Street mean PT", f"${D.ANALYSTS['mean_pt']:.0f} ({D.ANALYSTS['n_analysts']} an.)"),
    ]
    r += 1
    for a, b, c, d in snap:
        cell(ws, f"B{r}", a, S.KPI_LBL, None, None, LEFT); ws.merge_cells(f"B{r}:C{r}")
        cell(ws, f"D{r}", b, S.LABEL_B, None, None, LEFT)
        cell(ws, f"E{r}", c, S.KPI_LBL, None, None, LEFT)
        cell(ws, f"F{r}", d, S.LABEL_B, None, None, LEFT); ws.merge_cells(f"F{r}:G{r}")
        for col in S.cols_between("B","G"): ws[f"{col}{r}"].border = S.UNDER
        r += 1

    # scenario mini-table
    r += 1
    band(ws, r, "B", "G", "SCENARIOS  ($/share, probability-weighted →  $%.0f target)" % pt, S.H2, S.NAVY2_FILL)
    r += 1
    heads = ["", "Bear (25%)", "Base (50%)", "Bull (25%)"]
    for j,h in enumerate(heads):
        cell(ws, f"{get_column_letter(2+j)}{r}", h, S.F(9,True,S.NAVY), S.LIGHT_FILL, None, CENTER)
    cell(ws, f"B{r}", "  metric", S.F(9,True,S.NAVY), S.LIGHT_FILL, None, LEFT)
    srows = [("Revenue 2030E ($M)", lambda d: f"{M(d['rev'][4]):,.0f}"),
             ("EPS 2035E ($)", lambda d: f"${d['eps'][9]:,.2f}"),
             ("DCF value ($)", lambda d: f"${d['px']:,.0f}"),
             ("Comps value ($)", lambda d: f"${d['comp_px']:,.0f}")]
    for lab, fn in srows:
        r += 1
        cell(ws, f"B{r}", lab, S.LABEL, None, None, LEFT)
        for j, d in enumerate([sb, bs, bl]):
            cell(ws, f"{get_column_letter(3+j)}{r}", fn(d), S.LABEL_B if "value" in lab else S.LABEL, None, None, CENTER)

    # thesis bullets
    r += 2
    band(ws, r, "B", "G", "WHY UNDERPERFORM — IN ONE SCREEN", S.H2, S.NAVY2_FILL)
    bullets = [
        "Demand is real (InP backlog >$100M, >50% of revenue) — but throughput is gated by Chinese MOFCOM export permits, not orders.",
        "At ~37x FY27E sales, AXTI is priced richer than LITE/MACOM despite lower margins, policy risk and a ~$200-400M InP TAM.",
        "Capital intensity is the killer: cumulative capex ~$650M keeps free cash flow negative through ~2029; DCF supports only ~$14-17.",
        "The $550M raise removed solvency risk (net cash ~$600M ≈ $9/sh) but funds the very capex that depresses FCF, and diluted ~18%.",
        "Risk to the call: AI-optical euphoria + thin float can squeeze the stock higher; this is a risk-reward/valuation view, not a demand call.",
    ]
    for bsx in bullets:
        r += 1; ws.merge_cells(f"B{r}:G{r}")
        cell(ws, f"B{r}", "▸  " + bsx, S.F(9.5), align=LEFTW)
        ws.row_dimensions[r].height = 26
    r += 2
    ws.merge_cells(f"B{r}:G{r}")
    cell(ws, f"B{r}", "Tabs: Investment Thesis · Assumptions · Income Statement · Balance Sheet · Cash Flow · DCF · Comparables · Scenarios.  "
         "Forecast cells are live formulas — flex any blue input on the Assumptions tab and the model recomputes.", S.NOTE, align=LEFTW)
    ws.row_dimensions[r].height = 26
    r += 2
    ws.merge_cells(f"B{r}:G{r}")
    cell(ws, f"B{r}", "Disclaimer: For educational/illustrative purposes only; not investment advice. Built from public data (SEC filings, "
         "company releases) gathered via web research on Jun 17 2026; figures should be verified against primary filings before use.", S.NOTE, align=LEFTW)
    ws.row_dimensions[r].height = 26
    return ws


# ============================================================ MAIN
def main():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    try:
        wb.calculation = CalcProperties(calcId=0, fullCalcOnLoad=True)
    except Exception:
        pass
    ws_as, A = build_assumptions(wb)
    ws_is, isr = build_income_statement(wb, A)
    ws_bs, bsr = build_balance_sheet(wb, A, isr)
    build_cash_flow(wb, A, isr, bsr)
    build_dcf(wb, A, isr, bsr)
    build_comps(wb, A, isr)
    ws_sc, pt, dcf_pt, comp_pt, scen = build_scenarios(wb)
    build_thesis(wb)
    build_cover(wb, pt, dcf_pt, comp_pt, scen)
    # order: Cover, Thesis, Assumptions, IS, BS, CF, DCF, Comps, Scenarios
    order = ["Cover", "Investment Thesis", "Assumptions", "Income Statement",
             "Balance Sheet", "Cash Flow", "DCF", "Comparables", "Scenarios"]
    wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 99)
    wb.active = 0
    out = "../output/AXTI_Three_Statement_Model.xlsx"
    wb.save(out)
    print(f"Saved {out}")
    print(f"Price target ${pt:.2f}  DCF ${dcf_pt:.2f}  Comps ${comp_pt:.2f}  vs ${D.MARKET['ref_price']}")


if __name__ == "__main__":
    main()
