"""Builds one Excel financing model per company (live formulas, scenario switch) and a
JSON file of results that the deck builder reads.

    python build_models.py            # writes models/*.xlsx and data/*.json
"""
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from companies import COMPANIES
from engine import NF, NH, SCN, SCN_NAME, YEARS, run_all

NAVY = "1F2A44"
INPUT = Font(color="0000FF")
BOLD = Font(bold=True)
HEAD = Font(bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor=NAVY)
SUB = PatternFill("solid", fgColor="E8ECF2")
INFILL = PatternFill("solid", fgColor="FFF7D6")
THIN = Border(top=Side(style="thin", color="999999"))
M = '#,##0.0;(#,##0.0);"-"'
P = '0.0%;(0.0%);"-"'
X = '0.00"x";(0.00"x");"-"'
N0 = '#,##0;(#,##0);"-"'

COLS = [get_column_letter(3 + i) for i in range(9)]  # C..K
HC, FC = COLS[:NH], COLS[NH:]                          # history C-F, forecast G-K
LASTH = HC[-1]


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(italic=True, color="666666")
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 14
    for c in COLS:
        ws.column_dimensions[c].width = 12


def year_header(ws, r, label="US$ millions"):
    ws.cell(r, 1, label).font = HEAD
    ws.cell(r, 2, "").fill = HFILL
    ws.cell(r, 1).fill = HFILL
    for i, c in enumerate(COLS):
        cell = ws[f"{c}{r}"]
        cell.value = YEARS[i]
        cell.font = HEAD
        cell.fill = HFILL
        cell.alignment = Alignment(horizontal="right")


def section(ws, r, text):
    ws.cell(r, 1, text).font = BOLD
    for col in range(1, 12):
        ws.cell(r, col).fill = SUB


def put(ws, ref, value, fmt=M, inp=False, bold=False):
    ws[ref] = value
    ws[ref].number_format = fmt
    if inp:
        ws[ref].font = INPUT
        ws[ref].fill = INFILL
    if bold:
        ws[ref].font = BOLD


def build_workbook(c, res, path):
    wb = Workbook()
    kind = c["kind"]
    segs = c["segments"]

    # ------------------------------------------------------------ Cover
    ws = wb.active
    ws.title = "Cover"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 90
    ws["A1"] = f"{c['name']}: {'equity raise' if kind == 'investor' else 'term loan'} financing model"
    ws["A1"].font = Font(bold=True, size=16, color=NAVY)
    ws["A2"] = "Fictional company. All names and figures are invented for a portfolio case study."
    ws["A2"].font = Font(italic=True, color="C00000")
    rows = [
        ("Industry", c["industry"]), ("Country", c["country"]), ("Business", c["about"]),
        ("Units", "US$ millions unless stated"),
        ("Years", "FY2023A-FY2025A actual, FY2026E base year, FY2027F-FY2031F forecast"),
        ("Scenario switch", "Assumptions!C4 (1 = Base, 2 = Downside, 3 = Upside). Every sheet follows it."),
        ("Colour code", "Blue on yellow = input. Black = formula."),
        ("Sheets", "Assumptions, Model (P&L, working capital, PP&E, cash flow), Debt (schedule, "
                   "DSCR, covenants" + (", collateral)" if kind == "lender" else "), Returns (investor MOIC and IRR)")
         + ", Sources & Uses, Scenarios (values for all three cases), Checks"),
    ]
    for i, (a, b) in enumerate(rows):
        ws.cell(4 + i, 1, a).font = BOLD
        ws.cell(4 + i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")

    # ------------------------------------------------------- Assumptions
    A = wb.create_sheet("Assumptions")
    title(A, "Assumptions", "Change the scenario in C4; inputs are blue on yellow")
    A["A4"] = "Scenario (1 Base, 2 Downside, 3 Upside)"
    A["A4"].font = BOLD
    put(A, "C4", 1, "0", inp=True)
    A["D4"] = '=CHOOSE(C4,"Base","Downside","Upside")'
    A["D4"].font = BOLD
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3")
    A.add_data_validation(dv)
    dv.add("C4")
    r = 6
    sc = {}  # scalar name -> absolute ref

    def scalar(name, label, val, fmt=M):
        nonlocal r
        A.cell(r, 1, label)
        put(A, f"C{r}", val, fmt, inp=True)
        sc[name] = f"Assumptions!$C${r}"
        r += 1

    def scen_scalar(name, label, vals, fmt=P):
        """Three inputs (base, down, up) in C:E, live value in F."""
        nonlocal r
        A.cell(r, 1, label)
        for j, s in enumerate(SCN):
            put(A, f"{'CDE'[j]}{r}", vals[s], fmt, inp=True)
        put(A, f"F{r}", f"=CHOOSE($C$4,C{r},D{r},E{r})", fmt, bold=True)
        sc[name] = f"Assumptions!$F${r}"
        r += 1

    section(A, r, "Operating (single values)")
    A.cell(r, 3, "Base").font = BOLD
    A.cell(r, 4, "Downside").font = BOLD
    A.cell(r, 5, "Upside").font = BOLD
    A.cell(r, 6, "Live").font = BOLD
    r += 1
    for k, s in enumerate(segs):
        scalar(f"vc{k}", f"{s['name']}: variable costs, % of revenue", s["varcost"], P)
        if s["type"] == "cap":
            scalar(f"factor{k}", f"{s['name']}: factor to $m (capacity per unit x days / 1,000,000)",
                   s["factor"], "0.000000")
            scen_scalar(f"pg{k}", f"{s['name']}: annual change in {s['price_label'] or 'price'}",
                        s["price"]["g"])
    scen_scalar("shock", "Extra variable cost (percentage points, forecast)", c["cost_shock"])
    scalar("fg", "Fixed costs: annual growth", c["fixed"]["g"], P)
    scalar("fpu", f"Fixed costs added per new {segs[0]['unit_label'].lower()} ($m)", c["fixed"]["per_new_unit"], '0.000')
    scalar("dar", "D&A, % of opening gross PP&E", c["da"]["rate"], P)
    scalar("gppe", "Gross PP&E at end FY2026E", c["gross_ppe"])
    scalar("adep", "Accumulated depreciation at end FY2026E", c["acc_dep"])
    scalar("mcx", "Maintenance capex, % of revenue", c["maint_capex"], P)
    scalar("tax", "Tax rate (forecast)", c["tax_rate"], P)
    scalar("rec", "Receivable days (of revenue)", c["wc"]["rec"], N0)
    scalar("inv", "Inventory days (of variable costs)", c["wc"]["inv"], N0)
    scalar("pay", "Payable days (of variable costs)", c["wc"]["pay"], N0)
    scalar("cash", "Cash at end FY2026E", c["cash"])
    r += 1
    section(A, r, "Financing")
    r += 1
    scalar("d0", "Existing debt at end FY2026E", c["debt"]["open"])
    scalar("d0r", "Existing debt: interest rate", c["debt"]["rate"], P)
    scalar("L", "New term loan (drawn 1 Jan FY2027)", c["loan"]["amount"])
    scalar("Lr", "New term loan: interest rate", c["loan"]["rate"], P)
    scalar("Lf", "New term loan: arrangement fee", c["loan"]["fee"], P)
    scalar("E", "Equity raise (1 Jan FY2027)", c["equity"]["amount"])
    scalar("pre", "Pre-money equity value", c["equity"]["pre"])
    scalar("Ef", "Equity raise: fees", c["equity"]["fee"], P)
    scalar("xm", "Exit EV / EBITDA multiple (FY2031)", c["exit_multiple"], '0.0"x"')
    scalar("cl", "Covenant: maximum net debt / EBITDA", c["covenants"]["lev"], '0.00"x"')
    scalar("cd", "Covenant: minimum DSCR", c["covenants"]["dscr"], '0.00"x"')
    r += 1

    # time series (forecast columns G..K)
    year_header(A, r, "Forecast drivers")
    r += 1
    ts = {}

    def series(name, label, vals, fmt=M):
        nonlocal r
        A.cell(r, 1, label)
        for k, col in enumerate(FC):
            put(A, f"{col}{r}", vals[k], fmt, inp=True)
        ts[name] = r
        r += 1

    def scen_series(name, label, vals, fmt=P):
        nonlocal r
        section(A, r, label)
        r += 1
        rows_ = {}
        for s in SCN:
            A.cell(r, 1, f"  {SCN_NAME[s]}")
            for k, col in enumerate(FC):
                put(A, f"{col}{r}", vals[s][k], fmt, inp=True)
            rows_[s] = r
            r += 1
        A.cell(r, 1, "  Live (selected scenario)").font = BOLD
        for col in FC:
            put(A, f"{col}{r}", f"=CHOOSE($C$4,{col}{rows_['base']},{col}{rows_['down']},{col}{rows_['up']})",
                fmt, bold=True)
        ts[name] = r
        r += 1

    for k, s in enumerate(segs):
        if s["type"] == "cap":
            scen_series(f"u{k}", f"{s['name']}: {s['util_label'].lower()}", s["util"])
        else:
            scen_series(f"u{k}", f"{s['name']}: % of {segs[s['of']]['name'].lower()} revenue", s["pct"])
    series("cxg", "Growth capex", c["capex_growth"])
    series("d0rep", "Existing debt: scheduled repayment", c["debt"]["repay"])
    series("Lrep", "New term loan: repayment, % of amount", c["loan"]["repay"], P)

    def T(name, col):
        return f"Assumptions!{col}${ts[name]}"

    # ------------------------------------------------------------ Model
    Mo = wb.create_sheet("Model")
    title(Mo, "Operating model, P&L and cash flow", "=\"Scenario: \"&Assumptions!D4")
    r = 4
    year_header(Mo, r)
    r += 1
    rows = {}
    seg_rev = []
    for k, s in enumerate(segs):
        section(Mo, r, s["name"])
        r += 1
        if s["type"] == "cap":
            Mo.cell(r, 1, s["unit_label"])
            for i, col in enumerate(COLS):
                put(Mo, f"{col}{r}", s["units"][i], N0, inp=True)
            ur = r
            r += 1
            Mo.cell(r, 1, s["util_label"])
            for i, col in enumerate(HC):
                put(Mo, f"{col}{r}", s["util"]["hist"][i], P, inp=True)
            for col in FC:
                put(Mo, f"{col}{r}", f"={T(f'u{k}', col)}", P)
            utr = r
            r += 1
            Mo.cell(r, 1, s["price_label"] or "Price index")
            for i, col in enumerate(HC):
                put(Mo, f"{col}{r}", s["price"]["hist"][i], N0, inp=True)
            for j, col in enumerate(FC):
                prev = COLS[NH + j - 1]
                put(Mo, f"{col}{r}", f"={prev}{r}*(1+{sc[f'pg{k}']})", N0)
            pr = r
            r += 1
            Mo.cell(r, 1, f"{s['name']} revenue").font = BOLD
            for col in COLS:
                put(Mo, f"{col}{r}", f"={col}{ur}*{col}{utr}*{col}{pr}*{sc[f'factor{k}']}", M, bold=True)
            if k == 0:
                rows["units0"] = ur
        else:
            Mo.cell(r, 1, f"% of {segs[s['of']]['name'].lower()} revenue")
            for i, col in enumerate(HC):
                put(Mo, f"{col}{r}", s["pct"]["hist"][i], P, inp=True)
            for col in FC:
                put(Mo, f"{col}{r}", f"={T(f'u{k}', col)}", P)
            pr = r
            r += 1
            Mo.cell(r, 1, f"{s['name']} revenue").font = BOLD
            for col in COLS:
                put(Mo, f"{col}{r}", f"={col}{pr}*{col}{seg_rev[s['of']]}", M, bold=True)
        seg_rev.append(r)
        r += 2

    section(Mo, r, "Income statement")
    r += 1

    def line(key, label, fn, fmt=M, bold=False, cols=COLS, border=False):
        nonlocal r
        Mo.cell(r, 1, label).font = BOLD if bold else Font()
        for col in cols:
            put(Mo, f"{col}{r}", fn(col), fmt, bold=bold)
            if border:
                Mo[f"{col}{r}"].border = THIN
        rows[key] = r
        r += 1

    def inputs(key, label, vals, fmt=M, cols=HC):
        nonlocal r
        Mo.cell(r, 1, label)
        for i, col in enumerate(cols):
            put(Mo, f"{col}{r}", vals[i], fmt, inp=True)
        rows[key] = r
        return r

    for k, s in enumerate(segs):
        line(f"rev{k}", f"  {s['name']}", lambda col, k=k: f"={col}{seg_rev[k]}")
    line("rev", "Revenue", lambda col: "=" + "+".join(f"{col}{rows[f'rev{k}']}" for k in range(len(segs))),
         bold=True, border=True)
    for k, s in enumerate(segs):
        line(f"vc{k}", f"  Variable costs: {s['name'].lower()}",
             lambda col, k=k: f"=-{col}{rows[f'rev{k}']}*({sc[f'vc{k}']}" + (f"+{sc['shock']})" if col in FC else ")"))
    line("vc", "Variable costs", lambda col: "=" + "+".join(f"{col}{rows[f'vc{k}']}" for k in range(len(segs))))
    line("contrib", "Contribution", lambda col: f"={col}{rows['rev']}+{col}{rows['vc']}", bold=True)
    inputs("fixed", "Fixed costs (central, site and overheads)", [-x for x in c["fixed"]["hist"]])
    for j, col in enumerate(FC):
        put(Mo, f"{col}{r}",
            f"=-(-${LASTH}${r}*(1+{sc['fg']})^{j + 1}+{sc['fpu']}*({col}${rows['units0']}-${LASTH}${rows['units0']}))")
    r += 1
    line("ebitda", "EBITDA", lambda col: f"={col}{rows['contrib']}+{col}{rows['fixed']}", bold=True, border=True)
    line("margin", "EBITDA margin", lambda col: f"={col}{rows['ebitda']}/{col}{rows['rev']}", P)
    inputs("da", "Depreciation and amortisation", [-x for x in c["da"]["hist"]])
    r += 1  # forecast filled after PP&E block is placed
    da_row = rows["da"]
    line("ebit", "EBIT", lambda col: f"={col}{rows['ebitda']}+{col}{da_row}", bold=True)
    inputs("int", "Interest expense", [-x for x in c["interest_hist"]])
    r += 1
    int_row = rows["int"]
    line("ebt", "Profit before tax", lambda col: f"={col}{rows['ebit']}+{col}{int_row}", bold=True)
    inputs("taxr", "Tax rate", c["tax"], P)
    for col in FC:
        put(Mo, f"{col}{r}", f"={sc['tax']}", P)
    r += 1
    line("taxx", "Tax", lambda col: f"=-MAX({col}{rows['ebt']},0)*{col}{rows['taxr']}")
    line("ni", "Net income", lambda col: f"={col}{rows['ebt']}+{col}{rows['taxx']}", bold=True, border=True)
    r += 1

    section(Mo, r, "Working capital")
    r += 1
    line("ar", "Receivables", lambda col: f"={col}{rows['rev']}*{sc['rec']}/365")
    line("inv", "Inventory", lambda col: f"=-{col}{rows['vc']}*{sc['inv']}/365")
    line("ap", "Payables", lambda col: f"={col}{rows['vc']}*{sc['pay']}/365")
    line("nwc", "Net working capital", lambda col: f"={col}{rows['ar']}+{col}{rows['inv']}+{col}{rows['ap']}", bold=True)
    r += 1

    section(Mo, r, "PP&E (forecast)")
    r += 1
    prev = {col: COLS[NH + j - 1] for j, col in enumerate(FC)}
    gross_open = r
    Mo.cell(r, 1, "Gross PP&E, opening")
    for j, col in enumerate(FC):
        put(Mo, f"{col}{r}", f"={sc['gppe']}" if j == 0 else f"={prev[col]}{r + 3}")
    r += 1
    line("cxg", "Growth capex", lambda col: f"={T('cxg', col)}", cols=FC)
    line("cxm", "Maintenance capex", lambda col: f"={col}{rows['rev']}*{sc['mcx']}", cols=FC)
    line("gclose", "Gross PP&E, closing", lambda col: f"={col}{gross_open}+{col}{rows['cxg']}+{col}{rows['cxm']}", cols=FC)
    line("dep", "Depreciation (opening gross x rate)", lambda col: f"={col}{gross_open}*{sc['dar']}", cols=FC)
    acc_r = r
    Mo.cell(r, 1, "Accumulated depreciation, closing")
    for j, col in enumerate(FC):
        put(Mo, f"{col}{r}", (f"={sc['adep']}" if j == 0 else f"={prev[col]}{r}") + f"+{col}{rows['dep']}")
    rows["acc"] = r
    r += 1
    line("nppe", "Net PP&E, closing", lambda col: f"={col}{rows['gclose']}-{col}{acc_r}", bold=True, cols=FC)
    for col in FC:
        put(Mo, f"{col}{da_row}", f"=-{col}{rows['dep']}")
    r += 1

    section(Mo, r, "Cash flow (forecast)")
    r += 1
    line("cf_e", "EBITDA", lambda col: f"={col}{rows['ebitda']}", cols=FC)
    line("cf_t", "Tax paid", lambda col: f"={col}{rows['taxx']}", cols=FC)
    line("cf_w", "Change in working capital", lambda col: f"=-({col}{rows['nwc']}-{prev[col]}{rows['nwc']})", cols=FC)
    line("cf_m", "Maintenance capex", lambda col: f"=-{col}{rows['cxm']}", cols=FC)
    line("cfads", "Cash flow available for debt service (CFADS)",
         lambda col: f"=SUM({col}{rows['cf_e']}:{col}{rows['cf_m']})", bold=True, cols=FC, border=True)
    line("cf_g", "Growth capex", lambda col: f"=-{col}{rows['cxg']}", cols=FC)
    line("cf_i", "Interest paid", lambda col: f"={col}{int_row}", cols=FC)
    line("cf_p", "Debt repayment", lambda col: f"=-Debt!{col}{{PRIN}}", cols=FC)
    line("cf_eq", "Equity raised, net of fees",
         lambda col: f"={sc['E']}*(1-{sc['Ef']})" if col == FC[0] else "=0", cols=FC)
    line("cf_l", "Term loan drawn, net of fees",
         lambda col: f"={sc['L']}*(1-{sc['Lf']})" if col == FC[0] else "=0", cols=FC)
    line("ncf", "Net cash flow", lambda col: f"=SUM({col}{rows['cfads']}:{col}{rows['cf_l']})", bold=True, cols=FC, border=True)
    oc = r
    Mo.cell(r, 1, "Cash, opening")
    for j, col in enumerate(FC):
        put(Mo, f"{col}{r}", f"={sc['cash']}" if j == 0 else f"={prev[col]}{r + 1}")
    r += 1
    line("cash", "Cash, closing", lambda col: f"={col}{oc}+{col}{rows['ncf']}", bold=True, cols=FC)
    Mo.freeze_panes = "C5"

    # ------------------------------------------------------------- Debt
    D = wb.create_sheet("Debt")
    title(D, "Debt schedule, DSCR and covenants", "=\"Scenario: \"&Assumptions!D4")
    r = 4
    year_header(D, r)
    r += 1
    drow = {}

    def dline(key, label, fn, fmt=M, bold=False):
        nonlocal r
        D.cell(r, 1, label).font = BOLD if bold else Font()
        for j, col in enumerate(FC):
            put(D, f"{col}{r}", fn(col, j), fmt, bold=bold)
        drow[key] = r
        r += 1

    section(D, r, "Existing debt")
    r += 1
    eo = r
    dline("eo", "Opening", lambda col, j: f"={sc['d0']}" if j == 0 else f"={prev[col]}{eo + 3}")
    dline("er", "Repayment", lambda col, j: f"=MIN({T('d0rep', col)},{col}{eo})")
    dline("ei", "Interest", lambda col, j: f"={col}{eo}*{sc['d0r']}")
    dline("ec", "Closing", lambda col, j: f"={col}{eo}-{col}{drow['er']}", bold=True)
    r += 1
    section(D, r, c["loan"].get("name", "New term loan"))
    r += 1
    dline("ld", "Drawdown", lambda col, j: f"={sc['L']}" if j == 0 else "=0")
    lo = r
    dline("lo", "Opening (after drawdown)", lambda col, j: f"={col}{drow['ld']}" if j == 0 else f"={prev[col]}{lo + 3}+{col}{drow['ld']}")
    dline("lr", "Repayment", lambda col, j: f"={sc['L']}*{T('Lrep', col)}")
    dline("li", "Interest", lambda col, j: f"={col}{lo}*{sc['Lr']}")
    dline("lc", "Closing", lambda col, j: f"={col}{lo}-{col}{drow['lr']}", bold=True)
    r += 1
    section(D, r, "Total debt")
    r += 1
    dline("ti", "Interest", lambda col, j: f"={col}{drow['ei']}+{col}{drow['li']}")
    dline("tp", "Principal", lambda col, j: f"={col}{drow['er']}+{col}{drow['lr']}")
    dline("tc", "Total debt, closing", lambda col, j: f"={col}{drow['ec']}+{col}{drow['lc']}", bold=True)
    r += 1
    section(D, r, "Credit metrics")
    r += 1
    dline("cfads", "CFADS", lambda col, j: f"=Model!{col}{rows['cfads']}")
    dline("ds", "Debt service (interest + principal)", lambda col, j: f"={col}{drow['ti']}+{col}{drow['tp']}")
    dline("dscr", "DSCR", lambda col, j: f'=IF({col}{drow["ds"]}>0,{col}{drow["cfads"]}/{col}{drow["ds"]},"n/a")', X, bold=True)
    dline("nd", "Net debt", lambda col, j: f"={col}{drow['tc']}-Model!{col}{rows['cash']}")
    dline("lev", "Net debt / EBITDA", lambda col, j: f"={col}{drow['nd']}/Model!{col}{rows['ebitda']}", X, bold=True)
    dline("glev", "Total debt / EBITDA", lambda col, j: f"={col}{drow['tc']}/Model!{col}{rows['ebitda']}", X)
    dline("icr", "Interest cover (EBITDA / interest)",
          lambda col, j: f'=IF({col}{drow["ti"]}>0,Model!{col}{rows["ebitda"]}/{col}{drow["ti"]},"n/a")', X)
    r += 1
    section(D, r, "Covenant tests")
    r += 1
    dline("levok", "Net leverage within covenant?", lambda col, j: f'=IF({col}{drow["lev"]}<={sc["cl"]},"Pass","Breach")', "@")
    dline("levh", "Leverage headroom (EBITDA could fall by)",
          lambda col, j: f'=IF({col}{drow["nd"]}<=0,1,1-{col}{drow["lev"]}/{sc["cl"]})', P)
    dline("dscrok", "DSCR above minimum?", lambda col, j: f'=IF({col}{drow["ds"]}=0,"n/a",IF({col}{drow["dscr"]}>={sc["cd"]},"Pass","Breach"))', "@")
    r += 1
    sm = {}
    for key, label, f, fmt in [
        ("min_dscr", "Minimum DSCR, FY2027-FY2031", f"=MIN({FC[0]}{drow['dscr']}:{FC[-1]}{drow['dscr']})", X),
        ("max_lev", "Peak net debt / EBITDA", f"=MAX({FC[0]}{drow['lev']}:{FC[-1]}{drow['lev']})", X),
        ("cushion", "CFADS could fall by this much before debt service is uncovered", None, P),
    ]:
        D.cell(r, 1, label).font = BOLD
        if key == "cushion":
            f = f"=1-1/C{sm['min_dscr']}"
        put(D, f"C{r}", f, fmt, bold=True)
        sm[key] = r
        r += 1
    if kind == "lender":
        r += 1
        section(D, r, "Collateral at end FY2027")
        r += 1
        for key, label, f, fmt in [
            ("cppe", "Net PP&E (book value)", f"=Model!{FC[0]}{rows['nppe']}", M),
            ("crec", "Receivables at 50% advance rate", f"=0.5*Model!{FC[0]}{rows['ar']}", M),
            ("coll", "Collateral value", None, M),
            ("ltv", "Loan to value (total debt / collateral)", None, P),
            ("cover", "Collateral cover (collateral / total debt)", None, X),
        ]:
            D.cell(r, 1, label).font = BOLD if key in ("coll", "ltv", "cover") else Font()
            if key == "coll":
                f = f"=C{sm['cppe']}+C{sm['crec']}"
            if key == "ltv":
                f = f"={FC[0]}{drow['tc']}/C{sm['coll']}"
            if key == "cover":
                f = f"=C{sm['coll']}/{FC[0]}{drow['tc']}"
            put(D, f"C{r}", f, fmt)
            sm[key] = r
            r += 1
    # back-fill references from Model to Debt
    for col in FC:
        Mo[f"{col}{rows['cf_p']}"] = f"=-Debt!{col}{drow['tp']}"
        Mo[f"{col}{int_row}"] = f"=-Debt!{col}{drow['ti']}"
        Mo[f"{col}{int_row}"].number_format = M
    D.freeze_panes = "C5"

    # ---------------------------------------------------------- Returns
    ret = {}
    if kind == "investor":
        R = wb.create_sheet("Returns")
        title(R, "Investor returns (exit at end FY2031)", "=\"Scenario: \"&Assumptions!D4")
        R.column_dimensions["A"].width = 40
        items = [
            ("pre", "Pre-money equity value", f"={sc['pre']}", M),
            ("E", "New equity invested", f"={sc['E']}", M),
            ("post", "Post-money equity value", "=C5+C6", M),
            ("stake", "Investor stake", "=C6/C7", P),
            ("entry", "Entry EV / FY2026E EBITDA", f"=(C5+{sc['d0']}-{sc['cash']})/Model!{LASTH}{rows['ebitda']}", '0.0"x"'),
            ("eb", "FY2031 EBITDA", f"=Model!{FC[-1]}{rows['ebitda']}", M),
            ("xm", "Exit multiple", f"={sc['xm']}", '0.0"x"'),
            ("ev", "Exit enterprise value", "=C10*C11", M),
            ("debt", "Less: debt at exit", f"=-Debt!{FC[-1]}{drow['tc']}", M),
            ("cash", "Plus: cash at exit", f"=Model!{FC[-1]}{rows['cash']}", M),
            ("eqv", "Exit equity value", "=SUM(C12:C14)", M),
            ("proc", "Investor proceeds", "=C8*C15", M),
            ("moic", "Money multiple (MOIC)", "=C16/C6", X),
            ("irr", "IRR (5 years)", "=C17^(1/5)-1", P),
        ]
        for i, (key, label, f, fmt) in enumerate(items):
            R.cell(5 + i, 1, label).font = BOLD if key in ("moic", "irr", "eqv") else Font()
            put(R, f"C{5 + i}", f, fmt, bold=key in ("moic", "irr"))
            ret[key] = 5 + i
        r0 = 21
        R.cell(r0, 1, "MOIC sensitivity: exit multiple (down) vs FY2031 EBITDA change (across)").font = BOLD
        deltas = [-.10, -.05, 0, .05, .10]
        mults = [c["exit_multiple"] + d for d in (-2, -1, 0, 1, 2)]
        for j, d in enumerate(deltas):
            put(R, f"{get_column_letter(3 + j)}{r0 + 1}", d, '+0%;-0%;0%', bold=True)
        for i, m in enumerate(mults):
            put(R, f"B{r0 + 2 + i}", m, '0.0"x"', bold=True)
            for j in range(5):
                cl = get_column_letter(3 + j)
                put(R, f"{cl}{r0 + 2 + i}",
                    f"=$C$8*($B{r0 + 2 + i}*$C$10*(1+{cl}${r0 + 1})+$C$13+$C$14)/$C$6", X)
        ret["grid"] = (r0, deltas, mults)

    # -------------------------------------------------- Sources & Uses
    S = wb.create_sheet("Sources & Uses")
    title(S, "Sources and uses of funds (1 January FY2027)")
    S.column_dimensions["A"].width = 46
    S["A4"] = "Sources"
    S["A4"].font = BOLD
    put(S, "A5", "New equity")
    put(S, "C5", f"={sc['E']}")
    put(S, "A6", c["loan"].get("name", "New term loan"))
    put(S, "C6", f"={sc['L']}")
    S["A7"] = "Total sources"
    S["A7"].font = BOLD
    put(S, "C7", "=C5+C6", bold=True)
    S["A9"] = "Uses"
    S["A9"].font = BOLD
    for i, (lab, v) in enumerate(c["uses"]):
        S.cell(10 + i, 1, lab)
        put(S, f"C{10 + i}", v, inp=True)
    tu = 10 + len(c["uses"])
    S.cell(tu, 1, "Total uses").font = BOLD
    put(S, f"C{tu}", f"=SUM(C10:C{tu - 1})", bold=True)
    S.cell(tu + 1, 1, "Check: sources less uses")
    put(S, f"C{tu + 1}", f"=C7-C{tu}")

    # -------------------------------------------------------- Scenarios
    Z = wb.create_sheet("Scenarios")
    title(Z, "Scenario summary (values from build_models.py)",
          "Static values for all three cases; the other sheets show the case chosen in Assumptions!C4")
    Z.column_dimensions["A"].width = 40
    for j, s in enumerate(SCN):
        Z.cell(4, 3 + j, SCN_NAME[s]).font = HEAD
        Z.cell(4, 3 + j).fill = HFILL
    zrows = [("FY2031 revenue", "rev31", M), ("FY2031 EBITDA", "eb31", M), ("FY2031 EBITDA margin", "mg31", P),
             ("Revenue CAGR FY2026-FY2031", "cagr", P), ("Minimum DSCR", "min_dscr", X),
             ("Peak net debt / EBITDA", "max_lev", X), ("Lowest year-end cash", "min_cash", M)]
    if kind == "investor":
        zrows += [("Investor MOIC", "moic", X), ("Investor IRR", "irr", P)]
    for i, (lab, key, fmt) in enumerate(zrows):
        Z.cell(5 + i, 1, lab)
        for j, s in enumerate(SCN):
            x = res[s]
            v = {"rev31": x["revenue"][-1], "eb31": x["ebitda"][-1], "mg31": x["margin"][-1],
                 "cagr": (x["revenue"][-1] / x["revenue"][NH - 1]) ** (1 / 5) - 1}.get(key, x.get(key))
            put(Z, f"{get_column_letter(3 + j)}{5 + i}", v, fmt)

    # ----------------------------------------------------------- Checks
    K = wb.create_sheet("Checks")
    title(K, "Checks")
    checks = [
        ("Sources equal uses", f"=ABS('Sources & Uses'!C{tu + 1})<0.001"),
        ("Cash never negative", f"=MIN(Model!{FC[0]}{rows['cash']}:Model!{FC[-1]}{rows['cash']})>=0"),
        ("Loan fully drawn and not over-repaid", f"=MIN(Debt!{FC[0]}{drow['lc']}:Debt!{FC[-1]}{drow['lc']})>=0"),
        ("Net PP&E stays positive", f"=MIN(Model!{FC[0]}{rows['nppe']}:Model!{FC[-1]}{rows['nppe']})>0"),
    ]
    for i, (lab, f) in enumerate(checks):
        K.cell(4 + i, 1, lab)
        K[f"C{4 + i}"] = f
    K.cell(4 + len(checks), 1, "All checks pass").font = BOLD
    K[f"C{4 + len(checks)}"] = f"=AND(C4:C{3 + len(checks)})"
    K[f"C{4 + len(checks)}"].font = BOLD

    wb.save(path)
    return dict(rows=rows, drow=drow, sm=sm, ret=ret, checks_row=4 + len(checks))


def scalarize(res):
    def f(v):
        if isinstance(v, float):
            return round(v, 6)
        if isinstance(v, list):
            return [f(x) for x in v]
        return v
    return {s: {k: f(v) for k, v in r.items()} for s, r in res.items()}


def main():
    os.makedirs("models", exist_ok=True)
    os.makedirs("data", exist_ok=True)
    layout = {}
    for c in COMPANIES:
        res = run_all(c)
        path = f"models/{c['slug']}.xlsx"
        layout[c["slug"]] = build_workbook(c, res, path)
        out = {k: v for k, v in c.items()}
        out["results"] = scalarize(res)
        json.dump(out, open(f"data/{c['slug']}.json", "w"), indent=1)
        print("wrote", path)
    json.dump(layout, open("data/_layout.json", "w"), default=str)


if __name__ == "__main__":
    main()
