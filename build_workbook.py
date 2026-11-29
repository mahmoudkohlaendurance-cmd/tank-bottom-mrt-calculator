#!/usr/bin/env python3
"""Builds Tank_Bottom_MRT_Calculator.xlsx (live formulas, openpyxl only).
Run: python build_workbook.py     (needs openpyxl; the calculator script itself does not)
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side, Protection
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule

import tank_bottom_mrt as m
from test_tank_bottom_mrt import CASES

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "Tank_Bottom_MRT_Calculator.xlsx")

NOTICE = m.NOTICE
ED = {"2023": "2023 (Add.)", "2018": "2018 (Add. 1-2)"}
ED_LIST = '"2023 (Add. 3, also Add. 4),2018 (Add. 1-2)"'
T44_LIST = '"No detection/containment,With detection/containment,Reinforced lining (API 652)"'
TYPE_LIST = '"Bottom plate,Critical zone,Annular plate"'
YN = '"Yes,No"'

INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
CALC_FILL = PatternFill("solid", fgColor="F2F2F2")
WARN = Font(bold=True, color="C00000")
WHITE = Font(bold=True, color="FFFFFF")
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

# ---------------------------------------------------------------- schema
# key, header, kind ('g' global input, 'z' zone input, 'c' calc)
SCHEMA = [
    ("name", "Zone name", "z"), ("ztype", "Zone type", "z"),
    ("units", "Units", "g"), ("edition", "4.4.5.4 wording", "g"), ("age", "Age (y)", "g"), ("Or", "Or (y)", "g"),
    ("t44", "Table 4.4 design", "g"), ("cp", "Effective CP", "g"), ("mfls", "MFL scanned", "g"),
    ("mfl", "MFL threshold", "g"),
    ("t0", "t0 original", "z"), ("RTip", "RTip", "z"), ("RTbc", "RTbc", "z"), ("coat", "Coating life (y)", "z"),
    ("rep", "Repaired", "z"), ("patch", "Patch thk", "z"), ("rrate", "Repaired-area rate", "z"),
    ("iso", "Isolated pitting OK (2023)", "z"),
    ("D", "D", "g"), ("H", "H", "g"), ("tsh", "t shell course 1", "g"), ("tmin", "tmin lower shell", "g"),
    ("sg", "SG", "g"), ("ca0", "CA original", "g"), ("t650", "API 650 req. bottom", "g"),
    ("caA", "CA annular", "g"), ("t51", "API 650 T5.1 annular", "g"), ("interp", "Interpolate T4.5", "g"),
    ("rpb", "Release prev. barrier", "g"), ("itype", "Interval type", "g"),
]
CALC = [
    "active", "f", "g", "t0m", "ripm", "rbcm", "mflm", "patchm", "ratem", "ca0m", "t650m", "cam", "tshm", "tminm",
    "t51m", "Dm", "Hm", "miss", "coated", "stpr", "upr", "base", "rate", "mrt", "t44lim", "czlabel", "czuse", "czlim",
    "stress", "t45row", "t45col", "t45", "annreq", "lim", "basis", "margin", "verdict", "life", "interval",
]
CALC_HEAD = {
    "active": "Row active", "f": "mm per unit", "g": "m per unit", "t0m": "t0 (mm)", "ripm": "RTip (mm)",
    "rbcm": "RTbc (mm)", "mflm": "MFL (mm)", "patchm": "Patch (mm)", "ratem": "Rep. rate (mm/y)",
    "ca0m": "CA orig (mm)", "t650m": "API650 bottom (mm)", "cam": "CA annular (mm)", "tshm": "t shell (mm)",
    "tminm": "tmin shell (mm)", "t51m": "T5.1 (mm)", "Dm": "D (m)", "Hm": "H (m)", "miss": "Missing inputs",
    "coated": "Coating >= Or", "stpr": "StPr (mm/y)", "upr": "UPr (mm/y)", "base": "min(RTbc,RTip)+patch (mm)",
    "rate": "StPr+UPr (mm/y)", "mrt": "MRT (mm)", "t44lim": "Table 4.4 limit (mm)", "czlabel": "4.4.5.4 label",
    "czuse": "4.4.5.4 applies", "czlim": "4.4.5.4 limit (mm)", "stress": "Shell stress (MPa)",
    "t45row": "T4.5 row", "t45col": "T4.5 col", "t45": "Table 4.5 (mm)", "annreq": "Annular req. (mm)",
    "lim": "Governing limit (mm)", "basis": "Governing basis", "margin": "Margin (mm)", "verdict": "Verdict",
    "life": "Or_max (y)", "interval": "6.4.2 interval check",
}
COLS = [k for k, _, _ in SCHEMA] + CALC
COLIDX = {k: i + 1 for i, k in enumerate(COLS)}
T45_TBL = "'Table 4.5'!$B$5:$E$9"
T45_BP = "'Table 4.5'!$B$3:$E$3"


def formulas(r):
    """Calc formulas for row r. Returns {key: formula}. {x} -> cell ref on row r."""
    ref = {k: "%s%d" % (L(COLIDX[k]), r) for k in COLS}

    def x(s):
        out = s
        for k in sorted(ref, key=len, reverse=True):
            out = out.replace("{%s}" % k, ref[k])
        return out

    A, M = "{active}", '{miss}=""'
    ok = lambda e: x('=IF(AND(%s,%s),%s,"")' % (A, M, e))
    conv = lambda k, fac: x('=IF({active},IF({%s}="","",{%s}*{%s}),"")' % (k, k, fac))
    f = {}
    f["f"] = x('=IF({units}="in",25.4,1)')
    f["g"] = x('=IF({units}="in",0.3048,1)')
    for k, src in (("t0m", "t0"), ("ripm", "RTip"), ("rbcm", "RTbc"), ("mflm", "mfl"), ("ratem", "rrate"),
                   ("t650m", "t650"), ("tshm", "tsh"), ("tminm", "tmin"), ("t51m", "t51")):
        f[k] = conv(src, "f")
    f["Dm"], f["Hm"] = conv("D", "g"), conv("H", "g")
    for k, src in (("patchm", "patch"), ("ca0m", "ca0"), ("cam", "caA")):
        f[k] = x('=IF({active},IF({%s}="",0,{%s}*{f}),"")' % (src, src))
    f["miss"] = x(
        '=IF({active},TRIM(IF({age}="","age ","")&IF({Or}="","Or ","")&IF({t0}="","t0 ","")'
        '&IF({RTip}="","RTip ","")&IF({RTbc}="","RTbc ","")'
        '&IF({ztype}<>"Bottom plate",IF({tmin}="","tmin_shell ","")'
        '&IF(AND(LEFT({edition},4)="2023",{t650}=""),"t650 ",""),"")'
        '&IF({ztype}="Annular plate",IF({sg}="","sg ",IF({sg}<1,IF({D}="","D ","")&IF({H}="","H ","")'
        '&IF({tsh}="","t_shell ",""),IF({t51}="","t51 ",""))),"")'
        '&IF(AND({rep}="Yes",{rrate}=""),"repaired_rate ","")),"")')
    f["coated"] = ok('IF({coat}="",0,{coat})>={Or}')
    f["stpr"] = ok('IF({coated},0,MAX(0,{t0m}-{ripm})/{age})')
    f["upr"] = ok('IF({cp}="Yes",0,IF({rep}="Yes",{ratem},MAX(0,{t0m}-IF(AND({mfls}="Yes",{mflm}<>""),'
                  'MIN({mflm},{rbcm}),{rbcm}))/{age}))')
    f["base"] = ok('MIN({ripm},{rbcm})+IF({rep}="Yes",{patchm},0)')
    f["rate"] = ok('{stpr}+{upr}')
    f["mrt"] = ok('{base}-{Or}*{rate}')
    f["t44lim"] = ok('IF({t44}="No detection/containment",2.54,1.27)')
    f["czlabel"] = ok('IF(LEFT({edition},4)="2018","4.4.5.4 (2018: 1/2 original, 50% tmin shell, min 2.5 mm)",'
                      '"4.4.5.4 (2023: 1/2 API 650 thk, 50% tmin shell, min 2.5 mm)")')
    f["czuse"] = ok('AND(OR({ztype}="Critical zone",{ztype}="Annular plate"),'
                    'NOT(AND({ztype}="Critical zone",{iso}="Yes",LEFT({edition},4)="2023")))')
    f["czlim"] = ok('IF(OR({ztype}="Critical zone",{ztype}="Annular plate"),MAX(2.5,MIN('
                    'IF(LEFT({edition},4)="2018",0.5*({t0m}-{ca0m}),0.5*{t650m}),0.5*{tminm})),"")')
    f["stress"] = ok('IF(AND({ztype}="Annular plate",{sg}<1),2.34*({Dm}/0.3048)*(({Hm}/0.3048)-1)/({tshm}/25.4)*0.00689476,"")')
    f["t45row"] = ok('IF({stress}="","",1+({tshm}>19)+({tshm}>25)+({tshm}>32)+({tshm}>38))')
    f["t45col"] = ok('IF({stress}="","",1+({stress}>168)+({stress}>186)+({stress}>205))')
    f["t45"] = ok('IF({stress}="","",IF({stress}>223,"OUT",IF(OR({interp}<>"Yes",{t45col}=1),'
                  'INDEX(%s,{t45row},{t45col}),INDEX(%s,{t45row},{t45col}-1)+(INDEX(%s,{t45row},{t45col})-'
                  'INDEX(%s,{t45row},{t45col}-1))*({stress}-INDEX(%s,{t45col}-1))/(INDEX(%s,{t45col})-'
                  'INDEX(%s,{t45col}-1)))))' % (T45_TBL, T45_TBL, T45_TBL, T45_TBL, T45_BP, T45_BP, T45_BP))
    f["annreq"] = ok('IF({ztype}<>"Annular plate","",IF({sg}<1,IF({t45}="OUT","OUT",{t45}+{cam}),{t51m}+{cam}))')
    f["lim"] = ok('MAX({t44lim},IF({czuse},N({czlim}),0),IF({annreq}="OUT",0,N({annreq})))')
    f["basis"] = ok('IF({lim}={t44lim},"Table 4.4",IF(AND({czuse},{lim}=N({czlim})),{czlabel},'
                    'IF({sg}<1,"4.4.6.2 Table 4.5 + CA","4.4.6.3 API 650 Table 5.1 (input) + CA")))')
    f["margin"] = ok('{mrt}-{lim}')
    f["verdict"] = x('=IF({active},IF({miss}<>"","INPUT NEEDED",IF({annreq}="OUT","NOT COVERED",'
                     'IF({mrt}>={lim},"PASS","FAIL"))),"")')
    f["life"] = ok('IF({rate}<=0,"No limit (zero rate)",MAX(0,({base}-{lim})/{rate}))')
    f["interval"] = ok('IF({Or}>IF({rpb}="Yes",30,20),"EXCEEDS 6.4.2 maximum ("&IF({rpb}="Yes",30,20)&" y)",'
                       'IF(AND(LEFT({itype},4)="Init",{Or}>10),"WARNING: initial interval above 10 y needs Table 6.1 credits (6.4.2.1.1)",'
                       '"Within "&IF({rpb}="Yes",30,20)&" y cap (6.4.2)"))')
    return f


def style_header(ws, row, ncols, fill=HEAD_FILL, font=WHITE, height=45):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font, cell.border = fill, font, BOX
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[row].height = height


def yn(v):
    return "Yes" if v else "No"


# ---------------------------------------------------------------- build
wb = Workbook()
cal = wb.active
cal.title = "Calculator"
calc = wb.create_sheet("Calc")
tests = wb.create_sheet("Tests")
t45 = wb.create_sheet("Table 4.5")
notes = wb.create_sheet("Notes")

# ---- Calculator: globals -------------------------------------------------
cal["A1"] = "Tank Bottom MRT Calculator (API 653 4.4.5.1, Table 4.4, 4.4.5.4, 4.4.6, 6.4.2)"
cal["A1"].font = Font(bold=True, size=14)
cal["A2"] = NOTICE
cal["A2"].font = WARN
cal["A3"] = ("Yellow cells are inputs. Example data (invented) is loaded: overwrite it. Results in mm and in. "
             "Internal calculation in mm. Thickness inputs follow the selected unit.")
cal["A3"].font = Font(italic=True)

G = [  # key, label, example value, validation, note
    ("units", "Units for thickness and rates (mm or in)", "mm", ("list", '"mm,in"'), "D and H are m (mm) or ft (in)"),
    ("edition", "Wording used for 4.4.5.4", ED["2018"], ("list", ED_LIST),
     "2018 Add. 1-2: 1/2 original thickness. 2023 Add. 3 (also Add. 4): 3 mm = 1/2 of API 650 bottom thickness"),
    ("age", "Bottom age for rates (years)", 20, ("dec", 0.01), "linear rate basis, 4.4.5.1 UPr"),
    ("Or", "Or: interval to next internal inspection (years)", 10, ("dec", 0.01), "not to exceed 6.4.2"),
    ("t44", "Table 4.4 bottom/foundation design", "No detection/containment", ("list", T44_LIST),
     "2.54 mm (0.10 in.) or 1.27 mm (0.05 in.)"),
    ("cp", "Effective cathodic protection (UPr = 0)", "No", ("list", YN), "4.4.5.1"),
    ("mfls", "Floor scanned by MFL (Note 1)", "Yes", ("list", YN), "Note 1 applies only without effective CP"),
    ("mfl", "MFL threshold thickness", 4.8, ("dec", 0), "Note 1: owner-defined minimum thickness to be detected"),
    ("itype", "Interval type (6.4.2)", "Subsequent", ("list", '"Subsequent,Initial"'), "for the interval check only"),
    ("rpb", "Release prevention barrier (RPB)", "No", ("list", YN), "caps 20 y / 30 y with RPB (6.4.2)"),
    ("D", "Tank diameter D (annular, SG < 1.0)", 30, ("dec", 0), "m or ft"),
    ("H", "Design liquid level H (annular, SG < 1.0)", 12, ("dec", 0), "m or ft"),
    ("tsh", "First shell course thickness as constructed", 16, ("dec", 0), "Table 4.5 note a"),
    ("tmin", "tmin of lower shell course per 4.3.3.1", 12, ("dec", 0), "critical zone and annular plate"),
    ("sg", "Product specific gravity", 0.85, ("dec", 0), "< 1.0: Table 4.5; >= 1.0: API 650 Table 5.1"),
    ("ca0", "Original corrosion allowance (2018 wording)", 0, ("dec", 0), "excluded from 1/2 original thickness"),
    ("t650", "API 650 required bottom thickness excl. CA (2023 wording)", 6.0, ("dec", 0),
     "6 mm gives the 3 mm of 4.4.5.4 (2023)"),
    ("caA", "Specified corrosion allowance added to annular requirement", 0, ("dec", 0), "4.4.6.2 / 4.4.6.3"),
    ("t51", "API 650 Table 5.1 annular thickness (SG >= 1.0)", None, ("dec", 0),
     "INPUT: read from API 650 for the shell stress, not tabulated here"),
    ("interp", "Interpolate Table 4.5 on shell stress", "No", ("list", YN), "allowed by 4.4.6.2; No = step (conservative)"),
]
cal["A4"] = "GLOBAL INPUTS"
cal["A4"].font = Font(bold=True)
GROW = {}
for i, (k, lab, val, dv, note) in enumerate(G):
    r = 5 + i
    GROW[k] = r
    cal.cell(row=r, column=1, value=lab)
    c = cal.cell(row=r, column=2, value=val)
    c.fill, c.border = INPUT_FILL, BOX
    c.protection = Protection(locked=False)
    cal.cell(row=r, column=3, value=note).font = Font(italic=True, color="666666")
    if dv[0] == "list":
        v = DataValidation(type="list", formula1=dv[1], allow_blank=(k in ("t51",)), showErrorMessage=True)
    else:
        v = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1=str(dv[1]), allow_blank=True,
                           showErrorMessage=True, error="Enter a number >= %s" % dv[1])
    v.error = v.error or "Pick a value from the list"
    cal.add_data_validation(v)
    v.add(c)

Z0 = 5 + len(G) + 3          # zone header row
NZ = 8
cal.cell(row=Z0 - 1, column=1, value="ZONES (up to 8; leave name blank to skip a row)").font = Font(bold=True)
zin = ["Zone name", "Zone type", "t0 original (selected unit)", "RTip: min remaining, product side, after repairs",
       "RTbc: min remaining, soil side, after repairs", "Coating expected life (y)", "Repaired area",
       "Patch plate thickness", "Repaired-area corrosion rate (thk/y)", "Isolated pitting OK per engineer (2023, critical zone)"]
zout = ["Verdict", "MRT (mm)", "MRT (in.)", "Governing limit (mm)", "Governing limit (in.)", "Governing basis",
        "Margin (mm)", "Margin (in.)", "Remaining life Or_max (y)", "6.4.2 interval check", "StPr (mm/y)", "UPr (mm/y)",
        "Missing inputs"]
for j, h in enumerate(zin):
    cal.cell(row=Z0, column=1 + j, value=h)
for j, h in enumerate(zout):
    cal.cell(row=Z0, column=12 + j, value=h)
style_header(cal, Z0, 12 + len(zout) - 1, height=75)
cal.cell(row=Z0, column=11).fill = PatternFill(fill_type=None)
cal.cell(row=Z0, column=11).border = Border()

ex = m.EXAMPLE_ZONES
zkeys = ["name", "zone_type", "t0", "RTip", "RTbc", "coating_life", "repaired", "patch", "repaired_rate", "isolated_ok"]
zdv = {2: DataValidation(type="list", formula1=TYPE_LIST, showErrorMessage=True),
       7: DataValidation(type="list", formula1=YN, allow_blank=True, showErrorMessage=True),
       10: DataValidation(type="list", formula1=YN, allow_blank=True, showErrorMessage=True)}
numdv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                       showErrorMessage=True, error="Enter a number >= 0")
for v in list(zdv.values()) + [numdv]:
    cal.add_data_validation(v)
for i in range(NZ):
    r = Z0 + 1 + i
    for j, k in enumerate(zkeys):
        val = None
        if i < len(ex):
            val = ex[i].get(k)
            if k in ("repaired", "isolated_ok"):
                val = yn(val)
            if k == "coating_life" and val == 0:
                val = 0
        c = cal.cell(row=r, column=1 + j, value=val)
        c.fill, c.border = INPUT_FILL, BOX
        c.protection = Protection(locked=False)
        if (j + 1) in zdv:
            zdv[j + 1].add(c)
        elif j >= 2:
            numdv.add(c)

ZR0 = Z0 + 1

# ---- Calc sheet --------------------------------------------------------------
calc["A1"] = "Calculation engine (formulas only, protected). One row per zone on the Calculator sheet."
calc["A1"].font = Font(bold=True)
calc["A2"] = NOTICE
calc["A2"].font = WARN
HR = 4
for k in COLS:
    h = dict((a, b) for a, b, _ in SCHEMA).get(k) or CALC_HEAD[k]
    calc.cell(row=HR, column=COLIDX[k], value=h)
style_header(calc, HR, len(COLS))
for i in range(NZ):
    r = HR + 1 + i
    src = ZR0 + i
    for ki, k in enumerate(zkeys):
        key = {"name": "name", "zone_type": "ztype", "t0": "t0", "RTip": "RTip", "RTbc": "RTbc", "coating_life": "coat",
               "repaired": "rep", "patch": "patch", "repaired_rate": "rrate", "isolated_ok": "iso"}[k]
        a = "Calculator!%s%d" % (L(1 + ki), src)
        calc.cell(row=r, column=COLIDX[key], value='=IF(%s="","",%s)' % (a, a))
    for k, _ in [(k, 0) for k, _, kind in SCHEMA if kind == "g"]:
        a = "Calculator!$B$%d" % GROW[k]
        calc.cell(row=r, column=COLIDX[k], value='=IF(%s="","",%s)' % (a, a))
    calc.cell(row=r, column=COLIDX["active"], value='=Calculator!$A$%d<>""' % src)
    for k, fx in formulas(r).items():
        calc.cell(row=r, column=COLIDX[k], value=fx)
    for c in range(1, len(COLS) + 1):
        calc.cell(row=r, column=c).fill = CALC_FILL
calc.freeze_panes = calc.cell(row=HR + 1, column=3)

# ---- Calculator outputs referencing Calc -------------------------------------------
def C(k, i):
    return "Calc!%s%d" % (L(COLIDX[k]), HR + 1 + i)

outmap = [
    ("verdict", lambda i: "=%s" % C("verdict", i)),
    ("mrt_mm", lambda i: '=IF(OR(%s="",%s=""),"",%s)' % (C("mrt", i), C("mrt", i), C("mrt", i))),
    ("mrt_in", lambda i: '=IF(%s="","",%s/25.4)' % (C("mrt", i), C("mrt", i))),
    ("lim_mm", lambda i: '=IF(%s="","",%s)' % (C("lim", i), C("lim", i))),
    ("lim_in", lambda i: '=IF(%s="","",%s/25.4)' % (C("lim", i), C("lim", i))),
    ("basis", lambda i: "=%s" % C("basis", i)),
    ("mar_mm", lambda i: '=IF(%s="","",%s)' % (C("margin", i), C("margin", i))),
    ("mar_in", lambda i: '=IF(%s="","",%s/25.4)' % (C("margin", i), C("margin", i))),
    ("life", lambda i: "=%s" % C("life", i)),
    ("interval", lambda i: "=%s" % C("interval", i)),
    ("stpr", lambda i: "=%s" % C("stpr", i)),
    ("upr", lambda i: "=%s" % C("upr", i)),
    ("miss", lambda i: "=%s" % C("miss", i)),
]
fmts = {"mrt_mm": "0.00", "mrt_in": "0.000", "lim_mm": "0.00", "lim_in": "0.000", "mar_mm": "+0.00;-0.00;0.00",
        "mar_in": "+0.000;-0.000;0.000", "life": "0.0", "stpr": "0.000", "upr": "0.000"}
for i in range(NZ):
    r = ZR0 + i
    for j, (k, fn) in enumerate(outmap):
        c = cal.cell(row=r, column=12 + j, value=fn(i))
        c.border = BOX
        c.number_format = fmts.get(k, "General")
        c.alignment = Alignment(wrap_text=(k in ("basis", "interval")), vertical="top")
rng = "L%d:L%d" % (ZR0, ZR0 + NZ - 1)
cal.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=PatternFill("solid", bgColor="C6EFCE"), font=Font(bold=True, color="006100")))
cal.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=PatternFill("solid", bgColor="FFC7CE"), font=Font(bold=True, color="9C0006")))
cal.conditional_formatting.add(rng, FormulaRule(formula=['OR(L%d="INPUT NEEDED",L%d="NOT COVERED")' % (ZR0, ZR0)], fill=PatternFill("solid", bgColor="FFEB9C")))

r = ZR0 + NZ + 1
cal.cell(row=r, column=1, value="Not calculated here: settlement (Annex B), patch restrictions (9.10.1.1), "
                                "leak detection verification, CP survey.").font = Font(bold=True)
chk = [
    "[ ] Settlement evaluation per Annex B",
    "[ ] Patch plate restrictions per 9.10.1.1 (critical zone repairs)",
    "[ ] Leak detection and containment verified (basis for Table 4.4 choice)",
    "[ ] Cathodic protection survey (basis for UPr = 0)",
    "[ ] Coating condition and expected life documented (basis for StPr = 0)",
    "[ ] Critical zone: isolated pitting reviewed by the storage tank engineer (4.4.5.4)",
    "[ ] Annular plate: seismic requirements checked if thickened for seismic (4.4.6.4)",
    "[ ] Minimum projection and thickness at shell toe checked (4.4.5.7)",
]
for j, t in enumerate(chk):
    cal.cell(row=r + 1 + j, column=1, value=t)
rr = r + len(chk) + 2
cal.cell(row=rr, column=1, value=NOTICE).font = WARN
cal.column_dimensions["A"].width = 52
cal.column_dimensions["B"].width = 26
for c in range(3, 11):
    cal.column_dimensions[L(c)].width = 16
cal.column_dimensions["K"].width = 3
for c, w in zip(range(12, 25), (14, 10, 10, 12, 12, 42, 10, 10, 14, 44, 10, 10, 16)):
    cal.column_dimensions[L(c)].width = w
cal.freeze_panes = "A5"

# ---- Table 4.5 sheet -------------------------------------------------------------
t45["A1"] = "Table 4.5a (SI), annular plate thickness (mm), product SG < 1.0. Read from API 653 2014 Add. 2023; cross-checked against Ed.2014 Add.4 (2018) Table 4.5 (in.)."
t45["A1"].font = Font(bold=True)
t45["A2"] = "Shell stress upper bound (MPa), Note b: 2.34 D (H - 1) / t (USC formula, D and H in ft, t in in.)"
for j, b in enumerate(m.T45_S_BOUNDS):
    t45.cell(row=3, column=2 + j, value=b)
t45["A4"] = "First shell course t (mm), upper bound"
rows = ["t <= 19", "19 < t <= 25", "25 < t <= 32", "32 < t <= 38", "t > 38"]
for i, lab in enumerate(rows):
    t45.cell(row=5 + i, column=1, value=lab)
    for j, v in enumerate(m.T45_MM[i]):
        t45.cell(row=5 + i, column=2 + j, value=v)
t45["A11"] = "Same table in USC (in.), used for the cross-check:"
for j, b in enumerate((24300, 27000, 29700, 32400)):
    t45.cell(row=12, column=2 + j, value=b)
for i, lab in enumerate(rows):
    t45.cell(row=13 + i, column=1, value=lab)
    for j, v in enumerate(m.T45_IN[i]):
        t45.cell(row=13 + i, column=2 + j, value=v)
t45["A19"] = "Max difference SI vs USC x 25.4 (mm), must be below 0.03:"
t45["B19"] = "=MAX(" + ",".join("ABS(%s%d-%s%d*25.4)" % (L(2 + j), 5 + i, L(2 + j), 13 + i) for i in range(5) for j in range(4)) + ")"
t45["A20"] = "NOTE The table values assume uniform foundation support under the full annular plate width. Settlement adds stress."
t45.column_dimensions["A"].width = 44

# ---- Tests sheet -------------------------------------------------------------------
tests["A1"] = "Tests: invented worked example and edge cases. Same engine formulas as Calc; all cells are live."
tests["A1"].font = Font(bold=True)
tests["A2"] = NOTICE
tests["A2"].font = WARN
TH = 4
base_cols = len(COLS)
extra = ["Test case", "Expected MRT (mm)", "Expected limit (mm)", "Expected verdict", "Check"]
for j, h in enumerate(extra):
    tests.cell(row=TH, column=base_cols + 1 + j, value=h)
for k in COLS:
    h = dict((a, b) for a, b, _ in SCHEMA).get(k) or CALC_HEAD[k]
    tests.cell(row=TH, column=COLIDX[k], value=h)
style_header(tests, TH, base_cols + len(extra))
KEYMAP = {"name": "name", "ztype": "zone_type", "units": "units", "age": "age", "Or": "Or", "t44": "table44",
          "mfl": "mfl", "t0": "t0", "RTip": "RTip", "RTbc": "RTbc", "coat": "coating_life", "patch": "patch",
          "rrate": "repaired_rate", "D": "D", "H": "H", "tsh": "t_shell", "tmin": "tmin_shell", "sg": "sg",
          "ca0": "ca_orig", "t650": "t650", "caA": "ca_annular", "t51": "t51", "itype": "interval_type"}
BOOLMAP = {"cp": "cp", "mfls": "mfl_scanned", "rep": "repaired", "iso": "isolated_ok", "interp": "interpolate",
           "rpb": "rpb"}
for i, cs in enumerate(CASES):
    r = TH + 1 + i
    kw = cs["kw"]
    for k in COLS:
        if k in KEYMAP:
            v = kw.get(KEYMAP[k])
            tests.cell(row=r, column=COLIDX[k], value=v)
        elif k in BOOLMAP:
            tests.cell(row=r, column=COLIDX[k], value=yn(kw.get(BOOLMAP[k])))
    tests.cell(row=r, column=COLIDX["edition"], value=ED[kw["edition"]])
    tests.cell(row=r, column=COLIDX["active"], value=True)
    for k, fx in formulas(r).items():
        tests.cell(row=r, column=COLIDX[k], value=fx)
    for j, v in enumerate([cs["label"], cs["exp_mrt"], cs["exp_limit"], cs["exp_verdict"]]):
        tests.cell(row=r, column=base_cols + 1 + j, value=v)
    mrt, lim, ver = ("%s%d" % (L(COLIDX[k]), r) for k in ("mrt", "lim", "verdict"))
    e1, e2, e3 = (L(base_cols + 2 + j) + str(r) for j in range(3))
    tests.cell(row=r, column=base_cols + 5,
               value='=IF(AND(ABS(%s-%s)<0.005,ABS(%s-%s)<0.01,%s=%s),"OK","MISMATCH")' % (mrt, e1, lim, e2, ver, e3))
last = TH + len(CASES)
chkc = L(base_cols + 5)
tests["A3"] = '="Tests passed: "&COUNTIF(%s%d:%s%d,"OK")&" of "&%d' % (chkc, TH + 1, chkc, last, len(CASES))
tests["A3"].font = Font(bold=True, color="006100")
tests.freeze_panes = tests.cell(row=TH + 1, column=3)
tests.column_dimensions[L(base_cols + 1)].width = 48
for k in ("czlabel", "basis", "interval", "miss"):
    tests.column_dimensions[L(COLIDX[k])].width = 30
    calc.column_dimensions[L(COLIDX[k])].width = 30
tests.cell(row=last + 2, column=1, value="Expected values derived by hand from 4.4.5.1; T6, T7 to T11 are additional edge cases "
                                          "(2023 wording, CP, inch input, SG >= 1.0 input, Table 4.5 interpolation).")

# ---- Notes sheet -------------------------------------------------------------------------
lines = [
    NOTICE, "",
    "CODE BASIS (API 653 5th Ed. 2014 with Add. 1 to 4; Add. 4 = July 2025; 2023 text = Add. 3, unchanged in Add. 4)",
    "4.4.5.1  MRT = min(RTbc, RTip) - Or (StPr + UPr). StPr = 0 for coated areas if coating life >= Or. UPr = 0 for effective CP.",
    "Note 1   MFL scanned floors without effective CP: UPr thickness is the lesser of the MFL threshold or the minimum unrepaired thickness.",
    "         Repaired areas: use the repaired-area rate for UPr and add the patch thickness to min(RTbc, RTip).",
    "Table 4.4  2.54 mm (0.10 in.) with no leak detection and containment; 1.27 mm (0.05 in.) with it, or with reinforced lining > 1.27 mm per API 652.",
    "4.4.5.4  Critical zone (3.11: within 75 mm / 3 in. of the inside shell edge). Averaging of thickness is not permitted.",
    "         2023 Add.: smaller of 3 mm (one-half the API 650 required bottom thickness excl. CA) or 50 % of tmin of the lower shell course, not less than 2.5 mm.",
    "         2018 Add. 1 and 2: smaller of one-half the original bottom thickness (excl. original CA) or 50 % of tmin of the lower shell course, not less than 0.1 in.",
    "         The workbook offers both wordings. Isolated pitting or corroded areas in the critical zone: the storage tank engineer decides (2023); then Table 4.4 or RBI may govern.",
    "4.4.6    Annular plate: SG < 1.0 Table 4.5 plus CA with interpolation on shell stress; SG >= 1.0 API 650 Table 5.1 plus CA (input cell, not tabulated here).",
    "6.4.2    Caps: 20 y without / 30 y with a release prevention barrier. Initial interval: 10 y plus Table 6.1 credits (not calculated).",
    "", "Governing limit of a zone = largest of the applicable limits (Table 4.4, 4.4.5.4, 4.4.6). Remaining life Or_max = (min(RTbc,RTip)+patch - limit) / (StPr + UPr).",
    "Not calculated here: settlement (Annex B), patch restrictions (9.10.1.1), leak detection verification, CP survey.",
    "All example data are invented and are not from a real tank.",
]
for i, t in enumerate(lines):
    notes.cell(row=1 + i, column=1, value=t)
notes["A1"].font = WARN
notes.column_dimensions["A"].width = 160

# ---- protection (no password) --------------------------------------------------------
calc.protection.sheet = True
cal.protection.sheet = True
for ws in (cal, calc, tests, t45, notes):
    ws.sheet_view.zoomScale = 90
wb.save(OUT)
print("saved", OUT)
