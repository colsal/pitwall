"""
ARCHIVED (2026-12-02) -- v1 prototype, replaced by src/workbook/build_pitwall.py.
Kept for its pit-window maths (Normal burn model, safe/expected/stretch band), to be
reused when requirements R1/R2 are built. Known issue: it treats time_remaining as
seconds, but HH sometimes sends clock text ("01:59:51"), so 'race laps left' can break.
Still runnable: uv run python src/workbook/archive/build_pitwall_workbook_v1.py

Generate workbooks/pitwall_race.xlsx -- the live-wired race strategy workbook (prototype).

Builds a formula-only .xlsx (no macros) whose live cells pull from the Pitwall Excel
add-in (src/windows/Pitwall.Addin) via _xll.PW.* functions:
  Config (constants, named ranges) . _Feed (hidden raw PW.* pulls) . Energy Window GT (MJ)
  . Fuel Window GS (L) . Dashboard . Legend.

Core model: per-lap burn ~ Normal(mu, sigma), so
    P(make n laps) = NORM.DIST(R_usable, n*mu, sigma*sqrt(n), TRUE)
which gives a safe (P>=95%) / expected (R/mu) / stretch (P>=5%) pit-window band. mu and
sigma come live from PW.Stat over recent laps; a typed manual value always beats live.

Design rules (see docs/strategist-requirements.md, which supersedes earlier plans):
  * The add-in NEVER writes here; every live cell is IFERROR(...,"") so it blanks
    when the feed is down and the workbook degrades to a manual tool.
  * Manual entry ALWAYS beats live (effective-value pattern).
  * Constants live once, in Config, referenced by named range.  Glass-box.

Next: restructure into one visible GT tab + one GS tab (requirement R0).

Output goes to workbooks/ (gitignored -- generated files and the strategist's own
workbook never enter git).
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import LineChart, Reference
from openpyxl.utils import quote_sheetname

# ---- palette -----------------------------------------------------------------
HDR   = PatternFill("solid", fgColor="1F3864")   # deep navy header
SUB   = PatternFill("solid", fgColor="2E5496")   # sub-header
BAND  = PatternFill("solid", fgColor="D9E1F2")   # light-blue band
MANF  = PatternFill("solid", fgColor="FFF2CC")   # manual-entry (editable) = cream
OUTF  = PatternFill("solid", fgColor="E2EFDA")   # computed output = green tint
CFGF  = PatternFill("solid", fgColor="FCE4D6")   # config value = peach
WHITEB= Font(color="FFFFFF", bold=True)
BOLD  = Font(bold=True)
BIG   = Font(bold=True, size=20)
MED   = Font(bold=True, size=13)
THIN  = Side(style="thin", color="BFBFBF")
BOX   = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CTR   = Alignment(horizontal="center", vertical="center")
LEFT  = Alignment(horizontal="left", vertical="center")

wb = Workbook()
names = {}   # name -> "Sheet!$A$1"
def name(n, sheet, cell):
    names[n] = f"{quote_sheetname(sheet)}!{cell}"

def commit_names():
    for n, ref in names.items():
        wb.defined_names.add(DefinedName(n, attr_text=ref))

def hdr(ws, cell, text, fill=HDR, font=WHITEB):
    ws[cell] = text; ws[cell].fill = fill; ws[cell].font = font
    ws[cell].alignment = LEFT

# =============================================================================
# CONFIG / BoP  -- single source of truth
# =============================================================================
cfg = wb.active; cfg.title = "Config"
cfg.sheet_properties.tabColor = "FCE4D6"
cfg["A1"] = "CONFIG / BoP  —  edit per event; every other sheet reads these by name"
cfg["A1"].font = MED
cfg.merge_cells("A1:E1")

r = 3
def cfgrow(label, value, unit, nm=None, fmt=None):
    global r
    cfg[f"A{r}"] = label; cfg[f"A{r}"].font = BOLD
    c = cfg[f"B{r}"]; c.value = value; c.fill = CFGF; c.border = BOX; c.alignment = CTR
    if fmt: c.number_format = fmt
    cfg[f"C{r}"] = unit
    if nm: name(nm, "Config", f"$B${r}")
    r += 1

hdr(cfg, "A2", "  Cars in play (car number as HH broadcasts it — text)", SUB)
cfgrow("GT / GTD car",            "96", "car #", "cfg_gt_car")
cfgrow("GS car (selected)",       "95", "car #", "cfg_gs_car")
r += 1
hdr(cfg, f"A{r}", "  GT energy (MJ)", SUB); cfg.merge_cells(f"A{r}:E{r}"); r += 1
cfgrow("Tank / energy capacity",  864, "MJ",     "cfg_gt_capacity", "0")
cfgrow("Burn prior",              18.5,"MJ/lap", "cfg_gt_burn_prior","0.0")
cfgrow("Burn sigma prior",        1.2, "MJ/lap", "cfg_gt_sigma_prior","0.00")
cfgrow("Reserve (keep in hand)",  20,  "MJ",     "cfg_gt_reserve", "0")
r += 1
hdr(cfg, f"A{r}", "  GS fuel (liters)", SUB); cfg.merge_cells(f"A{r}:E{r}"); r += 1
cfgrow("Tank capacity",           81,  "L",      "cfg_gs_capacity", "0.0")
cfgrow("Green burn prior",        2.25,"L/lap",  "cfg_gs_burn_prior","0.00")
cfgrow("Burn sigma prior",        0.18,"L/lap",  "cfg_gs_sigma_prior","0.00")
cfgrow("Reserve (keep in hand)",  3,   "L",      "cfg_gs_reserve", "0.0")
cfgrow("Yellow burn factor",      1/3, "x green","cfg_yellow_factor","0.00")
r += 1
hdr(cfg, f"A{r}", "  Statistical / display", SUB); cfg.merge_cells(f"A{r}:E{r}"); r += 1
cfgrow("Sigma floor (min CV)",    0.03,"of burn","cfg_cv_floor","0.0%")
cfgrow("Safe confidence",         0.95,"P(make)","cfg_conf_safe","0%")
cfgrow("Stretch confidence",      0.05,"P(make)","cfg_conf_stretch","0%")
cfgrow("Pit-lane net loss",       26,  "sec",    "cfg_pit_loss")

# small BoP reference table (energy capacity per track, 2025) — reference only
r += 2
hdr(cfg, f"A{r}", "  GT energy capacity by event (MJ, 2025 BoP) — reference", SUB)
cfg.merge_cells(f"A{r}:E{r}"); r += 1
tracks = [("Daytona",872),("LongBeach",864),("Laguna S",864),("WG",902),
          ("CTMP",890),("RA",825),("VIR",865),("Atlanta",905),("Indy",876)]
cfg[f"A{r}"]="Event"; cfg[f"B{r}"]="MJ"; cfg[f"A{r}"].font=BOLD; cfg[f"B{r}"].font=BOLD; r+=1
for t,mj in tracks:
    cfg[f"A{r}"]=t; cfg[f"B{r}"]=mj; cfg[f"B{r}"].alignment=CTR; r+=1

cfg.column_dimensions["A"].width = 30
cfg.column_dimensions["B"].width = 12
cfg.column_dimensions["C"].width = 14

# =============================================================================
# _FEED  -- raw live pulls; pretty sheets read these named endpoints
# =============================================================================
fd = wb.create_sheet("_Feed")
fd.sheet_properties.tabColor = "808080"
fd["A1"] = "LIVE FEED (raw)  —  do not edit; PW.* pulls from the add-in"
fd["A1"].font = MED; fd.merge_cells("A1:D1")

def feed_block(title, rows, start):
    rr = start
    hdr(fd, f"A{rr}", title, SUB); fd.merge_cells(f"A{rr}:D{rr}"); rr += 1
    for label, formula, nm, fmt in rows:
        fd[f"A{rr}"] = label; fd[f"A{rr}"].font = BOLD
        c = fd[f"B{rr}"]; c.value = formula; c.border = BOX
        if fmt: c.number_format = fmt
        if nm: name(nm, "_Feed", f"$B${rr}")
        rr += 1
    return rr + 1

GT = 'cfg_gt_car'; GS = 'cfg_gs_car'
nxt = feed_block("Health", [
    ("Status", '=IFERROR(_xll.PW.Status(),"OFFLINE")', "feed_status", None),
    ("Age (s)", '=IFERROR(_xll.PW.Age(),"")', "feed_age", "0"),
    ("Diag",   '=IFERROR(_xll.PW.Diag(),"add-in not loaded")', "feed_diag", None),
], 3)
nxt = feed_block("Session (car key = \"*\")", [
    ("Time remaining (s)", '=IFERROR(_xll.PW.Live("*","time_remaining"),"")', "feed_time_rem", "0"),
    ("Session time (s)",   '=IFERROR(_xll.PW.Live("*","session_time"),"")', "feed_sess_time", "0"),
    ("Flag",               '=IFERROR(_xll.PW.Live("*","flag"),"")', "feed_flag", None),
], nxt)
nxt = feed_block("GT car (energy = MEASURED, own car)", [
    ("Lap",            f'=IFERROR(_xll.PW.Live({GT},"lap"),"")', "gt_live_lap", "0"),
    ("Last lap (s)",   f'=IFERROR(_xll.PW.Live({GT},"last_lap_s"),"")', "gt_live_laptime", "0.00"),
    ("Energy rem (MJ)",f'=IFERROR(_xll.PW.Live({GT},"energy_remaining_mj"),"")', "gt_live_energy", "0"),
    ("Burn mean (5)",  f'=IFERROR(_xll.PW.Stat({GT},"energy_consumed_last_lap_mj","mean",5),"")', "gt_live_burn_mean", "0.0"),
    ("Burn std (8)",   f'=IFERROR(_xll.PW.Stat({GT},"energy_consumed_last_lap_mj","std",8),"")', "gt_live_burn_std", "0.00"),
    ("Laptime mean(3)",f'=IFERROR(_xll.PW.Stat({GT},"last_lap_s","mean",3),"")', "gt_live_lt_mean", "0.00"),
    ("Pace slope (8)", f'=IFERROR(_xll.PW.Stat({GT},"last_lap_s","slope",8),"")', "gt_live_slope", "0.00"),
    ("Stint start lap",f'=IFERROR(_xll.PW.Live({GT},"stint_start_lap"),"")', "gt_live_stint_start", "0"),
], nxt)
nxt = feed_block("GS car (fuel is MANUAL — only pace/lap are live)", [
    ("Lap",            f'=IFERROR(_xll.PW.Live({GS},"lap"),"")', "gs_live_lap", "0"),
    ("Last lap (s)",   f'=IFERROR(_xll.PW.Live({GS},"last_lap_s"),"")', "gs_live_laptime", "0.00"),
    ("Laptime mean(3)",f'=IFERROR(_xll.PW.Stat({GS},"last_lap_s","mean",3),"")', "gs_live_lt_mean", "0.00"),
    ("Pace slope (8)", f'=IFERROR(_xll.PW.Stat({GS},"last_lap_s","slope",8),"")', "gs_live_slope", "0.00"),
], nxt)
fd.column_dimensions["A"].width = 22
fd.column_dimensions["B"].width = 16
fd.sheet_state = "hidden"

# =============================================================================
# Shared engine builder for an energy/fuel window sheet
# =============================================================================
def window_sheet(title, tab, unit, prefix, *, car_name, capacity, burn_prior,
                 sigma_prior, reserve, live_lap, live_val, live_burn_mean,
                 live_burn_std, live_lt_mean, live_slope, measured, gs=False):
    ws = wb.create_sheet(title)
    ws.sheet_properties.tabColor = tab
    ws["A1"] = title + f"   ({unit})"
    ws["A1"].font = MED; ws.merge_cells("A1:F1")

    # ---- input table -----------------------------------------------------
    ws["A3"]="INPUT"; ws["B3"]="LIVE"; ws["C3"]="MANUAL"; ws["D3"]="EFFECTIVE"; ws["E3"]="unit/notes"
    for col in "ABCDE":
        ws[f"{col}3"].fill = SUB; ws[f"{col}3"].font = WHITEB
    # rows: label, live_formula(or ""), manual_default, effective_formula, unit, name(effective)
    row = 4
    reg = {}   # key -> effective cell coord
    def inp(key, label, live, eff, unit, manual="", nm=None):
        nonlocal row
        ws[f"A{row}"]=label; ws[f"A{row}"].font=BOLD
        ws[f"B{row}"]=live
        cm=ws[f"C{row}"]; cm.value=manual; cm.fill=MANF; cm.border=BOX
        ce=ws[f"D{row}"]; ce.value=eff; ce.fill=BAND; ce.border=BOX; ce.font=BOLD
        ws[f"E{row}"]=unit
        reg[key]=f"D{row}"
        if nm: name(nm, title, f"$D${row}")
        row += 1

    C=lambda rr:f"C{rr}"
    # current lap
    inp("lap","Current lap",
        f"={live_lap}",
        f'=IF(C4<>"",C4,IFERROR({live_lap},0))', "lap", nm=f"{prefix}_lap")
    # remaining
    inp("R","Energy/fuel remaining",
        (f"={live_val}" if measured else ""),
        (f'=IF(C5<>"",C5,IFERROR({live_val},{capacity}))' if measured
         else f'=IF(C5<>"",C5,{capacity})'), unit, nm=f"{prefix}_R")
    # burn mean
    inp("mu","Burn μ (mean)",
        (f"={live_burn_mean}" if measured else ""),
        (f'=IF(C6<>"",C6,IF(ISNUMBER({live_burn_mean}),{live_burn_mean},{burn_prior}))'
         if measured else f'=IF(C6<>"",C6,{burn_prior})'),
        unit+"/lap", nm=f"{prefix}_mu_raw")
    # burn sigma
    inp("sig","Burn σ (std)",
        (f"={live_burn_std}" if measured else ""),
        (f'=IF(C7<>"",C7,IF(ISNUMBER({live_burn_std}),{live_burn_std},{sigma_prior}))'
         if measured else f'=IF(C7<>"",C7,{sigma_prior})'),
        unit+"/lap", nm=f"{prefix}_sig_raw")
    # lap time
    inp("lt","Lap time",
        f"={live_lt_mean}",
        f'=IF(C8<>"",C8,IFERROR({live_lt_mean},100))', "sec", nm=f"{prefix}_lt")
    reserve_ref = reserve
    # GS-only: expected yellow fraction over the window (flag-aware burn)
    if gs:
        ws["A9"]="Expected yellow fraction"; ws["A9"].font=BOLD
        cm=ws["C9"]; cm.value=0; cm.fill=MANF; cm.border=BOX; cm.number_format="0%"
        ce=ws["D9"]; ce.value="=IF(C9<>\"\",C9,0)"; ce.fill=BAND; ce.border=BOX
        ws["E9"]="of laps in window"
        reg["yf"]="D9"; row=10

    # ---- derived core ----------------------------------------------------
    d = row + 1
    ws[f"A{d}"]="ENGINE"; ws[f"A{d}"].fill=SUB; ws[f"A{d}"].font=WHITEB
    ws.merge_cells(f"A{d}:F{d}"); d += 1
    def out(key, label, formula, unit="", nm=None, fmt="0.0"):
        nonlocal d
        ws[f"A{d}"]=label; ws[f"A{d}"].font=BOLD
        c=ws[f"B{d}"]; c.value=formula; c.fill=OUTF; c.border=BOX; c.number_format=fmt
        ws[f"C{d}"]=unit
        reg[key]=f"B{d}"
        if nm: name(nm, title, f"$B${d}")
        d += 1

    mu_raw=reg["mu"]; sig_raw=reg["sig"]; Rc=reg["R"]; lapc=reg["lap"]; ltc=reg["lt"]
    # effective mu (GS folds in yellow fraction), effective sigma (floored)
    if gs:
        out("mu","μ effective (flag-adj)",
            f'={mu_raw}*(1-{reg["yf"]}*(1-cfg_yellow_factor))', unit+"/lap",
            nm=f"{prefix}_mu", fmt="0.00")
    else:
        out("mu","μ effective", f"={mu_raw}", unit+"/lap", nm=f"{prefix}_mu", fmt="0.00")
    muc=reg["mu"]
    out("sigma","σ effective (floored)",
        f"=MAX({sig_raw},cfg_cv_floor*{muc})", unit+"/lap", nm=f"{prefix}_sigma", fmt="0.00")
    sigc=reg["sigma"]
    out("Ruse","Usable (minus reserve)",
        f"=MAX(0,{Rc}-{reserve_ref})", unit, nm=f"{prefix}_Ruse", fmt="0.0")
    Ruse=reg["Ruse"]
    out("exp","Expected laps (P50)", f"={Ruse}/{muc}", "laps", nm=f"{prefix}_exp", fmt="0.0")
    out("sd","± laps (1 s.d.)",
        f"=({sigc}/{muc})*SQRT({Ruse}/{muc})", "laps", nm=f"{prefix}_sd", fmt="0.0")

    # curve occupies columns H:J starting row 4; safe/stretch counted off it
    P_RANGE=f"$J$5:$J$54"
    out("safe","Safe laps (P≥safe)",
        f'=COUNTIF({P_RANGE},">="&cfg_conf_safe)', "laps", nm=f"{prefix}_safe", fmt="0")
    out("stretch","Stretch laps (P≥stretch)",
        f'=COUNTIF({P_RANGE},">="&cfg_conf_stretch)', "laps", nm=f"{prefix}_stretch", fmt="0")
    safec=reg["safe"]; stretchc=reg["stretch"]; expc=reg["exp"]
    out("pitby_safe","PIT BY lap (safe)", f"={lapc}+{safec}", "lap",
        nm=f"{prefix}_pitby_safe", fmt="0")
    out("pitby_exp","Pit by lap (expected)", f"={lapc}+INT({expc})", "lap",
        nm=f"{prefix}_pitby_exp", fmt="0")
    out("pitby_stretch","Latest possible (stretch)", f"={lapc}+{stretchc}", "lap",
        nm=f"{prefix}_pitby_stretch", fmt="0")

    # ---- race context ----------------------------------------------------
    d += 1
    ws[f"A{d}"]="RACE CONTEXT"; ws[f"A{d}"].fill=SUB; ws[f"A{d}"].font=WHITEB
    ws.merge_cells(f"A{d}:F{d}"); d += 1
    out("rll","Race laps left (est)",
        f'=IF(C{d}<>"",C{d},IFERROR(feed_time_rem/{ltc},""))', "laps",
        nm=f"{prefix}_rll", fmt="0.0")
    # allow manual override for race laps left in the C column of that row
    ws[f"C{d-1}"].fill=MANF; ws[f"C{d-1}"].border=BOX
    rllc=reg["rll"]
    out("fulltank","Full-tank laps", f"={capacity}/{muc}", "laps",
        nm=f"{prefix}_fulltank", fmt="0.0")
    ftc=reg["fulltank"]
    out("stops","Stops remaining (est)",
        f"=MAX(0,ROUNDUP(({rllc}-{expc})/{ftc},0))", "stops",
        nm=f"{prefix}_stops", fmt="0")
    out("pend","P(reach finish, no stop)",
        f'=IFERROR(_xlfn.NORM.DIST({Ruse},{rllc}*{muc},{sigc}*SQRT({rllc}),TRUE),"")', "",
        nm=f"{prefix}_pend", fmt="0%")
    # need-to-save vs a target lap
    ws[f"A{d}"]="Target next-stop lap"; ws[f"A{d}"].font=BOLD
    cm=ws[f"C{d}"]; cm.value=""; cm.fill=MANF; cm.border=BOX
    reg["tgt"]=f"C{d}"; d+=1
    tgtc=reg["tgt"]
    out("save","Need to save? (target μ)",
        f'=IF({tgtc}="","—",IF(({tgtc}-{lapc})<={expc},"OK: "&TEXT({muc},"0.0"),'
        f'"SAVE to "&TEXT({Ruse}/MAX(1,{tgtc}-{lapc}),"0.00")&" {unit}/lap"))', "",
        nm=f"{prefix}_save", fmt="General")

    # ---- make-it curve table (H:J) --------------------------------------
    ws["H3"]="n laps"; ws["I3"]="target lap"; ws["J3"]="P(make it)"
    for col in "HIJ":
        ws[f"{col}3"].fill=SUB; ws[f"{col}3"].font=WHITEB
    ws["H4"]=0; ws["I4"]=f"={lapc}"; ws["J4"]=1
    for i in range(1,51):
        rr=4+i
        ws[f"H{rr}"]=i
        ws[f"I{rr}"]=f"={lapc}+{i}"
        ws[f"J{rr}"]=(f'=IFERROR(_xlfn.NORM.DIST({Ruse},H{rr}*{muc},{sigc}*SQRT(H{rr}),TRUE),"")')
        ws[f"J{rr}"].number_format="0%"

    # ---- chart -----------------------------------------------------------
    ch=LineChart(); ch.title=f"P(reach lap N without pitting) — {prefix.upper()}"
    ch.style=12; ch.height=7.5; ch.width=16
    ch.y_axis.title="P(make it)"; ch.x_axis.title="target lap"
    ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1
    data=Reference(ws, min_col=10, min_row=3, max_row=54)      # J
    cats=Reference(ws, min_col=9,  min_row=4, max_row=54)      # I
    ch.add_data(data, titles_from_data=True); ch.set_categories(cats)
    ch.legend=None
    ws.add_chart(ch, "A"+str(d+2))

    ws.column_dimensions["A"].width=26
    for col in "BCD": ws.column_dimensions[col].width=13
    ws.column_dimensions["E"].width=18
    for col in "HIJ": ws.column_dimensions[col].width=11
    return ws

window_sheet("Energy Window GT","C00000","MJ","gt",
    car_name="cfg_gt_car", capacity="cfg_gt_capacity", burn_prior="cfg_gt_burn_prior",
    sigma_prior="cfg_gt_sigma_prior", reserve="cfg_gt_reserve",
    live_lap="gt_live_lap", live_val="gt_live_energy", live_burn_mean="gt_live_burn_mean",
    live_burn_std="gt_live_burn_std", live_lt_mean="gt_live_lt_mean",
    live_slope="gt_live_slope", measured=True, gs=False)

window_sheet("Fuel Window GS","00B050","L","gs",
    car_name="cfg_gs_car", capacity="cfg_gs_capacity", burn_prior="cfg_gs_burn_prior",
    sigma_prior="cfg_gs_sigma_prior", reserve="cfg_gs_reserve",
    live_lap="gs_live_lap", live_val="", live_burn_mean="", live_burn_std="",
    live_lt_mean="gs_live_lt_mean", live_slope="gs_live_slope", measured=False, gs=True)

# =============================================================================
# DASHBOARD
# =============================================================================
db = wb.create_sheet("Dashboard", 0)
db.sheet_properties.tabColor = "1F3864"
db["A1"]="PITWALL — LIVE"; db["A1"].font=BIG
db.merge_cells("A1:H1")

# health strip
db["A3"]="FEED"; db["A3"].font=BOLD
c=db["B3"]; c.value="=feed_status"; c.font=MED; c.alignment=CTR; c.border=BOX
db["C3"]="age(s)"; db["D3"]="=feed_age"; db["D3"].alignment=CTR
db["E3"]="CLOCK(s)"; db["E3"].font=BOLD; db["F3"]="=feed_time_rem"; db["F3"].font=MED; db["F3"].alignment=CTR
db["G3"]="FLAG"; db["G3"].font=BOLD
c=db["H3"]; c.value="=feed_flag"; c.font=MED; c.alignment=CTR; c.border=BOX
db.conditional_formatting.add("B3",
    CellIsRule(operator="equal", formula=['"LIVE"'], fill=PatternFill("solid",fgColor="C6EFCE")))
db.conditional_formatting.add("B3",
    CellIsRule(operator="equal", formula=['"STALE"'], fill=PatternFill("solid",fgColor="FFEB9C")))
db.conditional_formatting.add("B3",
    CellIsRule(operator="equal", formula=['"OFFLINE"'], fill=PatternFill("solid",fgColor="FFC7CE")))
for f in ("GREEN","YELLOW","RED"):
    fillc={"GREEN":"C6EFCE","YELLOW":"FFEB9C","RED":"FFC7CE"}[f]
    db.conditional_formatting.add("H3",
        CellIsRule(operator="equal", formula=[f'"{f}"'], fill=PatternFill("solid",fgColor=fillc)))

# per-car table
cols=["CAR","LAP","LAST","PACE(3)","TREND","REMAIN","TILL PIT","BAND","PIT BY","P END"]
db.append([])   # row4 spacer
hr=5
for i,cname in enumerate(cols):
    cell=db.cell(row=hr, column=1+i, value=cname)
    cell.fill=HDR; cell.font=WHITEB; cell.alignment=CTR; cell.border=BOX

def car_row(rr, label, prefix, unit, live_last):
    vals=[
        label,
        f"={prefix}_lap",
        f'=IFERROR({live_last},"")',   # LAST = single last lap
        f"={prefix}_lt",               # PACE(3) = rolling mean lap time
        "",                             # TREND set below
        f'={prefix}_R&" {unit}"',
        f"={prefix}_exp",
        f'=TEXT({prefix}_safe,"0")&"–"&TEXT({prefix}_stretch,"0")',
        f"={prefix}_pitby_safe",
        f"={prefix}_pend",
    ]
    for i,v in enumerate(vals):
        cell=db.cell(row=rr, column=1+i, value=v)
        cell.alignment=CTR; cell.border=BOX
        if i==0: cell.font=BOLD; cell.fill=BAND
    db.cell(row=rr, column=7).font=MED   # TILL PIT emphasised
    db.cell(row=rr, column=9).font=MED   # PIT BY emphasised

# trend arrow from live slope (sec/lap): >0.1 slower ▲, <-0.1 faster ▼
def trend(prefix, slope_name):
    return (f'=IFERROR(IF({slope_name}>0.1,"▲ +"&TEXT({slope_name},"0.0"),'
            f'IF({slope_name}<-0.1,"▼ "&TEXT({slope_name},"0.0"),"▬")),"")')

car_row(6,"96 GT","gt","MJ","gt_live_laptime")
db.cell(row=6, column=5, value=trend("gt","gt_live_slope"))
car_row(7,"GS","gs","L","gs_live_laptime")
db.cell(row=7, column=5, value=trend("gs","gs_live_slope"))

widths=[9,7,8,9,9,11,9,10,8,7]
for i,w in enumerate(widths):
    db.column_dimensions[chr(65+i)].width=w

db["A9"]="Numbers blank when the feed is down — the workbook still works from the manual columns on each Window sheet."
db["A9"].font=Font(italic=True, size=9)
db.merge_cells("A9:J9")

# =============================================================================
# LEGEND
# =============================================================================
lg = wb.create_sheet("Legend")
lg["A1"]="HOW TO READ THIS WORKBOOK"; lg["A1"].font=MED
notes=[
 "",
 "FEED light:  LIVE = data fresh · STALE = ageing · OFFLINE = add-in/HH down (cells blank; use manual columns).",
 "Manual beats live:  type into a cream MANUAL cell to override the live value on any Window sheet.",
 "",
 "Energy/Fuel Window sheets — the probabilistic pit tool:",
 "  • Enter current lap + energy/fuel remaining (or let the live feed fill them).",
 "  • μ = mean burn per lap, σ = its spread — estimated live from recent laps, or set a prior.",
 "  • 'TILL PIT' = expected laps left; BAND = safe (95% you make it) … stretch (5%).",
 "  • Chart = P(reach lap N without pitting). Where it crosses your race-end lap = P(make the finish).",
 "  • Reserve (Config) is held back, so 'pit by' respects the fuel light, not a dry tank.",
 "  • GS is manual + flag-aware: set expected yellow fraction; yellow burns ⅓ of green (Config).",
 "",
 "Nothing here writes back to the feed. No macros. Every constant lives once, on Config.",
]
for i,t in enumerate(notes, start=2):
    lg[f"A{i}"]=t
lg.column_dimensions["A"].width=110

# =============================================================================
commit_names()
order=["Dashboard","Energy Window GT","Fuel Window GS","Config","Legend","_Feed"]
wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 99)
from pathlib import Path
out_dir = Path(__file__).resolve().parents[3] / "workbooks"
out_dir.mkdir(exist_ok=True)
out = out_dir / "pitwall_race.xlsx"
wb.save(out)
print("wrote", out)
print("named ranges:", len(names))
