"""Findlay Cadillac - warranty labor rate (ELR) resubmission tracker.

Checks closed customer-pay ROs against the plan from the Armatus SWAT call (Nov 20, 2026):
battery labor 0.6 hr at $171, TPMS sensor labor split out at the $285 door rate, repair work held
at the door rate (no end-of-ticket discounting), and tracks qualifying ELR (pre-discount in Qlik; Armatus scores post-discount) from the
12/1/2026 measurement start toward the 2/10/2027 data pull.

python3 -I cadillac_elr_tracker.py <config.json> <out.xlsx> [--grid <armatus_grid.csv>] <lines.csv> [<lines.csv> ...]

armatus_grid.csv (optional): the Audit-tab line grid of the latest Armatus SWAT workbook, saved as CSV - adds the discount baseline by advisor.

lines.csv columns (Qlik Closed ROs line pull, one row per %RO_Detail, labor types CP/CPEXT/CEMP):
ro,open,close,make,cust,advisor,tech,lt,opcode,desc,hrs,labor,parts
Output contains advisor names and RO detail: scratchpad only, never commit.
"""
import csv, json, re, sys, collections as C
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

CFG, OUT, FILES = sys.argv[1], sys.argv[2], sys.argv[3:]
GRID = None
if FILES and FILES[0] == "--grid": GRID, FILES = FILES[1], FILES[2:]
cfg = json.load(open(CFG))
DOOR, WLR, SWAT = cfg["door_rate"], cfg["current_wlr"], cfg["swat_best_post_discount_elr"]
START = cfg["measurement_start"]; PULL = cfg["armatus_data_pull"]
B_HRS, B_SALE = cfg["battery_standard"]["hours"], cfg["battery_standard"]["sale"]
ANN_HRS = cfg["annual_warranty_hours_est"]; DRAG = cfg.get("armatus_discount_drag", 0.0)
QLT = set(cfg["qualifying_labor_types"])
OP2CAT = {op: cat for cat, v in cfg["categories"].items() for op in v["opcodes"]}
QUAL = {cat: v["qualifying"] for cat, v in cfg["categories"].items()}
GENERIC = set(cfg["generic_opcodes"])

# ---------------- load ----------------
rows, seen = [], set()
for f in FILES:
    for r in csv.DictReader(open(f)):
        key = tuple(r.values())
        if key in seen: continue
        seen.add(key)
        for k in ("hrs", "labor", "parts"): r[k] = float(r[k] or 0)
        rows.append(r)

FOB = re.compile(r"FOB|KEY ?FOB|REMOTE|KEYLESS")
TPMS_RX = re.compile(r"TPMS|TMPS|TIRE PRESSURE|TIRE SENSOR|TIRE MONITOR|TIRE LIGHT|PRESSURE SENSOR|TPM SENSOR")
OTHER_RX = re.compile(r"KEY FOB|NEW KEY|PROGRAM KEY|KEYS? AND|\bKEY\b.*PROGRAM|ESTIMATE|BUMPER|COLLISION|WINDSHIELD|BODY SHOP|CUSTOMER SUPPLIED|ACCESSOR|PUDDLE|AFTERMARKET|RUNNING BOARD|DETAIL")
def classify(r):
    op, d = r["opcode"].upper(), r["desc"].upper()
    if op in OP2CAT and op not in GENERIC: return OP2CAT[op]
    if TPMS_RX.search(d): return "TPMS"
    if "BATTER" in d and not FOB.search(d): return "BATTERY"
    if OTHER_RX.search(d): return "OTHER"
    if op in ("DECLINED", "NWP") or d.startswith("DECLINED") or "CUSTOMER DECLINED" in d:
        return "DIAG" if r["labor"] > 0 else "MAINT"          # paid diagnosis on a declined repair counts (Armatus grid)
    if re.search(r"\bALIGN", d) and not re.search(r"MISALIGN", d): return "ALIGN"
    if re.search(r"\bBRAK|\bPADS\b|ROTORS?\b", d) and not re.search(r"BRAKE FLUID", d): return "BRAKES"   # Armatus leaves all brake lines out
    if re.search(r"MOUNT (AND|AN|&) BAL|\bTIRES?\b|BALANCE|ROTAT|FLAT REPAIR|PATCH", d): return "TIRE"
    if re.search(r"OIL (AND|&) FILTER|OIL CHANGE|CABIN FILTER|AIR FILTER|FUEL FILTER|SPARK PLUG|WIPER|FLUID EXCHANGE|FLUSH|SMOG|LOANER|SHUTTLE|RENTAL|^CF$", d): return "MAINT"
    if re.search(r"DIAG|CHECK ENGINE", d) and r["hrs"] <= 1.5: return "DIAG"
    return "REPAIR"

for r in rows:
    r["cat"] = classify(r)
    r["elr"] = r["labor"] / r["hrs"] if r["hrs"] else None
    r["period"] = "Post" if r["open"] >= START else ("SWAT window" if cfg["swat_best_window"][0] <= r["open"] <= cfg["swat_best_window"][1] else "Pre")

# alignment counts only on an RO with a qualifying repair line (NV/GM practice used in our rebuilds)
ro_has_repair = C.defaultdict(bool)
for r in rows:
    if r["lt"] in QLT and r["hrs"] > 0 and QUAL.get(r["cat"]) is True: ro_has_repair[r["ro"]] = True
for r in rows:
    q = QUAL.get(r["cat"])
    r["qual"] = (r["lt"] in QLT and (not cfg["on_brand_make"] or r["make"] == cfg["on_brand_make"]) and r["hrs"] > 0
                 and (q is True or (q == "with_repair" and ro_has_repair[r["ro"]])))

# ---------------- compliance checks (qualifying CP/CEMP lines + battery/TPMS on any CP line) ----------------
def check(r):
    if r["lt"] not in QLT or r["hrs"] <= 0: return None
    d = r["desc"].upper(); fl = []
    short = max(0.0, DOOR * r["hrs"] - r["labor"])
    if r["cat"] == "BATTERY":
        if abs(r["hrs"] - B_HRS) > 0.01 or abs(r["labor"] - B_SALE) > 0.5:
            fl.append(("Battery not at standard", f"{r['hrs']:.1f} hr / ${r['labor']:,.2f} vs {B_HRS} hr / ${B_SALE:,.0f}"))
    elif r["cat"] == "TPMS":
        if re.search(r"MOUNT|BALANCE", d): fl.append(("TPMS not split from mount/balance", "sensor labor on the same line as mount/balance"))
        if r["elr"] is not None and r["elr"] < DOOR - 0.5: fl.append(("TPMS sensor labor below door rate", f"${r['elr']:,.2f}/hr"))
    if not r["qual"]: return fl or None
    if r["cat"] not in ("BATTERY", "TPMS") and r["elr"] is not None and r["elr"] < DOOR - 0.5:
        if r["labor"] <= 0: why = "No-charge repair line ($0 labor)"
        elif re.search(r"COUPON|DISC|SPECIAL|\$\d", d): why = "Coupon / special on repair line"
        elif r["cat"] == "ALIGN": why = "Alignment on repair RO below door rate"
        elif r["cat"] == "DIAG": why = "Diagnosis below door rate"
        elif r["lt"] == "CEMP": why = "Employee repair below door rate"
        else: why = "Repair below door rate (discount / rate override)"
        fl.append((why, f"${r['elr']:,.2f}/hr"))
    return fl or None

for r in rows:
    r["flags"] = check(r) or []
    r["short"] = max(0.0, DOOR * r["hrs"] - r["labor"]) if r["flags"] else 0.0

def elr(L):
    h = sum(r["hrs"] for r in L); s = sum(r["labor"] for r in L)
    return (s / h if h else None), h, s

Q = [r for r in rows if r["qual"]]
post = [r for r in Q if r["period"] == "Post"]
pre = [r for r in Q if r["period"] != "Post"]
swat = [r for r in Q if r["period"] == "SWAT window"]
last_open = max(r["open"] for r in rows)

# ---------------- workbook ----------------
wb = Workbook()
NAVY, GOLD = "1F3864", "C9A04B"
H = Font(bold=True, color="FFFFFF", name="Arial", size=10); B = Font(bold=True, name="Arial", size=10)
N = Font(name="Arial", size=10); T = Font(bold=True, name="Arial", size=14, color=NAVY)
HF = PatternFill("solid", fgColor=NAVY)
G, Y, R = [PatternFill("solid", fgColor=c) for c in ("C6EFCE", "FFEB9C", "FFC7CE")]
GF, YF, RF = [Font(name="Arial", size=10, color=c, bold=True) for c in ("006100", "9C6500", "9C0006")]
thin = Side(style="thin", color="BFBFBF"); BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
MONEY, RATE, HRS, PCT = '$#,##0;[Red]-$#,##0', '$#,##0.00', '#,##0.0', '0.0%'

def header(ws, row, cols):
    for i, c in enumerate(cols, 1):
        x = ws.cell(row, i, c); x.font = H; x.fill = HF; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BOX
def put(ws, row, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        x = ws.cell(row, i, v); x.font = N; x.border = BOX
        if fmts and i - 1 < len(fmts) and fmts[i - 1]: x.number_format = fmts[i - 1]
def widths(ws, w):
    for i, v in enumerate(w, 1): ws.column_dimensions[get_column_letter(i)].width = v
def rate_color(cell, v):
    if v is None: return
    f, fo = (G, GF) if v >= WLR + 10 else ((Y, YF) if v >= WLR else (R, RF))
    cell.fill, cell.font = f, fo

# ---- Scorecard ----
ws = wb.active; ws.title = "Scorecard"
ws["A1"] = "Findlay Cadillac - Warranty Labor Rate Resubmission Tracker"; ws["A1"].font = T
ws["A2"] = (f"Qualifying customer-pay repair lines (CP + employee, all makes, warranty-like - same line rules as the Armatus SWAT grid). Measurement start {START}; "
            f"Armatus data pull {PULL}. Data through ROs opened {last_open}.")
ws["A2"].font = Font(name="Arial", size=9, italic=True)
header(ws, 4, ["Period", "Qualifying ROs", "Lines", "Sold hrs", "Labor sale (pre-discount)", "Pre-discount ELR (Qlik)", f"Est. post-discount ELR (less ${DRAG:.2f} discount drag)",
               "Est. post-discount vs WLR $213.38", "Lines below standard", "$ below door rate", "Pre-discount ELR if held at standard", "Est. annual warranty value vs WLR"])
def scorerow(name, L):
    e, h, s = elr(L); fl = [r for r in L if r["flags"]]; sh = sum(r["short"] for r in L)
    e2 = (s + sh) / h if h else None; ep = (e - DRAG) if e else None
    return [name, len({r["ro"] for r in L}), len(L), h, s, e, ep, (ep - WLR) if ep else None, len(fl), sh, e2,
            (ep - WLR) * ANN_HRS if ep else None]
periods = [("SWAT best window (Aug 6 - Sep 30)", swat), ("Before changes (Aug 6 - Nov 30)", pre), (f"Since changes ({START} on)", post)]
for i, (n, L) in enumerate(periods):
    put(ws, 5 + i, scorerow(n, L), [None, "#,##0", "#,##0", HRS, MONEY, RATE, RATE, '+$#,##0.00;[Red]-$#,##0.00', "#,##0", MONEY, RATE, MONEY])
    rate_color(ws.cell(5 + i, 7), ws.cell(5 + i, 7).value)
ws["A9"] = ("Armatus SWAT reference (Aug 6 - Sep 30, 2026): 130 ROs / 150 lines / 317.7 hrs, pre-discount $214.47, post-discount $205.83. "
            "Our rebuild of that window (row 5) uses the same line rules but keeps ~25 ROs Armatus removed on review, so it runs a little low.")
ws["A10"] = (f"Value basis: each $1/hr of ELR above the current WLR is worth about ${ANN_HRS:,.0f}/yr "
             f"({ANN_HRS:,} est. annual warranty hrs). ELR colors: green >= WLR + $10, yellow >= WLR, red below WLR.")
ws["A11"] = "Since-changes figures are directional until about 100 qualifying ROs have closed (GM's sample size); closed ROs only."
for c in ("A9", "A10", "A11"): ws[c].font = Font(name="Arial", size=9, italic=True)

r0 = 12
ws.cell(r0, 1, "Action items from the SWAT call - status since " + START).font = B
header(ws, r0 + 1, ["Action item (owner)", "Lines checked", "Following standard", "Compliance %", "Missed", "$ below door rate", "Status"])
def comp(name, L, test):
    ok = [r for r in L if test(r)]; miss = [r for r in L if not test(r)]
    pct = len(ok) / len(L) if L else None
    st = "No volume yet" if not L else ("On track" if pct >= 0.95 else ("Watch" if pct >= 0.85 else "Not sticking"))
    if L and len(L) < 10: st += " (small sample)"
    return [name, len(L), len(ok), pct, len(miss), sum(r["short"] for r in miss), st]
cp_post = [r for r in rows if r["period"] == "Post" and r["lt"] in QLT and r["hrs"] > 0]
items = [
    ("Battery labor 0.6 hr at $171 (Bryan)", [r for r in cp_post if r["cat"] == "BATTERY"], lambda r: not r["flags"]),
    ("TPMS sensor labor split out, at $285/hr (Bryan)", [r for r in cp_post if r["cat"] == "TPMS"], lambda r: not r["flags"]),
    ("Hold $285 door rate on repair lines (Bryan & advisors)", [r for r in post if r["cat"] not in ("BATTERY", "TPMS")], lambda r: not r["flags"]),
    ("No no-charge ($0) repair lines on CP", [r for r in post], lambda r: r["labor"] > 0),
    ("Diagnosis billed at door rate", [r for r in post if r["cat"] == "DIAG"], lambda r: not r["flags"]),
]
for i, (n, L, t) in enumerate(items):
    v = comp(n, L, t); put(ws, r0 + 2 + i, v, [None, "#,##0", "#,##0", PCT, "#,##0", MONEY, None])
    c = ws.cell(r0 + 2 + i, 7)
    c.fill, c.font = {"On track": (G, GF), "Watch": (Y, YF), "Not sticking": (R, RF)}.get(v[6].split(" (")[0], (PatternFill(), N))
put(ws, r0 + 8, ["Op codes classified as repair (Noah)", None, None, None, None, None, "Draft - confirm 'Op Code Map' tab"])
put(ws, r0 + 9, ["Avoid end-of-ticket discounts / no stacked ADC (Bryan & advisors)", None, None, None, None, None,
                  f"Not in Qlik - last measured drag ${DRAG:.2f}/hr (Armatus grid); needs weekly CDK discount report"])
put(ws, r0 + 10, ["Fleet work at $185 - mix", None, None, None, None, None, "Needs fleet account list from Bryan"])
widths(ws, [52, 14, 12, 12, 14, 16, 18, 14, 16, 16, 20])
ws.row_dimensions[4].height = 42; ws.row_dimensions[r0 + 1].height = 30; ws.freeze_panes = "A5"

# ---- 100-RO sequence ----
ws = wb.create_sheet("Sequence Since Start")
ws["A1"] = f"Qualifying ROs since {START}, in sequence (GM Option A uses 100 sequential warranty-like ROs)"; ws["A1"].font = B
header(ws, 3, ["#", "RO", "Opened", "Closed", "Advisor", "Qual. lines", "Hours", "Labor sale", "RO ELR", "Running ELR", "Running vs WLR", "Flags on RO"])
by_ro = C.OrderedDict()
for r in sorted(post, key=lambda r: (r["open"], r["ro"])): by_ro.setdefault(r["ro"], []).append(r)
ch = cs = 0
for i, (ro, L) in enumerate(by_ro.items(), 1):
    h = sum(x["hrs"] for x in L); s = sum(x["labor"] for x in L); ch += h; cs += s
    put(ws, 3 + i, [i, ro, L[0]["open"], L[0]["close"], L[0]["advisor"], len(L), h, s, s / h if h else None, cs / ch if ch else None,
                    (cs / ch - WLR) if ch else None, sum(len(x["flags"]) for x in L)],
        [None, None, None, None, None, "#,##0", HRS, MONEY, RATE, RATE, '+$#,##0.00;[Red]-$#,##0.00', "#,##0"])
    rate_color(ws.cell(3 + i, 10), cs / ch if ch else None)
widths(ws, [6, 11, 11, 11, 22, 10, 9, 12, 11, 12, 13, 10]); ws.freeze_panes = "A4"

# ---- Exceptions ----
ws = wb.create_sheet("Exceptions")
ws["A1"] = f"Lines that missed the plan - ROs opened {START} on (fix the process, then coach the advisor)"; ws["A1"].font = B
header(ws, 3, ["Opened", "Closed", "RO", "Advisor", "Tech", "Labor type", "Op code", "Description", "Category", "Sold hrs", "Labor sale",
               "Line ELR", "$ below door rate", "Issue", "Detail"])
ex = [r for r in rows if r["period"] == "Post" and r["flags"]]
ex.sort(key=lambda r: (-r["short"], r["open"]))
i = 4
for r in ex:
    for why, det in r["flags"]:
        put(ws, i, [r["open"], r["close"], r["ro"], r["advisor"], r["tech"], r["lt"], r["opcode"], r["desc"], r["cat"], r["hrs"], r["labor"],
                    r["elr"], r["short"], why, det], [None] * 9 + [HRS, MONEY, RATE, MONEY]); i += 1
widths(ws, [11, 11, 10, 22, 9, 8, 10, 48, 10, 9, 11, 10, 12, 36, 30]); ws.freeze_panes = "A4"
ws.auto_filter.ref = f"A3:O{max(i - 1, 3)}"

# ---- By advisor ----
ws = wb.create_sheet("By Advisor")
ws["A1"] = "Qualifying ELR by advisor - before vs since changes"; ws["A1"].font = B
header(ws, 3, ["Advisor", "Before: hrs", "Before: ELR", "Since: ROs", "Since: hrs", "Since: ELR", "Change", "Lines below standard",
               "$ below door rate", "Battery misses", "TPMS misses", "Pull on store ELR (leave-one-out)"])
advs = sorted({r["advisor"] for r in Q})
e_all, _, _ = elr(post)
i = 4
for a in sorted(advs, key=lambda a: -sum(r["hrs"] for r in post if r["advisor"] == a)):
    A0 = [r for r in pre if r["advisor"] == a]; A1 = [r for r in post if r["advisor"] == a]
    e0, h0, _ = elr(A0); e1, h1, _ = elr(A1)
    rest = [r for r in post if r["advisor"] != a]; er, _, _ = elr(rest)
    put(ws, i, [a, h0, e0, len({r["ro"] for r in A1}), h1, e1, (e1 - e0) if (e1 and e0) else None,
                sum(1 for r in A1 if r["flags"]), sum(r["short"] for r in A1),
                sum(1 for r in cp_post if r["advisor"] == a and r["cat"] == "BATTERY" and r["flags"]),
                sum(1 for r in cp_post if r["advisor"] == a and r["cat"] == "TPMS" and r["flags"]),
                (e_all - er) if (e_all and er and A1) else None],
        [None, HRS, RATE, "#,##0", HRS, RATE, '+$#,##0.00;[Red]-$#,##0.00', "#,##0", MONEY, "#,##0", "#,##0", '+$#,##0.00;[Red]-$#,##0.00'])
    rate_color(ws.cell(i, 6), e1); i += 1
widths(ws, [24, 11, 11, 10, 10, 11, 11, 12, 13, 10, 10, 16]); ws.row_dimensions[3].height = 42; ws.freeze_panes = "B4"

# ---- By category ----
ws = wb.create_sheet("By Category")
ws["A1"] = "Qualifying ELR by job category - what moves the rate"; ws["A1"].font = B
header(ws, 3, ["Category", "Before: hrs", "Before: % hrs", "Before: ELR", "Before: pull on ELR", "Since: hrs", "Since: % hrs", "Since: ELR", "Since: pull on ELR"])
cats = [c for c in cfg["categories"] if QUAL[c]]
e_pre, h_pre, _ = elr(pre); e_post, h_post, _ = elr(post)
for i, c in enumerate(cats, 4):
    def blk(L, e_tot, h_tot):
        S = [r for r in L if r["cat"] == c]; e, h, _ = elr(S); er, _, _ = elr([r for r in L if r["cat"] != c])
        return [h, h / h_tot if h_tot else None, e, (e_tot - er) if (S and e_tot and er) else None]
    put(ws, i, [c] + blk(pre, e_pre, h_pre) + blk(post, e_post, h_post),
        [None, HRS, PCT, RATE, '+$#,##0.00;[Red]-$#,##0.00', HRS, PCT, RATE, '+$#,##0.00;[Red]-$#,##0.00'])
ws.cell(4 + len(cats) + 1, 1, "Pull on ELR = store ELR minus the ELR without that category (negative = drags the rate down). Same method as the Armatus 'Impact' column.").font = Font(name="Arial", size=9, italic=True)
widths(ws, [14, 11, 11, 11, 14, 11, 11, 11, 14]); ws.row_dimensions[3].height = 30

# ---- Weekly trend ----
ws = wb.create_sheet("Weekly Trend")
ws["A1"] = "Qualifying ELR by week opened (Mon-Sun)"; ws["A1"].font = B
header(ws, 3, ["Week of", "Qualifying ROs", "Hours", "Labor sale", "ELR", "vs WLR", "Lines below standard", "$ below door rate"])
wk = C.defaultdict(list)
for r in Q:
    d = date.fromisoformat(r["open"]); wk[(d - timedelta(days=d.weekday())).isoformat()].append(r)
for i, k in enumerate(sorted(wk), 4):
    L = wk[k]; e, h, s = elr(L)
    put(ws, i, [k, len({r["ro"] for r in L}), h, s, e, e - WLR if e else None, sum(1 for r in L if r["flags"]), sum(r["short"] for r in L)],
        [None, "#,##0", HRS, MONEY, RATE, '+$#,##0.00;[Red]-$#,##0.00', "#,##0", MONEY])
    rate_color(ws.cell(i, 5), e)
widths(ws, [12, 13, 10, 12, 11, 11, 12, 13]); ws.freeze_panes = "A4"

# ---- Op code map ----
ws = wb.create_sheet("Op Code Map")
ws["A1"] = "Op code classification (DRAFT - Noah to confirm; generic op codes are classified line by line from the description)"; ws["A1"].font = B
header(ws, 3, ["Op code", "Category (most lines)", "Counts toward ELR?", "Lines (CP+EMP)", "Sold hrs", "ELR", "Example description"])
oc = C.defaultdict(list)
for r in rows:
    if r["lt"] in QLT: oc[r["opcode"]].append(r)
for i, (op, L) in enumerate(sorted(oc.items(), key=lambda kv: -sum(r["hrs"] for r in kv[1])), 4):
    cat = C.Counter(r["cat"] for r in L).most_common(1)[0][0]; e, h, _ = elr(L)
    qn = sum(1 for r in L if r["qual"])
    put(ws, i, [op, ("Generic - by description" if op in GENERIC else cat), "Yes" if qn == len(L) else ("No" if qn == 0 else f"Partly ({qn} of {len(L)})"),
                len(L), h, e, C.Counter(r["desc"] for r in L).most_common(1)[0][0]], [None, None, None, "#,##0", HRS, RATE, None])
widths(ws, [12, 24, 18, 12, 10, 10, 60]); ws.freeze_panes = "A4"

# ---- Discount baseline from the Armatus grid (optional) ----
if GRID:
    g = list(csv.DictReader(open(GRID)))
    adv_of = {r["ro"]: r["advisor"] for r in rows}
    ws = wb.create_sheet("Discount Baseline")
    ws["A1"] = "End-of-ticket discounting by advisor - Armatus SWAT grid lines (the window they scored), advisor from Qlik"; ws["A1"].font = B
    header(ws, 3, ["Advisor", "Lines", "Hours", "Pre-discount sale", "Discount $", "Lines discounted", "% lines discounted",
                   "Pre-discount ELR", "Post-discount ELR", "Discount drag $/hr"])
    agg = C.defaultdict(lambda: [0, 0.0, 0.0, 0.0, 0])
    for x in g:
        a = adv_of.get(str(x["RO #"]).strip(), "(not matched)"); d = float(x["Discount"] or 0)
        v = agg[a]; v[0] += 1; v[1] += float(x["Hours"]); v[2] += float(x["Pre-Discount Sale"]); v[3] += d; v[4] += (abs(d) > 0.005)
    tot = [0, 0.0, 0.0, 0.0, 0]
    i = 4
    for a, v in sorted(agg.items(), key=lambda kv: kv[1][3]):
        tot = [t + x for t, x in zip(tot, v)]
        put(ws, i, [a, v[0], v[1], v[2], v[3], v[4], v[4] / v[0], v[2] / v[1], (v[2] + v[3]) / v[1], -v[3] / v[1]],
            [None, "#,##0", HRS, MONEY, MONEY, "#,##0", PCT, RATE, RATE, RATE]); i += 1
    put(ws, i, ["Total", tot[0], tot[1], tot[2], tot[3], tot[4], tot[4] / tot[0], tot[2] / tot[1], (tot[2] + tot[3]) / tot[1], -tot[3] / tot[1]],
        [None, "#,##0", HRS, MONEY, MONEY, "#,##0", PCT, RATE, RATE, RATE])
    for c in range(1, 11): ws.cell(i, c).font = B
    ws.cell(i + 2, 1, "Discounts are allocated to lines by Armatus. Use this as the baseline; after 12/1 the same view needs a CDK discount report (Qlik does not carry discounts).").font = Font(name="Arial", size=9, italic=True)
    widths(ws, [24, 8, 9, 15, 12, 12, 12, 13, 13, 13]); ws.row_dimensions[3].height = 30

# ---- Method ----
ws = wb.create_sheet("Method & Limits")
notes = [
    "Source: Qlik Closed Repair Orders (c3efc739), Division CADILLAC, line grain (RO_Detail), filtered on RO opened date. Closed ROs only - open ROs appear once closed.",
    "Qualifying line: labor type CP or CEMP, vehicle make Cadillac, sold hours > 0, warranty-like category (repair, diagnosis, battery, TPMS, brakes; alignment only on an RO with a repair).",
    "Excluded: maintenance (oil, rotation, filters, BG fluid exchanges, wipers, inspections), tires/balance, CPEXT service-contract work (GM SPPM excludes service-contract repairs), non-Cadillac vehicles, internal and warranty labor.",
    "ELR = labor sale / sold hours, hour-weighted. At Cadillac, Qlik labor sale is PRE-discount: all 149 matched lines in the Armatus grid equal their pre-discount sale, and no discount shows in the RO header or misc sale. "
    f"Armatus scores post-discount ELR, so the scorecard subtracts the last measured discount drag (${DRAG:.2f}/hr, Aug 6 - Sep 30) as an estimate. Replace with actual discounts once a CDK discount report is added.",
    "Standards: battery 0.6 hr / $171 (Bryan, 11/30/2026); TPMS sensor R&R/programming on its own line at $285/hr; other qualifying repair lines at the $285 door rate.",
    "$ below door rate = $285 x sold hours - labor sale on a flagged line. ELR if held at standard adds those dollars back.",
    "Annual value uses an estimated warranty-hours base (config). Armatus's 'nearly $190K' figure uses their own hours and is not reproduced exactly.",
    "Limits: (1) discount codes and stacked ADC discounts are not in Qlik - a below-door line shows the result, not the discount code; the CDK discount report is needed to name stacked discounts. "
    "(2) Fleet accounts are not flagged in Qlik - send the fleet customer list to separate the $185 fleet mix. (3) Op-code classes are a draft; Armatus's own line rules may differ slightly. "
    "(4) Split 'C' tickets are kept as separate ROs, as in the Armatus grid.",
    "Line rules follow the Armatus SWAT grid: all makes; CP + employee labor types; batteries, TPMS (incl. tire-sensor lines on generic op codes), diagnosis (incl. paid declined diag) and repairs count; brakes, maintenance, tires, key fobs, accessories, body/glass and service contracts (CPEXT) do not. Armatus also drops some ROs on review (~25 of 157 in their window), so this tracker runs slightly conservative.",
    "Contains advisor names and RO detail - internal only.",
]
ws["A1"] = "Method & Limits"; ws["A1"].font = B
for i, n in enumerate(notes, 3):
    c = ws.cell(i, 1, n); c.font = N; c.alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 140

for s in wb.worksheets: s.sheet_view.showGridLines = False
wb["Scorecard"].sheet_properties.tabColor = GOLD
wb.save(OUT)

qa = {"lines": len(rows), "qualifying": len(Q), "post_ros": len(by_ro), "last_open": last_open,
      "elr": {n: round(elr(L)[0] or 0, 2) for n, L in periods}, "hours": {n: round(elr(L)[1], 1) for n, L in periods},
      "post_exceptions": len(ex), "post_short": round(sum(r["short"] for r in post), 2),
      "actions": {n: comp(n, L, t)[1:] for n, L, t in items}}
print(json.dumps(qa, indent=1, default=str))
