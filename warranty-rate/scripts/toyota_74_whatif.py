"""Toyota Policy 7.4 (Option B, effective labor rate) what-if for any Toyota store.

python3 -I toyota_74_whatif.py lines.csv config.json out.json

lines.csv: Qlik line pull (ro,open,make,custno,name,pt,lt,opcode,desc,hrs,labor,parts,pcost) - customer pay pay type.
config.json: {"store": "...", "cp": [...], "employee": [...], "third_party": [...], "policy": [...],
              "current_rate": 197.71, "cpi_pct": 2.7, "annual_warranty_hours": 19700,
              "window_days": 120, "sample": 30}

Method (Toyota 7.4): from a Region-assigned start date, the first 30 qualified customer-pay ROs, all within
the most recent 120 days, Toyota vehicles only. Qualified = repair/diagnosis lines; maintenance, tires,
fluids/filters, wipers, bulbs, inspections and accessories excluded; alignments, brake pads/rotors and
batteries counted (Toyota exceptions). ELR = qualified labor $ / qualified sold hours. Every possible start
date in the window is tested because the Region, not the dealer, picks it.
Aggregate output only (no RO detail is written).
"""
import csv, json, re, statistics, sys, collections as C
from datetime import date, timedelta

SRC, CFG, OUT = sys.argv[1:4]
cfg = json.load(open(CFG))
CP, EMP, THIRD, POL = (set(cfg.get(k, [])) for k in ("cp", "employee", "third_party", "policy"))
N = cfg.get("sample", 30); WIN = cfg.get("window_days", 120)

RX = [
 ("OTHER", r"SMS DISCLAIMER|^TEXT$|DETAIL|ACCESSOR|INSTALL (HITCH|ROOF|RUNNING|TOW)|SMOG|EMISSION TEST|SAFETY INSPECTION|PRE-?PURCHASE|APPRAIS|RECONDITION|CAR WASH|SHUTTLE|RENTAL|LOANER|PAINT|PPF|CERAMIC|TINT"),
 ("TIRE", r"\bTIRES?\b|BALANCE|ROTAT|MOUNT AND BAL|MOUNT & BAL|POTHOLE|TIRE REPAIR|FLAT REPAIR"),
 ("ALIGN", r"ALIGN"),
 ("BRAKE", r"BRAKE PAD|\bPADS\b|ROTORS?\b|BRAKE SHOE|REPLACE (FRONT|REAR) BRAKES|(FRONT|REAR) BRAKES?\b(?! FLUID)|RESURFACE"),
 ("MAINT", r"OIL (AND|&) FILTER|OIL CHANGE|\bLOF\b|LUBE|SYNTHETIC|\b\d{1,3}K\b|\d{1,3},\d{3} MILE|MILE (SERVICE|MAINT)|INTERVAL|MAINTENANCE|SERVICE MENU|ANNUAL SERVICE|MULTI[- ]?POINT|\bMPI\b|FILTER|FLUID|FLUSH|EXCHANGE|DRAIN AND FILL|COOLANT|\bBG\b|INDUCTION|FUEL SYSTEM SERVICE|THROTTLE BODY (SERVICE|CLEAN)|SPARK PLUG|WIPER|BULB|BATTERY (TERMINAL|SERVICE)|TERMINALS|TOYOTACARE|TOYOTA CARE|EXPRESS"),
 ("BATTERY", r"BATTER"),
]
def category(desc, hrs, labor):
    if hrs <= 0: return "NOHOURS"
    if hrs >= 15 and labor / hrs < 30: return "BADHOURS"
    d = desc.upper()
    for cat, pat in RX:
        if re.search(pat, d): return cat
    return "REPAIR"
QUALIFY = {"REPAIR", "ALIGN", "BRAKE", "BATTERY"}
EXCL_CUST = re.compile(r"COLLISION|BODY SHOP|FINDLAY|TOYOTA OF|RENT A CAR|ENTERPRISE|HERTZ|AVIS|BUDGET|AUTO BODY")

L = list(csv.DictReader(open(SRC)))
for r in L:
    for k in ("hrs", "labor"): r[k] = float(r[k])
    r["cat"] = category(r["desc"], r["hrs"], r["labor"])
end = max(r["open"] for r in L)
start = (date.fromisoformat(end) - timedelta(days=WIN - 1)).isoformat()

ros = C.OrderedDict()
for r in sorted(L, key=lambda x: (int(x["ro"]) if x["ro"].isdigit() else 0)):
    if start <= r["open"] <= end: ros.setdefault(r["ro"], []).append(r)

ev, excl, cat_hrs = [], C.Counter(), C.Counter()
for ro, lines in ros.items():
    h = lines[0]; lts = {x["lt"] for x in lines}
    cp = [x for x in lines if x["lt"] in CP]
    why = None
    if not cp: why = "no customer-pay labor"
    elif h["make"] not in ("TOYO", "SCIO"): why = "non-Toyota vehicle"
    elif lts & POL: why = "policy/goodwill on RO"
    elif lts & THIRD: why = "service contract / third party on RO"
    elif lts & EMP: why = "employee RO"
    elif EXCL_CUST.search(h["name"].upper()): why = "dealer/body shop/rental customer"
    if why: excl[why] += 1; continue
    q = [x for x in cp if x["cat"] in QUALIFY]
    for x in cp: cat_hrs[x["cat"]] += x["hrs"]
    if not q: excl["no qualified repair (maintenance/tires only)"] += 1; continue
    ev.append({"ro": ro, "open": h["open"], "H": sum(x["hrs"] for x in q), "D": sum(x["labor"] for x in q)})

wins = []
for d in sorted({e["open"] for e in ev}):
    pool = [e for e in ev if e["open"] >= d][:N]
    if len(pool) < N: break
    H = sum(e["H"] for e in pool); D = sum(e["D"] for e in pool)
    if H > 0: wins.append({"start": d, "end": pool[-1]["open"], "elr": D / H, "hrs": H})
vals = [w["elr"] for w in wins]
allH = sum(e["H"] for e in ev); allD = sum(e["D"] for e in ev)
cur = cfg["current_rate"]; cpi = cur * (1 + cfg["cpi_pct"] / 100); hrs = cfg["annual_warranty_hours"]
def val(rate): return round((rate - cur) * hrs)
best = max(wins, key=lambda w: w["elr"]); worst = min(wins, key=lambda w: w["elr"])
res = {
 "store": cfg["store"], "window": f"{start} to {end}", "qualified_ros": len(ev), "excluded": dict(excl),
 "start_dates_tested": len(wins), "elr_all_qualified": round(allD / allH, 2),
 "elr_best": round(best["elr"], 2), "best_start": best["start"],
 "elr_median": round(statistics.median(vals), 2), "elr_latest": round(wins[-1]["elr"], 2),
 "elr_low": round(worst["elr"], 2), "share_of_start_dates_beating_cpi": round(sum(v > cpi for v in vals) / len(vals), 3),
 "current_rate": cur, "cpi_rate": round(cpi, 2),
 "annual_value_vs_current": {"cpi": val(cpi), "best": val(best["elr"]), "median": val(statistics.median(vals)), "latest": val(wins[-1]["elr"]), "low": val(worst["elr"])},
 "cp_hours_by_category": {k: round(v, 1) for k, v in cat_hrs.most_common()},
}
json.dump(res, open(OUT, "w"), indent=1)
print(json.dumps(res, indent=1))
