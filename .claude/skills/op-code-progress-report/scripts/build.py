"""Op Code Progress Report builder: current period vs prior month, styled from last report's workbook.
usage: python3 -I build.py <last_report.xlsx> <input.json> <out.xlsx> [--validate]
--validate: input.json must hold the last report's own data; compares ranker + gross impact to it.
"""
import json, math, sys, copy
import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock

TPL, RAW, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
VALIDATE = '--validate' in sys.argv
OPR = '/home/user/Noah/day2-deck/build/prof/op_raw.txt'
SV = ['Alignment', 'Balance', 'Brake Flush', 'Fuel Service']
BENCH = [0.15, 0.15, 0.10, 0.075]
NOCALL = {3: {'VOLVO', 'AUDI HENDERSON', 'VW HENDERSON', 'AUDI RENO'}, 1: {'AUDI HENDERSON', 'AUDI RENO'}}

wb = openpyxl.load_workbook(TPL, rich_text=True)
wbv = openpyxl.load_workbook(TPL, data_only=True)
WR, WG, WD, WM = wb.worksheets
raw = json.load(open(RAW))

# ---- data: prior month and current period from the input JSON (see SKILL.md)
oct_ = {x[0]: x[1:6] for x in raw['prior']}
cur = {x[0]: x[1:6] for x in raw['cur']}
CL, PL = raw['cur_label'], raw['prior_label']          # e.g. "Nov 2026", "Oct 2026"
CS, PS = CL.split()[0], PL.split()[0]                  # "Nov", "Oct"
assert set(cur) == set(oct_), (set(cur) ^ set(oct_))

# display names from template ranker
disp = {}
for r in range(10, 10 + len(cur)):
    v = WR.cell(r, 3).value
    t = ''.join(b.text for b in v) if isinstance(v, CellRichText) else v
    disp[t.upper().replace('.', '')] = t
assert set(disp) == set(cur), set(disp) ^ set(cur)

# ---- gross per service
R = {}
for l in open(OPR):
    p = l.strip().split('|'); R[p[0]] = [int(p[1])] + [int(x) for x in p[2:6]] + [float(x) for x in p[6:10]]
grp = [sum(r[5 + i] for r in R.values()) / sum(r[1 + i] for r in R.values()) for i in range(4)]
bfs = {x[0]: (x[1], x[2]) for x in raw['bf_sa']}
grp[2] = sum(v[0] for v in bfs.values()) / sum(v[1] for v in bfs.values())
GPS = {}
for s, r in R.items():
    g = []
    for i in range(4):
        G, n = (bfs[s] if i == 2 else (r[5 + i], r[1 + i]))
        g.append(min(G / n if n >= 30 else grp[i], 2 * grp[i]))
    GPS[s] = g
ANNUAL = {s: r[0] * 12 / 9 for s, r in R.items()}

tr = lambda x: math.floor(x * 1000 + 1e-9) / 1000
rate = lambda d, s, i: d[s][1 + i] / d[s][0] if d[s][0] else 0.0
nc = lambda s, i: s in NOCALL.get(i, ())

def ranks(d, i):
    el = {s: round(rate(d, s, i), 12) for s in d if not nc(s, i)}
    return {s: 1 + sum(1 for o in el.values() if o > v) for s, v in el.items()}

RK = {p: [ranks(d, i) for i in range(4)] for p, d in (('o', oct_), ('n', cur))}
tot = lambda d: [sum(d[s][k] for s in d) for k in range(5)]
TO, TN = tot(oct_), tot(cur)
gavg = [tr(TN[1 + i] / TN[0]) for i in range(4)]

# ---- style prototypes (from template rich text)
def blk(cell, k): return copy.copy(cell.value[k].font)
F = dict(rnum11=blk(WR['B10'], 0), rnum10=blk(WR['H13'], 0), rflat=blk(WR['B10'], 1), rup=blk(WR['B15'], 1),
         rdn=blk(WR['B16'], 1), cup=blk(WR['G10'], 0), cdn=blk(WR['G16'], 0), cflat=blk(WR['P12'], 0),
         cnc=blk(WR['J11'], 0), na=blk(WR['H11'], 0), name=blk(WR['C10'], 0), gnum=blk(WG['G18'], 0),
         gup=blk(WG['G18'], 1))
gdn = copy.copy(F['gup']); gdn.color = copy.copy(F['rdn'].color)
gfl = copy.copy(F['rflat']); gfl.rFont = F['gnum'].rFont
STY = {k: copy.copy(WR[c]._style) for k, c in dict(aa='F10', ab='F12', pct_nc='I11').items()}
pct_fills = {k: (copy.copy(WR[c].fill), copy.copy(WR[c].font)) for k, c in
             dict(AA='M3', AB='M4', BA='M5', BB='M6').items()}
nc_font = copy.copy(WR['I11'].font)
ok_font = copy.copy(WR['F10'].font)

def rich(*parts): return CellRichText(*[TextBlock(f, t) for t, f in parts])

def rank_rt(s, i, big, g=False):
    if nc(s, i): return rich(('n/a', F['na']))
    n, o = RK['n'][i][s], RK['o'][i][s]; mv = o - n
    nf = F['gnum'] if g else (F['rnum11'] if big else F['rnum10'])
    if mv > 0: a = (f'▲{mv}', F['gup'] if g else F['rup'])
    elif mv < 0: a = (f'▼{-mv}', gdn if g else F['rdn'])
    else: a = ('–', gfl if g else F['rflat'])
    return rich((f'{n}  ', nf), a)

def chg_rt(pn, po, ncall=False):
    if ncall: return rich(('not called for', F['cnc']))
    d = round((pn - po) * 1000) / 10
    if d > 0: return rich((f'▲ {d:.1f} pts', F['cup']))
    if d < 0: return rich((f'▼ {-d:.1f} pts', F['cdn']))
    return rich(('flat', F['cflat']))

def color_pct(cell, v, i, s):
    cell.value = v
    if s is not None and nc(s, i):
        cell.fill = openpyxl.styles.PatternFill(fill_type=None); cell.font = copy.copy(nc_font); return
    a = 'A' if v >= BENCH[i] else 'B'; b = 'A' if v >= gavg[i] else 'B'
    fill, font = pct_fills[a + b]
    cell.fill = copy.copy(fill); f = copy.copy(font); f = openpyxl.styles.Font(name=ok_font.name, sz=ok_font.sz, b=True, color=copy.copy(font.color)); cell.font = f

# ---- Ranker
order = sorted(cur, key=lambda s: (RK['n'][0][s], disp[s]))
COLS = [(5, 6, 7), (8, 9, 10), (11, 12, 13), (14, 15, 16)]  # rank, %, chg  (alignment rank in B)
check = []
for k, s in enumerate(order):
    r = 10 + k
    WR.cell(r, 2).value = rank_rt(s, 0, True)
    WR.cell(r, 3).value = rich((disp[s], F['name']))
    WR.cell(r, 4).value = cur[s][0]
    WR.cell(r, 5).value = cur[s][1]
    for i in range(4):
        rc, pc, cc = (None, 6, 7) if i == 0 else COLS[i]
        if rc: WR.cell(r, rc).value = rank_rt(s, i, False)
        pn, po = tr(rate(cur, s, i)), tr(rate(oct_, s, i))
        color_pct(WR.cell(r, pc), pn, i, s)
        WR.cell(r, cc).value = chg_rt(pn, po, nc(s, i))
    check.append((disp[s], [str(WR.cell(r, c).value) for c in (2, 7, 8, 10, 11, 13, 14, 16)]))
WR['D44'] = TN[0]; WR['E44'] = TN[1]
for i, (pc, cc) in enumerate([(6, 7), (9, 10), (12, 13), (15, 16)]):
    pn, po = tr(TN[1 + i] / TN[0]), tr(TO[1 + i] / TO[0])
    WR.cell(44, pc).value = pn
    WR.cell(44, cc).value = chg_rt(pn, po)

# ---- Gross impact (exact rates, INEOS out, not-called out)
imp = {}
for s in cur:
    if s == 'INEOS': continue
    row = []
    for i in range(4):
        if nc(s, i): row.append(None); continue
        row.append((rate(cur, s, i) - rate(oct_, s, i)) * cur[s][0] * GPS[s][i])
    imp[s] = row
yr = lambda s, v: v * ANNUAL[s] / cur[s][0]
stot = {s: sum(x for x in v if x is not None) for s, v in imp.items()}
up = [s for s in stot if stot[s] > 0]; dn = [s for s in stot if stot[s] < 0]
def agg(ss, f=lambda s: stot[s]): return sum(f(s) for s in ss)
summary = {
    'gained': (agg(up), agg(up, lambda s: yr(s, stot[s])), len(up)),
    'lost': (agg(dn), agg(dn, lambda s: yr(s, stot[s])), len(dn)),
    'net': (agg(stot), agg(stot, lambda s: yr(s, stot[s])), len(stot)),
    'svc': [(sum(v[i] for v in imp.values() if v[i] is not None),
             sum(yr(s, v[i]) for s, v in imp.items() if v[i] is not None)) for i in range(4)],
}
for r, key in ((8, 'gained'), (9, 'lost'), (10, 'net')):
    m, y, n = summary[key]
    WG.cell(r, 4).value = round(m); WG.cell(r, 5).value = round(y / 12); WG.cell(r, 6).value = round(y); WG.cell(r, 7).value = n
for i in range(4):
    m, y = summary['svc'][i]
    WG.cell(11 + i, 4).value = round(m); WG.cell(11 + i, 5).value = round(y / 12); WG.cell(11 + i, 6).value = round(y)
na_style = copy.copy(WG['K18']._style); num_style = copy.copy(WG['H18']._style)
for k, s in enumerate(sorted(stot, key=lambda s: -stot[s])):
    r = 18 + k
    WG.cell(r, 2).value = k + 1
    WG.cell(r, 3).value = disp[s]
    WG.cell(r, 4).value = round(stot[s]); WG.cell(r, 5).value = round(yr(s, stot[s]) / 12); WG.cell(r, 6).value = round(yr(s, stot[s]))
    WG.cell(r, 7).value = rank_rt(s, 0, False, g=True)
    for i in range(4):
        c = WG.cell(r, 8 + i)
        if imp[s][i] is None: c.value = 'n/a'; c._style = copy.copy(na_style)
        else: c.value = round(imp[s][i]); c._style = copy.copy(num_style)

# ---- validation against the template's own numbers
if VALIDATE:
    bad = 0
    for r in range(18, 51):
        tv = [wbv.worksheets[1].cell(r, c).value for c in (3, 4, 5, 6, 8, 9, 10, 11)]
        nv = [WG.cell(r, c).value for c in (3, 4, 5, 6, 8, 9, 10, 11)]
        if tv[0] != nv[0] or any(isinstance(a, (int, float)) and abs(a - b) > 2 for a, b in zip(tv[1:], nv[1:])):
            bad += 1; print('GI diff', tv, nv)
    tpl = openpyxl.load_workbook(TPL, rich_text=True).worksheets[0]
    for k, (nm, vals) in enumerate(check):
        tv = [str(tpl.cell(10 + k, c).value) for c in (2, 7, 8, 10, 11, 13, 14, 16)]
        tn = ''.join(b.text for b in tpl.cell(10 + k, 3).value)
        if tn != nm or tv != vals: bad += 1; print('RK diff', tn, nm, tv, vals)
    print('summary', {k: [round(x) for x in v] for k, v in summary.items() if k != 'svc'}, [tuple(round(x) for x in t) for t in summary['svc']])
    print('VALIDATION DIFFS:', bad); sys.exit(0)

# ---- text updates
L = raw['period_text'] + f' vs {PL}'
WR.title = f'{CS} vs {PS}' if raw.get('full_month') else f'{CS} MTD vs {PS}'
WR['B3'] = L
WR['B4'] = f"Ranked by Alignment %, same as the Op Code Report. {raw['through_text']}"
WR['B48'] = f'{PL} rates use the same Qlik measures as the report: service count ÷ CP RO Total (op code report basis).'
WR['B49'] = f"% color uses the report's legend: benchmark and the {CS} group average. % shown truncated to 0.1%; point change = shown {CS} % minus shown {PS} %. Ties share a rank (Excel RANK)."
WR['C44'] = rich((f'Total ({len(cur)} stores)', F['name']))
WG['B3'] = L
mlab = raw['cur_col']                                   # "November" or "Dec MTD"
plab = 'Avg Month' if raw.get('full_month') else 'Month Pace'
WG['B4'] = (f"Gross impact = ({CS} closing % − {PS} closing %) × {CS} CP ROs × the store's labor + parts gross per service (same values as the Day 2 deck). "
            f"Yearly = at the 2026 CP RO run rate (Jan–Sep × 12/9); {plab.lower()} = yearly ÷ 12.")
WG['D7'] = mlab; WG['E7'] = plab
WG['D17'] = 'Gross Impact\n' + mlab; WG['E17'] = plab.replace(' ', '\n')
WG['B53'] = 'Group gross per service: ' + ', '.join(f'{n} ${g:,.0f}' for n, g in zip(SV, grp)) + '.'
WG['B55'] = (f"Impact reads: the extra (or fewer) services sold in {CS} because the closing % changed, times what each service is worth. "
             f"It holds {CS} RO volume fixed, so a store's traffic change doesn't count for or against it.")
WG['B56'] = (f"Services the manufacturer doesn't call for are left out (n/a). INEOS excluded (no gross history). {raw['caveat']}")
# Data
r = 2
for s in sorted(cur):
    for lab, d in ((PL, oct_), (raw['data_label'], cur)):
        WD.cell(r, 1).value = s; WD.cell(r, 2).value = lab
        for k in range(5): WD.cell(r, 3 + k).value = d[s][k]
        for i in range(4): WD.cell(r, 8 + i).value = rate(d, s, i)
        r += 1
WD.cell(r, 2).value = PL; WD.cell(r + 1, 2).value = raw['data_label']
WM['A2'] = raw['method_source']
WM['A4'] = (f"Ranking: by Alignment %, highest first, same as the Op Code Report's Store Ranker (Excel RANK on exact rates, ties share a rank, all stores incl. INEOS). "
            f"Rank movement = {PS} rank minus {CS} rank (▲ = moved up). Point change = shown {CS} % minus shown {PS} %.")
WM['A5'] = f"% colors follow the report's legend: benchmark (Alignment 15%, Balance 15%, Brake Flush 10%, Fuel 7.5%) and the {CS} group average."
WM['A6'] = (f"Gross impact (Gross Impact tab) = ({CS} rate − {PS} rate) × {CS} CP ROs × store gross per service (Jan–Sep 2026 labor + parts gross per service sold; "
            f"group average under 30 sold; capped at 2x group). {plab} = yearly ÷ 12. Yearly = impact × annual CP ROs (Jan–Sep 2026 × 12/9) ÷ {CS} CP ROs, i.e. the rate change held for a full year.")
WM['A9'] = 'Caveat: ' + raw['caveat'] + ' Small stores can move on a few ROs. Gross impact is an estimate from historical gross per service, not booked gross.'
wb.active = 0
wb.save(OUT)

# ---- email facts
facts = {'summary': summary, 'svc': []}
for i in range(4):
    el = [s for s in cur if s != 'INEOS' and not nc(s, i)]
    ch = {s: round((tr(rate(cur, s, i)) - tr(rate(oct_, s, i))) * 1000) / 10 for s in el}
    mv = {s: RK['o'][i][s] - RK['n'][i][s] for s in el}
    facts['svc'].append(dict(name=SV[i], improved=sum(1 for v in ch.values() if v > 0), n=len(el),
        oct=tr(TO[1 + i] / TO[0]), nov=tr(TN[1 + i] / TN[0]), yearly=summary['svc'][i][1],
        gains=sorted(((disp[s], ch[s]) for s in el), key=lambda x: -x[1])[:5],
        moves=sorted(((disp[s], mv[s], RK['n'][i][s]) for s in el), key=lambda x: -x[1])[:5],
        drops=sorted(((disp[s], ch[s]) for s in el), key=lambda x: x[1])[:3]))
facts['stores_up'] = sorted(((disp[s], round(stot[s])) for s in stot), key=lambda x: -x[1])[:5]
facts['stores_dn'] = sorted(((disp[s], round(stot[s])) for s in stot), key=lambda x: x[1])[:5]
json.dump(facts, open(OUT.replace('.xlsx', '_facts.json'), 'w'), indent=1, default=str)
print('built', OUT)
