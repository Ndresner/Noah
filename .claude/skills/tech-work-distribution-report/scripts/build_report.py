#!/usr/bin/env python3
"""Build the Technician Work Distribution ("who gets the gravy work") workbook from results.json.

results.json (schema: references/results_template.json) holds the Qlik pulls (tech x job group, tech x month,
advisor x tech), the tech roster (name, ADP title, group) and the report text (findings, questions). The builder
does all arithmetic; derived columns in the scorecard are Excel formulas so the SM can audit them.

Tabs: Summary, Cost & Gross, Job Mix, Monthly, Dispatch, Job Definitions, Methodology.
Run recalc.py on the output afterwards and never re-save it with openpyxl.

Usage:
  python3 build_report.py --results results.json --out "<Store> - Technician Work Distribution <Period>.xlsx"
"""
import argparse, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule, DataBarRule

NAVY = '1F3864'
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor=NAVY)
T = Font(bold=True, size=14, color=NAVY); B = Font(bold=True); SEC = Font(bold=True, size=12, color=NAVY)
NOTE = Font(italic=True, color='595959')
GREY = PatternFill('solid', fgColor='D9D9D9'); INPUT = PatternFill('solid', fgColor='FFF2CC')
cff = lambda h: PatternFill(fill_type='solid', start_color='FF' + h, end_color='FF' + h)
CF_RED, CF_YEL, CF_GRN, CF_ORG = cff('FFC7CE'), cff('FFEB9C'), cff('C6EFCE'), cff('FCE4D6')
thin = Side(style='thin', color='BFBFBF'); BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT, USD, USD2, N0, N1 = '0.0%', '$#,##0', '$#,##0.00', '#,##0', '#,##0.0'

DEFAULT_CATS = ['Maint packages', 'Oil service', 'Fluid & fuel services', 'Alignments', 'Brakes', 'Batteries',
                'Tires & balance', 'Used-car inspections', 'Quick / low pay', 'Diagnostic / repair', 'Warranty', 'All other']


def hdr(ws, r, cols, c0=1):
    for i, h in enumerate(cols):
        c = ws.cell(r, c0 + i, h); c.font = H; c.fill = HF; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    ws.row_dimensions[r].height = 45


def title(ws, t, sub):
    ws['A1'] = t; ws['A1'].font = T
    ws['A2'] = sub; ws['A2'].font = NOTE


def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[L(i)].width = x


def para(ws, r, text, ncols, h=None, font=None):
    c = ws.cell(r, 1, text); c.alignment = Alignment(wrap_text=True, vertical='top'); c.font = font or Font()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    ws.row_dimensions[r].height = h or max(18, 15 * (len(text) // 150 + 1))


def put(ws, r, c, v, fmt=None, bold=False, fill=None):
    x = ws.cell(r, c, v); x.border = BOX
    if fmt: x.number_format = fmt
    if bold: x.font = B
    if fill: x.fill = fill
    return x


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('--results', required=True); ap.add_argument('--out', required=True)
    a = ap.parse_args()
    d = json.load(open(a.results))
    cats = d.get('categories', DEFAULT_CATS)
    easy = d['easy_categories']
    groups = d['group_order']             # fairness groups, in display order
    lead_groups = d.get('excluded_groups', [])
    hi = d['high_cost_min']               # $/flag hr at or above = high-cost tier (line group)
    months = d['months']
    techs, tc, tm, adv = d['techs'], d['tech_cat'], d['tech_month'], d['adv_tech']

    def tot(t, i, only=None):
        return sum(v[i] for c, v in tc[t].items() if only is None or c in only)

    info = {}
    for t in techs:
        h, s, k = tot(t, 0), tot(t, 2), tot(t, 3)
        info[t] = dict(hrs=h, sale=s, cost=k, easy=tot(t, 0, easy), esale=tot(t, 2, easy), ecost=tot(t, 3, easy),
                       rate=k / h if h else 0, oil=tc[t].get('Oil service', [0, 0])[1])

    def members(g):
        return sorted([t for t in techs if techs[t][2] == g], key=lambda t: -info[t]['rate'])

    wb = Workbook()

    # ---------------- Summary ----------------
    ws = wb.active; ws.title = 'Summary'
    title(ws, f"{d['store']} - Who gets the easy-money work, and what it costs",
          f"Flagged (sold) hours by technician, {d['period']} | All pay types | Source: Qlik Closed Repair Orders "
          f"(labor sale and labor cost per line); names from the Technician Proficiency workbook")
    r = 4
    ws.cell(r, 1, 'What we found').font = SEC; r += 1
    for i, f in enumerate(d['findings'], 1):
        para(ws, r, f'{i}. {f}', 14); r += 1
    r += 1
    ws.cell(r, 1, 'Technician scorecard').font = SEC; r += 1
    cols = ['Technician', 'Tech #', 'Group', 'Labor cost per flag hr', 'Total flagged hrs', 'Easy-money hrs',
            '% of own hours from easy money', 'Share of group easy-money hrs', 'Fair share (share of group hrs)',
            'Points vs. fair share', 'Flag', 'Labor GP% (all work)', 'Labor GP% on easy-money work', 'Oil changes done']
    hdr(ws, r, cols); r += 1; sc_first = r
    chart_rows = []
    for g in groups + lead_groups:
        ts = members(g)
        if not ts:
            continue
        first, last = r, r + len(ts) - 1
        for t in ts:
            x = info[t]
            put(ws, r, 1, techs[t][0]); put(ws, r, 2, t); put(ws, r, 3, g)
            put(ws, r, 4, f'=IFERROR({x["cost"]:.2f}/E{r},0)', USD2)
            put(ws, r, 5, round(x['hrs'], 2), N1); put(ws, r, 6, round(x['easy'], 2), N1)
            put(ws, r, 7, f'=IFERROR(F{r}/E{r},0)', PCT)
            if g in lead_groups:
                for c in (8, 9, 10): put(ws, r, c, None)
                put(ws, r, 11, 'n/a (not compared)')
            else:
                put(ws, r, 8, f'=IFERROR(F{r}/SUM(F${first}:F${last}),0)', PCT)
                put(ws, r, 9, f'=IFERROR(E{r}/SUM(E${first}:E${last}),0)', PCT)
                put(ws, r, 10, f'=(H{r}-I{r})*100', '+0.0;-0.0;0.0')
                put(ws, r, 11, f'=IF(ABS(J{r})<5,"In line",IF(ABS(J{r})<10,"Watch","Well off fair share"))')
            put(ws, r, 12, round((x['sale'] - x['cost']) / x['sale'], 4) if x['sale'] else 0, PCT)
            put(ws, r, 13, round((x['esale'] - x['ecost']) / x['esale'], 4) if x['esale'] else None, PCT)
            put(ws, r, 14, x['oil'], N0)
            if g not in lead_groups:
                chart_rows.append(r)
            r += 1
        put(ws, r, 1, f'{g} total', bold=True, fill=GREY)
        for c in range(2, 15): put(ws, r, c, None, fill=GREY)
        k = sum(info[t]['cost'] for t in ts)
        put(ws, r, 4, f'=IFERROR({k:.2f}/E{r},0)', USD2, True, GREY)
        put(ws, r, 5, f'=SUM(E{first}:E{last})', N1, True, GREY); put(ws, r, 6, f'=SUM(F{first}:F{last})', N1, True, GREY)
        put(ws, r, 7, f'=IFERROR(F{r}/E{r},0)', PCT, True, GREY)
        s = sum(info[t]['sale'] for t in ts); es = sum(info[t]['esale'] for t in ts); ek = sum(info[t]['ecost'] for t in ts)
        put(ws, r, 12, round((s - k) / s, 4) if s else 0, PCT, True, GREY)
        put(ws, r, 13, round((es - ek) / es, 4) if es else None, PCT, True, GREY)
        put(ws, r, 14, f'=SUM(N{first}:N{last})', N0, True, GREY)
        r += 2
    sc_end = r - 2
    # Points vs fair share: same bands as the Flag column
    ws.conditional_formatting.add(f'J8:J{sc_end}', FormulaRule(formula=['AND(ISNUMBER(J8),ABS(J8)>=10)'], fill=CF_RED))
    ws.conditional_formatting.add(f'J8:J{sc_end}', FormulaRule(formula=['AND(ISNUMBER(J8),ABS(J8)>=5,ABS(J8)<10)'], fill=CF_YEL))
    ws.conditional_formatting.add(f'J8:J{sc_end}', FormulaRule(formula=['AND(ISNUMBER(J8),ABS(J8)<5)'], fill=CF_GRN))
    # High-cost techs: orange cost cell so the cost tier is visible next to their work mix
    ws.conditional_formatting.add(f'D8:D{sc_end}', FormulaRule(formula=[f'AND(ISNUMBER(D8),D8>={hi},LEN(B8)>0)'], fill=CF_ORG))
    # Labor GP% on easy-money work: red under 65%, yellow 65-75%
    ws.conditional_formatting.add(f'M8:M{sc_end}', FormulaRule(formula=['AND(ISNUMBER(M8),M8<0.65)'], fill=CF_RED))
    ws.conditional_formatting.add(f'M8:M{sc_end}', FormulaRule(formula=['AND(ISNUMBER(M8),M8>=0.65,M8<0.75)'], fill=CF_YEL))
    # % of own hours from easy money: data bar for a quick visual rank
    ws.conditional_formatting.add(f'G8:G{sc_end}', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1, color='5B9BD5'))
    ws.conditional_formatting.add(f'K8:K{sc_end}', FormulaRule(formula=['K8="In line"'], fill=CF_GRN))
    ws.conditional_formatting.add(f'K8:K{sc_end}', FormulaRule(formula=['K8="Watch"'], fill=CF_YEL))
    ws.conditional_formatting.add(f'K8:K{sc_end}', FormulaRule(formula=['K8="Well off fair share"'], fill=CF_RED))
    para(ws, r, d['scorecard_note'], 14, font=NOTE); r += 2
    # chart helper (short names + % easy) to the right
    ws.cell(7, 16, 'Technician').font = B; ws.cell(7, 17, '% of own hours from easy money').font = B
    for i, cr in enumerate(chart_rows):
        nm = ws.cell(cr, 1).value.split()
        ws.cell(8 + i, 16, f'{nm[0][0]}. {nm[-1]}'); ws.cell(8 + i, 17, f'=G{cr}').number_format = PCT
    ch = BarChart(); ch.type = 'bar'; ch.style = 10; ch.title = '% of own hours from easy-money jobs'
    ch.add_data(Reference(ws, min_col=17, min_row=7, max_row=7 + len(chart_rows)), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=16, min_row=8, max_row=7 + len(chart_rows)))
    ch.legend = None; ch.height = 11; ch.width = 16; ch.y_axis.numFmt = '0%'; ch.x_axis.scaling.orientation = 'maxMin'
    ws.add_chart(ch, f'A{r}')
    widths(ws, [24, 8, 22, 12, 11, 11, 13, 13, 13, 11, 18, 12, 13, 10, 3, 18, 14])
    ws.freeze_panes = f'B{sc_first}'

    # ---------------- Cost & Gross ----------------
    ws = wb.create_sheet('Cost & Gross')
    title(ws, 'Does the low-rate work land on the high-cost techs?',
          f"Labor sale, labor cost and gross by job group and by technician cost tier, {d['period']}")
    r = 4; ws.cell(r, 1, 'Labor economics by job group (all technicians)').font = SEC; r += 1
    hdr(ws, r, ['Job group', 'Easy money?', 'Flagged hrs', 'Lines', 'Labor sale', 'Labor cost', 'Labor gross',
                'Effective labor rate (sale per hr)', 'Labor cost per hr', 'Labor GP%']); r += 1
    f0 = r
    for c in cats:
        hrs = sum(tc[t].get(c, [0] * 4)[0] for t in techs); n = sum(tc[t].get(c, [0] * 4)[1] for t in techs)
        s = sum(tc[t].get(c, [0] * 4)[2] for t in techs); k = sum(tc[t].get(c, [0] * 4)[3] for t in techs)
        if not hrs and not s:
            continue
        put(ws, r, 1, c); put(ws, r, 2, 'Yes' if c in easy else 'No')
        put(ws, r, 3, round(hrs, 2), N1); put(ws, r, 4, n, N0); put(ws, r, 5, round(s, 2), USD); put(ws, r, 6, round(k, 2), USD)
        put(ws, r, 7, f'=E{r}-F{r}', USD); put(ws, r, 8, f'=IFERROR(E{r}/C{r},0)', USD); put(ws, r, 9, f'=IFERROR(F{r}/C{r},0)', USD2)
        put(ws, r, 10, f'=IFERROR(G{r}/E{r},0)', PCT); r += 1
    put(ws, r, 1, 'Total', bold=True, fill=GREY); put(ws, r, 2, None, fill=GREY)
    for c, fm in zip(range(3, 8), [N1, N0, USD, USD, USD]):
        put(ws, r, c, f'=SUM({L(c)}{f0}:{L(c)}{r-1})', fm, True, GREY)
    put(ws, r, 8, f'=IFERROR(E{r}/C{r},0)', USD, True, GREY); put(ws, r, 9, f'=IFERROR(F{r}/C{r},0)', USD2, True, GREY)
    put(ws, r, 10, f'=IFERROR(G{r}/E{r},0)', PCT, True, GREY)
    ws.conditional_formatting.add(f'J{f0}:J{r-1}', FormulaRule(formula=[f'J{f0}<0.6'], fill=CF_RED))
    ws.conditional_formatting.add(f'J{f0}:J{r-1}', FormulaRule(formula=[f'AND(J{f0}>=0.6,J{f0}<0.75)'], fill=CF_YEL))
    r += 1; para(ws, r, d['job_group_note'], 10, font=NOTE); r += 2

    ws.cell(r, 1, f'Line technicians by cost tier (high-cost = ${hi:.0f}+ per flag hour)').font = SEC; r += 1
    hdr(ws, r, ['Tier', 'Techs', 'Total flagged hrs', 'Share of line hrs', 'Easy-money hrs', 'Share of line easy-money hrs',
                '% of own hours from easy money', 'Oil changes done', 'Avg labor cost per hr', 'Labor GP% on easy-money work']); r += 1
    line = members(groups[0])
    tiers = [('High-cost', [t for t in line if info[t]['rate'] >= hi]), ('Other line techs', [t for t in line if info[t]['rate'] < hi])]
    t0 = r
    for nm, ts in tiers:
        hrs = sum(info[t]['hrs'] for t in ts); e = sum(info[t]['easy'] for t in ts); k = sum(info[t]['cost'] for t in ts)
        es = sum(info[t]['esale'] for t in ts); ek = sum(info[t]['ecost'] for t in ts)
        put(ws, r, 1, nm); put(ws, r, 2, ', '.join(techs[t][0] for t in ts)).alignment = Alignment(wrap_text=True)
        put(ws, r, 3, round(hrs, 2), N1); put(ws, r, 4, f'=C{r}/SUM(C${t0}:C${t0+1})', PCT)
        put(ws, r, 5, round(e, 2), N1); put(ws, r, 6, f'=E{r}/SUM(E${t0}:E${t0+1})', PCT); put(ws, r, 7, f'=E{r}/C{r}', PCT)
        put(ws, r, 8, sum(info[t]['oil'] for t in ts), N0); put(ws, r, 9, round(k / hrs, 2) if hrs else 0, USD2)
        put(ws, r, 10, round((es - ek) / es, 4) if es else 0, PCT)
        ws.row_dimensions[r].height = 45; r += 1
    r += 1
    ws.cell(r, 1, 'Where the oil changes go').font = SEC; r += 1
    hdr(ws, r, ['Group / tier', 'Oil changes', 'Share of all oil changes', 'Avg labor cost per hr', 'Labor gross per oil change',
                'Labor GP% on oil changes']); r += 1
    o0 = r
    oil_sets = [('Line - high-cost', tiers[0][1]), ('Line - other', tiers[1][1])] + [(g, members(g)) for g in groups[1:] + lead_groups]
    for nm, ts in oil_sets:
        n = sum(tc[t].get('Oil service', [0] * 4)[1] for t in ts)
        s = sum(tc[t].get('Oil service', [0] * 4)[2] for t in ts); k = sum(tc[t].get('Oil service', [0] * 4)[3] for t in ts)
        h = sum(tc[t].get('Oil service', [0] * 4)[0] for t in ts)
        if not n:
            continue
        put(ws, r, 1, nm); put(ws, r, 2, n, N0); put(ws, r, 3, f'=B{r}/SUM(B${o0}:B${o0+len(oil_sets)-1})', PCT)
        put(ws, r, 4, round(k / h, 2) if h else 0, USD2); put(ws, r, 5, round((s - k) / n, 2), USD2)
        put(ws, r, 6, round((s - k) / s, 4) if s else 0, PCT); r += 1
    ws.conditional_formatting.add(f'F{o0}:F{r-1}', FormulaRule(formula=[f'F{o0}<0.4'], fill=CF_RED))
    ws.conditional_formatting.add(f'F{o0}:F{r-1}', FormulaRule(formula=[f'AND(F{o0}>=0.4,F{o0}<0.55)'], fill=CF_YEL))
    r += 1
    ws.cell(r, 1, 'What reassigning work is worth (edit the yellow cells)').font = SEC; r += 1
    for txt in d['scenario_notes']:
        para(ws, r, txt, 10); r += 1
    r += 1
    hdr(ws, r, ['Scenario input / result', 'Value']); r += 1
    sc = d['scenario']
    put(ws, r, 1, 'Hours moved per quarter'); put(ws, r, 2, sc['hours'], N1, fill=INPUT); hr_ = r; r += 1
    put(ws, r, 1, 'From tech cost per flag hr'); put(ws, r, 2, sc['from_rate'], USD2, fill=INPUT); fr = r; r += 1
    put(ws, r, 1, 'To tech cost per flag hr'); put(ws, r, 2, sc['to_rate'], USD2, fill=INPUT); to = r; r += 1
    put(ws, r, 1, 'A. Labor cost saved per quarter if the from-tech is NOT given other work', bold=True)
    put(ws, r, 2, f'=B{hr_}*(B{fr}-B{to})', USD, True); r += 1
    put(ws, r, 1, '   ...the from-tech\'s pay drops by', bold=False); put(ws, r, 2, f'=B{hr_}*B{fr}', USD); r += 1
    put(ws, r, 1, 'B. Change if the from-tech fills the time with work another tech would have done anyway', bold=True)
    put(ws, r, 2, 0, USD, True); r += 1
    put(ws, r, 1, 'C. Added gross if the from-tech fills the time with NEW repair work at the repair rate', bold=True)
    put(ws, r, 2, sc['repair_elr'], USD2, fill=INPUT); ws.cell(r, 3, '<- repair effective labor rate (sale per hr)').font = NOTE; er = r; r += 1
    put(ws, r, 1, '   Added labor gross per quarter (new repair hours x (rate - from-tech cost))')
    put(ws, r, 2, f'=B{hr_}*(B{er}-B{fr})', USD, True); r += 1
    ws.column_dimensions['A'].width = 34
    widths(ws, [34, 30, 12, 12, 13, 13, 13, 14, 12, 12])
    for rr in range(r - 9, r):
        ws.cell(rr, 1).alignment = Alignment(wrap_text=True); ws.row_dimensions[rr].height = 30

    # ---------------- Job Mix ----------------
    ws = wb.create_sheet('Job Mix')
    title(ws, "Where each technician's hours come from", f"Flagged hours by job group, {d['period']} (job groups on Job Definitions)")
    cols = ['Technician', 'Group', 'Total hrs'] + cats[:]
    ins = cats.index(easy[-1]) + 1
    cols = cols[:3 + ins] + ['Easy-money total'] + cols[3 + ins:]
    order = [t for g in groups + lead_groups for t in members(g)]
    r = 4; hdr(ws, r, cols); r += 1; m0 = r
    for t in order:
        put(ws, r, 1, techs[t][0]); put(ws, r, 2, techs[t][2]); put(ws, r, 3, round(info[t]['hrs'], 2), N1)
        c = 4
        for k in cats[:ins]:
            put(ws, r, c, round(tc[t].get(k, [0])[0], 2), N1); c += 1
        put(ws, r, c, f'=SUM({L(4)}{r}:{L(c-1)}{r})', N1, True); c += 1
        for k in cats[ins:]:
            put(ws, r, c, round(tc[t].get(k, [0])[0], 2), N1); c += 1
        r += 1
    r += 1; ws.cell(r, 1, "Same, as % of each technician's hours").font = SEC; r += 1
    hdr(ws, r, cols); r += 1
    for i, t in enumerate(order):
        put(ws, r, 1, techs[t][0]); put(ws, r, 2, techs[t][2]); put(ws, r, 3, f'=C{m0+i}', N1)
        for c in range(4, len(cols) + 1):
            put(ws, r, c, f'=IFERROR({L(c)}{m0+i}/$C{m0+i},0)', PCT)
        r += 1
    p0 = r - len(order)
    for c in range(4, len(cols) + 1):   # per job group: compare techs down the column
        ws.conditional_formatting.add(f'{L(c)}{p0}:{L(c)}{r-1}', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='5B9BD5'))
    para(ws, r + 1, d['job_mix_note'] + ' Shading on the % table: darker = a bigger share of that tech\'s hours, compared within each column.', len(cols), font=NOTE)
    widths(ws, [24, 20, 10] + [11] * (len(cols) - 3)); ws.freeze_panes = 'C5'

    # ---------------- Monthly ----------------
    ws = wb.create_sheet('Monthly')
    title(ws, 'Is it consistent month to month?', "Easy-money hours, share of each technician's flagged hours, and labor cost per hour, by month")
    cols = ['Technician', 'Group'] + [f'{m} easy hrs' for m in months] + [f'{m} % of hrs' for m in months] + \
           [f'{m} total hrs' for m in months] + [f'{m} labor cost per hr' for m in months]
    r = 4; hdr(ws, r, cols); r += 1
    nm = len(months)
    for t in order:
        put(ws, r, 1, techs[t][0]); put(ws, r, 2, techs[t][2])
        for i, m in enumerate(months):
            v = tm[t].get(m, [0, 0, 0, 0])
            put(ws, r, 3 + i, round(v[1], 2), N1); put(ws, r, 3 + 2 * nm + i, round(v[0], 2), N1)
            put(ws, r, 3 + nm + i, f'=IFERROR({L(3+i)}{r}/{L(3+2*nm+i)}{r},0)', PCT)
            put(ws, r, 3 + 3 * nm + i, round(v[3] / v[0], 2) if v[0] > 0 else None, USD2)
        r += 1
    for i in range(1, nm):              # % of hrs moved 15+ points vs prior month
        cc, pc, pt = L(3 + nm + i), L(3 + nm + i - 1), L(3 + 2 * nm + i - 1)   # pt = prior month total hrs (skip new hires)
        ws.conditional_formatting.add(f'{cc}5:{cc}{r-1}', FormulaRule(formula=[f'AND(ISNUMBER({pc}5),{pt}5>0,ABS({cc}5-{pc}5)>=0.15)'], fill=CF_YEL))
    para(ws, r + 1, d['monthly_note'] + ' Yellow = easy-money share moved 15+ points from the prior month.', len(cols), font=NOTE)
    widths(ws, [24, 20] + [10] * (len(cols) - 2)); ws.freeze_panes = 'C5'

    # ---------------- Dispatch ----------------
    ws = wb.create_sheet('Dispatch')
    title(ws, 'Which advisors send easy-money work to the high-cost techs?',
          f"Easy-money flagged hours on each advisor's ROs, {d['period']} (RO-level advisor)")
    hi_set = set(tiers[0][1]); line_set = set(line)
    dest = [('High-cost line techs', lambda t: t in hi_set), ('Other line techs', lambda t: t in line_set and t not in hi_set)] + \
           [(g, (lambda g: lambda t: techs.get(t, ['', '', ''])[2] == g)(g)) for g in groups[1:] + lead_groups]
    cols = ['Advisor', 'All flagged hrs', 'Easy-money hrs'] + [f'Easy hrs to {n.lower()}' for n, _ in dest] + \
           ['High-cost share of line flagged hrs', 'High-cost share of line easy-money hrs', 'Points (easy share - hrs share)']
    r = 4; hdr(ws, r, cols); r += 1; a0 = r
    for av in sorted(adv, key=lambda x: -sum(v[0] for v in adv[x].values())):
        rows = adv[av]; tot_h = sum(v[0] for v in rows.values())
        if tot_h < d.get('min_advisor_hrs', 20):
            continue
        put(ws, r, 1, av.title()); put(ws, r, 2, round(tot_h, 2), N1); put(ws, r, 3, round(sum(v[1] for v in rows.values()), 2), N1)
        for i, (_, fn) in enumerate(dest):
            put(ws, r, 4 + i, round(sum(v[1] for t, v in rows.items() if fn(t)), 2), N1)
        lh = sum(v[0] for t, v in rows.items() if t in line_set); hh = sum(v[0] for t, v in rows.items() if t in hi_set)
        c = 4 + len(dest)
        put(ws, r, c, round(hh / lh, 4) if lh else None, PCT)
        put(ws, r, c + 1, f'=IFERROR(D{r}/(D{r}+E{r}),"")', PCT)
        put(ws, r, c + 2, f'=IFERROR(({L(c+1)}{r}-{L(c)}{r})*100,"")', '+0.0;-0.0;0.0'); r += 1
    put(ws, r, 1, 'Total', bold=True, fill=GREY)
    for c in range(2, 4 + len(dest)):
        put(ws, r, c, f'=SUM({L(c)}{a0}:{L(c)}{r-1})', N1, True, GREY)
    lh = sum(v[0] for rows in adv.values() for t, v in rows.items() if t in line_set)
    hh = sum(v[0] for rows in adv.values() for t, v in rows.items() if t in hi_set)
    c = 4 + len(dest)
    put(ws, r, c, round(hh / lh, 4), PCT, True, GREY); put(ws, r, c + 1, f'=IFERROR(D{r}/(D{r}+E{r}),"")', PCT, True, GREY)
    put(ws, r, c + 2, f'=IFERROR(({L(c+1)}{r}-{L(c)}{r})*100,"")', '+0.0;-0.0;0.0', True, GREY)
    pc = L(c + 2)
    ws.conditional_formatting.add(f'{pc}{a0}:{pc}{r}', FormulaRule(formula=[f'AND(ISNUMBER({pc}{a0}),{pc}{a0}>=10)'], fill=CF_RED))
    ws.conditional_formatting.add(f'{pc}{a0}:{pc}{r}', FormulaRule(formula=[f'AND(ISNUMBER({pc}{a0}),{pc}{a0}>=5,{pc}{a0}<10)'], fill=CF_YEL))
    para(ws, r + 2, d['dispatch_note'], len(cols), font=NOTE)
    widths(ws, [20, 11, 11] + [13] * len(dest) + [14, 14, 13])

    # ---------------- Job Definitions ----------------
    ws = wb.create_sheet('Job Definitions')
    title(ws, 'Job groups used in this report', 'Proposed from the data; the service manager should confirm or adjust the easy-money list')
    r = 4; hdr(ws, r, ['Category', 'Job group', 'Op codes / rule', 'What it is', 'Flagged hrs per job', 'Jobs in period']); r += 1
    for row in d['job_definitions']:
        for i, v in enumerate(row, 1):
            put(ws, r, i, v).alignment = Alignment(wrap_text=True, vertical='top')
        r += 1
    para(ws, r + 1, d['job_def_note'], 6, font=NOTE)
    widths(ws, [16, 24, 44, 40, 12, 10])

    # ---------------- Methodology ----------------
    ws = wb.create_sheet('Methodology')
    title(ws, 'Methodology and limitations', '')
    r = 3
    for k, v in d['methodology']:
        put(ws, r, 1, k, bold=True).alignment = Alignment(vertical='top')
        put(ws, r, 2, v).alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[r].height = max(18, 15 * (len(v) // 110 + 1)); r += 1
    widths(ws, [16, 120])

    wb.active = 0
    wb.save(a.out)
    print('wrote', a.out)


if __name__ == '__main__':
    main()
