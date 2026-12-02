#!/usr/bin/env python3
"""Build the Parts Pricing vs. Matrix audit workbook from results.json + matrix.json.

    python3 build_workbook.py --results results.json --matrix matrix.json --out "<Store> CP Parts Pricing Audit.xlsx"

Then ALWAYS run recalc.py on the output (CLAUDE.md rule) and never re-save it with openpyxl afterwards.
results.json schema: see references/results_template.json.
"""
import argparse, json
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

F = 'Arial'
NAVY = PatternFill('solid', fgColor='1F3864'); GOLD = PatternFill('solid', fgColor='FFC9A04B')
GREY = PatternFill('solid', fgColor='D9D9D9')
GRN = PatternFill('solid', fgColor='C6EFCE'); YEL = PatternFill('solid', fgColor='FFEB9C'); RED = PatternFill('solid', fgColor='FFC7CE')
HF = Font(name=F, bold=True, color='FFFFFF', size=10); BF = Font(name=F, size=10); BB = Font(name=F, size=10, bold=True)
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
MONEY = '$#,##0.00;[Red]-$#,##0.00'; MONEY0 = '$#,##0;[Red]-$#,##0'; PCT = '0.0%'; INT = '#,##0'

ROLE_TEXT = {
    'matrix': 'MATRIX - tested line by line',
    'list': 'LIST / MSRP type - should sell at list',
    'reimbursed': 'NOT MATRIX - reimbursed / factory-paid rate',
    'package': 'NOT MATRIX - package pricing',
    'discount': 'NOT MATRIX - discounted (fleet / employee / prepaid)',
    'unclear': 'UNCLEAR - confirm intended rule',
    'mixed': 'NOT TESTED - lines span several labor types',
}


def header(ws, row, cols):
    for i, h in enumerate(cols, 1):
        c = ws.cell(row, i, h); c.font = HF; c.fill = NAVY; c.border = BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 32


def title(ws, t, sub):
    ws['A1'] = t; ws['A1'].font = Font(name=F, size=14, bold=True, color='1F3864')
    ws['A2'] = sub; ws['A2'].font = Font(name=F, size=9, italic=True, color='595959')


def body(ws, r1, r2, ncol, fmts):
    for r in range(r1, r2 + 1):
        for c in range(1, ncol + 1):
            cell = ws.cell(r, c); cell.font = BF; cell.border = BOX
            if c in fmts: cell.number_format = fmts[c]


def rule_text(matrix, src):
    r = matrix['sources'].get(str(src))
    if not r: return 'No matrix row (system default price)'
    if r.get('unsupported'): return 'Unsupported formula - not tested'
    if len(r['bands']) == 1:
        b = r['bands'][0]
        return (b['base'].title() + (f" {'+' if b['pct'] > 0 else '-'}{abs(b['pct']):g}%" if b['pct'] else '')
                + (f" {'+' if b['add'] > 0 else '-'}${abs(b['add']):,.2f}" if b.get('add') else ''))
    lo = min(b['pct'] for b in r['bands']); hi = max(b['pct'] for b in r['bands'])
    bases = sorted({b['base'].title() for b in r['bands']})
    return f"{r['break_field'].title()}-break matrix: {'/'.join(bases)} {lo:+g}% to {hi:+g}% ({len(r['bands'])} bands)"


def split_key(k):
    # %Parts_Detail looks like "3PA62984/404712*10/2026-08-25" (logon/RO*line/open date)
    k = k.split('/', 1)[1] if k.count('/') >= 2 else k
    ro, rest = k.split('*', 1)
    line, dt = rest.split('/', 1)
    return ro, int(line), dt


def cause(e):
    if e['qty'] < 0: return 'Core / return credit (negative qty) - not a pricing miss'
    if e['unit_sale'] < e['unit_cost'] - 0.01: return 'Sold below cost'
    if e['list'] == 0: return '$0 list in parts master - manual price'
    if e['var'] < 0 and abs(e['unit_sale'] - e['list']) <= max(0.02, e['list'] * 0.005): return 'Sold at list instead of matrix'
    if e['var'] > 0 and e['list'] > 0 and e['unit_sale'] > e['list'] * 2: return 'Priced far above list'
    return 'Manual price override'


def usd(x):
    return ('-' if x < 0 else '') + f'${abs(x):,.0f}'


STATUS_FILL = {'Good': (GRN, '006100'), 'Watch': (YEL, '9C6500'), 'Action': (RED, '9C0006'), 'Not tested': (GREY, '595959')}
LEGEND = ('Status: Good = 95%+ of lines on matrix | Action = under 85% on matrix and net BELOW matrix by $500 or 1% of parts sale, whichever is larger | '
          'Watch = everything else (85-95% on matrix, small dollars, or priced above matrix) | Not tested = no usable matrix rule. '
          'Rank 1 = largest net dollars below the matrix. Net variance shading: red = under matrix, green = over.')


def tested(s, matrix):
    r = matrix['sources'].get(str(s['source']))
    return bool(r) and not r.get('unsupported') and bool(r.get('bands')) and not s.get('untested')


def status(match_lines, lines, net, actual=0):
    if not lines: return 'Not tested'
    pct = match_lines / lines
    if pct >= 0.95: return 'Good'
    # money left on the table, scaled to size ($500 or 1% of parts sale); priced ABOVE matrix is a Watch, not an Action
    if pct < 0.85 and net <= -max(500, 0.01 * abs(actual)): return 'Action'
    return 'Watch'


def paint(cell, st):
    fill, color = STATUS_FILL[st]
    cell.fill = fill; cell.font = Font(name=F, size=10, bold=True, color=color)
    cell.alignment = Alignment(horizontal='center')


def pct_cf(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThanOrEqual', formula=['0.95'], fill=GRN, font=Font(color='006100')))
    ws.conditional_formatting.add(rng, CellIsRule(operator='between', formula=['0.85', '0.9499'], fill=YEL, font=Font(color='9C6500')))
    ws.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0.85'], fill=RED, font=Font(color='9C0006')))


def var_scale(ws, rng):
    ws.conditional_formatting.add(rng, ColorScaleRule(start_type='min', start_color='F8696B', mid_type='num', mid_value=0,
                                                      mid_color='FFFFFF', end_type='max', end_color='63BE7B'))


def auto_findings(res, matrix=None):
    t, mt = res['totals'], '/'.join(res['matrix_types'])
    bs = [s for s in res['by_source'] if matrix is None or tested(s, matrix)]
    out = []
    pct = t['match_lines'] / t['lines'] if t['lines'] else 0
    under = sum(s['under_amt'] for s in bs); over = sum(s['over_amt'] for s in bs)
    out.append(f"{mt} parts hit the matrix on {pct:.1%} of lines ({t['match_lines']:,} of {t['lines']:,}). "
               f"Actual {usd(t['actual'])} vs. matrix {usd(t['matrix'])}: net {usd(t['actual'] - t['matrix'])} "
               f"({usd(under)} under, {usd(over)} over).")
    top = sorted([s for s in bs if s['under_amt'] < 0], key=lambda s: s['under_amt'])[:3]
    if top and under:
        parts = [f"source {s['source']} {s.get('description', '')}".strip() + f" {usd(s['under_amt'])}"
                 f" ({s['under_at_list_lines']} of {s['under_lines']} under lines sold at list)" for s in top]
        share = sum(s['under_amt'] for s in top) / under
        out.append(f"Largest under-matrix sources ({share:.0%} of under $): " + '; '.join(parts) + '.')
    atl = sum(s['under_at_list_lines'] for s in bs); ul = sum(s['under_lines'] for s in bs)
    if ul:
        out.append(f"{atl} of {ul} under-matrix lines ({atl / ul:.0%}) were sold at list instead of the matrix price.")
    zl = [s for s in bs if s['zero_list_lines']]
    if zl:
        out.append(f"{sum(s['zero_list_lines'] for s in zl)} lines carry a $0 list price in the parts master (sources "
                   f"{', '.join(str(s['source']) for s in zl)}). Where the matrix keys off list, the system cannot price them and the counter keys a price by hand.")
    bc = sum(s['below_cost_lines'] for s in bs)
    if bc:
        out.append(f"{bc} lines sold below cost ({usd(sum(s['below_cost_amt'] for s in bs))}).")
    ex = res.get('exceptions', {})
    ros = defaultdict(set)
    for d in ('under', 'over'):
        for e in ex.get(d, []):
            if e['qty'] > 0:   # core / return credits are not pricing decisions
                ros[split_key(e['key'])[0]].add(d)
    both = [r for r, s in ros.items() if len(s) == 2]
    if both:
        out.append(f"RO(s) {', '.join(both)} show parts repriced both below and above matrix on the same RO - "
                   f"looks like prices were moved to hit a quoted total. Worth a conversation.")
    for lt in res.get('labor_types', []):
        if lt['role'] in ('list', 'reimbursed', 'package', 'unclear') and lt.get('note'):
            out.append(f"{lt['code']}: {lt['note']}")
    return out


def build(res, matrix, out):
    wb = openpyxl.Workbook()
    mt = '/'.join(res['matrix_types'])
    period = (f"{res['period_detail']}. Source: Qlik Closed Parts Tickets + Closed Repair Orders, "
              f"Division = {res['division']}.")
    bs = sorted([s for s in res['by_source'] if tested(s, matrix)], key=lambda s: s['actual'] - s['matrix'])
    nt = sorted([s for s in res['by_source'] if not tested(s, matrix)], key=lambda s: -s['actual'])
    for i, s in enumerate(bs, 1):
        s['_rank'] = i; s['_status'] = status(s['match_lines'], s['lines'], s['actual'] - s['matrix'], s['actual'])
    n = len(bs); first, last = 5, 4 + n; tot = last + 1

    # ---------- Summary ----------
    ws = wb.active; ws.title = 'Summary'; ws.sheet_properties.tabColor = 'C9A04B'
    title(ws, f"{res['store']} - Customer Pay Parts Pricing vs. Matrix ({res['period_label']})", period)
    RL = res.get('rule_label', 'matrix')   # e.g. "expected price (labor-type price code)" when price codes are used
    ws['A4'] = f"{mt} part lines tested against the {RL}"; ws['A4'].font = BB
    src = "'Matrix Test by Source'"
    kp = [('ROs tested', f'{src}!G{tot}', INT),
          ('Part lines tested', f'{src}!F{tot}', INT),
          (f'Lines priced per {RL} (within 0.5% / $0.02)', f'{src}!J{tot}', INT),
          ('Line compliance %', '=B7/B6', PCT),
          ('Actual parts sale', f'{src}!H{tot}', MONEY0),
          (f'Parts sale at {RL}', f'{src}!I{tot}', MONEY0),
          ('Under $ (sold below rule)', f'{src}!L{tot}', MONEY0),
          ('Over $ (sold above rule)', f'{src}!O{tot}', MONEY0),
          (f'Net variance (actual - {RL})', '=B9-B10', MONEY0),
          ('Net variance per month', f"=B13/{res.get('months', 1)}", MONEY0)]
    for i, (k, f, fmt) in enumerate(kp, 5):
        ws.cell(i, 1, k).font = BF; c = ws.cell(i, 2, '=' + f if not f.startswith('=') else f)
        c.number_format = fmt; c.font = BB; ws.cell(i, 1).border = BOX; c.border = BOX
    pct_cf(ws, 'B8')
    for k in ('B13', 'B14'):
        ws.conditional_formatting.add(k, CellIsRule(operator='lessThan', formula=['-500'], fill=RED, font=Font(color='9C0006', bold=True)))
        ws.conditional_formatting.add(k, CellIsRule(operator='greaterThanOrEqual', formula=['-500'], fill=GRN, font=Font(color='006100', bold=True)))
    r = 16
    ws.cell(r, 1, 'Where to look first - sources ranked by net $ below matrix').font = BB
    r += 1
    for j, h in enumerate(['Source', 'Rank', 'Status', 'Match %', 'Net Var $', 'Lines'], 1):
        c = ws.cell(r, j, h); c.font = HF; c.fill = NAVY; c.border = BOX; c.alignment = Alignment(horizontal='center')
    r0 = r + 1
    for s in bs:
        r += 1
        vals = [f"{s['source']} {s.get('description', '')}".strip(), s['_rank'], s['_status'],
                s['match_lines'] / s['lines'] if s['lines'] else 0, s['actual'] - s['matrix'], s['lines']]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v); c.font = BF; c.border = BOX
        ws.cell(r, 4).number_format = PCT; ws.cell(r, 5).number_format = MONEY0; ws.cell(r, 6).number_format = INT
        ws.cell(r, 2).alignment = Alignment(horizontal='center'); paint(ws.cell(r, 3), s['_status'])
    if bs:
        pct_cf(ws, f'D{r0}:D{r}'); var_scale(ws, f'E{r0}:E{r}')
    for s in nt:
        r += 1
        vals = [f"{s['source']} {s.get('description', '')}".strip(), '', 'Not tested', None, None, s['lines']]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v); c.font = BF; c.border = BOX
        ws.cell(r, 6).number_format = INT; paint(ws.cell(r, 3), 'Not tested')
    r += 1
    c = ws.cell(r, 1, LEGEND); c.font = Font(name=F, size=8, italic=True); c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6); ws.row_dimensions[r].height = 36
    r += 2
    ws.cell(r, 1, 'Key findings').font = BB
    for t in auto_findings(res, matrix) + res.get('findings', []):
        r += 1; c = ws.cell(r, 1, t); c.font = BF; c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6); ws.row_dimensions[r].height = 42
    if res.get('questions'):
        r += 2; ws.cell(r, 1, 'Points to confirm').font = BB
        for q in res['questions']:
            r += 1; c = ws.cell(r, 1, '- ' + q); c.font = BF; c.alignment = Alignment(wrap_text=True, vertical='top')
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6); ws.row_dimensions[r].height = 30
    ws.column_dimensions['A'].width = 52; ws.column_dimensions['B'].width = 16
    for col in 'CDEF': ws.column_dimensions[col].width = 16

    # ---------- Results by Work Type (optional) ----------
    grp = res.get('by_group') or []
    if grp:
        ws = wb.create_sheet('Results by Work Type'); ws.sheet_properties.tabColor = 'C9A04B'
        title(ws, 'Matrix Compliance by Type of Work (labor-type group)',
              period + ' Each RO is counted in one group. Ranked by net $ below matrix.')
        cols = ['Rank', 'Status', 'Work Type', 'Labor Types', 'ROs', 'Lines', 'Actual Sale', 'Matrix Sale', 'Lines Match',
                'Match %', 'Net Var (Actual-Matrix)', 'Actual GP %', 'GP % at Matrix', 'Actual vs List', 'Note']
        header(ws, 4, cols)
        gs = sorted(grp, key=lambda g: g['actual'] - g['matrix'])
        for i, g in enumerate(gs, 5):
            st = status(g['match_lines'], g['lines'], g['actual'] - g['matrix'], g['actual'])
            vals = [i - 4, st, g['name'], g.get('labor_types', ''), g['ros'], g['lines'], g['actual'], g['matrix'], g['match_lines'],
                    f'=IF(F{i}>0,I{i}/F{i},"")', f'=G{i}-H{i}', f'=IF(G{i}>0,1-{g["cost"]}/G{i},"")',
                    f'=IF(H{i}>0,1-{g["cost"]}/H{i},"")', f'=IF({g["list"]}>0,G{i}/{g["list"]},"")', g.get('note', '')]
            for j, v in enumerate(vals, 1): ws.cell(i, j, v)
        e = 4 + len(gs)
        body(ws, 5, e, 15, {5: INT, 6: INT, 7: MONEY0, 8: MONEY0, 9: INT, 10: PCT, 11: MONEY0, 12: PCT, 13: PCT, 14: '0.00"x"'})
        for i, g in enumerate(gs, 5):
            paint(ws.cell(i, 2), ws.cell(i, 2).value); ws.cell(i, 1).alignment = Alignment(horizontal='center')
            ws.cell(i, 15).alignment = Alignment(wrap_text=True, vertical='top'); ws.row_dimensions[i].height = 64
        pct_cf(ws, f'J5:J{e}'); var_scale(ws, f'K5:K{e}')
        c = ws.cell(e + 2, 1, LEGEND); c.font = Font(name=F, size=8, italic=True)
        for col, w in zip('ABCDEFGHIJKLMNO', [7, 12, 26, 30, 8, 8, 13, 13, 10, 10, 15, 11, 11, 11, 60]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = 'D5'

    # ---------- Labor Type Review ----------
    ws = wb.create_sheet('Labor Type Review'); ws.sheet_properties.tabColor = 'C9A04B'
    title(ws, 'Customer Pay Labor Types - How Each Is Treated', period + ' Parts sale/cost from RO lines with parts.')
    cols = ['Labor Type', 'What it is', 'ROs', 'Parts Sale', 'Parts Cost', 'Gross Margin %', 'Treatment', 'Notes']
    header(ws, 4, cols)
    lts = res.get('labor_types', [])
    for i, lt in enumerate(lts, 5):
        vals = [lt['code'], lt.get('description', ''), lt.get('ros'), lt.get('parts_sale'), lt.get('parts_cost'),
                f'=IF(N(D{i})>0,(D{i}-E{i})/D{i},"")', ROLE_TEXT.get(lt['role'], lt['role']), lt.get('note', '')]
        for j, v in enumerate(vals, 1): ws.cell(i, j, v)
    if lts:
        body(ws, 5, 4 + len(lts), 8, {3: INT, 4: MONEY0, 5: MONEY0, 6: PCT})
        for rr, lt in enumerate(lts, 5):
            ws.cell(rr, 7).fill = GRN if lt['role'] == 'matrix' else (YEL if lt['role'] == 'unclear' else GREY)
            for cc in (2, 7, 8): ws.cell(rr, cc).alignment = Alignment(wrap_text=True, vertical='top')
            ws.row_dimensions[rr].height = 30
    for col, w in zip('ABCDEFGH', [12, 40, 9, 13, 13, 11, 36, 50]): ws.column_dimensions[col].width = w
    ws.freeze_panes = 'B5'

    # ---------- Matrix Test by Source ----------
    ws = wb.create_sheet('Matrix Test by Source'); ws.sheet_properties.tabColor = '1F3864'
    title(ws, f'{mt} - Actual vs. Matrix by Parts Source',
          period + f" ROs whose part-bearing lines are all {mt} ({res['totals']['ros']:,}).")
    cols = ['Rank', 'Status', 'Source', 'Description', 'Matrix Rule', 'Lines', 'ROs', 'Actual Sale', 'Matrix Sale', 'Lines Match',
            'Match %', 'Under-Matrix $', 'Under Lines', 'Under Lines Sold at List', 'Over-Matrix $', 'Over Lines',
            'Below-Cost Lines', '$0 List Lines', 'Net Var (Actual-Matrix)']
    header(ws, 4, cols)
    for i, s in enumerate(bs, first):
        vals = [s['_rank'], s['_status'], int(s['source']) if str(s['source']).isdigit() else s['source'], s.get('description', ''),
                rule_text(matrix, s['source']), s['lines'], s['ros'], s['actual'], s['matrix'], s['match_lines'],
                f'=IF(F{i}>0,J{i}/F{i},"")', s['under_amt'], s['under_lines'], s['under_at_list_lines'],
                s['over_amt'], s['over_lines'], s['below_cost_lines'], s['zero_list_lines'], f'=H{i}-I{i}']
        for j, v in enumerate(vals, 1): ws.cell(i, j, v)
    ws.cell(tot, 3, 'TOTAL'); ws.cell(tot, 4, mt + ' (tested sources)')
    for j in range(6, 20):
        Lc = get_column_letter(j)
        ws.cell(tot, j, {11: f'=J{tot}/F{tot}', 19: f'=H{tot}-I{tot}', 7: res['totals']['ros']}.get(j, f'=SUM({Lc}{first}:{Lc}{last})'))
    fm = {6: INT, 7: INT, 8: MONEY0, 9: MONEY0, 10: INT, 11: PCT, 12: MONEY0, 13: INT, 14: INT,
          15: MONEY0, 16: INT, 17: INT, 18: INT, 19: MONEY0}
    body(ws, first, tot, 19, fm)
    for i, s in enumerate(bs, first):
        paint(ws.cell(i, 2), s['_status']); ws.cell(i, 1).alignment = Alignment(horizontal='center')
    for j in range(1, 20):
        ws.cell(tot, j).font = BB; ws.cell(tot, j).fill = GOLD
    if bs:
        pct_cf(ws, f'K{first}:K{last}'); var_scale(ws, f'S{first}:S{last}')
        ws.conditional_formatting.add(f'Q{first}:Q{last}', CellIsRule(operator='greaterThan', formula=['0'], fill=RED, font=Font(color='9C0006')))
        ws.conditional_formatting.add(f'R{first}:R{last}', CellIsRule(operator='greaterThan', formula=['0'], fill=YEL, font=Font(color='9C6500')))
    r = tot + 1
    if nt:
        r += 1; ws.cell(r, 3, 'Not tested - no usable matrix rule (stored price field, no matrix row, or excluded)').font = BB
        for s in nt:
            r += 1
            vals = ['', 'Not tested', int(s['source']) if str(s['source']).isdigit() else s['source'], s.get('description', ''),
                    s.get('untested_reason') or rule_text(matrix, s['source']), s['lines'], s['ros'], s['actual']]
            for j, v in enumerate(vals, 1): ws.cell(r, j, v)
            body(ws, r, r, 8, fm); paint(ws.cell(r, 2), 'Not tested')
    ws.cell(r + 2, 1, 'Under/Over use a tolerance of the greater of $0.02 or 0.5% of the matrix unit price. ROs column '
            'is distinct per source; the total is distinct ROs overall. Net variance includes sub-tolerance rounding.').font = Font(name=F, size=8, italic=True)
    ws.cell(r + 3, 1, LEGEND).font = Font(name=F, size=8, italic=True)
    ws.column_dimensions['A'].width = 7; ws.column_dimensions['B'].width = 12; ws.column_dimensions['C'].width = 9
    ws.column_dimensions['D'].width = 30; ws.column_dimensions['E'].width = 44
    for j in range(6, 20): ws.column_dimensions[get_column_letter(j)].width = 13
    ws.freeze_panes = 'F5'

    # ---------- Exceptions ----------
    ex = res.get('exceptions', {})
    ws = wb.create_sheet('Top Exceptions' if not res.get('exceptions_complete') else 'All Exceptions')
    ws.sheet_properties.tabColor = '1F3864'
    title(ws, f'{mt} - Line-Level Pricing Exceptions',
          'Every exception line.' if res.get('exceptions_complete') else
          f"Largest {len(ex.get('under', []))} under-matrix and {len(ex.get('over', []))} over-matrix lines by $.")
    header(ws, 4, ['Direction', 'RO #', 'RO Line', 'Open Date', 'Part Number', 'Source', 'Qty', 'Unit Cost', 'List',
                   'Unit Sale', 'Matrix Price', 'Ext Variance $', 'Sale vs List %', 'Likely Cause', 'Rank'])
    r = 5
    for d, label in (('under', 'Under'), ('over', 'Over')):
        for k, e in enumerate(sorted(ex.get(d, []), key=lambda e: e['var'] if d == 'under' else -e['var']), 1):
            ro, line, dt = split_key(e['key'])
            vals = [label, int(ro) if ro.isdigit() else ro, line, dt, e['part'], int(e['source']) if str(e['source']).isdigit() else e['source'],
                    e['qty'], e['unit_cost'], e['list'], e['unit_sale'], f'=IF(G{r}<>0,J{r}-L{r}/G{r},"")', e['var'],
                    f'=IF(I{r}>0,J{r}/I{r}-1,"no list")', cause(e), f'{label} #{k}']
            for j, v in enumerate(vals, 1): ws.cell(r, j, v)
            r += 1
    if r > 5:
        body(ws, 5, r - 1, 15, {7: INT, 8: MONEY, 9: MONEY, 10: MONEY, 11: MONEY, 12: MONEY, 13: PCT})
        for rr in range(5, r):
            f = ws.cell(rr, 14).value
            ws.cell(rr, 14).fill = RED if f in ('Sold below cost', 'Priced far above list') else (YEL if f.startswith('$0') else GREY)
            ws.cell(rr, 1).fill = RED if ws.cell(rr, 1).value == 'Under' else YEL
            ws.cell(rr, 15).alignment = Alignment(horizontal='center')
        var_scale(ws, f'L5:L{r - 1}')
        ws.cell(r + 1, 1, 'Direction: red = sold under matrix, yellow = sold over matrix. Ext Variance shading: darker red = '
                'bigger shortfall, green = above matrix. Likely Cause: red = below cost or far above list, yellow = $0 list.').font = Font(name=F, size=8, italic=True)
    for col, w in zip('ABCDEFGHIJKLMNO', [10, 9, 8, 11, 18, 8, 6, 11, 11, 11, 12, 13, 12, 36, 10]): ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A5'

    # ---------- Extra analysis sheets (optional) ----------
    for xs in res.get('extra_sheets', []):
        ws = wb.create_sheet(xs['name'][:31]); ws.sheet_properties.tabColor = 'C9A04B'
        title(ws, xs['title'], xs.get('subtitle', ''))
        r = 4
        for tb in xs['tables']:
            if tb.get('heading'):
                ws.cell(r, 1, tb['heading']).font = BB; r += 1
            header(ws, r, tb['columns']); r0 = r + 1
            for row in tb['rows']:
                r += 1
                for j, v in enumerate(row, 1): ws.cell(r, j, v)
            fm = {int(k): {'money': MONEY0, 'money2': MONEY, 'pct': PCT, 'int': INT, 'x': '0.00"x"'}.get(v, v)
                  for k, v in tb.get('formats', {}).items()}
            if r >= r0: body(ws, r0, r, len(tb['columns']), fm)
            for hl in tb.get('highlight_rows', []):
                for j in range(1, len(tb['columns']) + 1): ws.cell(r0 + hl, j).fill = YEL
            if tb.get('note'):
                r += 1; ws.cell(r, 1, tb['note']).font = Font(name=F, size=8, italic=True)
            r += 2
        for j, w in enumerate(xs.get('widths', []), 1): ws.column_dimensions[get_column_letter(j)].width = w

    # ---------- Matrix Reference ----------
    ws = wb.create_sheet('Matrix Reference'); ws.sheet_properties.tabColor = '808080'
    title(ws, 'Pricing Matrix by Source (as provided)',
          'CDK price code: "COST + 275.00" = cost +275%; "LIST + 30.00" = list +30%. Break field = value tested against the range.')
    header(ws, 4, ['Source', 'Description', 'Price Field', 'Break Field', 'Break Range', 'Formula'])
    descs = {str(s['source']): s.get('description', '') for s in res['by_source']}
    descs.update({k: v['description'] for k, v in matrix.get('source_info', {}).items() if v.get('description')})
    r = 5
    for s, rule in matrix['sources'].items():
        for b in sorted(rule['bands'], key=lambda b: b['lo']):
            vals = [int(s) if s.isdigit() else s, descs.get(s, ''), rule['price_field'], rule['break_field'],
                    f"{b['lo']:,.2f} - {b['hi']:,.2f}", b['raw']]
            for j, v in enumerate(vals, 1): ws.cell(r, j, v)
            r += 1
    body(ws, 5, r - 1, 6, {})
    nm = matrix.get('sources_without_matrix') or []
    if nm:
        ws.cell(r + 1, 1, 'Sources with no matrix row (system default price): ' + ', '.join(nm)).font = Font(name=F, size=9, italic=True)
    for col, w in zip('ABCDEF', [9, 32, 12, 12, 24, 18]): ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A5'

    # ---------- Methodology ----------
    ws = wb.create_sheet('Methodology'); ws.sheet_properties.tabColor = '808080'
    title(ws, 'Methodology, Definitions & Limitations', '')
    mx = res.get('mixed') or {}
    notes = [
        ('Period', res['period_detail'] + ' (Qlik Year/Month = RO close date).'),
        ('Store filter', f"Division = {res['division']} (both Qlik apps)."),
        ('Part lines', 'Qlik "Closed Parts Tickets", invoice sale type = RO. Grain = one part line on an RO.'),
        ('Labor type', f'Part lines carry no labor type in Qlik. Each RO was classified in "Closed Repair Orders" from its labor lines '
                       f'that carry parts cost; only ROs whose part-bearing lines are ALL {mt} were tested.'),
        ('Not tested', f"ROs with parts on any other labor type (warranty, internal, list-priced or reimbursed C types). "
                       + (f"{mx.get('ros', 0):,} ROs mixed {mt} with other C types (${mx.get('parts_sale', 0):,.0f} parts sale)." if mx else '')),
        ('Matrix price', 'Source rule from the matrix export applied to the line\'s unit cost or list (per Break Field), rounded to the cent.'),
        ('Match tolerance', 'Unit sale within the greater of $0.02 or 0.5% of the matrix price = Match. "Sold at list" = within $0.02 / 0.5% of list.'),
        ('Cost / list timing', 'Unit cost and list are as stored on the ticket line at time of sale.'),
    ] + [(k, v) for k, v in res.get('method_notes', [])]
    header(ws, 3, ['Item', 'Detail'])
    for i, (a, b) in enumerate(notes, 4):
        ws.cell(i, 1, a).font = BB; c = ws.cell(i, 2, b); c.font = BF; c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(i, 1).alignment = Alignment(vertical='top'); ws.row_dimensions[i].height = 40
        ws.cell(i, 1).border = BOX; c.border = BOX
    ws.column_dimensions['A'].width = 24; ws.column_dimensions['B'].width = 110

    wb.active = 0
    wb.save(out)
    print('saved', out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--results', required=True); ap.add_argument('--matrix', required=True); ap.add_argument('--out', required=True)
    a = ap.parse_args()
    build(json.load(open(a.results)), json.load(open(a.matrix)), a.out)


if __name__ == '__main__':
    main()
