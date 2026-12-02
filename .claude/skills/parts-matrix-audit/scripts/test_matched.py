#!/usr/bin/env python3
"""Price-test part lines that match_parts_to_labor.py assigned to a price-code group.

    python3 test_matched.py --matched matched.json --codes-dir <dir with code_<N>.json> \
        --groups '{"25":"CA/CL","30":"CAO/CAM","1":"CLM"}' --source-desc '{"100":"AUDI",...}' --out tested.json

Each line in a tested group is priced with that group's rule for its source (parse_matrix.unit_price), and compared
with the same tolerance as the Qlik bundles: match = |unit sale - expected| <= max($0.02, 0.5% of expected).
Writes by_source rows (keyed "<source> <group label>"), by_group rows, totals, the top under/over lines and the
per-RO net, in the shapes build_workbook.py expects.
"""
import argparse, collections, json, os, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from parse_matrix import unit_price  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--matched', required=True); ap.add_argument('--codes-dir', required=True)
    ap.add_argument('--groups', required=True); ap.add_argument('--source-desc', default='{}')
    ap.add_argument('--logon', default=''); ap.add_argument('--top', type=int, default=30)
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    labels = json.loads(a.groups); desc = json.loads(a.source_desc)
    rules = {g: json.load(open(os.path.join(a.codes_dir, f'code_{g}.json')))['sources'] for g in labels}
    M = json.load(open(a.matched))
    rows = collections.OrderedDict(); exc = []; ro_net = collections.defaultdict(float); ro_grp = {}
    z = lambda: dict(lines=0, ros=set(), actual=0.0, matrix=0.0, list=0.0, cost=0.0, match_lines=0, under_lines=0,
                     under_amt=0.0, under_at_list_lines=0, over_lines=0, over_amt=0.0, below_cost_lines=0,
                     below_cost_amt=0.0, zero_list_lines=0)
    for p in M['lines']:
        g = p.get('grp')
        if g not in labels:
            continue
        key = f"{p['src']} {labels[g]}"
        r = rows.setdefault(key, z()); r['_g'] = g; r['_src'] = p['src']
        r['lines'] += 1; r['ros'].add(p['ro']); r['actual'] += p['es']; r['list'] += p['qty'] * p['lp']; r['cost'] += p['ec']
        rule = rules[g].get(p['src'])
        if not rule or rule.get('unsupported') or not rule.get('bands'):
            r['_untested'] = (rule or {}).get('reason') or 'no rule for this source'
            continue
        exp = unit_price(rule, p['uc'], p['lp'])
        r['matrix'] += p['qty'] * exp
        tol = max(0.02, exp * 0.005)
        if p['lp'] == 0 and p['us'] > 0:
            r['zero_list_lines'] += 1
        if p['us'] < p['uc'] - 0.01 and p['qty'] > 0:
            r['below_cost_lines'] += 1; r['below_cost_amt'] += p['qty'] * (p['us'] - p['uc'])
        var = p['qty'] * (p['us'] - exp)
        if abs(p['us'] - exp) <= tol:
            r['match_lines'] += 1
        elif p['us'] < exp:
            r['under_lines'] += 1; r['under_amt'] += var
            if abs(p['us'] - p['lp']) <= max(0.02, p['lp'] * 0.005):
                r['under_at_list_lines'] += 1
        else:
            r['over_lines'] += 1; r['over_amt'] += var
        ro_net[p['ro']] += p['qty'] * (p['us'] - exp); ro_grp.setdefault(p['ro'], set()).add(labels[g])
        if abs(p['us'] - exp) > tol:
            exc.append(dict(key=f"{a.logon}/{p['ro']}*{p['seq']}/{p['od']}", part=p['part'], source=key, var=round(var, 2),
                            qty=p['qty'], unit_cost=p['uc'], list=p['lp'], unit_sale=p['us'], how=p.get('how')))
    by_source = []
    for key, r in rows.items():
        b = {k: (round(v, 2) if isinstance(v, float) else v) for k, v in r.items() if not k.startswith('_')}
        b['ros'] = len(r['ros']); b['source'] = key
        b['description'] = f"{desc.get(r['_src'], '')} - code {r['_g']}".strip(' -')
        if r.get('_untested'):
            b['untested_reason'] = r['_untested']; b['matrix'] = 0
        by_source.append(b)
    tested = [b for b in by_source if 'untested_reason' not in b]
    allros = {p['ro'] for p in M['lines'] if p.get('grp') in labels}
    totals = {k: round(sum(b[k] for b in tested), 2) for k in ('lines', 'actual', 'matrix', 'list', 'cost', 'match_lines')}
    totals['ros'] = len(allros)
    by_group = []
    for g, lab in labels.items():
        bs = [b for b in tested if b['source'].endswith(' ' + lab)]
        gro = {p['ro'] for p in M['lines'] if p.get('grp') == g}
        by_group.append(dict(code=g, name=lab, ros=len(gro), **{k: round(sum(b[k] for b in bs), 2)
                        for k in ('lines', 'actual', 'matrix', 'cost', 'list', 'match_lines')}))
    exc.sort(key=lambda e: e['var'])
    out = dict(by_source=by_source, totals=totals, by_group=by_group,
               exceptions=dict(under=[e for e in exc if e['var'] < 0][:a.top],
                               over=sorted([e for e in exc if e['var'] > 0], key=lambda e: -e['var'])[:a.top]),
               ro_net=sorted(([ro, round(v, 2), sorted(ro_grp[ro])] for ro, v in ro_net.items()), key=lambda x: x[1])[:25],
               match_status=M['summary']['ros'])
    json.dump(out, open(a.out, 'w'), indent=1)
    print(json.dumps(dict(totals=totals, by_group=by_group, status=M['summary']['ros']), indent=1))


if __name__ == '__main__':
    main()
