#!/usr/bin/env python3
"""Resolve the parts price each customer-pay labor type should get, per source, from the store's CDK setup.

CDK chain: labor type (ULT report) -> parts pricing CODE -> OSPC "price codes by source" (formula per code, STD + per-source
overrides, repair-order overrides) -> if the formula is PRICEn, the price-break matrix ("Price Breaks by Source") for that field.

    python3 price_codes.py --ult ult.xlsx --codes price_codes.json --matrix matrix.json \
        --sources 100,101,104,150,200,300,400,999 --types CA,CAO,CAM,CL,CLM --out-dir <dir>

Writes <dir>/code_<N>.json (same shape as parse_matrix.py output, so qlik_expr.py --matrix takes it) for every code the
chosen labor types use, and <dir>/labor_type_codes.json (type -> code, description, per-source formula and rule text).
price_codes.json schema: see reference/parts_matrices/audi_henderson/2026-12-02_price_codes.json (transcribe the OSPC print).
Lookup order for (code, source): repair_order[source] -> repair_order[STD] -> parts[source] -> parts[STD].
"""
import argparse, copy, json, os, re, sys
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from parse_matrix import FORMULA_RE, describe  # noqa: E402


def read_ult(path):
    """Labor type -> {desc, code}. Finds the 'Parts Pricing' header block and its 'Code' column."""
    ws = openpyxl.load_workbook(path, data_only=True).active
    rows = [[('' if c is None else str(c).strip()) for c in r] for r in ws.iter_rows(values_only=True)]
    top = next(i for i, r in enumerate(rows) if 'Parts Pricing' in r)
    pp = rows[top].index('Parts Pricing')
    sub = rows[top + 1]
    code_col = next(j for j in range(pp, len(sub)) if sub[j] == 'Code')
    out = {}
    for r in rows[top + 2:]:
        if r and re.fullmatch(r'[A-Z0-9]{1,8}', r[0] or '') and len(r) > code_col:
            out[r[0]] = {'desc': r[1], 'code': r[code_col] or None}
    return out


def lookup(codes, code, src):
    for sec in ('repair_order', 'parts'):
        for key in (src, 'STD'):
            f = codes.get(sec, {}).get(key, {}).get(code)
            if f:
                return f, f'{sec}:{key}'
    return None, None


def rule_for(formula, src, matrix):
    f = re.sub(r'\s+', ' ', formula.upper().strip())
    m = re.fullmatch(r'PRICE(\d+)', f)
    if m:
        if f == matrix['price_field']:
            r = matrix['sources'].get(src)
            if not r:
                return {'unsupported': True, 'reason': f'{f} has no price-break row for source {src}', 'bands': []}
            r = copy.deepcopy(r)
            if r.get('unsupported'):
                r['reason'] = f'{f} for source {src} is itself not testable (price-break rule refers to a stored field)'
            return r
        return {'unsupported': True, 'reason': f'stored {f} (not in Qlik)', 'bands': []}
    mm = FORMULA_RE.match(f)
    if not mm:
        return {'unsupported': True, 'reason': f'formula "{formula}" not testable', 'bands': []}
    amt = float(mm.group(4) or 0) * (-1 if mm.group(2) == '-' else 1)
    band = {'lo': 0.0, 'hi': 9999999.0, 'base': mm.group(1), 'pct': 0.0 if mm.group(3) else amt, 'raw': formula}
    if mm.group(3):
        band['add'] = amt
    return {'price_field': 'CODE', 'break_field': 'COST', 'bands': [band]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--ult', required=True); ap.add_argument('--codes', required=True); ap.add_argument('--matrix', required=True)
    ap.add_argument('--sources', required=True, help='comma list of parts sources seen in the data')
    ap.add_argument('--types', required=True, help='comma list of labor types to resolve')
    ap.add_argument('--out-dir', required=True)
    a = ap.parse_args()
    ult, codes, matrix = read_ult(a.ult), json.load(open(a.codes)), json.load(open(a.matrix))
    srcs = [s.strip() for s in a.sources.split(',') if s.strip()]
    os.makedirs(a.out_dir, exist_ok=True)
    summary, done = {}, set()
    for lt in [t.strip() for t in a.types.split(',')]:
        info = ult.get(lt)
        if not info or not info['code']:
            print(f'WARNING: {lt} has no parts pricing code in the ULT report'); continue
        code = info['code']
        per = {}
        eff = {'price_field': f'CODE {code}', 'price_fields': {}, 'warnings': [], 'sources': {}}
        for s in srcs:
            f, where = lookup(codes, code, s)
            if not f:
                per[s] = {'formula': None, 'rule': 'no price code - system default'}; continue
            r = rule_for(f, s, matrix)
            eff['sources'][s] = r
            per[s] = {'formula': f, 'from': where,
                      'rule': r.get('reason') if r.get('unsupported') else describe(r)}
        summary[lt] = {'desc': info['desc'], 'code': code, 'by_source': per}
        if code not in done:
            json.dump(eff, open(os.path.join(a.out_dir, f'code_{code}.json'), 'w'), indent=1); done.add(code)
        print(f"{lt:6} code {code:>4}  " + '; '.join(f"{s}={v['formula']}" for s, v in per.items()))
    json.dump(summary, open(os.path.join(a.out_dir, 'labor_type_codes.json'), 'w'), indent=1)
    print('codes written:', ', '.join(sorted(done, key=int)))


if __name__ == '__main__':
    main()
