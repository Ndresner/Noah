#!/usr/bin/env python3
"""Assign each RO part line to a labor-type group by reconciling it to the RO's labor lines.

Qlik part lines (Closed Parts Tickets) carry no labor type, but each labor line in Closed Repair Orders carries its own
parts cost and parts sale. On an RO, the part lines split exactly into the labor lines' parts cost/sale, so a part line
can be tied to its labor line - and so its labor type / price code - by matching sums.

    python3 match_parts_to_labor.py --labor labor_lines.json --parts part_lines.json \
        --groups '{"25":["CA","CL"],"30":["CAO","CAM"],"1":["CLM"]}' --out matched.json

labor_lines.json: [{ro, line, lt, cost, sale}]   (labor lines with parts cost <> 0)
part_lines.json:  [{ro, seq, src, part, qty, uc, lp, us, ec, es, od}]   (all RO part lines on those ROs)
Labor types not in --groups go to group "X" (warranty, internal, other CP types) and are not tested.

Per RO: (1) part cost must tie to labor parts cost (+/- $0.05 or 0.1%), else the RO is 'unreconciled';
(2) single-group ROs: every part line goes to that group; (3) otherwise, part lines that equal exactly one labor
line's cost+sale are assigned first, then the rest are split among the groups by a cost+sale subset search.
Output: {"lines": [part line + "grp" + "how"], "ros": {ro: status}, "summary": {...}}.
"""
import argparse, collections, json

TOL = 5  # cents


def cents(x):
    return int(round(x * 100))


def subset(items, tc, ts, use_sale, limit=400000):
    """Find a subset of items [(idx, c, s)] with sum c == tc (and s == ts if use_sale). Returns list of idx or None."""
    def hit(k):
        return abs(k[0] - tc) <= TOL and (not use_sale or abs(k[1] - ts) <= TOL)
    states = {(0, 0): None}
    nonneg = all(c >= 0 for _, c, _ in items)   # with no credits, any partial sum over target is a dead end
    for idx, c, s in sorted(items, key=lambda x: -x[1]):
        new = {}
        for (sc, ss) in states:
            k = (sc + c, ss + s if use_sale else 0)
            if nonneg and k[0] > tc + TOL:
                continue
            if k not in states and k not in new:
                new[k] = ((sc, ss), idx)
        states.update(new)
        done = next((k for k in new if hit(k)), None)
        if done is not None:
            out, cur = [], done
            while states[cur] is not None:
                prev, i = states[cur]; out.append(i); cur = prev
            return out
        if len(states) > limit:
            return None
    return None


def match_ro(labor, parts, grp_of):
    lc = sum(cents(l['cost']) for l in labor); pc = sum(cents(p['ec']) for p in parts)
    if abs(lc - pc) > max(TOL, abs(lc) // 1000):
        return 'unreconciled', {}
    groups = {grp_of(l['lt']) for l in labor}
    if len(groups) == 1:
        g = groups.pop()
        return 'single', {i: (g, 'single') for i in range(len(parts))}
    sale_ok = abs(sum(cents(l['sale']) for l in labor) - sum(cents(p['es']) for p in parts)) <= max(TOL, abs(lc) // 1000)
    assign, left = {}, list(range(len(parts)))
    open_lines = list(labor)
    # 1) labor lines that equal exactly one part line (cost and sale)
    for l in sorted(labor, key=lambda l: -abs(l['cost'])):
        hits = [i for i in left if abs(cents(parts[i]['ec']) - cents(l['cost'])) <= 1
                and (not sale_ok or abs(cents(parts[i]['es']) - cents(l['sale'])) <= 1)]
        if len(hits) == 1:
            assign[hits[0]] = (grp_of(l['lt']), 'line'); left.remove(hits[0]); open_lines.remove(l)
    if not open_lines:
        return ('matched' if not left else 'partial'), assign
    # 2) remaining labor lines one at a time, smallest first; the largest takes what is left
    todo = sorted(open_lines, key=lambda l: abs(l['cost']))
    trial, tleft = dict(assign), list(left)
    for l in todo[:-1]:
        items = [(i, cents(parts[i]['ec']), cents(parts[i]['es'])) for i in tleft]
        pick = subset(items, cents(l['cost']), cents(l['sale']), sale_ok, limit=150000)
        if pick is None:
            break
        for i in pick:
            trial[i] = (grp_of(l['lt']), 'line'); tleft.remove(i)
    else:
        for i in tleft:
            trial[i] = (grp_of(todo[-1]['lt']), 'line')
        return 'matched', trial
    # 3) fall back: split the remaining parts among groups (largest group last = remainder)
    rem = collections.defaultdict(lambda: [0, 0])
    for l in open_lines:
        rem[grp_of(l['lt'])][0] += cents(l['cost']); rem[grp_of(l['lt'])][1] += cents(l['sale'])
    gs = sorted(rem, key=lambda g: abs(rem[g][0]))
    for g in gs[:-1]:
        items = [(i, cents(parts[i]['ec']), cents(parts[i]['es'])) for i in left]
        pick = subset(items, rem[g][0], rem[g][1], sale_ok)
        how = 'split'
        if pick is None and sale_ok:   # a few cents of sale drift on warranty/internal lines - cost alone decides
            pick, how = subset(items, rem[g][0], 0, False), 'split-cost'
        if pick is None:
            return 'partial', assign
        for i in pick:
            assign[i] = (g, how); left.remove(i)
    for i in left:
        assign[i] = (gs[-1], 'split')
    return 'matched', assign


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--labor', required=True); ap.add_argument('--parts', required=True)
    ap.add_argument('--groups', required=True); ap.add_argument('--out', required=True)
    a = ap.parse_args()
    grp = {lt: g for g, lts in json.loads(a.groups).items() for lt in lts}
    grp_of = lambda lt: grp.get(lt, 'X')
    L = collections.defaultdict(list); P = collections.defaultdict(list)
    for l in json.load(open(a.labor)): L[l['ro']].append(l)
    for p in json.load(open(a.parts)): P[p['ro']].append(p)
    out, status = [], {}
    for ro in sorted(set(L) | set(P)):
        st, asg = match_ro(L.get(ro, []), P.get(ro, []), grp_of)
        status[ro] = st
        for i, p in enumerate(P.get(ro, [])):
            g, how = asg.get(i, (None, st))
            out.append(dict(p, grp=g, how=how))
    cnt = collections.Counter(status.values())
    by = collections.defaultdict(lambda: [0, 0.0])
    for p in out:
        by[p['grp'] or 'unassigned'][0] += 1; by[p['grp'] or 'unassigned'][1] += p['es']
    summary = {'ros': dict(cnt), 'lines_by_group': {k: {'lines': v[0], 'sale': round(v[1], 2)} for k, v in by.items()}}
    json.dump({'lines': out, 'ros': status, 'summary': summary}, open(a.out, 'w'))
    print(json.dumps(summary, indent=1))


if __name__ == '__main__':
    main()
