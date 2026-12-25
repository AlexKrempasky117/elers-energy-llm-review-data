"""E-LERS inter-rater agreement, as pre-specified in ANALYSIS_PLAN_frozen_2026-11-22.md.

R1: first-rater scores, data/elers_fulltext_scores.csv (locked 2026-09-07). The S23 and S24 drafts in
    data/elers_r1_S23_S24.csv are read for the consensus list only; they are not first-author-verified,
    so S23 and S24 are excluded from every agreement statistic (plan section 1).
R2: E-LERS_rater2/R2_returned/R2_of_record.xlsx (AI-drafted, verified and revised by E.K.).
R3: the language-model rating frozen 2026-09-29, secondary comparison only.

U and n/a are never turned into numbers. Every statistic carries the number of items or studies
it rests on. Writes E-LERS_rater2/agreement_v3.json and prints a report.
"""
import csv, json, random, sys
from pathlib import Path
import openpyxl

ROOT = Path(sys.argv[1])
RD = ROOT / 'E-LERS_rater2'
SEED, REPS = 20261122, 2000
DIMS_R, DIMS_D = list('BSMLWR'), list('TA')


def norm(v):
    """Score cell to 0/1/2, 'U', 'n/a' or None."""
    if v is None:
        return None
    s = str(v).strip()
    if s == '':
        return None
    if s.lower() in ('na', 'n/a'):
        return 'n/a'
    if s.upper() == 'U':
        return 'U'
    if s in ('0', '1', '2', '0.0', '1.0', '2.0'):
        return int(float(s))
    raise ValueError('neznama hodnota skore: %r' % v)


smap = json.load(open(RD / 'ANALYZA_neposielat_Erikovi/sid_map_v3.json', encoding='utf-8'))
g2s = {g: s for s, g in smap.items()}

# ---------------- R1 ----------------
R1 = {}
for path in (ROOT / 'data/elers_fulltext_scores.csv', ROOT / 'data/elers_r1_S23_S24.csv'):
    for r in csv.DictReader(open(path, encoding='utf-8-sig')):
        if r['group_id'] in g2s:
            R1[g2s[r['group_id']]] = {d: norm(r[d]) for d in DIMS_R + DIMS_D}
R1_ELIG = {s: 'ano' for s in smap}                      # every packaged study was R1-eligible

# ---------------- R3 (secondary) ----------------
R3 = {}
with open(RD / 'ANALYZA_neposielat_Erikovi/r2_scores.jsonl', encoding='utf-8') as fh:
    for ln in fh:
        if ln.strip():
            d = json.loads(ln)
            R3[d['id']] = {k: norm(d.get(k)) for k in DIMS_R + DIMS_D}

# ---------------- statistics ----------------
Q = 3


def wq(a, b):
    return 1 - (a - b) ** 2 / (Q - 1) ** 2


def kappa_w(pairs):
    n = len(pairs)
    if n == 0:
        return None
    pa = [sum(1 for a, _ in pairs if a == k) / n for k in range(Q)]
    pb = [sum(1 for _, b in pairs if b == k) / n for k in range(Q)]
    po = sum(wq(a, b) for a, b in pairs) / n
    pe = sum(wq(k, l) * pa[k] * pb[l] for k in range(Q) for l in range(Q))
    return None if pe == 1 else (po - pe) / (1 - pe)


def gwet(pairs, weighted):
    n = len(pairs)
    if n == 0:
        return None
    w = wq if weighted else (lambda a, b: 1.0 if a == b else 0.0)
    pa = sum(w(a, b) for a, b in pairs) / n
    pi = [(sum(1 for a, _ in pairs if a == k) + sum(1 for _, b in pairs if b == k)) / (2 * n) for k in range(Q)]
    tw = sum(w(k, l) for k in range(Q) for l in range(Q))
    pe = tw / (Q * (Q - 1)) * sum(p * (1 - p) for p in pi)
    return None if pe == 1 else (pa - pe) / (1 - pe)


def icc21(rows):
    """ICC(2,1), two-way random, absolute agreement, single rater. rows: list of (x1, x2)."""
    n, k = len(rows), 2
    if n < 3:
        return None
    grand = sum(a + b for a, b in rows) / (n * k)
    rm = [(a + b) / 2 for a, b in rows]
    cm = [sum(r[j] for r in rows) / n for j in range(k)]
    ssr = k * sum((m - grand) ** 2 for m in rm)
    ssc = n * sum((m - grand) ** 2 for m in cm)
    sst = sum((x - grand) ** 2 for r in rows for x in r)
    sse = sst - ssr - ssc
    msr, msc, mse = ssr / (n - 1), ssc / (k - 1), sse / ((n - 1) * (k - 1))
    den = msr + (k - 1) * mse + k * (msc - mse) / n
    return None if den == 0 else (msr - mse) / den


def band(t):
    return 'low' if t <= 4 else ('moderate' if t <= 8 else 'high')


def boot(study_pairs, fn):
    """Percentile CI, resampling studies. study_pairs: dict sid -> list of item pairs."""
    rng = random.Random(SEED)
    ids = sorted(study_pairs)
    vals = []
    for _ in range(REPS):
        smp = [rng.choice(ids) for _ in ids]
        pairs = [p for s in smp for p in study_pairs[s]]
        v = fn(pairs)
        if v is not None:
            vals.append(v)
    if not vals:
        return None
    vals.sort()
    return [round(vals[int(0.025 * len(vals))], 3), round(vals[int(0.975 * len(vals)) - 1], 3)]


def compare(A, B, ids, label):
    out = {'label': label}
    # assessability on B..R
    cat = lambda v: 'numeric' if isinstance(v, int) else ('U' if v == 'U' else ('n/a' if v == 'n/a' else 'missing'))
    cross = {}
    for s in ids:
        for d in DIMS_R:
            key = '%s|%s' % (cat(A[s].get(d)), cat(B[s].get(d)))
            cross[key] = cross.get(key, 0) + 1
    out['assessability_items'] = cross
    # score agreement on items both numeric
    sp = {}
    for s in ids:
        pr = [(A[s][d], B[s][d]) for d in DIMS_R
              if isinstance(A[s].get(d), int) and isinstance(B[s].get(d), int)]
        if pr:
            sp[s] = pr
    pairs = [p for v in sp.values() for p in v]
    n = len(pairs)
    out['n_items'], out['n_studies'] = n, len(sp)
    if n:
        out['exact'] = round(sum(a == b for a, b in pairs) / n, 4)
        out['within_one'] = round(sum(abs(a - b) <= 1 for a, b in pairs) / n, 4)
        kw, ac2, ac1 = kappa_w(pairs), gwet(pairs, True), gwet(pairs, False)
        out['kappa_w_quadratic'] = [None if kw is None else round(kw, 3), boot(sp, kappa_w)]
        out['gwet_ac2_quadratic'] = [None if ac2 is None else round(ac2, 3), boot(sp, lambda p: gwet(p, True))]
        out['gwet_ac1_nominal'] = [None if ac1 is None else round(ac1, 3), boot(sp, lambda p: gwet(p, False))]
        out['disagreements'] = sum(a != b for a, b in pairs)
    per = {}
    for d in DIMS_R:
        pr = [(A[s][d], B[s][d]) for s in ids if isinstance(A[s].get(d), int) and isinstance(B[s].get(d), int)]
        e = {'n': len(pr), 'exact': round(sum(a == b for a, b in pr) / len(pr), 3) if pr else None}
        if len(pr) >= 10 and len({a for a, _ in pr}) >= 2 and len({b for _, b in pr}) >= 2:
            kw, ac2 = kappa_w(pr), gwet(pr, True)
            e['kappa_w'] = None if kw is None else round(kw, 3)
            e['ac2'] = None if ac2 is None else round(ac2, 3)
        per[d] = e
    out['per_dimension'] = per
    # totals
    full = [s for s in ids if all(isinstance(A[s].get(d), int) and isinstance(B[s].get(d), int) for d in DIMS_R)]
    tot = [(sum(A[s][d] for d in DIMS_R), sum(B[s][d] for d in DIMS_R)) for s in full]
    out['totals_n_studies'] = len(full)
    out['totals_excluded_with_U_or_missing'] = sorted(set(ids) - set(full))
    if tot:
        ic = icc21(tot)
        out['icc_2_1'] = None if ic is None else round(ic, 3)
        out['band_agreement'] = [sum(band(a) == band(b) for a, b in tot), len(tot)]
        out['exact_total'] = [sum(a == b for a, b in tot), len(tot)]
    # T and A
    ta = {}
    for d in DIMS_D:
        app = {'both n/a': 0, 'both scored': 0, 'mixed': 0, 'other': 0}
        pr = []
        for s in ids:
            a, b = A[s].get(d), B[s].get(d)
            if a == 'n/a' and b == 'n/a':
                app['both n/a'] += 1
            elif isinstance(a, int) and isinstance(b, int):
                app['both scored'] += 1
                pr.append((a, b))
            elif 'n/a' in (a, b):
                app['mixed'] += 1
            else:
                app['other'] += 1
        ta[d] = {'applicability': app, 'n_scored_pairs': len(pr),
                 'exact': [sum(a == b for a, b in pr), len(pr)]}
    out['T_A'] = ta
    return out


if '--validate' in sys.argv:
    # Reproduce the published version-1 figures (R1 vs R3 on the frozen sixteen) without touching R2.
    v = compare(R1, R3, [s for s in sorted(R3) if s in R1], 'VALIDATION: R1 vs R3, must match the manuscript')
    print(json.dumps({k: v[k] for k in ('n_items', 'n_studies', 'exact', 'within_one', 'kappa_w_quadratic',
                                         'gwet_ac1_nominal', 'gwet_ac2_quadratic', 'icc_2_1', 'band_agreement',
                                         'disagreements', 'T_A')}, indent=1))
    sys.exit(0)

# ---------------- R2 (opened only past this point) ----------------
wb = openpyxl.load_workbook(RD / 'R2_returned/R2_of_record.xlsx', data_only=True)
R2, R2_ELIG = {}, {}
for row in wb['Hodnotenie'].iter_rows(min_row=2, values_only=True):
    sid, dim, score = row[0], row[3], row[6]
    if sid in smap and dim in DIMS_R + DIMS_D:
        R2.setdefault(sid, {})[dim] = norm(score)
for row in wb['Oprávnenosť'].iter_rows(min_row=2, values_only=True):
    if row[0] in smap:
        v = str(row[3]).strip().lower().replace('á', 'a') if row[3] else None
        R2_ELIG[row[0]] = 'ano' if v in ('ano', 'yes') else v

all_ids = sorted(smap)
elig_r2 = {s: R2_ELIG.get(s) for s in all_ids}
inelig = sorted(s for s, v in elig_r2.items() if v != 'ano')
scored = [s for s in all_ids if s not in inelig]
missing_r2 = sorted({(s, d) for s in scored for d in DIMS_R + DIMS_D if R2.get(s, {}).get(d) is None})
missing_r1 = sorted({(s, d) for s in scored for d in DIMS_R + DIMS_D if R1.get(s, {}).get(d) is None})

res = {
    'plan': 'ANALYSIS_PLAN_frozen_2026-11-22.md',
    'eligibility': {'R1_all_eligible': len(all_ids), 'R2': elig_r2, 'R2_not_eligible_or_unverified': inelig},
    'missing_entries': {'R1': missing_r1, 'R2': missing_r2},
}
# Plan section 1: R1 is the first author's rating. The S23 and S24 entries are drafts the first author has
# not verified, so they are not R1 scores and S23 and S24 are excluded from every agreement statistic.
# They still enter the disagreement list below, which feeds consensus only.
primary_ids = [s for s in scored if s not in ('S23', 'S24')]
res['primary'] = compare(R1, R2, primary_ids, 'R1 vs R2, studies both judged eligible, S23 and S24 excluded')
# Added before R2 was opened: alex_scores.json, which fed the version-1 agreement figures, differs from
# the locked R1 file in two cells (S03 W 0 vs 2, S09 W 1 vs 0); the consensus agrees with the locked file
# in both. Primary R1 stays the locked file, as the plan specifies; this substitutes the two values.
R1alt = {s: dict(v) for s, v in R1.items()}
R1alt['S03']['W'], R1alt['S09']['W'] = 0, 1
res['sensitivity_alex_scores_W'] = compare(R1alt, R2, primary_ids,
                                           'R1 vs R2 with the two alex_scores.json W values substituted')
frozen16 = [s for s in primary_ids if s in R3]
res['secondary_R1_R3'] = compare(R1, R3, [s for s in sorted(R3) if s in R1], 'R1 vs R3 on the frozen sixteen')
res['secondary_R2_R3'] = compare(R2, R3, frozen16, 'R2 vs R3 on the frozen studies R2 scored')

# item-level disagreements for the consensus step
dis = []
for s in scored:
    for d in DIMS_R + DIMS_D:
        a, b = R1[s].get(d), R2.get(s, {}).get(d)
        if a != b:
            dis.append({'sid': s, 'group_id': smap[s], 'dim': d, 'R1': a, 'R2': b})
res['item_disagreements'] = dis

json.dump(res, open(RD / 'agreement_v3.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)


def show(c):
    print('--- %s' % c['label'])
    print('    poloziek s cislom u oboch: %d v %d studiach' % (c['n_items'], c['n_studies']))
    if c['n_items']:
        print('    presna zhoda %.1f %%, do jedneho bodu %.1f %%, nesulady %d'
              % (100 * c['exact'], 100 * c['within_one'], c['disagreements']))
        for k in ('kappa_w_quadratic', 'gwet_ac2_quadratic', 'gwet_ac1_nominal'):
            print('    %-20s %s  CI %s' % (k, c[k][0], c[k][1]))
    print('    ICC(2,1) na Sigma_R: %s  (studii %d); rovnake pasmo %s; rovnaky sucet %s'
          % (c.get('icc_2_1'), c['totals_n_studies'], c.get('band_agreement'), c.get('exact_total')))
    print('    vynechane zo suctov pre U alebo chybajuce: %s' % (c['totals_excluded_with_U_or_missing'] or '-'))
    print('    posudenie vypocitatelnosti: %s' % c['assessability_items'])
    print('    po dimenziach: %s' % {d: (v['n'], v['exact'], v.get('kappa_w'), v.get('ac2')) for d, v in c['per_dimension'].items()})
    print('    T/A: %s' % {d: (v['applicability'], v['exact']) for d, v in c['T_A'].items()})


print('opravnenost: R2 neoznacil ako oprávnené: %s' % (inelig or '-'))
print('chybajuce zaznamy: R1 %s | R2 %s' % (missing_r1 or '-', missing_r2 or '-'))
for k in ('primary', 'sensitivity_alex_scores_W', 'secondary_R1_R3', 'secondary_R2_R3'):
    show(res[k])
print()
print('nesuladov na urovni poloziek (pre konsenzus): %d' % len(dis))
