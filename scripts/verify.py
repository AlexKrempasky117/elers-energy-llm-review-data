"""Recompute the headline counts of the review from the released workbook.
Usage: python scripts/verify.py   (requires openpyxl)"""
from pathlib import Path
from collections import Counter
from statistics import median
import openpyxl

wb = openpyxl.load_workbook(Path(__file__).parents[1] / "data/SUPPLEMENTARY_MATERIALS.xlsx", data_only=True)


def table(name, first):
    rows = list(wb[name].iter_rows(values_only=True))
    h = next(i for i, r in enumerate(rows) if r[0] == first)
    return [dict(zip(rows[h], r)) for r in rows[h + 1:] if r[0]]


def check(label, got, want):
    print(f"{'ok  ' if got == want else 'FAIL'} {label}: {got} (reported {want})")
    return got == want


ok = []
reg = [r for r in table("Screening registry", "Registry ID") if not r["Registry ID"].startswith("OA")]
ok.append(check("unique database records", len(reg), 349))
wos = [r["WoS UID"] for r in reg if r["WoS UID"]]
ok.append(check("Web of Science records, unique UIDs", len(set(wos)), 168))
ok.append(check("new Web of Science records", sum(r["Registry ID"][0] == "W" for r in reg), 55))
inc = table("Included studies", "Record")
ok.append(check("included studies, database branch", sum(r["Branch"] == "database" for r in inc), 51))
ok.append(check("included studies, total", len(inc), 60))
cod = table("Role-commodity coding", "Record")
ok.append(check("coding instances, database branch", sum(r["Branch"] == "database" for r in cod), 54))
con = table("E-LERS consensus", "ID")
sums = [sum(int(r[d]) for d in "BSMLWR" if str(r[d]).isdigit()) for r in con]
ok.append(check("Sigma_R equals the sum of its dimensions", all(s == int(r["Sigma_R"]) for s, r in zip(sums, con)), True))
ok.append(check("audited studies", len(con), 21))
ok.append(check("median Sigma_R", median(sums), 3))
bands = Counter("low" if s < 5 else "moderate" if s < 9 else "high" for s in sums)
ok.append(check("bands low/moderate/high", (bands["low"], bands["moderate"], bands["high"]), (15, 5, 1)))
ok.append(check("resolved disagreements", sum(r["Dim"] in tuple("BSMLWRTA") for r in table("Consensus log", "ID")), 35))

r1 = {r["group_id"]: r for r in table("E-LERS scores", "group_id")}
r2 = {(r["Record"], r["Dim"]): r["Score"] for r in table("E-LERS rater 2", "ID")}
skip = {"G162", "G118", "G006", "G136"}  # exclusions of the frozen analysis plan
pairs = [(int(r1[g][d]), int(s)) for (g, d), s in r2.items()
         if d in "BSMLWR" and g not in skip and g in r1 and str(s).isdigit() and str(r1[g][d]).isdigit()]
ok.append(check("items scored by both raters", len(pairs), 113))
ok.append(check("exact agreement, %", round(100 * sum(a == b for a, b in pairs) / len(pairs), 1), 71.7))
ok.append(check("agreement within one point", all(abs(a - b) <= 1 for a, b in pairs), True))
raise SystemExit(0 if all(ok) else 1)
