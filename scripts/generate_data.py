"""
Synthetic data generator - Honeywell-style Operations Finance project.

IMPORTANT: every transaction, budget and vendor produced here is SYNTHETIC.
Nothing in this project is actual Honeywell financial data. Only the three
business-segment names are taken from public company information.

Produces (via build()):
  raw_df    - messy "source system" extract (mixed date formats, aliases, dupes...)
  clean_df  - what a correct cleaning process should keep
  exc_df    - rows removed during cleaning, with the reason
  budget_df - monthly budget by Segment x Department x Category (Jan-Dec)
  maps      - mapping tables (cost centres, aliases, masters)
  log       - counts for the data-quality log
"""
from __future__ import annotations

import random
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
FY, ELAPSED, SEED = 2026, 9, 2026          # actuals loaded Jan-Sep, budgets Jan-Dec
LAMBDA = 1.8                                # mean transactions per combo-month
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

SEGMENTS = [("Building Automation", "BA"),
            ("Process Automation and Technology", "PAT"),
            ("Industrial Automation", "IA")]
DEPARTMENTS = [("Operations", "OPS"), ("IT", "IT"), ("Finance & Admin", "FIN"),
               ("HR", "HR"), ("R&D", "RND"), ("Supply Chain", "SCM")]
CATEGORIES = ["Employee expenses", "Raw materials", "Equipment maintenance",
              "Software and IT", "Travel and transportation",
              "Electricity and utilities", "Research and development",
              "Administrative expenses"]
CAT_CODE = dict(zip(CATEGORIES, "ERMSTUDA"))

DEPT_CATS = {
    "Operations":      ["Employee expenses", "Raw materials", "Equipment maintenance", "Electricity and utilities"],
    "IT":              ["Software and IT", "Employee expenses", "Equipment maintenance"],
    "Finance & Admin": ["Employee expenses", "Administrative expenses", "Software and IT"],
    "HR":              ["Employee expenses", "Administrative expenses", "Travel and transportation"],
    "R&D":             ["Research and development", "Employee expenses", "Equipment maintenance", "Software and IT"],
    "Supply Chain":    ["Raw materials", "Travel and transportation", "Employee expenses", "Administrative expenses"],
}
CAT_BASE = {  # illustrative monthly budget (INR) per segment-department-category line
    "Employee expenses": 1_800_000, "Raw materials": 2_500_000,
    "Equipment maintenance": 600_000, "Software and IT": 500_000,
    "Travel and transportation": 250_000, "Electricity and utilities": 400_000,
    "Research and development": 1_200_000, "Administrative expenses": 200_000,
}
SEG_F = {"BA": 1.0, "PAT": 1.3, "IA": 1.1}
SEASON = {1: .97, 2: .95, 3: 1.08, 4: 1.0, 5: 1.0, 6: 1.07, 7: 1.0, 8: 1.0, 9: 1.08}

# alias (lower-case, trimmed) -> standard name. Used for the dirty data AND the mapping tables.
DEPT_ALIASES = {
    "Operations": ["operations dept", "ops", "operation"],
    "IT": ["i.t.", "it dept", "information technology"],
    "Finance & Admin": ["finance and admin", "fin & admin", "finance/admin"],
    "HR": ["human resources", "h.r."],
    "R&D": ["r & d", "research & development", "r and d"],
    "Supply Chain": ["supply-chain", "scm"],
}
CAT_ALIASES = {
    "Employee expenses": ["employee expense", "employee costs"],
    "Raw materials": ["raw material"],
    "Equipment maintenance": ["maintenance"],
    "Software and IT": ["software", "software & it"],
    "Travel and transportation": ["travel", "travel & transport"],
    "Electricity and utilities": ["utilities", "electricity"],
    "Research and development": ["r&d spend"],
    "Administrative expenses": ["admin expenses", "administration"],
}
SEG_ALIASES = {
    "Building Automation": ["ba"],
    "Process Automation and Technology": ["pat", "process automation & technology"],
    "Industrial Automation": ["ia"],
}
INVALID_CATS = ["Misc", "Entertainment", "Unknown", "Gifts"]


def _flat(master: list[str], aliases: dict) -> dict:
    m = {s.lower(): s for s in master}
    for std, lst in aliases.items():
        for a in lst:
            m[a.lower()] = std
    return m


def inr(n: int) -> str:
    s = str(int(abs(n)))
    if len(s) <= 3:
        return s
    head, tail, parts = s[:-3], s[-3:], []
    while len(head) > 2:
        parts.insert(0, head[-2:])
        head = head[:-2]
    if head:
        parts.insert(0, head)
    return ",".join(parts + [tail])


def _norm(x) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    return " ".join(str(x).strip().lower().split())


def build():
    rng = np.random.default_rng(SEED)
    random.seed(SEED)

    seg_names = [s for s, _ in SEGMENTS]
    seg_code = dict(SEGMENTS)
    dept_names = [d for d, _ in DEPARTMENTS]
    dept_code = dict(DEPARTMENTS)

    # ---------- cost centres + budget lines --------------------------------
    ccs = [(s, d) for s in seg_names for d in dept_names]
    cc_factor = {k: float(rng.normal(1.0, 0.06)) for k in ccs}
    cc_slope = {k: 0.0 for k in ccs}
    perm = rng.permutation(len(ccs))
    for i in perm[:4]:   # a few deliberately over-spending cost centres
        cc_factor[ccs[i]] = float(rng.uniform(1.10, 1.20))
        cc_slope[ccs[i]] = float(rng.uniform(0.010, 0.020))
    for i in perm[4:7]:  # a few under-spending ones
        cc_factor[ccs[i]] = float(rng.uniform(0.86, 0.92))

    combos = []
    for s, d in ccs:
        adj = float(rng.uniform(0.7, 1.3))
        for c in DEPT_CATS[d]:
            base = round(CAT_BASE[c] * SEG_F[seg_code[s]] * adj / 1000) * 1000
            combos.append(dict(seg=s, dept=d, cat=c, base=base))

    # ---------- "true" clean transactions ----------------------------------
    rows = []
    for m in range(1, ELAPSED + 1):
        for cb in combos:
            k = (cb["seg"], cb["dept"])
            n = int(rng.poisson(LAMBDA))
            for _ in range(n):
                amt = (cb["base"] * cc_factor[k] * (1 + cc_slope[k] * (m - 1)) * SEASON[m]
                       / LAMBDA * 0.96 * float(rng.lognormal(0, 0.30)))
                amt = max(5000, int(round(amt / 100) * 100))
                rows.append(dict(date=date(FY, m, int(rng.integers(1, 29))), seg=cb["seg"],
                                 dept=cb["dept"], cat=cb["cat"],
                                 vendor=f"Vendor {CAT_CODE[cb['cat']]}{int(rng.integers(1, 7))}",
                                 amount=amt))
    truth = pd.DataFrame(rows).sort_values("date", kind="stable").reset_index(drop=True)
    truth["id"] = [f"T{i + 1:04d}" for i in range(len(truth))]
    N = len(truth)

    # ---------- inject realistic mess into a raw extract --------------------
    def case_var(t):
        r = random.random()
        if r < .08:
            return t.upper()
        if r < .16:
            return t.lower()
        if r < .24:
            return " " + t
        if r < .32:
            return t + " "
        return t

    def dirty_name(std, aliases):
        v = std if random.random() < .72 else random.choice(aliases[std])
        return case_var(v)

    def dirty_date(d):
        r = random.random()
        if r < .55:
            return datetime(d.year, d.month, d.day)
        if r < .75:
            return d.strftime("%d-%m-%Y")
        if r < .90:
            return d.strftime("%Y/%m/%d")
        return d.strftime("%b %d, %Y")

    def dirty_amt(a):
        r = random.random()
        if r < .85:
            return int(a)
        if r < .95:
            return "₹" + inr(a)
        return f"{a:.2f}"

    idx = list(range(N))
    random.shuffle(idx)
    take = lambda k: [idx.pop() for _ in range(k)]
    missing_dept, invalid_cat, negative, blank_amt, conflict = take(6), take(7), take(5), take(4), take(3)
    exact_dup = take(25)

    raw = []
    for i, r in truth.iterrows():
        raw.append(dict(id=r["id"], date=dirty_date(r["date"]),
                        seg=case_var(r["seg"]) if random.random() > .10 else random.choice(SEG_ALIASES[r["seg"]]),
                        dept=dirty_name(r["dept"], DEPT_ALIASES), cat=dirty_name(r["cat"], CAT_ALIASES),
                        vendor=r["vendor"], amount=dirty_amt(r["amount"]), src=i))
    for i in missing_dept[:4]:
        raw[i]["dept"] = None
    for i in missing_dept[4:]:
        raw[i]["dept"] = "N/A"
    for i in invalid_cat:
        raw[i]["cat"] = random.choice(INVALID_CATS)
    for i in negative:
        raw[i]["amount"] = -int(truth.loc[i, "amount"])
    for i in blank_amt:
        raw[i]["amount"] = None

    out = list(raw)
    for i in exact_dup:                                   # exact copies
        dup = dict(raw[i])
        out.insert(random.randint(out.index(raw[i]) + 1, len(out)), dup)
    for i in conflict:                                    # same ID, different amount
        dup = dict(raw[i])
        dup["amount"] = int(round(truth.loc[i, "amount"] * 1.1 / 100) * 100)
        out.insert(random.randint(out.index(raw[i]) + 1, len(out)), dup)

    raw_df = pd.DataFrame([{"Transaction ID": r["id"], "Date": r["date"], "Segment": r["seg"],
                            "Department": r["dept"], "Category": r["cat"], "Vendor": r["vendor"],
                            "Amount": r["amount"]} for r in out])

    # ---------- cleaning (Python twin of the Power Query steps) ------------
    seg_map = _flat(seg_names, SEG_ALIASES)
    dept_map = _flat(dept_names, DEPT_ALIASES)
    cat_map = _flat(CATEGORIES, CAT_ALIASES)

    def parse_date(v):
        if isinstance(v, datetime):
            return v.date()
        for f in ("%d-%m-%Y", "%Y/%m/%d", "%b %d, %Y"):
            try:
                return datetime.strptime(str(v).strip(), f).date()
            except ValueError:
                pass
        return None

    def parse_amt(v):
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return None
        if isinstance(v, (int, float)):
            return float(v)
        try:
            return float(str(v).replace("₹", "").replace(",", "").strip())
        except ValueError:
            return None

    clean, exc = [], []
    seen_exact, seen_ids = set(), set()
    fixes = dict(date_text=0, dept_nonstd=0, cat_nonstd=0, seg_nonstd=0, amount_text=0)
    for r in raw_df.itertuples(index=False):
        rec = r._asdict() if hasattr(r, "_asdict") else dict(r)
        vals = list(r)
        key = tuple("" if (v is None or (isinstance(v, float) and np.isnan(v))) else str(v) for v in vals)
        tid, d_raw, s_raw, dp_raw, c_raw, vend, a_raw = vals

        def reject(reason):
            exc.append({"Transaction ID": tid,
                        "Raw Date": d_raw.strftime("%Y-%m-%d") if isinstance(d_raw, datetime) else d_raw,
                        "Raw Segment": s_raw, "Raw Department": dp_raw, "Raw Category": c_raw,
                        "Vendor": vend, "Raw Amount": a_raw, "Exception Reason": reason})

        if key in seen_exact:
            reject("Exact duplicate of an earlier row (removed)")
            continue
        seen_exact.add(key)

        reasons = []
        dn = _norm(dp_raw)
        dept = dept_map.get(dn) if dn not in ("", "n/a", "na", "-") else None
        if dept is None:
            reasons.append("Missing department" if dn in ("", "n/a", "na", "-") else "Unknown department")
        cat = cat_map.get(_norm(c_raw))
        if cat is None:
            reasons.append("Invalid expense category")
        seg = seg_map.get(_norm(s_raw))
        if seg is None:
            reasons.append("Unknown segment")
        dt = parse_date(d_raw)
        if dt is None:
            reasons.append("Unparseable date")
        amt = parse_amt(a_raw)
        if amt is None:
            reasons.append("Missing or non-numeric amount")
        elif amt <= 0:
            reasons.append("Negative or zero amount (held for review)")
        if reasons:
            reject("; ".join(reasons))
            continue
        if tid in seen_ids:
            reject("Duplicate Transaction ID with different values (first occurrence kept)")
            continue
        seen_ids.add(tid)

        fixes["date_text"] += not isinstance(d_raw, datetime)
        fixes["dept_nonstd"] += (dp_raw != dept)
        fixes["cat_nonstd"] += (c_raw != cat)
        fixes["seg_nonstd"] += (s_raw != seg)
        fixes["amount_text"] += isinstance(a_raw, str)
        clean.append({"Transaction ID": tid, "Date": dt, "Segment": seg, "Department": dept,
                      "Category": cat, "Vendor": vend, "Actual": int(round(amt))})

    clean_df = pd.DataFrame(clean).sort_values("Transaction ID").reset_index(drop=True)
    exc_df = pd.DataFrame(exc)

    # ---------- budgets -----------------------------------------------------
    brows = []
    for m in range(1, 13):
        for cb in combos:
            brows.append({"Month No": m, "Month": MONTHS[m - 1], "Segment": cb["seg"],
                          "Department": cb["dept"], "Category": cb["cat"], "Budget": cb["base"]})
    budget_full = pd.DataFrame(brows)
    # deliberately drop two budget lines that DO have transactions (tests "missing budgets")
    cm = clean_df.assign(m=pd.to_datetime(clean_df["Date"]).dt.month)
    cand = cm[(cm.m >= 3) & (cm.m <= 6)].drop_duplicates(["m", "Segment", "Department", "Category"])
    pick = cand.sample(2, random_state=SEED)
    drop_keys = {(int(r.m), r.Segment, r.Department, r.Category) for r in pick.itertuples()}
    keep = [(int(r["Month No"]), r["Segment"], r["Department"], r["Category"]) not in drop_keys
            for _, r in budget_full.iterrows()]
    budget_df = budget_full[keep].reset_index(drop=True)

    # ---------- mapping tables ---------------------------------------------
    cc_rows = [{"Cost Centre ID": f"{seg_code[s]}-{dept_code[d]}", "Segment": s, "Department": d,
                "Segment Code": seg_code[s]} for s, d in ccs]

    def alias_rows(master, aliases):
        out_ = [(s.lower(), s) for s in master]
        for std, lst in aliases.items():
            out_ += [(a, std) for a in lst]
        return out_

    maps = dict(cost_centres=cc_rows, segments=SEGMENTS, departments=dept_names, categories=CATEGORIES,
                dept_alias=alias_rows(dept_names, DEPT_ALIASES),
                cat_alias=alias_rows(CATEGORIES, CAT_ALIASES),
                seg_alias=alias_rows(seg_names, SEG_ALIASES))

    reason_counts = exc_df["Exception Reason"].value_counts().to_dict()
    log = dict(raw_rows=len(raw_df), clean_rows=len(clean_df), exc_rows=len(exc_df),
               reasons=reason_counts, fixes=fixes, budget_rows=len(budget_df),
               missing_budget=[f"{MONTHS[k[0]-1]} | {k[1]} | {k[2]} | {k[3]}" for k in sorted(drop_keys)],
               missing_dept=len(missing_dept), invalid_cat=len(invalid_cat), negative=len(negative),
               blank_amt=len(blank_amt), conflict=len(conflict), exact_dup=len(exact_dup))
    return raw_df, clean_df, exc_df, budget_df, maps, log


def main():
    raw_df, clean_df, exc_df, budget_df, maps, log = build()
    d = ROOT / "data"
    d.mkdir(parents=True, exist_ok=True)
    raw_df.to_excel(d / "raw_transactions.xlsx", index=False, sheet_name="Raw_Transactions")
    budget_df.to_excel(d / "budget_data.xlsx", index=False, sheet_name="Budget_Data")
    with pd.ExcelWriter(d / "department_mapping.xlsx") as w:
        pd.DataFrame(maps["cost_centres"]).to_excel(w, sheet_name="Cost_Centres", index=False)
        pd.DataFrame(maps["dept_alias"], columns=["Alias (lower-case)", "Standard Department"]).to_excel(w, sheet_name="Dept_Aliases", index=False)
        pd.DataFrame(maps["cat_alias"], columns=["Alias (lower-case)", "Standard Category"]).to_excel(w, sheet_name="Category_Aliases", index=False)
        pd.DataFrame(maps["seg_alias"], columns=["Alias (lower-case)", "Standard Segment"]).to_excel(w, sheet_name="Segment_Aliases", index=False)
    print(log)


if __name__ == "__main__":
    main()
