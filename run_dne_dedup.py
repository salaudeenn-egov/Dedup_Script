"""
D&E DUPLICATE CHECK + COHORT  (one script, start to end)
=======================================================
What it does, in plain words
  1. Reads the children-treated extract (the zip in data/), every cycle.
  2. Keeps the treated rows (Administration Status = ADMINISTRATION_SUCCESS).
  3. Flags duplicates in each cycle, D&E style:
        Type 1 = the same Individual ID got the same product (SPAQ / VAS) again in the cycle  (no merge: one child)
        Type 2 = a DIFFERENT Individual ID with the same child key, same CDD
        Type 3 = a DIFFERENT Individual ID with the same child key, different CDD
     child key = ward | full child name (given + family) | household head name | age | gender
                 (lower case, extra spaces removed; rows with no child name are never matched)
  4. Merges IDs that share a child key (in any cycle) into one child.
     Kept ID = the ID dosed first (earliest treatment time); ties -> smaller ID.
  5. Counts the cohort (children treated in Cycle 1 AND every later cycle) with and without duplicates.
  6. Writes one Excel workbook (output/<STATE>_DnE_Cohort.xlsx):
        Impact              cohort before / after, duplicate types per cycle, cycle by cycle
        With duplicates     per-LGA cohort, every ID counted
        Without duplicates  per-LGA cohort, merged IDs counted as one child
        Cross-check         'With duplicates' vs the team cohort CSV (only if TEAM_CSV is set)
        Merged IDs          one row per merged ID: both IDs + Beneficiary IDs, both children's details,
                            merge type, cycles compared, treated cycles, counted twice per cycle
        Duplicates          one row per flagged treatment record (Type 1 / 2 / 3), with the kept child

How to run
  pip install pandas numpy python-calamine xlsxwriter psutil
  python run_dne_dedup.py
  Settings are just below. A quick test on one LGA: TEST_LGA = "Toto".
  The first run reads the zip (about 2 min) and keeps a copy of each part in work/; a re-run skips that.

Contains child names: internal use only.
"""
import glob
import os
import pickle
import re
import sys
import time
import zipfile

import numpy as np
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))

# ============================== SETTINGS ==============================
STATE = "Nasarawa"
INPUT_ZIP = os.path.join(HERE, "data", "Nasarawa_CHILDREN_TREATED_20261208_090513.zip")
TEAM_CSV = os.path.join(HERE, "data", "Nasarawa Cohort Data.csv")   # "" = no Cross-check sheet
CYCLES = ["01", "02", "03", "04", "05"]
TEST_LGA = ""                         # "" = all LGAs; e.g. "Toto" = quick test on one LGA
FULL_NAME_AND_GENDER = True           # True = D&E v2 key (given + family name, gender must match)
                                      # False = D&E v1 key (the 'Child Name' column, no gender)
OUT_DIR = os.path.join(HERE, "output")
WORK_DIR = os.path.join(HERE, "work", "dne")
MIN_FREE_MB = 600                     # stop cleanly if free RAM falls below this (0 = off)
# ======================================================================

OK = "ADMINISTRATION_SUCCESS"
READ = ["Individual ID", "Beneficiary Id", "LGA", "Ward", "Health Facility", "productName", "Cycle Index",
        "Administration Status", "Timestamp", "Client Reference ID", "Username", "Child Name", "Age",
        "Household Head Name", "Gender", "Given Name", "Family Name", "Date of Birth"]
CATS = ["LGA", "Ward", "Health Facility", "productName", "Cycle Index", "Administration Status", "Username", "Gender",
        "Date of Birth"]
T0 = time.time()


def log(*a):
    el = int(time.time() - T0)
    try:
        import psutil
        ram = f"  [python {psutil.Process().memory_info().rss // 2**20:,} MB, free {psutil.virtual_memory().available // 2**20:,} MB]"
    except ImportError:
        ram = ""
    print(f"[{time.strftime('%H:%M:%S')} +{el // 60}m{el % 60:02d}s]", *a, ram, flush=True)


def ram_guard():
    """Background check: stop the run cleanly before the PC runs out of RAM."""
    try:
        import psutil
    except ImportError:
        return
    if not MIN_FREE_MB:
        return
    import threading

    def watch():
        while True:
            free = psutil.virtual_memory().available // 2**20
            if free < MIN_FREE_MB:
                print(f"STOPPED: free RAM {free:,} MB is below {MIN_FREE_MB:,} MB. Close other apps and run again "
                      "(parts already read are kept in work/).", flush=True)
                os._exit(3)
            time.sleep(2)
    threading.Thread(target=watch, daemon=True).start()


def norm_text(s):
    return s.fillna("").astype(str).str.lower().str.split().str.join(" ")


def as_text(v):
    """Excel cell -> text ('12.0' -> '12'); blank -> ''."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


# ============================== STEP 1: read the extract ==============================
def read_extract():
    """Each CHILDREN_TREATED Excel file in the zip -> one small table of the columns used, saved in WORK_DIR.
    A re-run with the same zip reads these saved parts instead of the zip."""
    from python_calamine import CalamineWorkbook
    tag = f"{os.path.basename(INPUT_ZIP)}|{os.path.getsize(INPUT_ZIP)}|{os.path.getmtime(INPUT_ZIP)}|{TEST_LGA}"
    os.makedirs(WORK_DIR, exist_ok=True)
    kf = os.path.join(WORK_DIR, "_input.txt")
    if not os.path.exists(kf) or open(kf, encoding="utf-8").read() != tag:
        for f in glob.glob(os.path.join(WORK_DIR, "*.pkl")):
            os.remove(f)
        open(kf, "w", encoding="utf-8").write(tag)
    with zipfile.ZipFile(INPUT_ZIP) as z:
        names = sorted(n for n in z.namelist()
                       if os.path.basename(n).upper().startswith("CHILDREN_TREATED") and n.lower().endswith(".xlsx"))
        if not names:
            sys.exit(f"No CHILDREN_TREATED_*.xlsx files in {INPUT_ZIP}")
        for n_, name in enumerate(names, start=1):
            out = os.path.join(WORK_DIR, re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.basename(name)) + ".pkl")
            if os.path.exists(out):
                continue
            tmp = os.path.join(WORK_DIR, "_part.xlsx")         # unzip one part to disk: less RAM than in memory
            with z.open(name) as src, open(tmp, "wb") as dst:
                while True:
                    b = src.read(1 << 22)
                    if not b:
                        break
                    dst.write(b)
            wb = CalamineWorkbook.from_path(tmp)
            frames = []
            for sheet in wb.sheet_names:
                it = wb.get_sheet_by_name(sheet).iter_rows()
                hdr = [str(h).strip() for h in next(it, [])]
                miss = [c for c in ["Individual ID", "Cycle Index", "Administration Status", "Timestamp", "Ward",
                                    "Child Name", "Household Head Name", "Age", "Username", "productName"] if c not in hdr]
                if miss:
                    sys.exit(f"{name} | {sheet}: columns missing: {', '.join(miss)}")
                idx = {c: hdr.index(c) for c in READ if c in hdr}
                cols = {c: [] for c in READ}
                i_id = idx["Individual ID"]
                i_lga = idx.get("LGA")
                for row in it:
                    if not row or row[i_id] in ("", None):
                        continue
                    if TEST_LGA and str(row[i_lga]) != TEST_LGA:
                        continue
                    for c in READ:
                        cols[c].append(row[idx[c]] if c in idx else None)
                frames.append(pd.DataFrame(cols))
            del wb
            os.remove(tmp)
            df = pd.concat(frames, ignore_index=True)
            df["Cycle Index"] = df["Cycle Index"].map(lambda v: str(int(float(v))).zfill(2) if v not in ("", None) else "")
            df["Age"] = pd.to_numeric(df["Age"], errors="coerce")
            df["Beneficiary Id"] = df["Beneficiary Id"].map(as_text)
            df["Date of Birth"] = df["Date of Birth"].map(as_text)
            for c in CATS:
                df[c] = df[c].astype(str).replace({"None": "", "nan": ""}).astype("category")
            with open(out + ".tmp", "wb") as fh:
                pickle.dump(df, fh, protocol=pickle.HIGHEST_PROTOCOL)
            os.replace(out + ".tmp", out)
            log(f"  read part {n_}/{len(names)} {os.path.basename(name)}: {len(df):,} rows")
    return [os.path.join(WORK_DIR, re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.basename(n)) + ".pkl") for n in names]


# ============================== STEP 2: treated rows ==============================
def load_treated(parts):
    keep_parts, n_read, n_other = [], 0, 0
    for p in parts:
        x = pickle.load(open(p, "rb"))
        n_read += len(x)
        keep = x["Cycle Index"].astype(str).isin(CYCLES)
        n_other += int((~keep).sum())
        keep_parts.append(x[keep & (x["Administration Status"].astype(str) == OK)])
    df = pd.concat(keep_parts, ignore_index=True)
    del keep_parts
    for c in CATS:
        df[c] = df[c].astype(str).astype("category")
    n = len(df)
    df = df.drop_duplicates(["Client Reference ID", "Individual ID", "productName", "Administration Status", "Cycle Index"])
    stats = {"rows read": n_read, "rows in other cycles (left out)": n_other, "repeated rows (removed)": n - len(df)}
    df["Cycle Index"] = df["Cycle Index"].astype(str)
    df["ts"] = pd.to_datetime(df["Timestamp"], errors="coerce", utc=True)
    pr = df["productName"].astype(str)
    df["family"] = np.where(pr.str.contains("VAS"), "VAS", np.where(pr.str.startswith("SPAQ"), "SPAQ", "Other"))
    log(f"  {stats}; treated records kept {len(df):,}")
    return df.reset_index(drop=True), stats


# ============================== STEP 3: D&E types (per cycle) ==============================
def dne_types(d):
    d = d.copy()
    if FULL_NAME_AND_GENDER:
        full = (norm_text(d["Given Name"]) + " " + norm_text(d["Family Name"])).str.strip()
        d["child_n"] = full.where(full.ne(""), norm_text(d["Child Name"]))
    else:
        d["child_n"] = norm_text(d["Child Name"])
    d["head_n"] = norm_text(d["Household Head Name"])
    age = d["Age"].map(lambda v: "" if pd.isna(v) else str(int(v)) if float(v).is_integer() else str(v))
    d["key"] = d["Ward"].astype(str).str.lower().str.strip() + "|" + d["child_n"] + "|" + d["head_n"] + "|" + age
    if FULL_NAME_AND_GENDER:
        d["key"] = d["key"] + "|" + d["Gender"].astype(str).str.upper().str.strip()
    d["user"] = d["Username"].astype(str).str.lower().str.strip()
    # Type 1: same ID, same product family, more than one record in the cycle
    g = d.groupby(["Individual ID", "family"], observed=True)["user"]
    cnt, users = g.transform("size"), g.transform("nunique")
    d["T1"] = np.where(cnt > 1, np.where(users == 1, "same CDD", "different CDD"), "")
    # Type 2 / 3: another ID with the same key (same CDD / different CDD)
    valid = d["child_n"].ne("")
    t = d.loc[valid, ["key", "Individual ID", "user"]].drop_duplicates()
    n_k = t.groupby("key").size()
    n_ku = t.groupby(["key", "user"]).size().to_dict()
    n_ki = t.groupby(["key", "Individual ID"]).size().to_dict()
    v = d.loc[valid, ["key", "Individual ID", "user"]]
    k_ = v["key"].map(n_k).to_numpy()
    ku = np.array([n_ku[x] for x in zip(v["key"], v["user"])])
    ki = np.array([n_ki[x] for x in zip(v["key"], v["Individual ID"])])
    d["T2"], d["T3"] = False, False
    d.loc[valid, "T2"] = ku - 1 > 0                       # another ID, same key, same CDD
    d.loc[valid, "T3"] = (k_ - ku - ki + 1) > 0           # another ID, same key, different CDD
    d["any"] = (d["T1"] != "") | d["T2"] | d["T3"]
    return d


# ============================== STEP 4: merge IDs with the same key ==============================
def merge_map(typed):
    """IDs that share a key in any cycle = one child. Kept = first dosed (earliest treatment time), tie -> smaller ID."""
    parent = {}

    def find(x):
        parent.setdefault(x, x)
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for _, ids in typed[typed["child_n"] != ""].groupby("key")["Individual ID"]:
        u = pd.unique(ids)
        if len(u) > 1:
            r0 = find(u[0])
            for x in u[1:]:
                rx = find(x)
                if rx != r0:
                    parent[rx] = r0
    first = typed.groupby("Individual ID")["ts"].min()
    far = pd.Timestamp.max.tz_localize("UTC")
    groups = {}
    for x in list(parent):
        groups.setdefault(find(x), []).append(x)
    out = {}
    for m in groups.values():
        keep = min(m, key=lambda i: (first.get(i) if pd.notna(first.get(i, pd.NaT)) else far, i))
        for i in m:
            out[i] = keep
    return out


# ============================== STEP 5: cohort ==============================
def cohort_table(typed, id_col, lga_of):
    h = pd.crosstab(typed[id_col], typed["Cycle Index"]).reindex(columns=CYCLES, fill_value=0) > 0
    h["LGA"] = h.index.map(lga_of).fillna("")
    h["first"] = np.select([h[c] for c in CYCLES], list(range(1, len(CYCLES) + 1)), default=0)
    rows = []
    for lga, g in list(h.groupby("LGA")) + [("Total", h)]:
        r = {"LGA": lga}
        chain = g[CYCLES[0]].copy()
        r["C1"] = int(chain.sum())
        for k in range(2, len(CYCLES) + 1):
            chain = chain & g[CYCLES[k - 1]]
            r[f"C1..{k}"] = int(chain.sum())
            r[f"new{k}"] = int((g["first"] == k).sum())
        rows.append(r)
    return pd.DataFrame(rows)


# ============================== STEP 6: details of both children ==============================
def first_visit_details(parts, want):
    """For the IDs in want: first visit (any status, earliest Timestamp) details + every Beneficiary ID per cycle."""
    use = ["Individual ID", "Beneficiary Id", "Cycle Index", "Timestamp", "LGA", "Ward", "Username", "Child Name",
           "Gender", "Date of Birth", "Household Head Name", "Age"]
    got = []
    for n_, p in enumerate(parts):
        x = pickle.load(open(p, "rb"))
        x = x.loc[x["Individual ID"].isin(want), use].copy()
        x["_ord"] = n_ * 10**8 + np.arange(len(x))
        for c in x.columns:
            if isinstance(x[c].dtype, pd.CategoricalDtype):
                x[c] = x[c].astype(str)
        got.append(x)
    X = pd.concat(got, ignore_index=True)
    X["ts"] = pd.to_datetime(X["Timestamp"], errors="coerce", utc=True)
    F = X.sort_values(["ts", "_ord"], kind="stable").drop_duplicates("Individual ID").set_index("Individual ID")
    B = X.loc[X["Beneficiary Id"] != "", ["Individual ID", "Cycle Index", "Beneficiary Id"]].drop_duplicates()
    by_cyc = {(i, c): b for i, c, b in zip(B["Individual ID"], B["Cycle Index"], B["Beneficiary Id"])}
    allb = B.sort_values("Cycle Index", kind="stable").groupby("Individual ID")["Beneficiary Id"] \
        .agg(lambda s: "; ".join(dict.fromkeys(s))).to_dict()
    return F, by_cyc, allb


def compute(parts):
    log("STEP 2/6  keep treated rows (ADMINISTRATION_SUCCESS) and drop repeated rows")
    dose, stats = load_treated(parts)
    log("STEP 3/6  flag duplicates per cycle (Type 1 / 2 / 3)")
    typed = pd.concat([dne_types(dose[dose["Cycle Index"] == c]) for c in CYCLES], ignore_index=True)
    del dose
    summ = []
    for c in CYCLES:
        d = typed[typed["Cycle Index"] == c]
        summ.append({"t1": int((d["T1"] != "").sum()), "t2": int(d["T2"].sum()), "t3": int(d["T3"].sum()),
                     "doses": len(d)})
        log(f"  cycle {c}: Type 1 {summ[-1]['t1']:,}, Type 2 {summ[-1]['t2']:,}, Type 3 {summ[-1]['t3']:,} records")

    log("STEP 4/6  merge IDs that share a child key; kept = first dosed")
    last = typed.sort_values("ts").drop_duplicates("Individual ID", keep="last").set_index("Individual ID")
    lga_of = last["LGA"].astype(str)                  # LGA of an ID = LGA of its last treatment (for the cohort)
    del last
    mm = merge_map(typed)
    typed["kept"] = typed["Individual ID"].map(lambda i: mm.get(i, i))

    log("STEP 5/6  cohort with and without duplicates")
    before = cohort_table(typed, "Individual ID", lga_of)
    after = cohort_table(typed, "kept", lga_of).set_index("LGA").reindex(before["LGA"]).reset_index()
    log(f"  with duplicates   : {before.iloc[-1].to_dict()}")
    log(f"  without duplicates: {after.iloc[-1].to_dict()}")
    for c, s in zip(CYCLES, summ):
        d = typed[typed["Cycle Index"] == c]
        s["flagged"] = int(d["any"].sum())
        s["kids_with"] = int(d["Individual ID"].nunique())
        s["kids_without"] = int(d["kept"].nunique())

    log("STEP 6/6  merged IDs and duplicate records, with both children's details")
    treated = {c: set(typed.loc[typed["Cycle Index"] == c, "Individual ID"]) for c in CYCLES}
    first_ts = typed.groupby("Individual ID")["ts"].min()
    far = pd.Timestamp.max.tz_localize("UTC")
    groups = {}
    for i, k in mm.items():
        groups.setdefault(k, set()).add(i)
    # counted twice in cycle c = another ID of the same child (kept first, then earlier) was also treated in c
    twice = {}
    for k, mem in groups.items():
        order = sorted(mem, key=lambda i: (i != k, first_ts.get(i) if pd.notna(first_ts.get(i, pd.NaT)) else far, i))
        for c in CYCLES:
            t = [i for i in order if i in treated[c]]
            for i in t[1:]:
                twice[(i, c)] = 1
    fl = typed[typed["any"]].copy()
    t23 = fl.groupby("Individual ID").agg(t2=("T2", "any"), t3=("T3", "any"))
    want = set(mm) | set(fl["Individual ID"]) | set(fl["kept"])
    F, by_cyc, allb = first_visit_details(parts, want)
    log(f"  details found for {F.index.isin(list(want)).sum():,} of {len(want):,} IDs")

    def fact(i, col):
        if i not in F.index:
            return ""
        v = F.at[i, col]
        return "" if v is None or (isinstance(v, float) and np.isnan(v)) or v in ("None", "nan") else v

    def merge_type(i):
        t2 = bool(t23["t2"].get(i, False)) if i in t23.index else False
        t3 = bool(t23["t3"].get(i, False)) if i in t23.index else False
        return ("Type 2 + Type 3" if t2 and t3 else "Type 2 (same CDD)" if t2 else "Type 3 (different CDD)" if t3
                else "Matched across cycles only")

    n = len(CYCLES)
    mrows = []
    for i, k in sorted(mm.items(), key=lambda x: (str(lga_of.get(x[1], "")), x[1], x[0])):
        if i == k:
            continue
        a = {j for j, c in enumerate(CYCLES, start=1) if i in treated[c]}
        b = {j for j, c in enumerate(CYCLES, start=1) if k in treated[c]}
        r = {"Merged ID": i, "Ben dup": allb.get(i, ""), "Kept ID": k, "Ben kept": allb.get(k, ""),
             "Merge type": merge_type(i),
             "Cycles compared": "Same cycles" if a == b else "Some cycles overlap" if a & b else "No overlap (split history)"}
        for lab, col in (("LGA", "LGA"), ("Ward", "Ward"), ("CDD", "Username"), ("Child", "Child Name"),
                         ("Gender", "Gender"), ("DOB", "Date of Birth"), ("Head", "Household Head Name"), ("Age", "Age")):
            r[f"{lab} dup"], r[f"{lab} kept"] = fact(i, col), fact(k, col)
        for j in range(1, n + 1):
            r[f"Treated C{j}"] = "Yes" if j in a else "No"
        r["Treated kept"] = ", ".join(str(j) for j in sorted(b))
        r["Adds cycles"] = "Yes" if a - b else "No"
        for j, c in enumerate(CYCLES, start=1):
            r[f"Twice C{j}"] = twice.get((i, c), 0)
        mrows.append(r)
    md = pd.DataFrame(mrows)
    # checks: per cycle, 'counted twice' sums = drop in children treated; every Type 2/3 ID is in a merged group
    for j, (c, s) in enumerate(zip(CYCLES, summ), start=1):
        assert int(md[f"Twice C{j}"].sum()) == s["kids_with"] - s["kids_without"], f"cycle {c}: counted-twice check"
    gsize = pd.Series(mm).value_counts()
    bad = [i for i in t23.index[t23["t2"] | t23["t3"]] if gsize.get(mm.get(i, i), 1) < 2]
    assert not bad, f"{len(bad)} Type 2/3 IDs are not in a merged group"
    log(f"  merged IDs {len(md):,} in {int((gsize > 1).sum()):,} groups; checks OK (counted-twice sums, Type 2/3 grouped)")

    fl["Cycle"] = fl["Cycle Index"].astype(int)
    fl["Type"] = [", ".join(p for p, on in (("Type 1", a != ""), ("Type 2", b), ("Type 3", c)) if on)
                  for a, b, c in zip(fl["T1"], fl["T2"], fl["T3"])]
    fl = fl.sort_values(["LGA", "Ward", "key", "Cycle"], key=lambda s: s.astype(str))
    cyc = fl["Cycle Index"].astype(str)
    dup = pd.DataFrame({
        "Type": fl["Type"].to_numpy(), "LGA": fl["LGA"].astype(str).to_numpy(),
        "Ward dup": fl["Ward"].astype(str).to_numpy(), "Ward kept": [fact(k, "Ward") for k in fl["kept"]],
        "CDD dup": fl["Username"].astype(str).to_numpy(), "CDD kept": [fact(k, "Username") for k in fl["kept"]],
        "Child dup": fl["Child Name"].to_numpy(), "Child kept": [fact(k, "Child Name") for k in fl["kept"]],
        "Gender dup": fl["Gender"].astype(str).to_numpy(), "Gender kept": [fact(k, "Gender") for k in fl["kept"]],
        "DOB dup": fl["Date of Birth"].astype(str).to_numpy(), "DOB kept": [fact(k, "Date of Birth") for k in fl["kept"]],
        "Head dup": fl["Household Head Name"].to_numpy(), "Head kept": [fact(k, "Household Head Name") for k in fl["kept"]],
        "Age dup": fl["Age"].to_numpy(), "Age kept": [fact(k, "Age") for k in fl["kept"]],
        "Cycle": fl["Cycle"].to_numpy(),
        "ID": fl["Individual ID"].to_numpy(),
        "Ben": [by_cyc.get((i, c)) or allb.get(i, "") for i, c in zip(fl["Individual ID"], cyc)],
        "Kept ID": fl["kept"].to_numpy(),
        "Ben kept": [by_cyc.get((k, c)) or allb.get(k, "") for k, c in zip(fl["kept"], cyc)],
    })
    return dict(stats=stats, summ=summ, before=before, after=after, merged_df=md, dup_df=dup,
                groups=int((gsize > 1).sum()))


# ============================== write the workbook ==============================
MERGED_COLS = [("Merged ID", "Merged ID (duplicate)", 38), ("Ben dup", "Beneficiary ID (duplicate)", 16),
               ("Kept ID", "Kept ID (first dosed = earliest treatment time)", 38), ("Ben kept", "Beneficiary ID (kept)", 16),
               ("Merge type", "Merge type", 24), ("Cycles compared", "Cycles compared (duplicate vs kept)", 24)] + \
              [(f"{k} {w}", f"{h} ({'duplicate' if w == 'dup' else 'kept'})", wd)
               for k, h, wd in (("LGA", "LGA", 14), ("Ward", "Ward", 18), ("CDD", "CDD", 22), ("Child", "Child", 20),
                                ("Gender", "Gender", 10), ("DOB", "Date of birth", 12), ("Head", "Head", 20),
                                ("Age", "Age in months", 9))
               for w in ("dup", "kept")] + \
              [(f"Treated C{k}", f"Treated in Cycle {k}", 10) for k in range(1, len(CYCLES) + 1)] + \
              [("Treated kept", "Treated cycles (kept)", 12), ("Adds cycles", "Adds a cycle to the kept child", 12)] + \
              [(f"Twice C{k}", f"Counted twice in Cycle {k} (1 = yes)", 11) for k in range(1, len(CYCLES) + 1)]
DUP_COLS = [("Type", "Type", 16), ("LGA", "LGA", 14)] + \
           [(f"{k} {w}", f"{h} ({'duplicate' if w == 'dup' else 'kept'})", wd)
            for k, h, wd in (("Ward", "Ward", 18), ("CDD", "CDD", 22), ("Child", "Child", 20), ("Gender", "Gender", 10),
                             ("DOB", "Date of birth", 12), ("Head", "Head", 20), ("Age", "Age in months", 9))
            for w in ("dup", "kept")] + \
           [("Cycle", "Cycle", 7), ("ID", "ID", 38), ("Ben", "Beneficiary ID", 16), ("Kept ID", "Kept ID", 38),
            ("Ben kept", "Beneficiary ID (kept)", 16)]
TEXT_COLS = {"Ben dup", "Ben kept", "Ben", "DOB dup", "DOB kept", "Treated kept"}   # stay text (12-digit IDs)


def lga_key(s):
    return re.sub(r"[^a-z]", "", str(s).lower())


def write(R, out):
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name as col
    N = len(CYCLES)
    wb = xlsxwriter.Workbook(out, {"strings_to_formulas": False, "strings_to_urls": False, "nan_inf_to_errors": True,
                                   "constant_memory": True})           # rows written top to bottom: low RAM
    f = wb.add_format
    NAVY = "#273A80"
    hdr = f({"bold": True, "bg_color": NAVY, "font_color": "white", "border": 1, "align": "center", "valign": "vcenter",
             "text_wrap": True})
    sub = f({"italic": True, "font_color": "#5B6377", "font_size": 8, "text_wrap": True, "border": 1, "align": "center",
             "bg_color": "#EDEDED"})
    num = f({"num_format": "#,##0", "border": 1})
    pct = f({"num_format": "0.0%", "border": 1})
    chg = f({"num_format": "+#,##0;-#,##0;0", "border": 1})
    chgp = f({"num_format": "+0.0%;-0.0%;0.0%", "border": 1, "bold": True, "bg_color": "#FDE9D9"})
    txt = f({"border": 1})
    tt = f({"bold": True, "border": 1, "bg_color": "#F3F7FA"})
    tn = f({"bold": True, "num_format": "#,##0", "border": 1, "bg_color": "#F3F7FA"})
    tp = f({"bold": True, "num_format": "0.0%", "border": 1, "bg_color": "#F3F7FA"})
    tc = f({"bold": True, "num_format": "+#,##0;-#,##0;0", "border": 1, "bg_color": "#F3F7FA"})
    title = f({"bold": True, "font_size": 14, "font_color": NAVY})
    small = f({"italic": True, "font_color": "#5B6377"})
    S, md, dup = R["summ"], R["merged_df"], R["dup_df"]

    def share(a, b):
        return a / b if b else 0

    def lab(k):
        return "Cycle 1" if k == 1 else ("All %d cycles" % N if k == N else "Cycles " + ", ".join(str(i) for i in range(1, k)) + f" & {k}")

    def cycles_txt(k):
        return "1" if k == 1 else ("1 & 2" if k == 2 else ", ".join(str(i) for i in range(1, k)) + " & " + str(k))

    impact = wb.add_worksheet("Impact")

    def cohort(name, tbl):
        ws = wb.add_worksheet(name)
        heads = [("LGA", "LGA"), ("Cycle 1 children (treated in Cycle 1)", "New Ben Cycle-1")]
        cnt, pc, new, miss = {1: 1}, {}, {}, {}
        c = 2
        for k in range(2, N + 1):
            prev = "Cycle-1" if k == 2 else ("Cycle-1 & 2" if k == 3 else "Cycle-" + "&".join(str(i) for i in range(1, k)))
            Cc = col(c + 1)
            heads += [(f"New in Cycle {k} (first treated in Cycle {k})", f"New Ben Cycle-{k}"),
                      (f"Treated in Cycles {cycles_txt(k)}", "Cohort for Cycle -" + "&".join(str(i) for i in range(1, k + 1))),
                      (f"Missed by Cycle {k} (= B - {Cc})", f"In Cycle{k}: Missed Benf form  {prev}"),
                      (f"% treated in Cycles {cycles_txt(k)} (= {Cc} / B)",
                       "Cohort for Cycle -" + "&".join(str(i) for i in range(1, k + 1)) + " (%)")]
            new[k], cnt[k], miss[k], pc[k] = c, c + 1, c + 2, c + 3
            c += 4
        ws.set_column(0, 0, 18)
        ws.set_column(1, len(heads), 14)
        ws.freeze_panes(2, 1)
        ws.set_row(0, 48)
        ws.set_row(1, 24)
        for j, (h, s) in enumerate(heads):
            ws.write_string(0, j, h, hdr)
        for j, (h, s) in enumerate(heads):
            ws.write_string(1, j, s, sub)
        rows = tbl[tbl["LGA"] != "Total"].reset_index(drop=True)
        first = 3
        for i, r in rows.iterrows():
            x = first + i
            ws.write_string(x - 1, 0, str(r["LGA"]), txt)
            ws.write_number(x - 1, 1, int(r["C1"]), num)
            for k in range(2, N + 1):
                C_ = col(cnt[k])
                ws.write_number(x - 1, new[k], int(r[f"new{k}"]), num)
                ws.write_number(x - 1, cnt[k], int(r[f"C1..{k}"]), num)
                ws.write_formula(x - 1, miss[k], f"=B{x}-{C_}{x}", num, int(r["C1"]) - int(r[f"C1..{k}"]))
                ws.write_formula(x - 1, pc[k], f"=IFERROR({C_}{x}/B{x},0)", pct, share(r[f"C1..{k}"], r["C1"]))
        t = first + len(rows)
        last = t - 1
        tot = tbl[tbl["LGA"] == "Total"].iloc[0]
        ws.write_string(t - 1, 0, STATE, tt)
        ws.write_formula(t - 1, 1, f"=SUM(B{first}:B{last})", tn, int(tot["C1"]))
        for k in range(2, N + 1):
            for cc_, v in ((new[k], tot[f"new{k}"]), (cnt[k], tot[f"C1..{k}"])):
                L = col(cc_)
                ws.write_formula(t - 1, cc_, f"=SUM({L}{first}:{L}{last})", tn, int(v))
            C_ = col(cnt[k])
            ws.write_formula(t - 1, miss[k], f"=B{t}-{C_}{t}", tn, int(tot["C1"]) - int(tot[f"C1..{k}"]))
            ws.write_formula(t - 1, pc[k], f"=IFERROR({C_}{t}/B{t},0)", tp, share(tot[f"C1..{k}"], tot["C1"]))
        ws.write_string(t + 1, 0, "Grey row = matching column name in the team cohort CSV. % = share of Cycle 1 children.", small)
        return t, cnt, pc

    t1, cc, pcs = cohort("With duplicates", R["before"])
    t2, _, _ = cohort("Without duplicates", R["after"])
    b_tot, a_tot = R["before"].iloc[-1], R["after"].iloc[-1]

    # ---------------- Impact (first sheet)
    ws = impact
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 40)
    ws.set_column(1, N + 3, 15)
    m_ = [k for k, _, _ in MERGED_COLS]
    d_ = [k for k, _, _ in DUP_COLS]
    CY = col(d_.index("Cycle"))
    AD = col(m_.index("Adds cycles"))
    ws.write_string(0, 0, f"{STATE} SMC - cohort before and after merging duplicates (D&E method)", title)
    for j, h in enumerate(["", "With duplicates", "Without duplicates", "Change"]):
        if h:
            ws.write_string(2, j, h, hdr)
    items = [(f"Treated in {lab(k)}", col(cc[k]), False, k) for k in range(1, N + 1)] + \
            [(f"% treated in {lab(k)}", col(pcs[k]), True, k) for k in range(2, N + 1)]
    r = 3
    for name, L, pp, k in items:
        key = "C1" if k == 1 else f"C1..{k}"
        vb = share(b_tot[key], b_tot["C1"]) if pp else int(b_tot[key])
        va = share(a_tot[key], a_tot["C1"]) if pp else int(a_tot[key])
        ws.write_string(r, 0, name, txt)
        ws.write_formula(r, 1, f"='With duplicates'!{L}{t1}", pct if pp else num, vb)
        ws.write_formula(r, 2, f"='Without duplicates'!{L}{t2}", pct if pp else num, va)
        ws.write_formula(r, 3, f"=C{r + 1}-B{r + 1}", chgp if pp else chg, va - vb)
        r += 1
    r += 1
    for j, h in enumerate(["Duplicate type (treatment records)"] + [f"Cycle {k}" for k in range(1, N + 1)] + ["Total"]):
        ws.write_string(r, j, h, hdr)
    for name, k in (("Type 1 - same ID dosed again (no merge)", "t1"), ("Type 2 - same CDD, new ID", "t2"),
                    ("Type 3 - different CDD, new ID", "t3")):
        r += 1
        ws.write_string(r, 0, name, txt)
        for j, s in enumerate(S, start=1):
            ws.write_number(r, j, s[k], num)
        ws.write_formula(r, N + 1, f"=SUM(B{r + 1}:{col(N)}{r + 1})", num, sum(s[k] for s in S))
    r += 2
    heads = ["Cycle", "Treatment records", "Flagged records (any type) - rows of this cycle in 'Duplicates'",
             "Children treated - with duplicates", "Children treated - without duplicates",
             "IDs merged in this cycle (= D - E) - sum of 'Counted twice' in 'Merged IDs'",
             "Cohort up to this cycle - with duplicates", "Cohort up to this cycle - without duplicates",
             "Cohort change (= H - G)"]
    ws.set_row(r, 60)
    for j, h in enumerate(heads):
        ws.write_string(r, j, h, hdr)
    top = r + 2
    for k, s in enumerate(S, start=1):
        r += 1
        x = r + 1
        L = col(cc[k])
        key = "C1" if k == 1 else f"C1..{k}"
        TW = col(m_.index(f"Twice C{k}"))
        ws.write_string(r, 0, f"Cycle {k}", txt)
        ws.write_number(r, 1, s["doses"], num)
        ws.write_formula(r, 2, f"=COUNTIF(Duplicates!{CY}:{CY},{k})", num, s["flagged"])
        ws.write_number(r, 3, s["kids_with"], num)
        ws.write_number(r, 4, s["kids_without"], num)
        ws.write_formula(r, 5, f"=SUM('Merged IDs'!{TW}:{TW})", num, s["kids_with"] - s["kids_without"])
        ws.write_formula(r, 6, f"='With duplicates'!{L}{t1}", num, int(b_tot[key]))
        ws.write_formula(r, 7, f"='Without duplicates'!{L}{t2}", num, int(a_tot[key]))
        ws.write_formula(r, 8, f"=H{x}-G{x}", chg, int(a_tot[key]) - int(b_tot[key]))
    r += 1
    ws.write_string(r, 0, "Sum of all cycles", tt)
    ws.write_formula(r, 1, f"=SUM(B{top}:B{r})", tn, sum(s["doses"] for s in S))
    ws.write_formula(r, 2, f"=SUM(C{top}:C{r})", tn, sum(s["flagged"] for s in S))
    ws.write_formula(r, 5, f"=SUM(F{top}:F{r})", tn, sum(s["kids_with"] - s["kids_without"] for s in S))
    r += 1
    ws.write_string(r, 0, "Different IDs merged (each ID once)", tt)
    ws.write_formula(r, 5, "=COUNTA('Merged IDs'!A:A)-1", tn, len(md))
    r += 1
    adds = int((md["Adds cycles"] == "Yes").sum()) if len(md) else 0
    ws.write_string(r, 0, "  of which add a cycle to the kept child", txt)
    ws.write_formula(r, 5, f"=COUNTIF('Merged IDs'!{AD}:{AD},\"Yes\")", num, adds)
    ws.write_string(r, 6, "<- these can raise the multi-cycle rows; the rest only remove a double count", small)
    r += 2
    ws.write_string(r, 0, "Cohort up to Cycle k = children treated in Cycle 1 AND every cycle up to k.", small)
    key_txt = ("ward + full child name + head name + age + gender" if FULL_NAME_AND_GENDER
               else "ward + child name + head name + age")
    ws.write_string(r + 1, 0, f"Same child = same {key_txt}. Kept ID = the ID dosed first; ties -> smaller ID.", small)
    ws.write_string(r + 2, 0, "Type 1 (same ID repeated) is one child, so it is never merged.", small)

    # ---------------- Cross-check (team cohort CSV)
    if TEAM_CSV and os.path.exists(TEAM_CSV):
        team = pd.read_csv(TEAM_CSV, encoding="utf-8-sig", thousands=",")
        tm = team.assign(k=team["LGA"].map(lga_key)).set_index("k")
        team_cols = {1: "New Ben Cycle-1"}
        for k in range(2, N + 1):
            team_cols[k] = "Cohort for Cycle -" + "&".join(str(i) for i in range(1, k + 1))
        w = wb.add_worksheet("Cross-check")
        heads = ["LGA"]
        for k in range(1, N + 1):
            heads += [f"{lab(k)} - ours", f"{lab(k)} - team", "diff"]
        w.set_column(0, 0, 18)
        w.set_column(1, len(heads), 12)
        w.freeze_panes(1, 1)
        for j, h in enumerate(heads):
            w.write_string(0, j, h, hdr)
        lgas = [l for l in R["before"]["LGA"] if l != "Total"]
        bt = R["before"].set_index("LGA")
        sums = [0] * len(heads)
        for i, lga in enumerate(lgas):
            x = i + 2
            w.write_string(x - 1, 0, lga, txt)
            k_ = lga_key(lga)
            for k in range(1, N + 1):
                o, t, d = 1 + 3 * (k - 1), 2 + 3 * (k - 1), 3 + 3 * (k - 1)
                ov = int(bt.at[lga, "C1" if k == 1 else f"C1..{k}"])
                w.write_formula(x - 1, o, f"='With duplicates'!{col(cc[k])}{x + 1}", num, ov)
                sums[o] += ov
                tv = int(tm.at[k_, team_cols[k]]) if (k_ in tm.index and team_cols[k] in tm.columns) else None
                if tv is not None:
                    w.write_number(x - 1, t, tv, num)
                    sums[t] += tv
                w.write_formula(x - 1, d, f'=IFERROR({col(o)}{x}-{col(t)}{x},"")', chg, ov - tv if tv is not None else "")
                sums[d] += ov - tv if tv is not None else 0
        x = len(lgas) + 2
        w.write_string(x - 1, 0, STATE, tt)
        for c_ in range(1, len(heads)):
            L = col(c_)
            w.write_formula(x - 1, c_, f"=SUM({L}2:{L}{len(lgas) + 1})", tc if c_ % 3 == 0 else tn, sums[c_])
        w.write_string(x + 1, 0, f"ours = 'With duplicates'; team = {os.path.basename(TEAM_CSV)}; diff = ours - team", small)

    # ---------------- Merged IDs + Duplicates (row by row)
    def table(name, cols, df):
        w = wb.add_worksheet(name)
        src = [k for k, _, _ in cols]
        for j, (_, _, wd) in enumerate(cols):
            w.set_column(j, j, wd)
        w.freeze_panes(1, 1)
        w.set_row(0, 45)
        for j, (_, h, _) in enumerate(cols):
            w.write_string(0, j, h, hdr)
        for i, row in enumerate(df[src].itertuples(index=False, name=None), start=1):
            for j, v in enumerate(row):
                if v is None or v == "" or (isinstance(v, float) and np.isnan(v)):
                    continue
                if isinstance(v, (int, float, np.integer, np.floating)) and src[j] not in TEXT_COLS:
                    w.write_number(i, j, float(v))
                else:
                    w.write_string(i, j, str(v))
        w.autofilter(0, 0, max(len(df), 1), len(cols) - 1)
        return w

    table("Merged IDs", MERGED_COLS, md)
    if len(dup) > 1_048_000:
        sys.exit("More than 1,048,000 duplicate records: split the Duplicates sheet (Excel row limit).")
    table("Duplicates", DUP_COLS, dup)
    impact.activate()
    wb.close()
    log(f"saved {out}")



def resolve_input():
    """INPUT_ZIP if it exists, else the newest <STATE>_CHILDREN_TREATED*.zip in data/ (a renamed zip still works)."""
    global INPUT_ZIP
    if not os.path.exists(INPUT_ZIP):
        found = sorted(glob.glob(os.path.join(HERE, "data", f"{STATE}_CHILDREN_TREATED*.zip")), key=os.path.getmtime)
        if not found:
            sys.exit(f"Input not found: {INPUT_ZIP} (and no {STATE}_CHILDREN_TREATED*.zip in data/)")
        INPUT_ZIP = found[-1]

# ============================== main ==============================
def main():
    ram_guard()
    os.makedirs(OUT_DIR, exist_ok=True)
    resolve_input()
    log(f"STEP 1/6  read the extract: {INPUT_ZIP}" + (f" (LGA {TEST_LGA} only)" if TEST_LGA else ""))
    parts = read_extract()
    R = compute(parts)
    name = f"{STATE}_DnE_Cohort" + (f"_TEST_{TEST_LGA}" if TEST_LGA else "") + ".xlsx"
    write(R, os.path.join(OUT_DIR, name))
    b, a = R["before"].iloc[-1], R["after"].iloc[-1]
    k = f"C1..{len(CYCLES)}"
    log(f"DONE in {(time.time() - T0) / 60:.1f} min. Cohort all {len(CYCLES)} cycles: with duplicates "
        f"{b[k] / b['C1']:.2%} -> without {a[k] / a['C1']:.2%}; merged IDs {len(R['merged_df']):,}")


if __name__ == "__main__":
    main()
