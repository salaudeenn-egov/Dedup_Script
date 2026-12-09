"""
PES UNIVERSITY DUPLICATE CHECK + COHORT  (one script, start to end)
==================================================================
What it does, in plain words
  1. Reads the children-treated extract (the zip in data/), every cycle.
  2. Runs the PES University dedup method (egovernments/pes-university-projects, branch dedup-engine-sarayu)
     per cycle, on one record per child ID (first treated visit in that cycle). The PES maths is in the
     PES MATHS section below, copied from the checked port: same weights, limits and rules.
        Which children are compared: same cycle AND one of (1) ward + birth year + gender, (2) ward + name sound,
          (3) ward + first word of head name + gender, (4) name sound + birth year + gender.
          A look-alike group bigger than 60 children is skipped (PES rule). Different gender = never the same child.
        Score 0-100%: first name 34 points (spelling, typing slips, sound), household head 26, birth date 18,
          GPS 14 (full at 0 m, none at 500 m), other names 8. Empty fields: their points go to the others.
        82% or more = Duplicate (merged). 62% to 82% = Check by hand (NOT merged).
        Sibling guard: within 50 m + same head + different first name -> never Duplicate (Check by hand).
     Our data in PES fields: given name = first word of child name, family name = the other words,
     father = household head, birth date = visit month minus age in months, area = LGA + ward.
  3. IDs joined by a Duplicate count as one child. Kept ID = the ID treated first (earliest timestamp).
  4. Counts the cohort (children treated in Cycle 1 AND every later cycle) with and without duplicates.
  5. Writes output/<STATE>_PES_Cohort.xlsx:
        Impact                       cohort before / after, what PES found per cycle, cycle by cycle
        With duplicates              per-LGA cohort, every ID counted
        Without duplicates           per-LGA cohort, merged IDs counted as one child
        Duplicates found             one row per merged ID: both IDs + Beneficiary IDs, both children's details,
                                     PES score, reason, treated cycles, counted twice per cycle
        Protected siblings (82%+)    scored 82%+ but kept apart by the sibling guard (NOT merged)
        Check by hand (62-82%)       random examples per LGA and score band (NOT merged)
        How to read this
     plus output/<STATE>_PES_Check_by_hand_full.csv (every Check-by-hand record).

How to run
  pip install pandas numpy python-calamine xlsxwriter psutil
  python run_pes_dedup.py
  Settings are just below. A quick test on one LGA: TEST_LGA = "Toto".
  The slowest of the three methods (string comparisons on millions of pairs, WORKERS processes in parallel).
  Each finished cycle is saved in work/; a re-run continues from there.

Contains child names: internal use only.
"""
import glob
import math
import os
import pickle
import re
import shutil
import sys
import time
import zipfile
from collections import defaultdict
from multiprocessing import Pool

import numpy as np
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))

# ============================== SETTINGS ==============================
STATE = "Nasarawa"
INPUT_ZIP = os.path.join(HERE, "data", "Nasarawa_CHILDREN_TREATED_DEDUP_20261208_090513.zip")
CYCLES = ["01", "02", "03", "04", "05"]
TEST_LGA = ""                         # "" = all LGAs; e.g. "Toto" = quick test on one LGA
WORKERS = 6                           # parallel processes for the name comparisons (fewer = less RAM, slower)
OUT_DIR = os.path.join(HERE, "output")
WORK_DIR = os.path.join(HERE, "work", "pes")
MIN_FREE_MB = 600                     # stop cleanly if free RAM falls below this (0 = off)
# ======================================================================

OK = "ADMINISTRATION_SUCCESS"

# ======================================================================================
# PES MATHS - copied from the checked PES port (duplicate_check_3_methods.py), unchanged
# ======================================================================================
# PES settings - copied from the PES University code (branch dedup-engine-sarayu). Do not change.
PES_WEIGHTS = [                       # (field, how it is compared, weight)
    ("given_name", "name_best", 0.16), ("given_name", "typing", 0.10), ("given_name", "sound", 0.08),
    ("father_name", "spelling", 0.16), ("father_name", "typing", 0.06), ("father_name", "sound", 0.04),
    ("family_name", "spelling", 0.08), ("birth_date", "date", 0.18),
]
PES_GPS_WEIGHT = 0.14                 # GPS: full points at 0 m, zero points at 500 m
PES_DUPLICATE = 0.82                  # 82% or more = duplicate
PES_CHECK = 0.62                      # 62% to 82% = check by hand
PES_MAX_GROUP = 60                    # PES does not compare look-alike groups bigger than this

def as_text(v):
    """A cell value as Excel shows it (24.0 -> '24', empty -> '')."""
    if v is None or (isinstance(v, float) and v != v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


# ============================================================================ STEP 2: PES - clean names
def clean_name(raw):
    """PES name cleaning: lower case, no accents/apostrophes, local spellings (Oumar = Umar), letters only."""
    t = as_text(raw).lower().strip()
    for a, b in zip("àáâãäåèéêëìíîïòóôõöùúûüñçýÿ", "aaaaaaeeeeiiiiooooouuuuncyy"):
        t = t.replace(a, b)
    for ap in ("'", "\u2019", "\u02bc", "`"):
        t = t.replace(ap, "")
    for a, b in (("ou", "u"), ("dj", "j"), ("kh", "k"), ("gh", "g"), ("ph", "f"), ("ei", "e"), ("ai", "e"), ("ey", "e")):
        t = t.replace(a, b)
    t = "".join(ch if ("a" <= ch <= "z" or ch == " ") else " " for ch in t)
    return " ".join(p for p in t.split(" ") if p)


# ============================================================================ STEP 3: PES - compare two names / dates / places
def jaro_winkler(a, b):
    """Spelling likeness 0..1 (letters in the same order, extra credit for the same start)."""
    if a == b:
        return 1.0 if a else 0.0
    if not a or not b:
        return 0.0
    window = max(max(len(a), len(b)) // 2 - 1, 0)
    used_a, used_b, m = [False] * len(a), [False] * len(b), 0
    for i, ch in enumerate(a):
        for j in range(max(0, i - window), min(len(b), i + window + 1)):
            if not used_b[j] and b[j] == ch:
                used_a[i] = used_b[j] = True
                m += 1
                break
    if m == 0:
        return 0.0
    t, k = 0, 0
    for i in range(len(a)):
        if used_a[i]:
            while not used_b[k]:
                k += 1
            t += a[i] != b[k]
            k += 1
    jaro = (m / len(a) + m / len(b) + (m - t / 2) / m) / 3
    prefix = 0
    for x, y in zip(a[:4], b[:4]):
        if x != y:
            break
        prefix += 1
    return jaro + prefix * 0.1 * (1 - jaro)


def typing_likeness(a, b):
    """Typing slips 0..1 (Damerau-Levenshtein: missing, extra, wrong or swapped letters)."""
    if not a or not b:
        return 0.0
    d = [[i + j if i * j == 0 else 0 for j in range(len(b) + 1)] for i in range(len(a) + 1)]
    for i in range(1, len(a) + 1):
        for j in range(1, len(b) + 1):
            d[i][j] = min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] != b[j - 1]))
            if i > 1 and j > 1 and a[i - 1] == b[j - 2] and a[i - 2] == b[j - 1]:
                d[i][j] = min(d[i][j], d[i - 2][j - 2] + 1)
    return 1 - d[len(a)][len(b)] / max(len(a), len(b))


def soundex(name):
    codes = {**dict.fromkeys("bfpv", "1"), **dict.fromkeys("cgjkqsxz", "2"), **dict.fromkeys("dt", "3"),
             "l": "4", "m": "5", "n": "5", "r": "6"}
    letters = [c for c in name.split(" ")[0] if "a" <= c <= "z"] if name else []
    if not letters:
        return ""
    out, prev = letters[0].upper(), codes.get(letters[0], "")
    for ch in letters[1:]:
        c = codes.get(ch, "")
        if c and c != prev:
            out += c
        if ch not in "hw":
            prev = c
        if len(out) >= 4:
            break
    return (out + "000")[:4]


def metaphone(name):
    """PES simplified Double Metaphone (first word, 4 sounds): returns (main, alternative)."""
    s = "".join(c for c in (name.split(" ")[0] if name else "") if "a" <= c <= "z")
    if not s:
        return "", ""
    vowels, main, alt, i, n = "aeiouy", [], [], 0, len(s)

    def add(p, a=None):
        main.append(p)
        alt.append(p if a is None else a)

    def nxt(k, c):
        return k + 1 < n and s[k + 1] == c

    if s[:2] in ("gn", "kn", "pn", "wr", "ps"):
        i = 1
    if s[0] == "x":
        add("s")
        i = 1
    while i < n and (len("".join(main)) < 4 or len("".join(alt)) < 4):
        c = s[i]
        step = 1
        if c in vowels:
            if i == 0:
                add("a")
        elif c == "b":
            add("p"); step = 2 if nxt(i, "b") else 1
        elif c == "c":
            if nxt(i, "h"):
                add("x"); step = 2
            elif i + 1 < n and s[i + 1] in "iey":
                add("s"); step = 2
            else:
                add("k"); step = 2 if nxt(i, "c") else 1
        elif c == "d":
            if i + 2 < n and s[i + 1] == "g" and s[i + 2] in "iey":
                add("j"); step = 3
            else:
                add("t"); step = 2 if nxt(i, "d") else 1
        elif c == "g":
            if nxt(i, "h"):
                add("k"); step = 2
            elif i + 1 < n and s[i + 1] in "iey":
                add("j", "k"); step = 2
            else:
                add("k"); step = 2 if nxt(i, "g") else 1
        elif c == "h":
            if (i == 0 or s[i - 1] in vowels) and i + 1 < n and s[i + 1] in vowels:
                add("h")
        elif c in "jklmnr":
            add(c); step = 2 if nxt(i, c) else 1
        elif c == "p":
            if nxt(i, "h"):
                add("f"); step = 2
            else:
                add("p"); step = 2 if nxt(i, "p") else 1
        elif c in "qx":
            add("k")
        elif c == "s":
            if nxt(i, "h"):
                add("x"); step = 2
            else:
                add("s"); step = 2 if nxt(i, "s") else 1
        elif c == "t":
            if nxt(i, "h"):
                add("0"); step = 2
            else:
                add("t"); step = 2 if nxt(i, "t") else 1
        elif c == "v":
            add("f"); step = 2 if nxt(i, "v") else 1
        elif c == "w":
            if i + 1 < n and s[i + 1] in vowels:
                add("a")
        elif c == "z":
            add("s"); step = 2 if nxt(i, "z") else 1
        i += step
    return "".join(main)[:4].upper(), "".join(alt)[:4].upper()


def sound_likeness(a, b):
    """1 = both sound codes agree, 0.5 = one agrees, 0 = none (Mahamat / Muhammad = 1)."""
    if not a or not b:
        return 0.0
    m1, m2 = metaphone(a), metaphone(b)
    meta = bool(m1[0] and m2[0] and set(m1) & set(m2))
    sx = soundex(a) == soundex(b)
    return 1.0 if meta and sx else 0.5 if meta or sx else 0.0


def name_best(a, b):
    """Spelling likeness, or short form (Ibrahim / Ibra) - whichever is higher."""
    if not a or not b:
        return 0.0
    short, long_ = sorted((a, b), key=len)
    part = 0.0 if len(short) < 3 else 1.0 if long_.startswith(short) else 0.85 if short in long_ else 0.0
    return max(jaro_winkler(a, b), part)


# ======================================================================================
# PES SCORING - copied from pes_cohort.py, unchanged (all pairs at once, same floats as pes_score)
# ======================================================================================
W = {k: w for k, w in (("g_nb", .16), ("g_ty", .10), ("g_so", .08), ("f_jw", .16), ("f_ty", .06), ("f_so", .04),
                         ("fam", .08), ("dob", .18))}
assert [w for _, _, w in PES_WEIGHTS] == list(W.values()) and PES_GPS_WEIGHT == 0.14
assert (PES_DUPLICATE, PES_CHECK, PES_MAX_GROUP) == (0.82, 0.62, 60)


# ------------------------------------------------------------------ workers (string comparisons, cached by unique pair)
def _given(chunk):
    return [(name_best(a, b), typing_likeness(a, b), sound_likeness(a, b)) for a, b in chunk]


def _father(chunk):
    return [(jaro_winkler(a, b), typing_likeness(a, b), sound_likeness(a, b)) for a, b in chunk]


def _family(chunk):
    return [(jaro_winkler(a, b),) for a, b in chunk]


def _meta(chunk):
    return [metaphone(a)[0] for a in chunk]


def pmap(pool, fn, items, size=20000):
    out = []
    for r in pool.imap(fn, [items[i:i + size] for i in range(0, len(items), size)], chunksize=1):
        out.extend(r)
    return out


CHECK_COLS = ["ID", "Matched with", "LGA", "Ward", "CDD", "Child", "Head", "Age", "Cycle", "PES score",
              "Maybe brother or sister", "Reason"]



# ------------------------------------------------------------------ PES on one cycle
def kids_of(d):
    """One PES record per ID: first treated visit in the cycle (same as PES port pes_children)."""
    k = d.sort_values("ts", kind="stable").drop_duplicates("Individual ID").reset_index(drop=True)
    child = k["Child Name"].map(clean_name)
    words = child.str.split(" ", n=1)
    out = pd.DataFrame({"id": k["Individual ID"].astype(str).to_numpy()})
    out["given"] = words.str[0].fillna("").to_numpy()
    out["family"] = words.str[1].fillna("").to_numpy()
    out["father"] = k["Household Head Name"].map(clean_name).to_numpy()
    age = pd.to_numeric(k["Age"], errors="coerce")
    ok = k["ts"].notna() & age.notna()
    m = (k["ts"].dt.year * 12 + k["ts"].dt.month - 1 - age.round()).where(ok)
    out["bm"] = m.fillna(-1).astype(np.int64).to_numpy()              # birth month index, -1 = unknown
    out["year"] = np.where(out["bm"] >= 0, out["bm"] // 12, 0)
    g = k["Gender"].astype(str).str.strip().str.lower()
    out["gender"] = g.where(~g.isin(["nan", "none", ""]), "").to_numpy()
    out["ward"] = (k["LGA"].astype(str).str.strip().str.lower() + "|" + k["Ward"].astype(str).str.strip().str.lower()).to_numpy()
    out["lat"] = k["latitude"].to_numpy(dtype=float)
    out["lon"] = k["longitude"].to_numpy(dtype=float)
    out["user"] = k["Username"].astype(str).str.strip().str.lower().to_numpy()
    out["child_raw"] = k["Child Name"].astype(str).to_numpy()
    out["head_raw"] = k["Household Head Name"].astype(str).to_numpy()
    out["age"] = age.to_numpy()
    out["lga"] = k["LGA"].astype(str).to_numpy()
    out["ward_raw"] = k["Ward"].astype(str).to_numpy()
    return out


def block_pairs(kids):
    """PES 4 blocking rules, groups of 2..60 only; rule 2 skips different-gender pairs. Returns int64 codes i*n+j."""
    n = len(kids)
    has = lambda c: kids[c].astype(bool) if kids[c].dtype == object else kids[c] != 0   # noqa: E731
    fw = kids["father"].str.split(" ").str[0]
    rules = [
        (has("ward") & (kids["year"] != 0) & has("gender"), [kids["ward"], kids["year"], kids["gender"]]),
        (has("ward") & has("given") & has("sound"), [kids["ward"], kids["sound"]]),
        (has("ward") & has("father") & has("gender"), [kids["ward"], fw, kids["gender"]]),
        (has("given") & (kids["year"] != 0) & has("gender") & has("sound"), [kids["sound"], kids["year"], kids["gender"]]),
    ]
    tri = {}
    codes, stats = [], []
    for no, (mask, keys) in enumerate(rules):
        idx = np.flatnonzero(mask.to_numpy())
        key = pd.MultiIndex.from_arrays([pd.Series(k).iloc[idx].to_numpy() for k in keys])
        gid = pd.factorize(key)[0]
        order = np.argsort(gid, kind="stable")
        gid_s, idx_s = gid[order], idx[order]
        bounds = np.flatnonzero(np.diff(gid_s)) + 1
        starts = np.r_[0, bounds]
        ends = np.r_[bounds, len(gid_s)]
        sizes = ends - starts
        use = (sizes >= 2) & (sizes <= PES_MAX_GROUP)
        ii, jj = [], []
        for s0, sz in zip(starts[use], sizes[use]):
            if sz not in tri:
                tri[sz] = np.triu_indices(sz, 1)
            a, b = tri[sz]
            mem = idx_s[s0:s0 + sz]
            ii.append(mem[a])
            jj.append(mem[b])
        if ii:
            i_, j_ = np.concatenate(ii), np.concatenate(jj)
            lo, hi = np.minimum(i_, j_), np.maximum(i_, j_)
            if no == 1:
                ga, gb = kids["gender"].to_numpy()[lo], kids["gender"].to_numpy()[hi]
                keep = ~((ga != "") & (gb != "") & (ga != gb))
                lo, hi = lo[keep], hi[keep]
            codes.append(lo.astype(np.int64) * n + hi)
        stats.append({"rule": no + 1, "groups compared": int(use.sum()), "groups too big (skipped)": int((sizes > PES_MAX_GROUP).sum()),
                      "records in skipped groups": int(sizes[sizes > PES_MAX_GROUP].sum())})
    allc = np.unique(np.concatenate(codes)) if codes else np.zeros(0, np.int64)
    return allc // n, allc % n, stats


def cached(pool, fn, a, b, width):
    """Run fn on unique (a,b) string pairs only; returns array (len(a), width)."""
    key = pd.MultiIndex.from_arrays([a, b])
    codes, uniq = pd.factorize(key)
    res = pmap(pool, fn, list(uniq))
    arr = np.array(res, dtype=float).reshape(-1, width)
    return arr[codes]


def score_pairs(pool, kids, I, J):
    """Exactly PES pes_score, same order of float operations, for all pairs at once."""
    g = kids["gender"].to_numpy()
    keep = ~((g[I] != "") & (g[J] != "") & (g[I] != g[J]))       # different gender -> Clear
    I, J = I[keep], J[keep]
    giv, fat, fam = kids["given"].to_numpy(), kids["father"].to_numpy(), kids["family"].to_numpy()
    gp = (giv[I] != "") & (giv[J] != "")
    fp = (fat[I] != "") & (fat[J] != "")
    mp = (fam[I] != "") & (fam[J] != "")
    G = np.zeros((len(I), 3))
    F = np.zeros((len(I), 3))
    M = np.zeros((len(I), 1))
    if gp.any():
        G[gp] = cached(pool, _given, giv[I][gp], giv[J][gp], 3)
    if fp.any():
        F[fp] = cached(pool, _father, fat[I][fp], fat[J][fp], 3)
    if mp.any():
        M[mp] = cached(pool, _family, fam[I][mp], fam[J][mp], 1)
    bm = kids["bm"].to_numpy()
    dp = (bm[I] >= 0) & (bm[J] >= 0)
    yi, yj = bm[I] // 12, bm[J] // 12
    D = np.where(bm[I] == bm[J], 1.0, np.where(yi == yj, 0.60, np.where(np.abs(yi - yj) == 1, 0.40, 0.0)))
    parts = [(gp, G[:, 0], .16), (gp, G[:, 1], .10), (gp, G[:, 2], .08), (fp, F[:, 0], .16), (fp, F[:, 1], .06),
             (fp, F[:, 2], .04), (mp, M[:, 0], .08), (dp, D, .18)]
    total = np.zeros(len(I))
    used = np.zeros(len(I))
    missing = np.zeros(len(I))
    for present, s, w in parts:                     # same loop order as PES -> same floats
        total = np.where(present, total + s * w, total)
        used = np.where(present, used + w, used)
        missing = np.where(present, missing, missing + w)
    lat, lon = kids["lat"].to_numpy(), kids["lon"].to_numpy()
    dist = np.full(len(I), np.nan)
    gps = ~(np.isnan(lat[I]) | np.isnan(lon[I]) | np.isnan(lat[J]) | np.isnan(lon[J]))
    r = math.radians
    for k in np.flatnonzero(gps):                   # math.* like the port
        a1, o1, a2, o2 = lat[I[k]], lon[I[k]], lat[J[k]], lon[J[k]]
        h = math.sin(r(a2 - a1) / 2) ** 2 + math.cos(r(a1)) * math.cos(r(a2)) * math.sin(r(o2 - o1) / 2) ** 2
        dist[k] = 6371000 * 2 * math.atan2(math.sqrt(h), math.sqrt(1 - h))
    gscore = np.array([round(max(0.0, 1 - float(d) / 500), 4) if d == d else 0.0 for d in dist])
    total = total + gscore * 0.14
    used = used + 0.14
    total = np.where(missing > 0, total / used * (used + missing), total)
    score = np.array([round(float(x), 4) for x in total])
    verdict = np.where(score >= PES_DUPLICATE, 2, np.where(score >= PES_CHECK, 1, 0))
    sib = gps & (np.array([max(0.0, 1 - d / 50) if d == d else 0.0 for d in dist]) >= 0.90) \
        & (F[:, 0] >= 0.85) & (G[:, 0] < 0.75)
    verdict = np.where(sib & (verdict == 2), 1, verdict)
    return pd.DataFrame({"i": I, "j": J, "score": score, "verdict": verdict, "sibling": sib, "dist": dist,
                         "g_nb": G[:, 0], "f_jw": F[:, 0]})


def reason(k, i, j, s, d, sib, verdict):
    gi, gj = k["given"][i], k["given"][j]
    ni = (k["given"][i] + " " + k["family"][i]).strip()
    nj = (k["given"][j] + " " + k["family"][j]).strip()
    if ni == nj and ni:
        nm = "Same name"
    elif gi == gj and gi:
        nm = "Same first name"
    else:
        nm = f"Name spelled differently ({ni} / {nj})"
    fi, fj = k["father"][i], k["father"][j]
    hd = "same head" if fi == fj and fi else ("head spelled differently" if jaro_winkler(fi, fj) >= 0.85 else "different head")
    bi, bj = k["bm"][i], k["bm"][j]
    if bi < 0 or bj < 0:
        ag = "age missing"
    elif bi == bj:
        ag = "same age"
    else:
        g = abs(int(bi) - int(bj))
        ag = f"age {g} month{'s' if g > 1 else ''} apart"
    gp = "no GPS" if d != d else f"{d:,.0f} m apart"
    txt = f"{nm}, {hd}, {ag}, {gp}"
    if verdict == 1 and sib:
        txt += " - maybe a brother or sister"
    return txt


# ------------------------------------------------------------------ check-by-hand scan
BANDS = [(0.62, 0.70, "62-70%"), (0.70, 0.76, "70-76%"), (0.76, 0.82, "76-82%")]


def scan_checks(parts, per_band=10):
    """Protected siblings = Check by hand rows with score 82%+ (PES sibling guard). Normal = 62-82%.
    Returns protected count per cycle, all protected rows, normal examples (per LGA x score band)."""
    prot_n, prot_rows, normal = [], [], []
    for pth in parts:
        n = 0
        for ch in pd.read_csv(pth, chunksize=500_000, encoding="utf-8"):
            hi = ch["PES score"] >= PES_DUPLICATE
            n += int(hi.sum())
            prot_rows.append(ch[hi])
            lo = ch[~hi].copy()
            lo["Band"] = pd.cut(lo["PES score"], [b[0] for b in BANDS] + [BANDS[-1][1]], right=False,
                                labels=[b[2] for b in BANDS])
            normal.append(lo.sample(frac=1, random_state=1).groupby(["LGA", "Band"], observed=True).head(per_band))
        prot_n.append(n)
    prot = pd.concat(prot_rows, ignore_index=True).sort_values(["LGA", "Ward", "Cycle", "PES score"],
                                                              ascending=[True, True, True, False])
    nm = pd.concat(normal, ignore_index=True)
    nm = nm.sample(frac=1, random_state=1).groupby(["LGA", "Band"], observed=True).head(per_band) \
        .sort_values(["LGA", "PES score"], ascending=[True, False])
    return prot_n, prot, nm


# ======================================================================================
# READ THE EXTRACT
# ======================================================================================
READ = ["Individual ID", "Beneficiary Id", "LGA", "Ward", "Username", "Child Name", "Age", "Household Head Name",
        "Gender", "latitude", "longitude", "Timestamp", "Cycle Index", "productName", "Client Reference ID",
        "Administration Status", "Date of Birth"]
CATS = ["LGA", "Ward", "Username", "Gender", "Cycle Index", "productName", "Administration Status", "Date of Birth"]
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
    if not MIN_FREE_MB:
        return
    try:
        import psutil
    except ImportError:
        return
    import threading

    def watch():
        while True:
            free = psutil.virtual_memory().available // 2**20
            if free < MIN_FREE_MB:
                print(f"STOPPED: free RAM {free:,} MB is below {MIN_FREE_MB:,} MB. Close other apps (or set WORKERS lower) "
                      "and run again; finished cycles are kept in work/.", flush=True)
                os._exit(3)
            time.sleep(2)
    threading.Thread(target=watch, daemon=True).start()


def resolve_input():
    """INPUT_ZIP if it exists, else the newest <STATE>_CHILDREN_TREATED*.zip in data/."""
    global INPUT_ZIP
    if not os.path.exists(INPUT_ZIP):
        found = sorted(glob.glob(os.path.join(HERE, "data", f"{STATE}_CHILDREN_TREATED*.zip")), key=os.path.getmtime)
        if not found:
            sys.exit(f"Input not found: {INPUT_ZIP} (and no {STATE}_CHILDREN_TREATED*.zip in data/)")
        INPUT_ZIP = found[-1]


def part_dir():
    d = os.path.join(WORK_DIR, "_parts" + (f"_TEST_{TEST_LGA}" if TEST_LGA else ""))
    key = f"{os.path.basename(INPUT_ZIP)}|{os.path.getsize(INPUT_ZIP)}|{os.path.getmtime(INPUT_ZIP)}"
    kf = os.path.join(d, "_input.txt")
    if os.path.isdir(d) and (not os.path.exists(kf) or open(kf, encoding="utf-8").read() != key):
        shutil.rmtree(d)
        log("saved parts were for another input: cleared")
    os.makedirs(d, exist_ok=True)
    open(kf, "w", encoding="utf-8").write(key)
    return d


def read_extract():
    """Each CHILDREN_TREATED Excel file in the zip -> one table of the columns used, saved in work/."""
    from python_calamine import CalamineWorkbook
    d = part_dir()
    out_paths = []
    with zipfile.ZipFile(INPUT_ZIP) as z:
        names = sorted(n for n in z.namelist()
                       if os.path.basename(n).upper().startswith("CHILDREN_TREATED") and n.lower().endswith(".xlsx"))
        if not names:
            sys.exit(f"No CHILDREN_TREATED_*.xlsx files in {INPUT_ZIP}")
        for k, name in enumerate(names, start=1):
            out = os.path.join(d, re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.basename(name)) + ".pkl")
            out_paths.append(out)
            if os.path.exists(out):
                continue
            tmp = os.path.join(d, "_part.xlsx")
            with z.open(name) as src, open(tmp, "wb") as dst:
                shutil.copyfileobj(src, dst, 1 << 22)
            wb = CalamineWorkbook.from_path(tmp)
            frames = []
            for sheet in wb.sheet_names:
                it = wb.get_sheet_by_name(sheet).iter_rows()
                hdr = [str(h).strip() for h in next(it, [])]
                miss = [c for c in ["Individual ID", "Cycle Index", "Administration Status", "Timestamp", "Ward",
                                    "Child Name", "Household Head Name", "Age", "Username", "LGA"] if c not in hdr]
                if miss:
                    sys.exit(f"{name} | {sheet}: columns missing: {', '.join(miss)}")
                idx = {c: hdr.index(c) for c in READ if c in hdr}
                cols = {c: [] for c in READ}
                i_id, i_lga = idx["Individual ID"], idx["LGA"]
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
            df["Beneficiary Id"] = df["Beneficiary Id"].map(as_text)
            df["Date of Birth"] = df["Date of Birth"].map(as_text)
            for c in CATS:
                df[c] = df[c].astype(str).replace({"None": "", "nan": ""}).astype("category")
            df.to_pickle(out + ".tmp")
            os.replace(out + ".tmp", out)
            log(f"  read part {k}/{len(names)} {os.path.basename(name)}: {len(df):,} rows")
    return out_paths


def load(parts, cycles):
    """Treated rows of these cycles (one row per treatment record), for PES."""
    keep_cols = ["Individual ID", "LGA", "Ward", "Username", "Child Name", "Age", "Household Head Name", "Gender",
                 "latitude", "longitude", "Timestamp", "Cycle Index", "productName", "Client Reference ID",
                 "Administration Status"]
    got, n_read = [], 0
    for p in parts:
        x = pd.read_pickle(p)
        n_read += len(x)
        got.append(x[x["Cycle Index"].astype(str).isin(cycles) & (x["Administration Status"].astype(str) == OK)][keep_cols])
        del x
    df = pd.concat(got, ignore_index=True)
    del got
    n = len(df)
    df = df.drop_duplicates(["Client Reference ID", "Individual ID", "productName", "Administration Status", "Cycle Index"])
    rep = n - len(df)
    df = df.drop(columns=["Client Reference ID", "productName", "Administration Status"]).reset_index(drop=True)
    df["Cycle Index"] = df["Cycle Index"].astype(str)
    df["ts"] = pd.to_datetime(df["Timestamp"], errors="coerce", utc=True)
    df = df.drop(columns=["Timestamp"])
    for c in ("latitude", "longitude"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in ("LGA", "Ward", "Username", "Gender", "Cycle Index"):
        df[c] = df[c].astype(str).astype("category")
    return df, {"rows read": n_read, "repeats": rep}


def load_slim(parts):
    """Only what the cohort needs: ID, LGA, cycle, time of treated rows (low memory)."""
    got, n_read = [], 0
    for p in parts:
        x = pd.read_pickle(p)
        n_read += len(x)
        x = x[x["Cycle Index"].astype(str).isin(CYCLES) & (x["Administration Status"].astype(str) == OK)]
        got.append(pd.DataFrame({"Individual ID": x["Individual ID"].astype(str).to_numpy(),
                                 "LGA": x["LGA"].astype(str).to_numpy(),
                                 "Cycle Index": x["Cycle Index"].astype(str).to_numpy(),
                                 "ts": pd.to_datetime(x["Timestamp"], errors="coerce", utc=True)}))
        del x
    df = pd.concat(got, ignore_index=True)
    df["LGA"] = df["LGA"].astype("category")
    df["Cycle Index"] = df["Cycle Index"].astype("category")
    return df, n_read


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


def first_visit_details(parts, want):
    """For the IDs in want: first visit (any status) details + every Beneficiary ID per cycle."""
    use = ["Individual ID", "Beneficiary Id", "Cycle Index", "Timestamp", "LGA", "Ward", "Username", "Child Name",
           "Gender", "Date of Birth", "Household Head Name", "Age"]
    got = []
    for n_, p in enumerate(parts):
        x = pd.read_pickle(p)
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


# ======================================================================================
# COMPUTE: PES per cycle, merge, cohort, merged IDs
# ======================================================================================
def compute(parts, pool):
    tag = f"_TEST_{TEST_LGA}" if TEST_LGA else ""
    dup_pairs, best_all, summ, block_stats, check_top, check_parts = [], [], [], [], [], []
    stats = {"repeats": 0}
    ck_cols = {"id": "ID", "other": "Matched with", "cycle": "Cycle", "score": "PES score", "reason": "Reason"}
    for n_c, c in enumerate(CYCLES, start=1):
        t0 = time.time()
        ckpt = os.path.join(WORK_DIR, f"_pes_cycle{c}{tag}.pkl")
        part = os.path.join(WORK_DIR, f"_pes_check_{c}{tag}.csv")
        if os.path.exists(ckpt) and os.path.exists(part):
            K = pickle.load(open(ckpt, "rb"))
            if K.get("_key") != INPUT_KEY[0]:
                K = None
        else:
            K = None
        if K is not None:
            log(f"  cycle {c}: loaded from work/ (finished earlier)")
        else:
            log(f"  cycle {c}: PES on the children of this cycle ({n_c}/{len(CYCLES)})")
            d, st = load(parts, [c])
            kids = kids_of(d)
            ug = kids["given"].unique().tolist()
            snd = dict(zip(ug, pmap(pool, _meta, ug)))
            kids["sound"] = kids["given"].map(snd)
            I, J, bs = block_pairs(kids)
            CH = 2_000_000                               # score in chunks to keep memory low; keep non-Clear only
            flag = pd.concat([(lambda x: x[x["verdict"] > 0])(score_pairs(pool, kids, I[a:a + CH], J[a:a + CH]))
                              for a in range(0, len(I), CH)] or [pd.DataFrame(columns=["i", "j", "verdict"])],
                             ignore_index=True)
            n_pairs = int(len(I))
            del I, J
            kid_cols = {col: kids[col].to_numpy() for col in kids.columns}
            ids = kid_cols["id"]
            isd = (flag["verdict"] == 2).to_numpy()
            dp = pd.DataFrame({"a": ids[flag["i"].to_numpy()[isd]], "b": ids[flag["j"].to_numpy()[isd]]})
            # best result per ID in this cycle (Duplicate beats Check, then higher score); reason for that pair
            side = pd.concat([flag.assign(me=flag["i"], ot=flag["j"]), flag.assign(me=flag["j"], ot=flag["i"])],
                             ignore_index=True)
            del flag
            best = side.sort_values(["verdict", "score"], ascending=False, kind="stable").drop_duplicates("me") \
                .reset_index(drop=True)
            del side
            me, ot = best["me"].to_numpy(), best["ot"].to_numpy()
            best["same_cdd"] = kid_cols["user"][me] == kid_cols["user"][ot]
            best["reason"] = [reason(kid_cols, i, j, sc_, dd, sb, v) for i, j, sc_, dd, sb, v in
                              zip(me, ot, best["score"], best["dist"], best["sibling"], best["verdict"])]
            out = pd.DataFrame({"cycle": int(c), "id": ids[me], "other": ids[ot], "verdict": best["verdict"].to_numpy(),
                                "score": best["score"].to_numpy(), "sibling": best["sibling"].to_numpy(),
                                "same_cdd": best["same_cdd"].to_numpy(), "reason": best["reason"].to_numpy(),
                                "LGA": kid_cols["lga"][me], "Ward": kid_cols["ward_raw"][me], "CDD": kid_cols["user"][me],
                                "Child": kid_cols["child_raw"][me], "Head": kid_cols["head_raw"][me],
                                "Age": kid_cols["age"][me]})
            sm = {"doses": len(d), "kids_with": len(kids), "pairs compared": n_pairs,
                  "dup_same": int(((out["verdict"] == 2) & out["same_cdd"]).sum()),
                  "dup_diff": int(((out["verdict"] == 2) & ~out["same_cdd"]).sum()),
                  "check": int((out["verdict"] == 1).sum()),
                  "sibling": int(((out["verdict"] == 1) & out["sibling"]).sum())}
            del d, kids, best, kid_cols
            chk = out[out["verdict"] == 1].rename(columns=ck_cols)
            chk["Maybe brother or sister"] = np.where(chk["sibling"], "Yes", "No")
            chk = chk.sort_values(["LGA", "Ward", "PES score"], ascending=[True, True, False], kind="stable")
            chk[CHECK_COLS].to_csv(part + ".tmp", index=False, encoding="utf-8")
            os.replace(part + ".tmp", part)
            top = chk.sort_values("PES score", ascending=False, kind="stable").groupby("LGA", sort=False).head(50)
            K = {"dup_pairs": dp, "dup_best": out[out["verdict"] == 2].reset_index(drop=True), "summ": sm,
                 "block": [{"Cycle": int(c), **b_} for b_ in bs], "check_top": top, "repeats": st["repeats"],
                 "_key": INPUT_KEY[0]}
            del out, chk
            pickle.dump(K, open(ckpt + ".tmp", "wb"), protocol=pickle.HIGHEST_PROTOCOL)
            os.replace(ckpt + ".tmp", ckpt)
        s_ = K["summ"]
        dup_pairs.append(K["dup_pairs"])
        best_all.append(K["dup_best"])
        summ.append(s_)
        block_stats += K["block"]
        check_top.append(K["check_top"])
        check_parts.append(part)
        stats["repeats"] += K["repeats"]
        log(f"  cycle {c}: children {s_['kids_with']:,}, pairs {s_['pairs compared']:,}, "
            f"Duplicate IDs {s_['dup_same'] + s_['dup_diff']:,} (same CDD {s_['dup_same']:,}), "
            f"Check by hand IDs {s_['check']:,} ({time.time() - t0:.0f}s)")
        del K

    log("STEP 3/5  merge Duplicate pairs (kept = treated first) and count the cohort")
    dose, n_read = load_slim(parts)
    stats["rows read"] = n_read
    first_ts = dose.groupby("Individual ID")["ts"].min()
    best = pd.concat(best_all, ignore_index=True)
    dup = pd.concat(dup_pairs, ignore_index=True).rename(columns={"a": "id_i", "b": "id_j"})
    parent = {}

    def find(x):
        parent.setdefault(x, x)
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for a, b in zip(dup["id_i"], dup["id_j"]):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra
    far = pd.Timestamp.max.tz_localize("UTC")
    groups = defaultdict(list)
    for x in list(parent):
        groups[find(x)].append(x)
    mm = {}
    for mem in groups.values():
        keep = min(mem, key=lambda i: (first_ts.get(i) if pd.notna(first_ts.get(i, pd.NaT)) else far, i))
        for i in mem:
            mm[i] = keep
    gsize = pd.Series([len(m) for m in groups.values()])
    log(f"  merge groups {len(groups):,}, IDs merged {sum(len(m) - 1 for m in groups.values()):,}, "
        f"biggest group {gsize.max() if len(gsize) else 0}")

    dose["kept"] = dose["Individual ID"].map(lambda i: mm.get(i, i))
    last = dose.sort_values("ts").drop_duplicates("Individual ID", keep="last").set_index("Individual ID")
    lga_of = last["LGA"].astype(str)
    del last
    before = cohort_table(dose, "Individual ID", lga_of)
    after = cohort_table(dose, "kept", lga_of).set_index("LGA").reindex(before["LGA"]).reset_index()
    for c, s in zip(CYCLES, summ):
        s["kids_without"] = int(dose.loc[dose["Cycle Index"] == c, "kept"].nunique())
    log(f"  with duplicates   : {before.iloc[-1].to_dict()}")
    log(f"  without duplicates: {after.iloc[-1].to_dict()}")

    log("STEP 4/5  merged IDs with both children's details")
    treated = {c: set(dose.loc[dose["Cycle Index"] == c, "Individual ID"]) for c in CYCLES}
    twice = {}
    for k, mem in groups.items():
        kp = mm[mem[0]]
        order = sorted(mem, key=lambda i: (i != kp, first_ts.get(i) if pd.notna(first_ts.get(i, pd.NaT)) else far, i))
        for c in CYCLES:
            t = [i for i in order if i in treated[c]]
            for i in t[1:]:
                twice[(i, c)] = 1
    bestd = best[best["verdict"] == 2].sort_values("score", ascending=False, kind="stable").drop_duplicates("id").set_index("id")
    want = set(mm) | set(bestd["other"])
    F, by_cyc, allb = first_visit_details(parts, want)
    first_cyc = dose.groupby("Individual ID", observed=True)["Cycle Index"].min().astype(str)

    def ben(i):
        return by_cyc.get((i, first_cyc.get(i, ""))) or allb.get(i, "")

    def fact(i, col):
        if i not in F.index:
            return ""
        v = F.at[i, col]
        return "" if v is None or (isinstance(v, float) and np.isnan(v)) or v in ("None", "nan") else v

    rows = []
    for i, k in mm.items():
        if i == k:
            continue
        b = bestd.loc[i]
        r = {"Merged ID": i, "Ben dup": ben(i), "Kept ID": k, "Ben kept": ben(k), "Matched with": b["other"],
             "LGA": lga_of.get(i, "")}
        for lab, col in (("LGA", "LGA"), ("Ward", "Ward"), ("CDD", "Username"), ("Child", "Child Name"),
                         ("Gender", "Gender"), ("DOB", "Date of Birth"), ("Head", "Household Head Name"), ("Age", "Age")):
            r[f"{lab} dup"], r[f"{lab} kept"] = fact(i, col), fact(k, col)
        r.update({"Found in cycle": int(b["cycle"]), "PES score": float(b["score"]),
                  "Same / different CDD": "Same CDD" if b["same_cdd"] else "Different CDD", "Reason": b["reason"]})
        for n_, cc in enumerate(CYCLES, start=1):
            r[f"Treated C{n_}"] = "Yes" if i in treated[cc] else "No"
        r["Treated kept"] = ", ".join(str(int(cc)) for cc in CYCLES if k in treated[cc])
        r["Adds cycles"] = "Yes" if any(i in treated[cc] and k not in treated[cc] for cc in CYCLES) else "No"
        for n_, cc in enumerate(CYCLES, start=1):
            r[f"Twice C{n_}"] = twice.get((i, cc), 0)
        rows.append(r)
    md = pd.DataFrame(rows)
    if len(md):
        md = md.sort_values(["LGA", "Kept ID", "Merged ID"]).reset_index(drop=True)
    for n_, (c, s) in enumerate(zip(CYCLES, summ), start=1):
        got = int(md[f"Twice C{n_}"].sum()) if len(md) else 0
        assert got == s["kids_with"] - s["kids_without"], f"cycle {c}: counted-twice check"
    log(f"  merged IDs {len(md):,}; check OK (counted-twice sums = drop in children)")
    ct = pd.concat(check_top, ignore_index=True)
    if len(ct):
        ct = ct.sort_values("PES score", ascending=False, kind="stable").groupby("LGA", sort=False).head(50) \
            .sort_values(["LGA", "PES score"], ascending=[True, False])
    n_check = sum(x["check"] for x in summ)
    return dict(stats=stats, summ=summ, before=before, after=after, merged_df=md, check_df=ct, n_check=n_check,
                check_parts=check_parts, block=pd.DataFrame(block_stats), groups=len(groups),
                biggest=int(gsize.max()) if len(gsize) else 0)


# ======================================================================================
# WRITE THE WORKBOOK
# ======================================================================================
DUP_COLS = [("Merged ID", "Merged ID (duplicate)", 38), ("Ben dup", "Beneficiary ID (duplicate)", 16),
            ("Kept ID", "Kept ID (first treated = earliest timestamp)", 38), ("Ben kept", "Beneficiary ID (kept)", 16),
            ("Matched with", "Matched with (PES pair)", 38)] + \
           [(f"{k} {w}", f"{h} ({'duplicate' if w == 'dup' else 'kept'})", wd)
            for k, h, wd in (("LGA", "LGA", 14), ("Ward", "Ward", 18), ("CDD", "CDD", 22), ("Child", "Child", 20),
                             ("Gender", "Gender", 10), ("DOB", "Date of birth", 12), ("Head", "Head", 20),
                             ("Age", "Age in months", 9))
            for w in ("dup", "kept")] + \
           [("Found in cycle", "Found in cycle", 9), ("PES score", "PES score", 9),
            ("Same / different CDD", "Same / different CDD", 15), ("Reason", "Reason (plain words)", 60)] + \
           [(f"Treated C{k}", f"Treated in Cycle {k}", 10) for k in range(1, len(CYCLES) + 1)] + \
           [("Treated kept", "Treated cycles (kept)", 12), ("Adds cycles", "Adds a cycle to the kept child", 12)] + \
           [(f"Twice C{k}", f"Counted twice in Cycle {k} (1 = yes)", 10) for k in range(1, len(CYCLES) + 1)]
TEXT_COLS = {"Ben dup", "Ben kept", "DOB dup", "DOB kept", "Treated kept"}


def write(R, out):
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name as col
    N = len(CYCLES)
    S = R["summ"]
    wb = xlsxwriter.Workbook(out, {"strings_to_formulas": False, "strings_to_urls": False, "nan_inf_to_errors": True})
    f = wb.add_format
    NAVY, GREEN, AMBER, GREY = "#273A80", "#E2F0D9", "#FFF2CC", "#EDEDED"
    hdr = f({"bold": True, "bg_color": NAVY, "font_color": "white", "border": 1, "align": "center", "valign": "vcenter",
             "text_wrap": True})
    sub = f({"italic": True, "font_color": "#5B6377", "font_size": 8, "text_wrap": True, "border": 1, "align": "center",
             "bg_color": GREY})
    num = f({"num_format": "#,##0", "border": 1})
    pct = f({"num_format": "0.0%", "border": 1})
    chg = f({"num_format": "+#,##0;-#,##0;0", "border": 1})
    chgp = f({"num_format": "+0.0%;-0.0%;0.0%", "border": 1, "bold": True, "bg_color": GREEN})
    txt = f({"border": 1})
    wrap = f({"border": 1, "text_wrap": True, "valign": "top"})
    tt = f({"bold": True, "border": 1, "bg_color": "#F3F7FA"})
    tn = f({"bold": True, "num_format": "#,##0", "border": 1, "bg_color": "#F3F7FA"})
    tp = f({"bold": True, "num_format": "0.0%", "border": 1, "bg_color": "#F3F7FA"})
    title = f({"bold": True, "font_size": 14, "font_color": NAVY})
    h2 = f({"bold": True, "font_size": 12, "font_color": NAVY})
    small = f({"italic": True, "font_color": "#5B6377"})

    def share(a, b):
        return a / b if b else 0

    def lab(k):
        return "Cycle 1" if k == 1 else ("All %d cycles" % N if k == N else "Cycles " + ", ".join(str(i) for i in range(1, k)) + f" & {k}")

    def cycles_txt(k):
        return "1" if k == 1 else ("1 & 2" if k == 2 else ", ".join(str(i) for i in range(1, k)) + " & " + str(k))

    prot_n, prot_df, normal_ex = scan_checks(R["check_parts"]) if R["n_check"] else ([0] * N, pd.DataFrame(), pd.DataFrame())
    for s_, pn in zip(S, prot_n):
        s_["protected"] = pn
        s_["check_normal"] = s_["check"] - pn
    log(f"  protected siblings (82%+ kept apart): {sum(prot_n):,}; check-by-hand examples {len(normal_ex):,}")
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
        for j, (h, s) in enumerate(heads):
            ws.write_string(0, j, h, hdr)
            ws.write_string(1, j, s, sub)
        ws.set_row(0, 48)
        ws.set_row(1, 24)
        ws.set_column(0, 0, 18)
        ws.set_column(1, len(heads), 14)
        ws.freeze_panes(2, 1)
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
    md = R["merged_df"]

    # ---------------- Impact (first sheet)
    ws = impact
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 44)
    ws.set_column(1, 9, 15)
    ws.write_string(0, 0, f"{STATE} SMC - cohort before and after removing duplicates (PES University method)", title)
    r = 2
    ws.write_string(r, 0, "1. Cohort", h2)
    r += 1
    for j, h in enumerate(["", "With duplicates", "Without duplicates", "Change"]):
        if h:
            ws.write_string(r, j, h, hdr)
    items = [(f"Treated in {lab(k)}", col(cc[k]), False, k) for k in range(1, N + 1)] + \
            [(f"% treated in {lab(k)}", col(pcs[k]), True, k) for k in range(2, N + 1)]
    r += 1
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
    ws.write_string(r, 0, "2. What PES found (children = IDs, each counted once per cycle)", h2)
    r += 1
    for j, h in enumerate(["PES result"] + [f"Cycle {k}" for k in range(1, N + 1)] + ["Total", "% of children checked"]):
        ws.write_string(r, j, h, hdr)
    kids_row = r + 7                                     # Excel row of "Children checked" below
    for name, fn in (("Duplicate (82% or more) - same CDD", lambda s: s["dup_same"]),
                     ("Duplicate (82% or more) - different CDD", lambda s: s["dup_diff"]),
                     ("Check by hand (62% to 82%) - not merged", lambda s: s["check_normal"]),
                     ("Protected siblings (scored 82%+, kept apart) - not merged", lambda s: s["protected"]),
                     ("    of Check by hand: maybe a brother or sister", lambda s: s["sibling"])):
        r += 1
        ws.write_string(r, 0, name, txt)
        for j, s in enumerate(S, start=1):
            ws.write_number(r, j, fn(s), num)
        tot = sum(fn(s) for s in S)
        ws.write_formula(r, N + 1, f"=SUM(B{r + 1}:{col(N)}{r + 1})", tn, tot)
        ws.write_formula(r, N + 2, f"=IFERROR({col(N + 1)}{r + 1}/{col(N + 1)}{kids_row},0)", pct,
                         share(tot, sum(s["kids_with"] for s in S)))
    r += 1
    ws.write_string(r, 0, "Children checked (one record per ID)", tt)
    for j, s in enumerate(S, start=1):
        ws.write_number(r, j, s["kids_with"], tn)
    ws.write_formula(r, N + 1, f"=SUM(B{r + 1}:{col(N)}{r + 1})", tn, sum(s["kids_with"] for s in S))
    r += 1
    ws.write_string(r, 0, "Pairs PES compared", txt)
    for j, s in enumerate(S, start=1):
        ws.write_number(r, j, s["pairs compared"], num)
    r += 2
    ws.write_string(r, 0, "3. Cycle by cycle", h2)
    r += 1
    heads = ["Cycle", "Treatment records", "Children treated - with duplicates", "Children treated - without duplicates",
             "IDs merged in this cycle (= C - D)", "Cohort up to this cycle - with duplicates",
             "Cohort up to this cycle - without duplicates", "Cohort change (= G - F)"]
    for j, h in enumerate(heads):
        ws.write_string(r, j, h, hdr)
    ws.set_row(r, 45)
    for k, s in enumerate(S, start=1):
        r += 1
        x = r + 1
        L = col(cc[k])
        key = "C1" if k == 1 else f"C1..{k}"
        ws.write_string(r, 0, f"Cycle {k}", txt)
        ws.write_number(r, 1, s["doses"], num)
        ws.write_number(r, 2, s["kids_with"], num)
        ws.write_number(r, 3, s["kids_without"], num)
        ws.write_formula(r, 4, f"=C{x}-D{x}", num, s["kids_with"] - s["kids_without"])
        ws.write_formula(r, 5, f"='With duplicates'!{L}{t1}", num, int(b_tot[key]))
        ws.write_formula(r, 6, f"='Without duplicates'!{L}{t2}", num, int(a_tot[key]))
        ws.write_formula(r, 7, f"=G{x}-F{x}", chg, int(a_tot[key]) - int(b_tot[key]))
    r += 1
    ws.write_string(r, 0, "Different IDs merged (each ID once)", tt)
    ws.write_formula(r, 4, "=COUNTA('Duplicates found'!A:A)-1", tn, len(md))
    r += 1
    adds = int((md["Adds cycles"] == "Yes").sum()) if len(md) else 0
    AD = col([k for k, _, _ in DUP_COLS].index("Adds cycles"))
    ws.write_string(r, 0, "  of which add a cycle to the kept child", txt)
    ws.write_formula(r, 4, f"=COUNTIF('Duplicates found'!{AD}:{AD},\"Yes\")", num, adds)
    ws.write_string(r, 5, "<- these can raise the multi-cycle rows; the rest only remove a double count", small)
    r += 2
    ws.write_string(r, 0, "PES compares different IDs only; the same ID dosed twice (D&E Type 1) is one child and does not "
                          "change the cohort. Kept ID = the ID treated first.", small)

    # ---------------- Duplicates found
    w = wb.add_worksheet("Duplicates found")
    src = [k for k, _, _ in DUP_COLS]
    for j, (_, h, wd) in enumerate(DUP_COLS):
        w.write_string(0, j, h, hdr)
        w.set_column(j, j, wd)
    w.set_row(0, 45)
    w.freeze_panes(1, 1)
    gfmt = {j: f({"bg_color": GREEN, "num_format": "0%" if src[j] == "PES score" else "General"}) for j in range(len(src))}
    if len(md):
        for i, row in enumerate(md[src].itertuples(index=False, name=None), start=1):
            for j, v in enumerate(row):
                if v is None or v == "" or (isinstance(v, float) and np.isnan(v)):
                    w.write_blank(i, j, None, gfmt[j])
                elif isinstance(v, (int, float, np.integer, np.floating)) and src[j] not in TEXT_COLS:
                    w.write_number(i, j, float(v), gfmt[j])
                else:
                    w.write_string(i, j, str(v), gfmt[j])
    w.autofilter(0, 0, max(len(md), 1), len(src) - 1)

    # ---------------- Check by hand: examples in Excel, full list as CSV
    csrc = ["ID", "Matched with", "LGA", "Ward", "CDD", "Child", "Head", "Age", "Cycle", "PES score",
            "Maybe brother or sister", "Reason"]
    if R["n_check"]:
        csv_path = os.path.join(OUT_DIR, os.path.basename(out).replace("_Cohort", "_Check_by_hand_full").replace(".xlsx", ".csv"))
        with open(csv_path + ".tmp", "w", encoding="utf-8-sig", newline="") as fo:
            for n_, pth in enumerate(R["check_parts"]):
                with open(pth, encoding="utf-8", newline="") as fi:
                    if n_:
                        fi.readline()
                    shutil.copyfileobj(fi, fo)
        os.replace(csv_path + ".tmp", csv_path)
        log(f"  check-by-hand full list: {R['n_check']:,} rows -> {csv_path}")
        ch = ["ID", "Looks like (PES pair)", "LGA", "Ward", "CDD", "Child", "Head", "Age (months)", "Cycle", "PES score",
              "Maybe brother or sister", "Reason (plain words)"]
        cw = [38, 38, 14, 18, 22, 20, 20, 9, 7, 9, 12, 70]
        afmt = {j: f({"bg_color": AMBER, "num_format": "0%" if csrc[j] == "PES score" else "General"}) for j in range(len(csrc))}
        pfmt = {j: f({"bg_color": "#DDEBF7", "num_format": "0%" if csrc[j] == "PES score" else "General"}) for j in range(len(csrc))}

        def sheet(name, note, frame, fm, extra=None):
            w = wb.add_worksheet(name)
            w.write_string(0, 0, note, small)
            heads = ch + ([extra] if extra else [])
            for j, h in enumerate(heads):
                w.write_string(1, j, h, hdr)
                w.set_column(j, j, (cw + [10])[j])
            w.set_row(1, 30)
            w.freeze_panes(2, 1)
            if len(frame):
                cols_ = csrc + (["Band"] if extra else [])
                for i, row in enumerate(frame[cols_].itertuples(index=False, name=None), start=2):
                    for j, v in enumerate(row):
                        if v is None or (isinstance(v, float) and np.isnan(v)):
                            continue
                        ff = fm[min(j, len(fm) - 1)]
                        if isinstance(v, (int, float, np.integer, np.floating)):
                            w.write_number(i, j, float(v), ff)
                        else:
                            w.write_string(i, j, str(v), ff)
            w.autofilter(1, 0, len(frame) + 1, len(heads) - 1)

        sheet("Protected siblings (82%+)",
              f"All {len(prot_df):,} records PES scored 82%+ but did NOT merge: within 50 m, same household head, different "
              "first name - PES treats them as possible brothers / sisters (often twins).", prot_df, pfmt)
        sheet("Check by hand (62-82%)",
              f"Examples: up to 10 per LGA from each score band (62-70%, 70-76%, 76-82%), picked at random. NOT merged. "
              f"All {sum(s_['check_normal'] for s_ in S):,} records are in {os.path.basename(csv_path)}.",
              normal_ex, afmt, extra="Score band")

    # ---------------- How to read this
    w = wb.add_worksheet("How to read this")
    w.hide_gridlines(2)
    w.set_column(0, 0, 28)
    w.set_column(1, 1, 100)
    w.write_string(0, 0, "How to read this file", title)
    notes = [
        ("Treated", "A child with ADMINISTRATION_SUCCESS in that cycle. Each ID is counted once per cycle."),
        ("Cohort %", "Children treated in Cycle 1 AND every cycle up to the one shown, divided by Cycle 1 children."),
        ("PES method", "Made by PES University for eGov. It gives every pair of look-alike children a match score from "
                       "0% to 100%. Used exactly as written - same weights, limits and rules."),
        ("Which children are compared", "Same cycle, and one of: (1) ward + birth year + gender, (2) ward + name sound, "
                                        "(3) ward + first word of head name + gender, (4) name sound + birth year + gender. "
                                        "Groups bigger than 60 are skipped (PES rule)."),
        ("How the score is made", "First name 34 points, household head 26, birth date 18, GPS 14 (full at 0 m, none at "
                                  "500 m), other names 8. Empty field: its points go to the others."),
        ("Duplicate", "82% or more: counted as one child; the ID treated first is kept (green rows)."),
        ("Check by hand", "62% to 82%: possibly the same child, NOT merged (amber rows; full list in the CSV)."),
        ("Protected siblings", "82%+ but within 50 m, same head, different first name (e.g. twins): NOT merged (blue rows)."),
        ("Our data in PES fields", "father = household head, first name = first word of child name, other names = the rest, "
                                   "birth date = visit month minus age in months, area = LGA + ward."),
        ("Known weak spot", "GPS is only 14 of 100 points: two children with the same common name, same head name and same "
                            "age can pass 82% even far apart, and matches can chain into big groups (largest here: "
                            f"{R['biggest']} IDs). The Reason column shows the distance."),
        ("Adds a cycle", "The duplicate ID was treated in a cycle where the kept ID was not."),
        ("Counted twice", "This ID and another ID of the same child were both treated in that cycle."),
        ("Privacy", "Contains child and household head names. Internal use only."),
    ]
    for i, (a, b) in enumerate(notes, start=2):
        w.write_string(i, 0, a, tt)
        w.write_string(i, 1, b, wrap)
        w.set_row(i, 33 if len(b) > 110 else 18)
    impact.activate()
    wb.close()
    log(f"saved {out}")


# ======================================================================================
# MAIN
# ======================================================================================
INPUT_KEY = [None]


def main():
    ram_guard()
    resolve_input()
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(WORK_DIR, exist_ok=True)
    INPUT_KEY[0] = (os.path.basename(INPUT_ZIP), os.path.getsize(INPUT_ZIP), os.path.getmtime(INPUT_ZIP), TEST_LGA)
    log(f"STEP 1/5  read the extract: {INPUT_ZIP}" + (f" (LGA {TEST_LGA} only)" if TEST_LGA else ""))
    parts = read_extract()
    log(f"STEP 2/5  PES per cycle ({WORKERS} worker processes)")
    with Pool(WORKERS) as pool:
        R = compute(parts, pool)
    log("STEP 5/5  write the Excel workbook")
    tag = f"_TEST_{TEST_LGA}" if TEST_LGA else ""
    write(R, os.path.join(OUT_DIR, f"{STATE}_PES_Cohort{tag}.xlsx"))
    b, a = R["before"].iloc[-1], R["after"].iloc[-1]
    k = f"C1..{len(CYCLES)}"
    log(f"DONE in {(time.time() - T0) / 60:.1f} min. Cohort all {len(CYCLES)} cycles: with duplicates "
        f"{b[k] / b['C1']:.2%} -> without {a[k] / a['C1']:.2%}; merged IDs {len(R['merged_df']):,}")


if __name__ == "__main__":
    main()
