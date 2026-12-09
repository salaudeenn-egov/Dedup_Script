"""
AI INNOVATION DUPLICATE CHECK + COHORT  (one script, start to end)
=================================================================
What it does, in plain words
  1. Reads the children-treated extract (the zip in data/), every cycle, only the columns the method uses.
  2. Runs the AI Innovation team's method (github.com/singhalkarun/nigeria-hcm-dedup, rule set "s"),
     ported to Python step for step (the ENGINE section below, unchanged; their 32 test scenarios pass):
        step 3  shortlist pairs: same household / within 100 m / same phone, AND a name key
                (same name, same words, first-word sound, full sound, shared word), birth dates <= 430 days apart
        step 4  name test: same / different order / spelled differently / sounds the same
        step 5  link two IDs only when the names match AND (same household, OR same head name within 50 m)
                AND the birth dates agree; linked IDs form one group (= one child)
  3. Kept ID = first come: the child with the earliest Timestamp (visit time on the phone) in each group;
     ties -> smaller ID.
  4. Counts the cohort (children treated in Cycle 1 AND every later cycle) with and without duplicates.
     Treated = ADMINISTRATION_SUCCESS, each ID once per cycle.
  5. Writes one Excel workbook (output/<STATE>_AII_Cohort.xlsx):
        Impact              cohort before / after, what was found per cycle, cycle by cycle
        With duplicates     per-LGA cohort, every ID counted
        Without duplicates  per-LGA cohort, merged IDs counted as one child
        Duplicates found    one row per merged ID: both IDs + Beneficiary IDs, both children's details and
                            first-visit times, why they were linked, treated cycles, counted twice per cycle.
                            Yellow = possible twins (information only, nothing is un-merged):
                              dark yellow  = different first name + same CDD + entered under 1 min apart
                              light yellow = different first name AND (same household + same birth date,
                                             OR same CDD + entered 1 to 30 min apart)

How to run
  pip install pandas numpy python-calamine xlsxwriter metaphone jellyfish psutil
  python run_ai_innovation_dedup.py
  Settings are just below. A quick test on one LGA: TEST_LGA = "Toto".
  Needs about 5 GB of free RAM for the full state: close other apps first. The run stops cleanly if RAM
  gets low; each part read is kept in work/ so a re-run continues from there.

Contains child names: internal use only.
"""
import glob
import math
import os
import pickle
import re
import sys
import time
import unicodedata
import zipfile
from collections import defaultdict
from functools import lru_cache

import numpy as np
import pandas as pd

try:
    from metaphone import doublemetaphone
except ImportError:
    sys.exit("pip install metaphone")
try:
    from jellyfish import levenshtein_distance
except ImportError:
    sys.exit("pip install jellyfish")

HERE = os.path.dirname(os.path.abspath(__file__))

# ============================== SETTINGS ==============================
STATE = "Nasarawa"
INPUT_ZIP = os.path.join(HERE, "data", "Nasarawa_CHILDREN_TREATED_DEDUP_20261208_090513.zip")
CYCLES = ["01", "02", "03", "04", "05"]
TREATED = ["ADMINISTRATION_SUCCESS"]  # rows that count as treated in the cohort
TEST_LGA = ""                         # "" = all LGAs; e.g. "Toto" = quick test on one LGA
OUT_DIR = os.path.join(HERE, "output")
WORK_DIR = os.path.join(HERE, "work", "aii")
WAT_HOURS = 1                         # timestamps shown in Nigeria time (UTC + 1)
TWIN_GAP_MIN = 30                     # light yellow: same CDD + entered within this many minutes
POTENTIAL_MIN = 1                     # dark yellow: same CDD + entered under this many minutes
MIN_FREE_MB = 600                     # stop cleanly if free RAM falls below this (0 = off)
LOW_FREE_MB = 1500                    # between parts: below this, wait for RAM (close other apps)
WAIT_MAX_MIN = 10                     # ... for at most this many minutes, then carry on
USE_CACHE = True                      # reuse the method result of the last run with the same input
# ======================================================================

# The AI Innovation method's own settings (rule set "s", config/rulesets.toml) - do not change
COLUMNS = {                           # report columns the method needs
    "id": "Individual ID", "name": "Child Name", "age_months": "Age", "gender": "Gender",
    "head_name": "Household Head Name", "lat": "latitude", "lon": "longitude", "time": "Timestamp",
    "cycle": "Cycle Index", "status": "Administration Status", "lga": "LGA", "ward": "Ward", "user": "Username",
}
OPTIONAL = {                          # extract columns used when present (None = absent)
    "household_id": "Household ID", "date_of_birth": "Date of Birth", "given_name": "Given Name",
    "family_name": "Family Name", "is_head": "Is Head", "individual_gender": "Individual Gender",
    "registered_time": "Registered Time", "registered_by": "Registered By",
    "head_id": "Head Individual ID", "head_name_index": "Head Name (index)", "head_gender": "Head Gender",
    "phone_hash": "Head Phone Hash", "household_lat": "Household Latitude", "household_lon": "Household Longitude",
    "household_members": "Household Members", "locality": "Locality Code", "campaign": None,
}
RULESET = dict(name="s", care="head", head_dist_m=50, phone_max=10, tol=3, xdays=60, xband=False)
DOB_GAP = 430                         # step 3: birth dates not more than 430 days apart
NEAR_M = 100                          # step 3: households not more than 100 m apart
PHONE_GROUP_MAX = 50                  # step 3: phone on 50 households or fewer
CHUNK_ROWS = 3_000_000                # rows per join chunk in step 3 (set from free RAM at run time)

# ======================================================================================
# ENGINE - the AI Innovation method (from aii_dedup.py, unchanged; self-test 32/32)
#   stage() = their stage.sql, candidates()/name_test()/household_pairs()/facts() = pairs.sql,
#   resolve()/components() = resolve.sql, build_tables() = turns the extract into their tables
# ======================================================================================
SIMILAR = ("order", "letter", "groups", "sound")
T0 = time.time()


def log(*a):
    el = int(time.time() - T0)
    print(f"[{time.strftime('%H:%M:%S')} +{el // 60}m{el % 60:02d}s]", *a, flush=True)


# ============================== name functions (sql/lib/names.sql) ==============================
_NON = re.compile(r"[^a-z]+")


def _s(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return ""
    return str(v)


def nm(gn, fn=""):
    """lower(unaccent(gn || ' ' || fn)), every run of non a-z -> one space, trim."""
    s = unicodedata.normalize("NFKD", f"{_s(gn)} {_s(fn)}")
    s = "".join(ch for ch in s if not unicodedata.combining(ch)).lower()
    return _NON.sub(" ", s).strip()


def word_near(x, y):
    return x == y or (len(x) >= 4 and len(y) >= 4 and abs(len(x) - len(y)) <= 1 and levenshtein_distance(x, y) <= 1)


def _trigrams(w):
    p = "  " + w + " "
    return {p[i:i + 3] for i in range(len(p) - 2)}


def similarity(a, b):
    """pg_trgm similarity of two one-word strings."""
    if not a or not b:
        return 0.0
    ta, tb = _trigrams(a), _trigrams(b)
    return len(ta & tb) / len(ta | tb)


def name_rel(a, b):
    if not a or not b:
        return "other"
    if a.replace(" ", "") == b.replace(" ", ""):
        return "same"
    wa, wb = a.split(" "), b.split(" ")
    if len(wa) == len(wb):
        if sorted(wa) == sorted(wb):
            return "order"
        hit, eq = True, 0
        sb, sa = set(wb), set(wa)
        for x in wa:
            if x in sb:
                eq += 1
                continue
            if not any(word_near(x, y) for y in wb):
                hit = False
                break
        if hit:
            for y in wb:
                if y in sa:
                    continue
                if not any(word_near(x, y) for x in wa):
                    hit = False
                    break
        if hit and eq >= 1:
            return "letter"
    if similarity(a.replace(" ", ""), b.replace(" ", "")) >= 0.7:
        return "groups"
    return "other"


@lru_cache(maxsize=None)
def dmeta(w):
    """PostgreSQL fuzzystrmatch dmetaphone = primary Double Metaphone code, cut to 4 characters (assumed)."""
    return (doublemetaphone(w)[0] or "")[:4]


def snd(n):
    if not n:
        return None
    s = " ".join(dmeta(w) for w in n.split(" ")).strip(" ")
    return s or None


def rel5(a, b, sa, sb):
    if a.replace(" ", "") == b.replace(" ", ""):
        return "same"
    r = name_rel(a, b)
    if r != "other":
        return r
    if sa is not None and sa == sb:
        return "sound"
    return "other"


def haversine(lat1, lon1, lat2, lon2):
    lat1, lon1, lat2, lon2 = (np.radians(np.asarray(x, dtype=float)) for x in (lat1, lon1, lat2, lon2))
    h = np.sin((lat2 - lat1) / 2) ** 2 + np.cos(lat1) * np.cos(lat2) * np.sin((lon2 - lon1) / 2) ** 2
    return 6371000 * 2 * np.arcsin(np.sqrt(np.clip(h, 0, 1)))


def months_between(d0, d1):
    """age(d1, d0) in whole months (PostgreSQL age())."""
    m = (d1.year - d0.year) * 12 + (d1.month - d0.month)
    if d1.day < d0.day:
        m -= 1
    return m


# ============================== step 2: stage (sql/stage/stage.sql) ==============================
def stage(ind, hh):
    """ind: id, gn, fn, dob (datetime64[D] or NaT), gender, created (UTC Timestamp), created_by, hh, is_head,
            campaigns (tuple).   hh: id, head_id, members, loc, lat, lon, head_sex (or None), phone_hash.
       Returns ti, th with integer keys (ix = rank of the id, so the smallest ix = the smallest id)."""
    ti = ind.sort_values("id", kind="stable").reset_index(drop=True).copy()
    ti["ix"] = np.arange(len(ti), dtype=np.int64)
    cd = ti["created"].dt.tz_convert("Africa/Lagos").dt.tz_localize(None).dt.normalize()
    ti["cd"] = cd
    ti["nm"] = [nm(g, f) for g, f in zip(ti["gn"], ti["fn"])]
    ti["nm2"] = ti["nm"].str.replace(" ", "", regex=False)
    ti["named"] = [(_s(g).strip() + _s(f).strip()) != "" for g, f in zip(ti["gn"], ti["fn"])]
    ti["snd"] = [snd(n) for n in ti["nm"]]
    ti["srt"] = [" ".join(sorted(n.split(" "))) for n in ti["nm"]]
    ti["mp"] = [dmeta(n.split(" ")[0]) if n else "" for n in ti["nm"]]
    ti["nw"] = [len(n.split(" ")) if n else 0 for n in ti["nm"]]
    ti["l2"] = ti["nm2"].str.len()
    dob = ti["dob"]
    ti["typed"] = dob.notna() & (dob.dt.day == cd.dt.day)
    ti["dobd"] = ((dob - pd.Timestamp("1970-01-01")).dt.days).astype("float")     # days, NaN = none
    ti["cdd"] = (cd - pd.Timestamp("1970-01-01")).dt.days.astype(np.int64)
    ti["age_m"] = [months_between(d, c) if pd.notna(d) else np.nan for d, c in zip(dob, cd)]
    ti["gender"] = ti["gender"].fillna("").astype(str)

    th = hh.copy().reset_index(drop=True)
    th["hx"] = np.arange(len(th), dtype=np.int64)
    gps = th["lat"].notna() & th["lon"].notna()
    th["cy"] = np.where(gps, np.floor(th["lat"].astype(float) * 1000), np.nan)
    th["cx"] = np.where(gps, np.floor(th["lon"].astype(float) * 1000), np.nan)
    # head name keys: from the head individual when it is in the data, else the given head name
    head = ti.set_index("id")
    hn = []
    for hid, given in zip(th["head_id"], th.get("head_name", pd.Series([""] * len(th)))):
        if isinstance(hid, str) and hid in head.index:
            hn.append(head.at[hid, "nm"])
        else:
            hn.append(nm(given, ""))
    th["head_nm"] = hn
    th["head_nm2"] = th["head_nm"].str.replace(" ", "", regex=False)
    th["head_snd"] = [snd(n) for n in th["head_nm"]]
    th["head_srt"] = [" ".join(sorted(n.split(" "))) for n in th["head_nm"]]
    th["head_mp"] = [dmeta(n.split(" ")[0]) if n else "" for n in th["head_nm"]]
    th["head_nw"] = [len(n.split(" ")) if n else 0 for n in th["head_nm"]]
    th["head_l2"] = th["head_nm2"].str.len()
    if "head_sex" not in th or th["head_sex"].isna().all():
        th["head_sex"] = [head.at[h, "gender"] if isinstance(h, str) and h in head.index else "" for h in th["head_id"]]
    th["head_sex"] = th["head_sex"].fillna("").astype(str)
    ph = th["phone_hash"].replace("", np.nan) if "phone_hash" in th else pd.Series(np.nan, index=th.index)
    th["phone_hash"] = ph
    th["phone_n"] = ph.map(ph.value_counts()).astype("float")
    hx = dict(zip(th["id"], th["hx"]))
    ti["hx"] = ti["hh"].map(hx).astype("float")                                   # NaN = no household
    return ti, th


# ============================== step 3 + 4: pairs (sql/pairs/pairs.sql) ==============================
WAYS = {1: "same household", 2: "within 100 m", 4: "same phone"}
KEYS = {1: "same name", 2: "same words", 4: "first-word sound", 8: "full sound", 16: "shared word"}
OFFS = [(dy, dx) for dy in (-1, 0, 1) for dx in (-1, 0, 1)]


def _codes(a, b, n):
    lo, hi = np.minimum(a, b), np.maximum(a, b)
    return lo.astype(np.int64) * n + hi.astype(np.int64)


def _join(d, key, way, extra_eq=()):
    """Self-join of d on key (+ same hh / grid neighbours / same phone group). Returns pair codes (a<b)."""
    n = NTOT[0]
    if way == 1:
        on = ["hx", key, *extra_eq]
        L, R = d, d
    elif way == 4:
        on = ["pg", key, *extra_eq]
        L = R = d[d["pg"].notna()]
    else:
        on = [key, "cy", "cx", *extra_eq]
        R = d[d["cy"].notna()]
        L = pd.concat([R.assign(cy=R["cy"] + dy, cx=R["cx"] + dx) for dy, dx in OFFS], ignore_index=True)
    cols = list(dict.fromkeys(["ix", "hx", "dobd", "lat", "lon", "nw", "l2"] + on))
    m = L[cols].merge(R[cols], on=on, suffixes=("_a", "_b"))
    keep = (m["ix_b"] > m["ix_a"]) & ((m["dobd_b"] - m["dobd_a"]).abs() <= DOB_GAP)
    if way != 1:
        hx_a = m["hx_a"] if "hx_a" in m else m["hx"]
        hx_b = m["hx_b"] if "hx_b" in m else m["hx"]
        keep &= hx_a != hx_b
    if key == "w":
        keep &= (m["nw_a"] == m["nw_b"]) & ((m["l2_a"] - m["l2_b"]).abs() <= 1)
    m = m[keep]
    if way == 2:
        m = m[haversine(m["lat_a"], m["lon_a"], m["lat_b"], m["lon_b"]) <= NEAR_M]
    return _codes(m["ix_a"].to_numpy(), m["ix_b"].to_numpy(), n)


def _chunks(d, key):
    """Split d by a hash of the key so each join stays small (exact: equal keys stay in one chunk)."""
    k = max(1, int(len(d) * 9 // CHUNK_ROWS) + 1)
    if k == 1:
        yield d
        return
    hv = pd.util.hash_pandas_object(d[key], index=False).to_numpy() % k
    for i in range(k):
        yield d[hv == i]


NTOT = [0]


def candidates(ti, th, use_phone):
    NTOT[0] = len(ti)
    c = ti[(ti["nm2"] != "") & ti["dobd"].notna() & ti["hx"].notna()].copy()
    c["hx"] = c["hx"].astype(np.int64)
    h = th.set_index("hx")
    c["cy"] = c["hx"].map(h["cy"])
    c["cx"] = c["hx"].map(h["cx"])
    c["lat"] = c["hx"].map(h["lat"]).astype(float)
    c["lon"] = c["hx"].map(h["lon"]).astype(float)
    pg = h["phone_hash"].where(h["phone_n"] <= PHONE_GROUP_MAX)
    c["pg"] = c["hx"].map(pg)
    c["mpk"] = c["mp"].replace("", np.nan)
    c["sndk"] = c["snd"]
    cw = c[["ix", "hx", "dobd", "lat", "lon", "nw", "l2", "cy", "cx", "pg", "nm"]].copy()
    cw["w"] = cw["nm"].str.split(" ")
    cw = cw.explode("w")
    cw = cw[cw["w"].str.len() >= 2].drop_duplicates(["ix", "w"])
    log(f"step 3: {len(c):,} individuals can pair (name + birth date + household); {len(cw):,} name words")
    parts, stats = [], []
    ways = [1, 2] + ([4] if use_phone else [])
    for way in ways:
        for kb, key in ((1, "nm2"), (2, "srt"), (4, "mpk"), (8, "sndk"), (16, "w")):
            src = cw if key == "w" else c
            src = src[src[key].notna()]
            got = [ _join(part, key, way) for part in _chunks(src, key)]
            codes = np.unique(np.concatenate(got)) if got else np.array([], dtype=np.int64)
            stats.append({"way": WAYS[way], "key": KEYS[kb], "pairs": len(codes)})
            parts.append(pd.DataFrame({"code": codes, "way": np.int8(way), "key": np.int8(kb)}))
            log(f"   {WAYS[way]:<15} {KEYS[kb]:<17} {len(codes):>12,}")
    allp = pd.concat(parts, ignore_index=True)
    g = allp.groupby("code").agg(way=("way", lambda s: int(np.bitwise_or.reduce(s.to_numpy()))),
                                 key=("key", lambda s: int(np.bitwise_or.reduce(s.to_numpy())))).reset_index()
    log(f"step 3: distinct candidate pairs {len(g):,}")
    return g, pd.DataFrame(stats)


def name_test(ti, cand):
    n = NTOT[0]
    a = (cand["code"] // n).to_numpy()
    b = (cand["code"] % n).to_numpy()
    NM, SN = ti["nm"].to_numpy(), ti["snd"].to_numpy()
    cache = {}
    rel = []
    for i, j in zip(a, b):
        k = (NM[i], NM[j])
        r = cache.get(k)
        if r is None:
            r = rel5(NM[i], NM[j], SN[i], SN[j])
            cache[k] = r
        rel.append(r)
    p = cand.assign(a=a, b=b, rel=rel)
    log("step 4: name labels " + ", ".join(f"{k} {v:,}" for k, v in p["rel"].value_counts().items()))
    return p[p["rel"] != "other"].reset_index(drop=True), p["rel"].value_counts()


def household_pairs(th, p1, ti, full):
    """sql 4: pairs of households (those of the individual pairs; with full=True also head-name blocking)."""
    n = max(len(th), 1)
    hxa = ti["hx"].to_numpy()[p1["a"].to_numpy()]
    hxb = ti["hx"].to_numpy()[p1["b"].to_numpy()]
    d = hxa != hxb
    codes = [_codes(hxa[d].astype(np.int64), hxb[d].astype(np.int64), n)]
    if full:
        hk = th[th["head_nm2"] != ""].copy()
        hk["pg"] = hk["phone_hash"].where(hk["phone_n"] <= PHONE_GROUP_MAX)
        hk["head_mpk"] = hk["head_mp"].replace("", np.nan)
        hkw = hk[["hx", "head_nm", "head_nw", "head_l2", "cy", "cx", "lat", "lon", "pg"]].copy()
        hkw["w"] = hkw["head_nm"].str.split(" ")
        hkw = hkw.explode("w")
        hkw = hkw[hkw["w"].str.len() >= 2].drop_duplicates(["hx", "w"])
        for key, src in (("head_nm2", hk), ("head_srt", hk), ("head_mpk", hk), ("head_snd", hk), ("w", hkw)):
            s = src[src[key].notna()]
            for way in (2, 4):
                if way == 2:
                    R = s[s["cy"].notna()]
                    L = pd.concat([R.assign(cy=R["cy"] + dy, cx=R["cx"] + dx) for dy, dx in OFFS], ignore_index=True)
                    on = [key, "cy", "cx"]
                else:
                    L = R = s[s["pg"].notna()]
                    on = ["pg", key]
                cols = list(dict.fromkeys(["hx", "lat", "lon"] + (["head_nw", "head_l2"] if key == "w" else []) + on))
                m = L[cols].merge(R[cols], on=on, suffixes=("_a", "_b"))
                m = m[m["hx_b"] > m["hx_a"]]
                if key == "w":
                    m = m[(m["head_nw_a"] == m["head_nw_b"]) & ((m["head_l2_a"] - m["head_l2_b"]).abs() <= 1)]
                if way == 2:
                    m = m[haversine(m["lat_a"], m["lon_a"], m["lat_b"], m["lon_b"]) <= NEAR_M]
                codes.append(_codes(m["hx_a"].to_numpy(), m["hx_b"].to_numpy(), n))
    hc = np.unique(np.concatenate(codes))
    a, b = hc // n, hc % n
    T = th.set_index("hx")
    x, y = T.loc[a], T.loc[b]
    head_rel = []
    for xn, yn, xs, ys, x2, y2 in zip(x["head_nm"], y["head_nm"], x["head_snd"], y["head_snd"], x["head_nm2"], y["head_nm2"]):
        head_rel.append("none" if x2 == "" or y2 == "" else rel5(xn, yn, xs, ys))
    hp = pd.DataFrame({
        "a": a, "b": b, "head_rel": head_rel,
        "head_same_sex": x["head_sex"].to_numpy() == y["head_sex"].to_numpy(),
        "dist_m": haversine(x["lat"].to_numpy(dtype=float), x["lon"].to_numpy(dtype=float),
                            y["lat"].to_numpy(dtype=float), y["lon"].to_numpy(dtype=float)),
        "same_phone": (x["phone_hash"].notna().to_numpy() & (x["phone_hash"].to_numpy() == y["phone_hash"].to_numpy())),
    })
    hp["phone_n"] = np.where(hp["same_phone"], x["phone_n"].to_numpy(), np.nan)
    log(f"household pairs {len(hp):,}")
    return hp


def facts(ti, p1, hp):
    a, b = p1["a"].to_numpy(), p1["b"].to_numpy()
    T = ti
    p = p1.copy()
    p["hh_a"], p["hh_b"] = T["hx"].to_numpy()[a], T["hx"].to_numpy()[b]
    p["same_sex"] = T["gender"].to_numpy()[a] == T["gender"].to_numpy()[b]
    p["gap"] = T["dobd"].to_numpy()[b] - T["dobd"].to_numpy()[a]
    p["reg_gap"] = T["cdd"].to_numpy()[b] - T["cdd"].to_numpy()[a]
    p["head_a"], p["head_b"] = T["is_head"].to_numpy()[a], T["is_head"].to_numpy()[b]
    p["typed_a"], p["typed_b"] = T["typed"].to_numpy()[a], T["typed"].to_numpy()[b]
    cb = T["created_by"].astype(str).to_numpy()
    p["same_login"] = cb[a] == cb[b]
    ct = T["created"].astype("int64").to_numpy() // 10**9
    p["min10"] = np.abs(ct[b] - ct[a]) <= 600
    p["same_hh"] = p["hh_a"] == p["hh_b"]
    lo, hi = np.minimum(p["hh_a"], p["hh_b"]), np.maximum(p["hh_a"], p["hh_b"])
    h = hp.set_index(["a", "b"])
    j = pd.DataFrame({"a": lo.astype(np.int64), "b": hi.astype(np.int64)}).join(h, on=["a", "b"])
    for c in ("dist_m", "head_rel", "head_same_sex", "same_phone", "phone_n"):
        p[c] = j[c].to_numpy()
    p["same_phone"] = p["same_phone"].fillna(False).astype(bool)
    return p


# ============================== step 5: resolve (sql/resolve/resolve.sql) ==============================
def components(n, a, b):
    """Union-find; label = smallest index of the component. Returns label per vertex 0..n-1."""
    par = np.arange(n, dtype=np.int64)

    def find(x):
        r = x
        while par[r] != r:
            r = par[r]
        while par[x] != r:
            par[x], x = r, par[x]
        return r

    for x, y in zip(a, b):
        rx, ry = find(int(x)), find(int(y))
        if rx != ry:
            if rx < ry:
                par[ry] = rx
            else:
                par[rx] = ry
    return np.array([find(i) for i in range(n)], dtype=np.int64)


def resolve(ti, th, p, hp, rs, cross):
    use_head, use_phone = rs["care"] in ("head", "both"), rs["care"] in ("phone", "both")
    cs = ti["campaigns"].to_numpy()
    a, b = p["a"].to_numpy(), p["b"].to_numpy()
    one = np.array([bool(set(cs[i]) & set(cs[j])) for i, j in zip(a, b)], dtype=bool)
    name_ok = (p["rel"].to_numpy() == "same") | p["same_sex"].to_numpy()
    gap, rg = p["gap"].to_numpy(), p["reg_gap"].to_numpy()
    birth_one = one & ((gap == 0) | (np.abs(np.abs(gap) - np.abs(rg)) <= rs["tol"]))
    sh = p["same_hh"].to_numpy()
    nh = ~sh & ~p["head_a"].to_numpy().astype(bool) & ~p["head_b"].to_numpy().astype(bool)
    hr = p["head_rel"].to_numpy()
    head_ok = (hr == "same") | (np.isin(hr, SIMILAR) & (p["head_same_sex"].to_numpy() == True))  # noqa: E712
    dist = p["dist_m"].to_numpy(dtype=float)
    care_head = nh & head_ok & (dist <= rs["head_dist_m"])
    pn = p["phone_n"].to_numpy(dtype=float)
    care_phone = nh & p["same_phone"].to_numpy() & (pn <= rs["phone_max"])
    ok = name_ok & (sh | (use_head & care_head) | (use_phone & care_phone))
    p = p.assign(one_campaign=one, name_ok=name_ok, birth_one=birth_one, care_head=care_head,
                 care_phone=care_phone, ok=ok)
    p["link"] = ok & one & birth_one
    n = len(ti)
    L = p[p["link"]]
    u = components(n, L["a"].to_numpy(), L["b"].to_numpy())            # step 1 units
    ucs = defaultdict(set)
    for i, c in enumerate(cs):
        ucs[u[i]].update(c)
    # step 2: across campaigns, one to one
    xl = set()
    X = p[p["ok"] & ~p["one_campaign"]]
    for i, j, g, ca_i in zip(X["a"], X["b"], X["gap"], (cs[k] for k in X["a"])):
        ua, ub = u[i], u[j]
        ya, yb = ucs[ua], ucs[ub]
        for ca, cb in cross:
            m1 = ca in ya and cb not in ya and cb in yb and ca not in yb
            m2 = cb in ya and ca not in ya and ca in yb and cb not in yb
            if not (m1 or m2):
                continue
            dg = g if ca in ca_i else -g
            if abs(g) <= rs["xdays"] or (rs["xband"] and 301 <= dg <= 430):
                xl.add((ca, cb, ua if ca in ya else ub, ub if ca in ya else ua))
    ca_cnt, cb_cnt = defaultdict(int), defaultdict(int)
    for ca, cb, x, y in xl:
        ca_cnt[(ca, cb, x)] += 1
        cb_cnt[(ca, cb, y)] += 1
    xk = [(x, y) for ca, cb, x, y in xl if ca_cnt[(ca, cb, x)] == 1 and cb_cnt[(ca, cb, y)] == 1]
    # households
    hrel = hp["head_rel"].to_numpy()
    hok = (hrel == "same") | (np.isin(hrel, SIMILAR) & hp["head_same_sex"].to_numpy())
    hcare = np.zeros(len(hp), dtype=bool)
    if use_head:
        hcare |= hp["dist_m"].to_numpy(dtype=float) <= rs["head_dist_m"]
    if use_phone:
        hcare |= hp["same_phone"].to_numpy() & (hp["phone_n"].to_numpy(dtype=float) <= rs["phone_max"])
    hl = hp[hok & hcare]
    ix_of = dict(zip(ti["id"], ti["ix"]))
    head_ix = th["head_id"].map(ix_of).to_numpy()
    e2 = list(xk)
    for x, y in zip(hl["a"], hl["b"]):
        ha, hb = head_ix[x], head_ix[y]
        if not (pd.isna(ha) or pd.isna(hb)) and u[int(ha)] != u[int(hb)]:
            e2.append((u[int(ha)], u[int(hb)]))
    g2 = components(n, [x for x, _ in e2], [y for _, y in e2])
    golden = g2[u]
    gh = components(len(th), hl["a"].to_numpy(), hl["b"].to_numpy())
    st = {"links_one_campaign": int(p["link"].sum()), "pairs_across": int(len(X)), "unit_links_across": len(xl),
          "one_to_one": len(xk), "household_links": len(hl), "unique_individuals": int(len(np.unique(golden))),
          "unique_households": int(len(np.unique(gh)))}
    return golden, gh, p, st


def run_engine(ind, hh, rs=RULESET, cross=(), full_households=True, use_phone_way=True):
    ti, th = stage(ind, hh)
    cand, kstats = candidates(ti, th, use_phone_way)
    p1, labels = name_test(ti, cand)
    hp = household_pairs(th, p1, ti, full_households)
    p = facts(ti, p1, hp)
    golden, gh, p, st = resolve(ti, th, p, hp, rs, cross)
    ti["golden_ix"] = golden
    ti["golden_id"] = ti["id"].to_numpy()[golden]
    th["golden_hh"] = th["id"].to_numpy()[gh]
    return dict(ti=ti, th=th, cand=cand, kstats=kstats, labels=labels, hp=hp, pairs=p, stats=st)



def build_tables(df):
    C, O = COLUMNS, {k: (v if v and v in df.columns else None) for k, v in OPTIONAL.items()}
    used = {k: v for k, v in O.items() if v}
    missing = [k for k, v in O.items() if not v]
    df = df.copy()
    df["_ts"] = pd.to_datetime(df[C["time"]], errors="coerce", utc=True)
    for c in (C["lat"], C["lon"]):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    bad = ~((df[C["lat"]].abs() > 0.01) & (df[C["lon"]].abs() > 0.01))
    df.loc[bad, [C["lat"], C["lon"]]] = np.nan
    df = df.sort_values(["_ts"], kind="stable")
    k = df.drop_duplicates(C["id"]).set_index(C["id"])                 # first visit of each child
    gps = df.dropna(subset=[C["lat"], C["lon"]]).drop_duplicates(C["id"]).set_index(C["id"])
    ind = pd.DataFrame({"id": k.index.astype(str)})
    idx = ind["id"]
    if O["given_name"] or O["family_name"]:
        gn = k[O["given_name"]].reindex(idx).to_numpy() if O["given_name"] else ""
        fn = k[O["family_name"]].reindex(idx).to_numpy() if O["family_name"] else ""
        ind["gn"], ind["fn"] = gn, fn
        empty = [nm(g, f) == "" for g, f in zip(ind["gn"], ind["fn"])]
        ind.loc[empty, "gn"] = k[C["name"]].reindex(idx).to_numpy()[empty]       # report name if index name empty
        ind.loc[empty, "fn"] = ""
    else:
        ind["gn"], ind["fn"] = k[C["name"]].reindex(idx).to_numpy(), ""
    sex = k[O["individual_gender"]].reindex(idx) if O["individual_gender"] else None
    rep_sex = k[C["gender"]].reindex(idx)
    ind["gender"] = (sex.where(sex.notna() & (sex.astype(str).str.strip() != ""), rep_sex) if sex is not None
                     else rep_sex).fillna("").astype(str).str.upper().str.strip().to_numpy()
    first_ts = k["_ts"].reindex(idx)
    if O["registered_time"]:
        rt = pd.to_datetime(k[O["registered_time"]].reindex(idx), errors="coerce", utc=True)
        ind["created"] = rt.fillna(first_ts).to_numpy()
    else:
        ind["created"] = first_ts.to_numpy()
    ind["created"] = pd.to_datetime(ind["created"], utc=True)
    ind["created_by"] = (k[O["registered_by"]].reindex(idx) if O["registered_by"] else k[C["user"]].reindex(idx)).astype(str).to_numpy()
    # date of birth
    cd = ind["created"].dt.tz_convert("Africa/Lagos").dt.tz_localize(None).dt.normalize()
    age = pd.to_numeric(k[C["age_months"]].reindex(idx), errors="coerce").round().to_numpy()
    tot = cd.dt.year * 12 + cd.dt.month - 1 - age
    ok = ~np.isnan(tot)
    der = pd.Series(pd.NaT, index=ind.index, dtype="datetime64[ns]")
    if ok.any():
        y, m = (tot[ok] // 12).astype(int), (tot[ok] % 12 + 1).astype(int)
        start = pd.to_datetime(pd.DataFrame({"year": y, "month": m, "day": 1}))
        dim = start.dt.days_in_month.to_numpy()
        der[ok] = (start + pd.to_timedelta(np.minimum(cd[ok].dt.day.to_numpy(), dim) - 1, unit="D")).to_numpy()
    if O["date_of_birth"]:
        real = pd.to_datetime(k[O["date_of_birth"]].reindex(idx), errors="coerce").reset_index(drop=True)
        ind["dob"] = real.fillna(der)
        ind["dob_source"] = np.where(real.notna(), "index", np.where(der.notna(), "age", "none"))
    else:
        ind["dob"] = der
        ind["dob_source"] = np.where(der.notna(), "age", "none")
    ind["is_head"] = (k[O["is_head"]].reindex(idx).astype(str).str.lower().isin(["true", "1", "yes"]).to_numpy()
                      if O["is_head"] else False)
    ind["campaigns"] = [(str(c),) for c in (k[O["campaign"]].reindex(idx) if O["campaign"] else ["C"] * len(idx))]
    # households
    if O["household_id"]:
        hcol = k[O["household_id"]].reindex(idx).astype(str)
        hcol = hcol.where(~hcol.isin(["", "nan", "None"]), "H-" + idx)
        ind["hh"] = hcol.to_numpy()
        hh_mode = "index"
    else:
        ind["hh"] = ("H-" + idx).to_numpy()
        hh_mode = "own"
    lat = gps[C["lat"]].reindex(idx).to_numpy()
    lon = gps[C["lon"]].reindex(idx).to_numpy()
    per = pd.DataFrame({"hh": ind["hh"], "id": idx, "lat": lat, "lon": lon,
                        "head_name": k[O["head_name_index"]].reindex(idx).to_numpy() if O["head_name_index"] else "",
                        "rep_head": k[C["head_name"]].reindex(idx).to_numpy(),
                        "head_id": k[O["head_id"]].reindex(idx).to_numpy() if O["head_id"] else None,
                        "head_sex": k[O["head_gender"]].reindex(idx).to_numpy() if O["head_gender"] else "",
                        "phone_hash": k[O["phone_hash"]].reindex(idx).to_numpy() if O["phone_hash"] else "",
                        "hlat": pd.to_numeric(k[O["household_lat"]].reindex(idx), errors="coerce").to_numpy() if O["household_lat"] else np.nan,
                        "hlon": pd.to_numeric(k[O["household_lon"]].reindex(idx), errors="coerce").to_numpy() if O["household_lon"] else np.nan,
                        "members": k[O["household_members"]].reindex(idx).to_numpy() if O["household_members"] else np.nan,
                        "loc": k[O["locality"]].reindex(idx).to_numpy() if O["locality"] else k[C["ward"]].reindex(idx).to_numpy()})
    per = per.sort_values("id")
    hh = per.groupby("hh", sort=True).agg(
        lat=("lat", "first"), lon=("lon", "first"), hlat=("hlat", "first"), hlon=("hlon", "first"),
        head_name=("head_name", "first"), rep_head=("rep_head", "first"), head_id=("head_id", "first"),
        head_sex=("head_sex", "first"), phone_hash=("phone_hash", "first"), members=("members", "first"),
        loc=("loc", "first")).reset_index().rename(columns={"hh": "id"})
    hgps = hh["hlat"].notna() & hh["hlon"].notna() & (hh["hlat"].abs() > 0.01) & (hh["hlon"].abs() > 0.01)
    hh["lat"] = np.where(hgps, hh["hlat"], hh["lat"])
    hh["lon"] = np.where(hgps, hh["hlon"], hh["lon"])
    hn = hh["head_name"].fillna("").astype(str)
    hh["head_name"] = np.where(hn.str.strip() != "", hn, hh["rep_head"].fillna("").astype(str))
    hh["head_sex"] = hh["head_sex"].fillna("").astype(str).str.upper().str.strip()
    hh["phone_hash"] = hh["phone_hash"].fillna("").astype(str).replace("nan", "")
    if not O["head_id"]:
        hh["head_id"] = None
    info = {"used": used, "missing": missing, "household_mode": hh_mode,
            "dob_from_index": int((ind["dob_source"] == "index").sum()),
            "dob_from_age": int((ind["dob_source"] == "age").sum()),
            "dob_none": int((ind["dob_source"] == "none").sum()),
            "phone": bool(O["phone_hash"]) and (hh["phone_hash"] != "").any()}
    meta = k[[C["lga"], C["ward"], C["user"], C["name"], C["head_name"], C["age_months"]]].reindex(idx).reset_index(drop=True)
    meta.columns = ["LGA", "Ward", "CDD", "Child", "Head", "Age"]
    meta["id"] = idx.to_numpy()
    return ind, hh[["id", "head_id", "members", "loc", "lat", "lon", "head_name", "head_sex", "phone_hash"]], info, meta


def cohort_table(dose, col, lga_of, cycles):
    h = pd.crosstab(dose[col], dose["cyc"]).reindex(columns=cycles, fill_value=0) > 0
    h["LGA"] = h.index.map(lga_of).fillna("")
    first = np.select([h[c] for c in cycles], list(range(1, len(cycles) + 1)), default=0)
    h["first"] = first
    rows = []
    for lga, g in list(h.groupby("LGA")) + [("Total", h)]:
        r = {"LGA": lga}
        chain = g[cycles[0]].copy()
        r["C1"] = int(chain.sum())
        for i in range(2, len(cycles) + 1):
            chain = chain & g[cycles[i - 1]]
            r[f"C1..{i}"] = int(chain.sum())
            r[f"new{i}"] = int((g["first"] == i).sum())
        r[f"cohort % (C1..{len(cycles)} / C1)"] = round(100 * r[f"C1..{len(cycles)}"] / r["C1"], 2) if r["C1"] else 0
        rows.append(r)
    return pd.DataFrame(rows)


# ======================================================================================
# READ THE EXTRACT (low RAM: one part at a time, only the needed columns, checkpoints)
# ======================================================================================
NEED = set(COLUMNS.values()) | {v for v in OPTIONAL.values() if v} | {"Beneficiary Id"}
_SHARE = {}                                                      # repeated text kept once (less RAM)
REPEATS = [0]


def free_mb():
    try:
        import psutil
        return psutil.virtual_memory().available // 2**20
    except ImportError:
        return None


def ram_note():
    try:
        import psutil
        return f"python {psutil.Process().memory_info().rss // 2**20:,} MB, free {free_mb():,} MB"
    except ImportError:
        return "RAM n/a"


def ram_guard():
    """Background check: stop the run cleanly before the PC runs out of RAM."""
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
                print(f"STOPPED: free RAM {free:,} MB is below {MIN_FREE_MB:,} MB "
                      f"(python {psutil.Process().memory_info().rss // 2**20:,} MB). Close other apps and run again "
                      "(parts already read are kept in work/).", flush=True)
                os._exit(3)
            time.sleep(2)
    threading.Thread(target=watch, daemon=True).start()


def wait_for_ram(label):
    t = time.time()
    while LOW_FREE_MB and (free_mb() or 10**9) < LOW_FREE_MB and time.time() - t < WAIT_MAX_MIN * 60:
        log(f"low RAM before {os.path.basename(label)}: {ram_note()} - waiting (close other apps)...")
        time.sleep(30)


def share(df):
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = [_SHARE.setdefault(v, v) if isinstance(v, str) else v for v in df[c]]
    return df


def read_part(path):
    """One Excel part, row by row: keep only the needed columns (and TEST_LGA rows)."""
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_path(path)
    frames = []
    for sheet in wb.sheet_names:
        it = wb.get_sheet_by_name(sheet).iter_rows()
        hdr = [str(h) for h in next(it, [])]
        keep = [(j, h) for j, h in enumerate(hdr) if h in NEED]
        if not keep:
            continue
        cols = {h: [] for _, h in keep}
        lj = hdr.index(COLUMNS["lga"]) if TEST_LGA and COLUMNS["lga"] in hdr else None
        for row in it:
            if lj is not None and str(row[lj]) != TEST_LGA:
                continue
            for j, h in keep:
                v = row[j] if j < len(row) else ""
                if v is None or v == "":
                    v = None
                elif isinstance(v, float) and v.is_integer():
                    v = str(int(v))                              # 6.0 -> "6"
                else:
                    v = str(v)
                cols[h].append(_SHARE.setdefault(v, v) if v is not None else None)
        frames.append(pd.DataFrame(cols, dtype=object))
        del it
    del wb
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=sorted(NEED))


def tidy(part, label):
    """Per part: required columns, cycle as 01..05, keep CYCLES, drop exact repeat rows (each part holds its own
    IDs of one cycle, so this equals doing it on the whole extract)."""
    miss = sorted(set(COLUMNS.values()) - set(part.columns))
    if miss:
        sys.exit(f"Required columns missing in {label}: {', '.join(miss)}")
    cy = part[COLUMNS["cycle"]].fillna("").astype(str).str.strip()
    cy = cy.where(~cy.str.isdigit(), cy.str.zfill(2))
    part[COLUMNS["cycle"]] = [_SHARE.setdefault(v, v) for v in cy]
    part = part[cy.isin(CYCLES).to_numpy()]
    n = len(part)
    part = part.drop_duplicates().reset_index(drop=True)
    REPEATS[0] += n - len(part)
    return part


def checkpoint_dir():
    """One folder per input (zip + size + time + cycles + test LGA); another input clears it."""
    d = os.path.join(WORK_DIR, "_checkpoint" + (f"_TEST_{TEST_LGA}" if TEST_LGA else ""))
    key = f"{os.path.basename(INPUT_ZIP)}|{os.path.getsize(INPUT_ZIP)}|{os.path.getmtime(INPUT_ZIP)}|{','.join(CYCLES)}"
    kf = os.path.join(d, "_input.txt")
    if os.path.isdir(d) and (not os.path.exists(kf) or open(kf, encoding="utf-8").read() != key):
        import shutil
        shutil.rmtree(d)
        log("checkpoints were for another input: cleared")
    os.makedirs(d, exist_ok=True)
    open(kf, "w", encoding="utf-8").write(key)
    return d


def read_extract():
    ck = checkpoint_dir()
    parts = []
    with zipfile.ZipFile(INPUT_ZIP) as z:
        names = sorted(n for n in z.namelist()
                       if os.path.basename(n).upper().startswith("CHILDREN_TREATED") and n.lower().endswith(".xlsx"))
        if not names:
            sys.exit(f"No CHILDREN_TREATED_*.xlsx files in {INPUT_ZIP}")
        for k, n in enumerate(names, start=1):
            f = os.path.join(ck, re.sub(r"[^A-Za-z0-9_.-]+", "_", n) + ".pkl")
            if os.path.exists(f):
                part = share(pd.read_pickle(f))
                log(f"  part {k}/{len(names)} {os.path.basename(n)}: {len(part):,} rows (saved earlier)")
            else:
                wait_for_ram(n)
                tmp = os.path.join(ck, "_part.xlsx")             # unzip one part to disk: less RAM
                with z.open(n) as src, open(tmp, "wb") as dst:
                    while True:
                        b = src.read(1 << 22)
                        if not b:
                            break
                        dst.write(b)
                part = tidy(read_part(tmp), n)
                os.remove(tmp)
                part.to_pickle(f + ".tmp")
                os.replace(f + ".tmp", f)
                log(f"  part {k}/{len(names)} {os.path.basename(n)}: {len(part):,} rows   [{ram_note()}]")
            parts.append(part)
    import gc
    df = pd.concat(parts, ignore_index=True)
    del parts[:]
    gc.collect()
    df["_treated"] = df[COLUMNS["status"]].astype(str).isin(TREATED)
    log(f"  rows {len(df):,} in cycles {', '.join(CYCLES)} (exact repeats removed {REPEATS[0]:,}); "
        f"treated rows {int(df['_treated'].sum()):,}   [{ram_note()}]")
    return df


# ======================================================================================
# FIRST COME, COHORT, DUPLICATES FOUND
# ======================================================================================
LABEL = {"same": "Same name", "order": "Same names, different order", "letter": "Name spelled differently",
         "groups": "Name spelled differently", "sound": "Name sounds the same"}


def reason(r, nm_a, nm_b):
    """Plain-words reason for a linked pair."""
    t = LABEL.get(r["rel"], str(r["rel"]))
    if r["rel"] != "same":
        t += f" ({nm_a} / {nm_b})"
    if r["same_hh"]:
        t += ", same household"
    elif r["care_head"]:
        t += ", same head name"
    elif r["care_phone"]:
        t += ", same head phone"
    g = r["gap"]
    if pd.notna(g):
        t += ", same birth date" if g == 0 else f", birth dates {int(abs(g)):,} days apart"
    d = r["dist_m"]
    if pd.notna(d):
        t += f", {int(round(d)):,} m apart"
    return t


def slim_for_engine(df):
    """Rows the method reads: per child the first visit and the first visit with valid GPS (same tables,
    much less RAM than the whole extract)."""
    ts = pd.to_datetime(df[COLUMNS["time"]], errors="coerce", utc=True)
    order = ts.sort_values(kind="stable").index
    ids = df[COLUMNS["id"]]
    first = ids.loc[order].drop_duplicates().index
    lat = pd.to_numeric(df[COLUMNS["lat"]], errors="coerce")
    lon = pd.to_numeric(df[COLUMNS["lon"]], errors="coerce")
    ok = ((lat.abs() > 0.01) & (lon.abs() > 0.01)).loc[order].to_numpy()
    gfirst = ids.loc[order[ok]].drop_duplicates().index
    keep = np.union1d(first.to_numpy(), gfirst.to_numpy())
    return df.loc[keep]


def pick_chunk():
    """Join chunk from free RAM: smaller = less RAM, same result (equal keys stay in one chunk)."""
    global CHUNK_ROWS
    f = free_mb()
    if f is None:
        return
    CHUNK_ROWS = 3_000_000 if f > 6000 else 1_500_000 if f > 3500 else 750_000 if f > 2000 else 300_000
    log(f"  join chunk {CHUNK_ROWS:,} rows (free RAM {f:,} MB)")


def details_both(md, treated, first_cyc, first_ts):
    """Both children side by side (first visit, any status): Beneficiary ID, LGA, Ward, CDD, child, gender,
    date of birth, head, age, first-visit time (WAT); kept child's treated cycles; twin colour."""
    want = set(md["Merged ID"]) | set(md["Kept ID"]) | set(md["Matched with"])
    use = ["Individual ID", "Beneficiary Id", "Cycle Index", "Timestamp", "LGA", "Ward", "Username", "Child Name",
           "Given Name", "Gender", "Date of Birth", "Household Head Name", "Age", "Household ID"]
    got = []
    for f in sorted(glob.glob(os.path.join(checkpoint_dir(), "*.pkl"))):
        d = pd.read_pickle(f)
        got.append(d.loc[d["Individual ID"].isin(want), [c for c in use if c in d.columns]].copy())
        del d
    X = pd.concat(got, ignore_index=True)
    X["ts"] = pd.to_datetime(X["Timestamp"], errors="coerce", utc=True)
    F = X.sort_values("ts", kind="stable").drop_duplicates("Individual ID").set_index("Individual ID")
    B = X.loc[X["Beneficiary Id"].notna(), ["Individual ID", "Cycle Index", "Beneficiary Id"]].drop_duplicates()
    by_cyc = {(i, c): b for i, c, b in zip(B["Individual ID"], B["Cycle Index"], B["Beneficiary Id"])}
    allb = B.sort_values("Cycle Index", kind="stable").groupby("Individual ID")["Beneficiary Id"] \
        .agg(lambda s: "; ".join(dict.fromkeys(s))).to_dict()
    del X, got
    log(f"  details found for {len(F):,} of {len(want):,} IDs")

    def ben(i):
        c = str(first_cyc.get(i, "") or "").zfill(2)
        return by_cyc.get((i, c)) or allb.get(i, "")

    def fact(i, col):
        if col not in F.columns or i not in F.index:
            return ""
        v = F.at[i, col]
        return "" if v is None or (isinstance(v, float) and np.isnan(v)) else v

    def ts(i):
        t = first_ts.get(i, pd.NaT)
        return "" if pd.isna(t) else f"{t + pd.Timedelta(hours=WAT_HOURS):%Y-%m-%d %H:%M}"

    def first_word(i):
        s = nm(fact(i, "Given Name") or fact(i, "Child Name"))
        return s.split(" ")[0] if s else ""

    def twin(a, b):
        """Yellow if the first names differ AND (same household + same birth date, OR same CDD + first-visit
        times within TWIN_GAP_MIN minutes). Dark yellow = same CDD + under POTENTIAL_MIN minutes."""
        fa, fb = first_word(a), first_word(b)
        ra, rb = nm(fact(a, "Child Name")), nm(fact(b, "Child Name"))
        first_diff = bool(fa and fb and not word_near(fa, fb) and sorted(ra.split()) != sorted(rb.split()))
        ta, tb = first_ts.get(a, pd.NaT), first_ts.get(b, pd.NaT)
        gap = abs((ta - tb).total_seconds()) / 60 if pd.notna(ta) and pd.notna(tb) else None
        if not first_diff:
            return "No", "", "", gap
        same_hh = fact(a, "Household ID") != "" and fact(a, "Household ID") == fact(b, "Household ID")
        same_dob = fact(a, "Date of Birth") != "" and fact(a, "Date of Birth") == fact(b, "Date of Birth")
        same_cdd = fact(a, "Username") != "" and fact(a, "Username") == fact(b, "Username")
        why = []
        if same_hh and same_dob:
            why.append("same household + same birth date + different first name")
        if same_cdd and gap is not None and gap <= TWIN_GAP_MIN:
            why.append(f"same CDD + entered {gap:.1f} min apart + different first name")
        if not why:
            return "No", "", "", gap
        level = "Potential twin" if (same_cdd and gap is not None and gap < POTENTIAL_MIN) else "Possible twin"
        return "Yes", "; ".join(why), level, gap

    n = len(CYCLES)
    out = []
    for r in md.itertuples(index=False):
        rest = dict(zip(md.columns, r))
        i, g, other = rest["Merged ID"], rest["Kept ID"], rest["Matched with"]
        x = {"Merged ID": i, "Ben dup": ben(i), "Kept ID": g, "Ben kept": ben(g), "Matched with": other}
        for lab_, col_ in (("LGA", "LGA"), ("Ward", "Ward"), ("CDD", "Username"), ("Child", "Child Name"),
                           ("Gender", "Gender"), ("DOB", "Date of Birth"), ("Head", "Household Head Name")):
            x[f"{lab_} dup"], x[f"{lab_} kept"] = fact(i, col_), fact(g, col_)
        x["LGA dup"] = x["LGA dup"] or rest["LGA"]
        x["Age dup"] = pd.to_numeric(fact(i, "Age"), errors="coerce")
        x["Age kept"] = pd.to_numeric(fact(g, "Age"), errors="coerce")
        x["TS dup"], x["TS kept"] = ts(i), ts(g)
        for c in ["Found in cycle", "Match type", "Same / different CDD", "Reason"] + \
                 [f"Treated C{k}" for k in range(1, n + 1)]:
            x[c] = rest[c]
        x["Treated kept"] = ", ".join(str(int(c)) for c in CYCLES if g in treated[c])
        x["Adds cycles"] = rest["Adds cycles"]
        for k in range(1, n + 1):
            x[f"Twice C{k}"] = rest[f"Twice C{k}"]
        x["Twin"], x["Twin why"], x["Twin level"], gp = twin(i, other)
        x["Gap min"] = round(gp, 1) if gp is not None else np.nan
        x["LGA"] = rest["LGA"]
        out.append(x)
    return pd.DataFrame(out)


def compute(df):
    import gc
    C = COLUMNS
    log("STEP 2/5  run the AI Innovation method")
    dose = df.loc[df["_treated"], [C["id"], C["cycle"]]].copy()
    dose.columns = ["id", "cyc"]
    dose = dose.drop_duplicates()
    cyc_all = df[[C["id"], C["cycle"]]].drop_duplicates()
    doses_of = df.loc[df["_treated"], C["cycle"]].value_counts().to_dict()
    slim = slim_for_engine(df)
    n_rows = len(df)
    del df
    gc.collect()
    log(f"  method input: {len(slim):,} rows (first visit + first GPS visit per child) of {n_rows:,}   [{ram_note()}]")
    ind, hh, info, meta = build_tables(slim)
    first_ts = pd.to_datetime(slim[C["time"]], errors="coerce", utc=True).groupby(slim[C["id"]].to_numpy()).min()
    del slim
    gc.collect()
    pick_chunk()
    log(f"  children {len(ind):,}, households {len(hh):,}; birth date from index {info['dob_from_index']:,}, "
        f"from age {info['dob_from_age']:,}")
    camps = sorted({c for t in ind["campaigns"] for c in t})
    cross = [(camps[i], camps[i + 1]) for i in range(len(camps) - 1)]
    E = run_engine(ind, hh, RULESET, cross, full_households=info["household_mode"] == "index",
                   use_phone_way=info["phone"])
    ti, p = E["ti"], E["pairs"]
    log("  result: " + ", ".join(f"{k} {v:,}" for k, v in E["stats"].items()))

    log("STEP 3/5  kept ID = first come (earliest timestamp)")
    gm = dict(zip(ti["id"], ti["golden_id"]))
    far = pd.Timestamp.max.tz_localize("UTC")
    grp = defaultdict(list)
    for i, g in gm.items():
        grp[g].append(i)
    changed = 0
    for g, mem in grp.items():
        if len(mem) < 2:
            continue
        k = min(mem, key=lambda i: (first_ts.get(i, far) if pd.notna(first_ts.get(i, pd.NaT)) else far, i))
        if k != g:
            changed += 1
            for i in mem:
                gm[i] = k
    log(f"  first come: kept ID differs from the smallest ID in {changed:,} of "
        f"{sum(1 for m in grp.values() if len(m) > 1):,} groups")
    del grp

    log("STEP 4/5  cohort with and without duplicates")
    dose["kept"] = dose["id"].map(gm).fillna(dose["id"])
    lga_of = meta.set_index("id")["LGA"].astype(str)
    before = cohort_table(dose, "id", lga_of, CYCLES)
    after = cohort_table(dose, "kept", lga_of, CYCLES).set_index("LGA").reindex(before["LGA"]).fillna(0).reset_index()
    log(f"  with duplicates   : {before.iloc[-1].to_dict()}")
    log(f"  without duplicates: {after.iloc[-1].to_dict()}")

    # each merged ID: its nearest linked partner inside the same group
    T = ti.set_index("ix")
    L = p[p["link"]].copy()
    L["id_a"], L["id_b"] = T.loc[L["a"], "id"].to_numpy(), T.loc[L["b"], "id"].to_numpy()
    side = pd.concat([L.assign(me=L["id_a"], ot=L["id_b"]), L.assign(me=L["id_b"], ot=L["id_a"])], ignore_index=True)
    side = side[side["me"].map(gm) == side["ot"].map(gm)]
    side = side.sort_values("dist_m", na_position="last", kind="stable").drop_duplicates("me").set_index("me")
    nm_of = dict(zip(ti["id"], ti["nm"]))
    M = meta.set_index("id")
    cdd_of = M["CDD"].astype(str)
    treated = {c: set(dose.loc[dose["cyc"] == c, "id"]) for c in CYCLES}
    first_cyc = cyc_all.groupby(C["id"])[C["cycle"]].min()

    groups = defaultdict(list)
    for i, g in gm.items():
        groups[g].append(i)
    groups = {g: m for g, m in groups.items() if len(m) > 1}
    twice = {}                     # counted twice in cycle c = another ID of the same child (kept first) also treated
    for g, mem in groups.items():
        order = sorted(mem, key=lambda i: (i != g, i))
        for c in CYCLES:
            t = [i for i in order if i in treated[c]]
            for i in t[1:]:
                twice[(i, c)] = 1
    rows = []
    for g, mem in groups.items():
        for i in mem:
            if i == g:
                continue
            if i in side.index:
                s = side.loc[i]
                other, rel = s["ot"], s["rel"]
                why = reason(s, nm_of.get(i, ""), nm_of.get(s["ot"], ""))
            else:
                other, rel = g, "group"
                why = "Joined to the group through another linked child or the household of the kept child"
            r = {"Merged ID": i, "Kept ID": g, "Matched with": other, "LGA": lga_of.get(i, ""),
                 "Found in cycle": int(first_cyc.get(i, "0") or 0), "Match type": rel,
                 "Same / different CDD": "Same CDD" if cdd_of.get(i) == cdd_of.get(other) else "Different CDD",
                 "Reason": why}
            for n_, c in enumerate(CYCLES, start=1):
                r[f"Treated C{n_}"] = "Yes" if i in treated[c] else "No"
            r["Adds cycles"] = "Yes" if any(i in treated[c] and g not in treated[c] for c in CYCLES) else "No"
            for n_, c in enumerate(CYCLES, start=1):
                r[f"Twice C{n_}"] = twice.get((i, c), 0)
            rows.append(r)
    cols = ["Merged ID", "Kept ID", "Matched with", "LGA", "Found in cycle", "Match type", "Same / different CDD",
            "Reason"] + [f"Treated C{k}" for k in range(1, len(CYCLES) + 1)] + ["Adds cycles"] + \
           [f"Twice C{k}" for k in range(1, len(CYCLES) + 1)]
    md = pd.DataFrame(rows, columns=cols).sort_values(["LGA", "Kept ID", "Merged ID"]).reset_index(drop=True)
    md = details_both(md, treated, first_cyc, first_ts)

    summ = []
    for n_, c in enumerate(CYCLES, start=1):
        d = dose[dose["cyc"] == c]
        inc = md[md[f"Treated C{n_}"] == "Yes"]
        s = {"doses": int(doses_of.get(c, 0)),
             "kids_with": int(d["id"].nunique()), "kids_without": int(d["kept"].nunique()),
             "dup_same": int((inc["Same / different CDD"] == "Same CDD").sum()),
             "dup_diff": int((inc["Same / different CDD"] == "Different CDD").sum())}
        assert int(md[f"Twice C{n_}"].sum()) == s["kids_with"] - s["kids_without"], f"cycle {c}: counted-twice check"
        summ.append(s)
    log(f"  merged IDs {len(md):,} in {len(groups):,} groups; check OK (counted-twice sums = drop in children)")
    return dict(summ=summ, before=before, after=after, merged_df=md, groups=len(groups))


# ======================================================================================
# WRITE THE WORKBOOK
# ======================================================================================
DUP_COLS = [("Merged ID", "Merged ID (duplicate)", 38), ("Ben dup", "Beneficiary ID (duplicate)", 16),
            ("Kept ID", "Kept ID (first come = earliest timestamp)", 38), ("Ben kept", "Beneficiary ID (kept)", 16),
            ("Matched with", "Matched with (linked pair)", 38)] + \
           [(f"{k} {w}", f"{h} ({'duplicate' if w == 'dup' else 'kept'})", wd)
            for k, h, wd in (("LGA", "LGA", 14), ("Ward", "Ward", 18), ("CDD", "CDD", 22), ("Child", "Child", 20),
                             ("Gender", "Gender", 10), ("DOB", "Date of birth", 12), ("Head", "Head", 20),
                             ("Age", "Age in months", 9))
            for w in ("dup", "kept")] + \
           [("TS dup", "Timestamp child 1 (duplicate)", 17), ("TS kept", "Timestamp child 2 (kept)", 17),
            ("Found in cycle", "First seen in cycle", 9), ("Match type", "Match type (name)", 12),
            ("Same / different CDD", "Same / different CDD", 15), ("Reason", "Reason (plain words)", 70)] + \
           [(f"Treated C{k}", f"Treated in Cycle {k}", 10) for k in range(1, len(CYCLES) + 1)] + \
           [("Treated kept", "Treated cycles (kept)", 12), ("Adds cycles", "Adds a cycle to the kept child", 12)] + \
           [(f"Twice C{k}", f"Counted twice in Cycle {k} (1 = yes)", 10) for k in range(1, len(CYCLES) + 1)] + \
           [("Twin", "Likely twins / siblings", 10), ("Twin level", "Twin level", 14),
            ("Gap min", "Time gap with matched ID (minutes)", 12), ("Twin why", "Why yellow", 45)]


def write(R, out):
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name as col
    N = len(CYCLES)
    S, md = R["summ"], R["merged_df"]
    wb = xlsxwriter.Workbook(out, {"strings_to_formulas": False, "strings_to_urls": False, "nan_inf_to_errors": True})
    f = wb.add_format
    NAVY, GREEN, GREY = "#273A80", "#E2F0D9", "#EDEDED"
    hdr = f({"bold": True, "bg_color": NAVY, "font_color": "white", "border": 1, "align": "center", "valign": "vcenter",
             "text_wrap": True})
    sub = f({"italic": True, "font_color": "#5B6377", "font_size": 8, "text_wrap": True, "border": 1, "align": "center",
             "bg_color": GREY})
    num = f({"num_format": "#,##0", "border": 1})
    pct = f({"num_format": "0.0%", "border": 1})
    chg = f({"num_format": "+#,##0;-#,##0;0", "border": 1})
    chgp = f({"num_format": "+0.0%;-0.0%;0.0%", "border": 1, "bold": True, "bg_color": GREEN})
    txt = f({"border": 1})
    tt = f({"bold": True, "border": 1, "bg_color": "#F3F7FA"})
    tn = f({"bold": True, "num_format": "#,##0", "border": 1, "bg_color": "#F3F7FA"})
    tp = f({"bold": True, "num_format": "0.0%", "border": 1, "bg_color": "#F3F7FA"})
    title = f({"bold": True, "font_size": 14, "font_color": NAVY})
    h2 = f({"bold": True, "font_size": 12, "font_color": NAVY})
    small = f({"italic": True, "font_color": "#5B6377"})
    green_row = f({"bg_color": GREEN})

    def lab(k):
        return "Cycle 1" if k == 1 else ("All %d cycles" % N if k == N else "Cycles " + ", ".join(str(i) for i in range(1, k)) + f" & {k}")

    def cycles_txt(k):
        return "1" if k == 1 else ("1 & 2" if k == 2 else ", ".join(str(i) for i in range(1, k)) + " & " + str(k))

    def share_(a, b):
        return a / b if b else 0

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
                ws.write_formula(x - 1, pc[k], f"=IFERROR({C_}{x}/B{x},0)", pct, share_(r[f"C1..{k}"], r["C1"]))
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
            ws.write_formula(t - 1, pc[k], f"=IFERROR({C_}{t}/B{t},0)", tp, share_(tot[f"C1..{k}"], tot["C1"]))
        ws.write_string(t + 1, 0, "Grey row = matching column name in the team cohort CSV. % = share of Cycle 1 children.", small)
        return t, cnt, pc

    t1, cc, pcs = cohort("With duplicates", R["before"])
    t2, _, _ = cohort("Without duplicates", R["after"])
    b_tot, a_tot = R["before"].iloc[-1], R["after"].iloc[-1]

    # ---------------- Impact (first sheet)
    ws = impact
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 42)
    ws.set_column(1, 9, 15)
    ws.write_string(0, 0, f"{STATE} SMC - cohort before and after removing duplicates (AI Innovation method)", title)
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
        vb = share_(b_tot[key], b_tot["C1"]) if pp else int(b_tot[key])
        va = share_(a_tot[key], a_tot["C1"]) if pp else int(a_tot[key])
        ws.write_string(r, 0, name, txt)
        ws.write_formula(r, 1, f"='With duplicates'!{L}{t1}", pct if pp else num, vb)
        ws.write_formula(r, 2, f"='Without duplicates'!{L}{t2}", pct if pp else num, va)
        ws.write_formula(r, 3, f"=C{r + 1}-B{r + 1}", chgp if pp else chg, va - vb)
        r += 1
    r += 1
    ws.write_string(r, 0, "2. What the AI Innovation method found (treated children, each ID once per cycle)", h2)
    r += 1
    for j, h in enumerate(["Result"] + [f"Cycle {k}" for k in range(1, N + 1)] + ["Total", "% of children"]):
        ws.write_string(r, j, h, hdr)
    kids_row = r + 4
    for name, fn in (("Merged duplicate ID - same CDD as its match", lambda s: s["dup_same"]),
                     ("Merged duplicate ID - different CDD", lambda s: s["dup_diff"])):
        r += 1
        ws.write_string(r, 0, name, txt)
        for j, s in enumerate(S, start=1):
            ws.write_number(r, j, fn(s), num)
        tot = sum(fn(s) for s in S)
        ws.write_formula(r, N + 1, f"=SUM(B{r + 1}:{col(N)}{r + 1})", tn, tot)
        ws.write_formula(r, N + 2, f"=IFERROR({col(N + 1)}{r + 1}/{col(N + 1)}{kids_row},0)", pct,
                         share_(tot, sum(s["kids_with"] for s in S)))
    r += 1
    ws.write_string(r, 0, "Children treated (one record per ID)", tt)
    for j, s in enumerate(S, start=1):
        ws.write_number(r, j, s["kids_with"], tn)
    ws.write_formula(r, N + 1, f"=SUM(B{r + 1}:{col(N)}{r + 1})", tn, sum(s["kids_with"] for s in S))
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
    ws.write_string(r, 0, "  of which add a cycle to the kept child", txt)
    AD = col([k for k, _, _ in DUP_COLS].index("Adds cycles"))
    ws.write_formula(r, 4, f"=COUNTIF('Duplicates found'!{AD}:{AD},\"Yes\")", num, adds)
    ws.write_string(r, 5, "<- these can raise the multi-cycle rows; the rest only remove a double count", small)
    r += 2
    ws.write_string(r, 0, "Kept ID = first come: the child with the earliest timestamp (visit time on the phone) in "
                          "each group; ties -> smaller ID. Two IDs are linked only when the names match AND they are in "
                          "the same household (or the same head name within 50 m) AND the birth dates agree.", small)

    # ---------------- Duplicates found
    w = wb.add_worksheet("Duplicates found")
    src = [k for k, _, _ in DUP_COLS]
    yellow = f({"bg_color": "#FFFF99"})
    dark = f({"bg_color": "#FFC000"})
    lvl_j, twin_j = src.index("Twin level"), src.index("Twin")
    as_text = {"Ben dup", "Ben kept", "DOB dup", "DOB kept", "TS dup", "TS kept", "Treated kept"}
    for j, (_, h, wd) in enumerate(DUP_COLS):
        w.write_string(0, j, h, hdr)
        w.set_column(j, j, wd)
    w.set_row(0, 45)
    w.freeze_panes(1, 1)
    for i, row in enumerate(md[src].itertuples(index=False, name=None), start=1):
        fm = (dark if row[lvl_j] == "Potential twin" else yellow) if row[twin_j] == "Yes" else green_row
        for j, v in enumerate(row):
            if v is None or (isinstance(v, float) and np.isnan(v)) or v == "":
                w.write_blank(i, j, None, fm)
            elif isinstance(v, (int, float, np.integer, np.floating)) and src[j] not in as_text:
                w.write_number(i, j, float(v), fm)
            else:
                w.write_string(i, j, str(v), fm)
    w.autofilter(0, 0, max(len(md), 1), len(DUP_COLS) - 1)
    w.write_string(0, len(DUP_COLS) + 1, f"Dark yellow = Potential twin: different first name + same CDD + entered under "
                                         f"{POTENTIAL_MIN} min apart", dark)
    w.write_string(1, len(DUP_COLS) + 1, "Light yellow = Possible twin: different first name AND (same household + same "
                                         f"birth date, OR same CDD + entered 1 to {TWIN_GAP_MIN} min apart)", yellow)
    w.write_string(2, len(DUP_COLS) + 1, "Yellow is information only: these IDs are still merged.", small)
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

# ======================================================================================
# MAIN
# ======================================================================================
def main():
    ram_guard()
    resolve_input()
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(WORK_DIR, exist_ok=True)
    tag = f"_TEST_{TEST_LGA}" if TEST_LGA else ""
    cache = os.path.join(WORK_DIR, f"_result_{STATE}{tag}.pkl")
    key = (os.path.basename(INPUT_ZIP), os.path.getsize(INPUT_ZIP), os.path.getmtime(INPUT_ZIP), tuple(CYCLES))
    R = None
    if USE_CACHE and os.path.exists(cache):
        R = pickle.load(open(cache, "rb"))
        if R.get("_key") != key:
            R = None
        else:
            log(f"method result loaded from work/ (delete {os.path.basename(cache)} to recompute)")
    if R is None:
        log(f"STEP 1/5  read the extract: {INPUT_ZIP}" + (f" (LGA {TEST_LGA} only)" if TEST_LGA else ""))
        R = compute(read_extract())
        R["_key"] = key
        pickle.dump(R, open(cache, "wb"), protocol=pickle.HIGHEST_PROTOCOL)
    log("STEP 5/5  write the Excel workbook")
    write(R, os.path.join(OUT_DIR, f"{STATE}_AII_Cohort{tag}.xlsx"))
    b, a = R["before"].iloc[-1], R["after"].iloc[-1]
    k = f"C1..{len(CYCLES)}"
    log(f"DONE in {(time.time() - T0) / 60:.1f} min. Cohort all {len(CYCLES)} cycles: with duplicates "
        f"{b[k] / b['C1']:.2%} -> without {a[k] / a['C1']:.2%}; merged IDs {len(R['merged_df']):,}")


if __name__ == "__main__":
    main()
