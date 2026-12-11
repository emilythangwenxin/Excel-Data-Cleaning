"""
Script 2: Match and clean names (step 2 of 2)

Purpose:
    Replaces messy names (typos, different spellings, reversed order, one-word
    entries) with the official names from a master list, then writes the
    results back next to the original data. Cells may contain several names
    separated by a slash (e.g. "John Smith / Ali Khan").

What it does:
    1. Loads master.xlsx and builds lookup tables from the official names
       and their optional variants.
    2. Reads the Excel file, numbers each row (row_id = Excel row number),
       and splits cells on the separator so every name gets its own row.
    3. Matches each name against the master list, trying in this order:
         a. Exact match (after lowercasing and removing punctuation)
         b. Reordered words ("Smith John" matches "John Smith")
         c. One-word names (fixed only if exactly one option fits)
         d. Fuzzy match for typos (must reach THRESHOLD and clearly beat
            the runner-up, otherwise it is not guessed)
    4. Names that cannot be matched with confidence keep their original text
       and are listed for review.
    5. Joins the names back together by row_id, so each cleaned cell
       returns to its original Excel row.

Input:
    original.xlsx  - the file with the messy names (set INPUT_FILE, NAME_COLUMN)
    master.xlsx    - column "official_name" (required), column "variants"
                     with alternate spellings separated by ; (optional)

Output:
    original_cleaned.xlsx - your original columns plus "<NAME_COLUMN>_clean"
                            and a "needs_review" flag
    review.xlsx           - uncertain names with the best guess and score

Fixing review items:
    Add the spelling to the "variants" column in master.xlsx and rerun.

Requires: pandas, openpyxl, rapidfuzz
"""

# ----------- IMPORTS ---------------------------------------------------------------------------
import re
import pandas as pd
from rapidfuzz import process, fuzz

# ---------- SETTINGS ---------------------------------------------------------------------------
INPUT_FILE      = "original.xlsx"
MASTER_FILE     = "master.xlsx"
HEADER_ROW      = 5
NAME_COLUMN     = "BU Owner Name"
SEPARATOR       = "/"
OUTPUT_FILE     = "original_cleaned.xlsx"
THRESHOLD       = 85      # fuzzy score needed to auto-accept (0-100)
MIN_GAP         = 4       # best match must beat the runner-up (another person) by this much
AUTO_FIX_SINGLE = True    # fix one-word names if only one manager fits
# -----------------------------------------------------------------------------------------------

def normalize(s):
    s = str(s).lower()
    s = re.sub(r"[^\w\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

# --------- Load Master List --------------------------------------------------------------------
master = pd.read_excel(MASTER_FILE, keep_default_na=False, na_values=[""])
officials = master["official_name"].dropna().astype(str).str.strip().tolist()

key_to_official = {}      # normalized spelling -> official name
for _, r in master.iterrows():
    off = str(r["official_name"]).strip()
    key_to_official[normalize(off)] = off
    if "variants" in master.columns and pd.notna(r.get("variants")):
        for v in str(r["variants"]).split(";"):
            if v.strip():
                key_to_official[normalize(v)] = off

# reversed-order lookup: set of words -> official (only if unique)
set_lookup, dup_sets = {}, set()
for k, off in key_to_official.items():
    fs = frozenset(k.split())
    if fs in set_lookup and set_lookup[fs] != off:
        dup_sets.add(fs)
    set_lookup[fs] = off
for fs in dup_sets:
    del set_lookup[fs]

master_keys = list(key_to_official.keys())

def match(key):
    """Return (official or None, status, score, best_guess)."""
    if not key:
        return None, "empty", 0, ""
    # 1. exact
    if key in key_to_official:
        return key_to_official[key], "exact", 100, key_to_official[key]
    # 2. reversed / reordered words
    fs = frozenset(key.split())
    if fs in set_lookup:
        return set_lookup[fs], "reordered", 100, set_lookup[fs]
    # 3. single word (first or last name only)
    words = key.split()
    if len(words) == 1 and AUTO_FIX_SINGLE:
        hits = {key_to_official[k] for k in master_keys if key in k.split()}
        if len(hits) == 1:
            o = hits.pop()
            return o, "single_word", 100, o
        return None, "review: ambiguous single word", 0, "; ".join(sorted(hits))
    # 4. fuzzy (typos), order-insensitive
    results = process.extract(key, master_keys, scorer=fuzz.token_sort_ratio, limit=5)
    best_key, best_score, _ = results[0]
    best_off = key_to_official[best_key]
    runner = max((s for k, s, _ in results[1:] if key_to_official[k] != best_off), default=0)
    if best_score >= THRESHOLD and best_score - runner >= MIN_GAP:
        return best_off, "fuzzy", round(best_score), best_off
    return None, "review: low confidence", round(best_score), best_off

# ---- split ----
df = pd.read_excel(INPUT_FILE, sheet_name="App Overview", header=HEADER_ROW - 1, keep_default_na=False, na_values=[""])
df["row_id"] = df.index + HEADER_ROW + 1
split = df[["row_id", NAME_COLUMN]].copy()
split["original"] = split[NAME_COLUMN].fillna("").astype(str).str.split(SEPARATOR)
split = split.explode("original")
split["original"] = split["original"].str.strip()
split = split[split["original"] != ""]

# ---- match ----
out = split["original"].apply(lambda s: match(normalize(s)))
split["official"]   = [o[0] for o in out]
split["status"]     = [o[1] for o in out]
split["score"]      = [o[2] for o in out]
split["best_guess"] = [o[3] for o in out]
split["final"]      = split["official"].fillna(split["original"])   # unmatched keep original text

# ---- review list ----
review = split[split["status"].str.startswith("review")]
review[["row_id", "original", "best_guess", "score", "status"]] \
    .to_excel("review.xlsx", index=False)

# ---- group back by row_id, in original order ----
joined = (split
               .groupby("row_id")["final"]
               .agg(lambda x: f" {SEPARATOR} ".join(x)))
flagged = split[split["status"].str.startswith("review")].groupby("row_id").size()

clean = df["row_id"].map(joined).fillna(df[NAME_COLUMN])
clean.to_frame(name=NAME_COLUMN + "_clean").to_excel(
    OUTPUT_FILE, index=False, startrow=HEADER_ROW - 1)

print(split["status"].value_counts().to_string())
print(f"\nSaved {OUTPUT_FILE} and review.xlsx ({len(review)} names to check).")
print("To fix review items: add the spelling to the 'variants' column in master.xlsx, then rerun.")
