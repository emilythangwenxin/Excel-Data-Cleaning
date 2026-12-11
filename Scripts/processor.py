"""
Script 1: Extract and list names (step 1 of 2)

Purpose:
    Prepares a messy Excel column of names for cleaning. Cells may contain
    several names separated by a slash (e.g. "John Smith / Ali Khan").

What it does:
    1. Reads the Excel file and numbers each row (row_id = Excel row number).
    2. Splits cells on the separator so every name gets its own row (keeping row_id and position so names can be put back later).
    3. Normalizes each name into a matching key (lowercase, no punctuation,
       extra spaces removed). The original text is left unchanged.
    4. Counts how often each unique spelling appears (Determine range of inputs to create a master list).

Master List:
    The answer key with the official correct spelling (Create the list manually)

Input:
    An Excel file with a column of names (set INPUT_FILE and NAME_COLUMN below).

Output:
    split_names.xlsx  - one row per name occurrence (to confirm the split works)
    candidates.xlsx   - unique spellings with counts, sorted by frequency;
                        use it to build the official master.xlsx list

Next step:
    Create master.xlsx (column "official_name"), then run script2_clean.py.

Requires: pandas, openpyxl
"""

#--------------------IMPORTS---------------------------
import re
import pandas as pd


#--------------------SETTINGS--------------------------
INPUT_FILE = "original.xlsx"
HEADER_ROW = 5
NAME_COLUMN = "Infra/ Platform Owner Name"
SEPARATOR = "/"
SHEET_NAME = "App Overview"


#--------------------CLEANING-------------------------
def normalize(s):
    s = str(s).lower()
    s = re.sub(r"[^\w\s]", " ", s)                  # remove punctuation
    s = re.sub(r"\s+", " ", s).strip()              # collapse spaces
    return s

df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_NAME, header=HEADER_ROW - 1)
df.columns = df.columns.astype(str).str.strip()      # remove stray spaces in headers
if NAME_COLUMN not in df.columns:
    raise SystemExit(f"Column '{NAME_COLUMN}' not found.\n"
                     f"Columns read (with HEADER_ROW={HEADER_ROW}): {list(df.columns)}\n"
                     f"Fix NAME_COLUMN or HEADER_ROW at the top of the script.")

df["row_id"] = df.index + HEADER_ROW + 1                       

split = df[["row_id", NAME_COLUMN]].copy()
split["name"] = split[NAME_COLUMN].fillna("").astype(str).str.split(SEPARATOR)
split = split.explode("name")                       # Each separated name is in it's own row
split["name"] = split["name"].str.strip()           # Removes whitespace at front and back
split = split[split["name"] != ""]                  # Removes empty rows (Trailing Slash / Double Slash)
split["key"] = split["name"].apply(normalize)       # Creates key columns (Contains cleaned data)

split[["row_id", "name", "key"]].to_excel("split_names.xlsx", index=False)

candidates = (split.groupby("key")
                   .agg(count=("key", "size"), example=("name", "first"))
                   .reset_index()
                   .sort_values("count", ascending=False))  # Collapses the split table into one row per unique spelling, with a count of how often it appears
candidates.to_excel("candidates.xlsx", index=False)

print(f"{len(split)} name rows, {len(candidates)} unique spellings.")   # Counts the rows in the split table (total number of names found (duplicates included))
print("Next: build master.xlsx (column 'official_name', optional 'variants' separated by ;)")   # Creates a message reminder to continue with the next steps
