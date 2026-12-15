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
import os
import pandas as pd



#--------------------CLEANING-------------------------
def normalize(s):
    s = str(s).lower()
    s = re.sub(r"[^\w\s]", " ", s)                  # remove punctuation
    s = re.sub(r"\s+", " ", s).strip()              # collapse spaces
    return s

# Main extraction function
def process_extraction(
    input_file,
    output_folder,
    sheet_name,
    header_row,
    name_column,
    separator
):

    # Read the selected Excel sheet
    df = pd.read_excel(
        input_file,
        sheet_name=sheet_name,
        header=header_row - 1
    )

    # Remove unnecessary spaces from column headers
    df.columns = df.columns.astype(str).str.strip()

    # Check whether the selected name column exists
    if name_column not in df.columns:
        raise ValueError(
            f"Column '{name_column}' not found. "
            f"Columns available: {list(df.columns)}"
        )

    # Preserve original Excel row numbers
    df["row_id"] = df.index + header_row + 1

    # Keep only the row ID and selected name column
    split = df[["row_id", name_column]].copy()

    # Split names using the separator provided by the user
    split["name"] = (
        split[name_column]
        .fillna("")
        .astype(str)
        .str.split(separator)
    )

    # Convert each separated name into its own row
    split = split.explode("name")

    # Remove leading and trailing spaces
    split["name"] = split["name"].str.strip()

    # Remove empty names
    split = split[split["name"] != ""]

    # Generate normalized names for comparison
    split["key"] = split["name"].apply(normalize)

    # Create output folder if it does not exist
    os.makedirs(output_folder, exist_ok=True)

    # Define output file paths
    split_output = os.path.join(
        output_folder,
        "split_names.xlsx"
    )

    candidates_output = os.path.join(
        output_folder,
        "candidates.xlsx"
    )

    # Export extracted names
    split[["row_id", "name", "key"]].to_excel(
        split_output,
        index=False
    )

    # Group identical normalized names and count occurrences
    candidates = (
        split.groupby("key")
        .agg(
            count=("key", "size"),
            example=("name", "first")
        )
        .reset_index()
        .sort_values("count", ascending=False)
    )

    # Export candidate names
    candidates.to_excel(
        candidates_output,
        index=False
    )

    # Return output information to the caller
    return {
        "split_file": split_output,
        "candidates_file": candidates_output,
        "total_names": len(split),
        "unique_spellings": len(candidates)
    }
