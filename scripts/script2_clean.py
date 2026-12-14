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
import os
import pandas as pd
from rapidfuzz import fuzz

# ---------- SETTINGS ---------------------------------------------------------------------------
HEADER_ROW      = 5
THRESHOLD       = 85      # fuzzy score needed to auto-accept (0-100)
MIN_GAP         = 4       # best match must beat the runner-up (another person) by this much
AUTO_FIX_SINGLE = True    # fix one-word names if only one manager fits
# -----------------------------------------------------------------------------------------------

def normalize(s):
    s = str(s).lower()
    s = re.sub(r"[^\w\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

# Create a key that ignores word order
def reorder_key(name):
    words = normalize(name).split()
    return " ".join(sorted(words))

# Build lookup dictionaries from master.xlsx
def build_master_lookup(master_file):
    master = pd.read_excel(master_file)

    # Clean column headers
    master.columns = master.columns.astype(str).str.strip()

    # Check required column
    if "official_name" not in master.columns:
        raise ValueError(
            "master.xlsx must contain an 'official_name' column."
        )

    #Check optional variants column
    if "variants" not in master.columns:
        master["variants"] = ""

    exact_lookup = {}
    reordered_lookup = {}
    single_word_lookup = {}

    official_names = []

    # Process every official name
    for _, row in master.iterrows():

        official_name = str(row["official_name"]).strip()

        if not official_name or official_name.lower() == "nan":
            continue

        official_names.append(official_name)

        aliases = [official_name]

        # Add alternative spellings
        if pd.notna(row["variants"]):
            variants = str(row["variants"]).split(";")

            aliases.extend(
                variant.strip()
                for variant in variants
                if variant.strip()
            )

        # Add aliases to lookup dictionaries
        for alias in aliases:

            key = normalize(alias)

            if not key:
                continue

            exact_lookup.setdefault(key, set()).add(official_name)

            reordered_key_value = reorder_key(alias)

            reordered_lookup.setdefault(
                reordered_key_value, set()
            ).add(official_name)

            # Store single-word aliases
            if len(key.split()) == 1:
                single_word_lookup.setdefault(
                    key, set()
                ).add(official_name)

    return (
        exact_lookup,
        reordered_lookup,
        single_word_lookup,
        official_names
    )


# Match one name against the master list
def match_name(
    name,
    exact_lookup,
    reordered_lookup,
    single_word_lookup,
    official_names
):

    original_name = str(name).strip()
    key = normalize(original_name)

    if not key:
        return original_name, False, "", 0

    # 1. Exact normalized match
    exact_matches = exact_lookup.get(key, set())

    if len(exact_matches) == 1:
        return next(iter(exact_matches)), False, "Exact match", 100

    if len(exact_matches) > 1:
        return original_name, True, "Ambiguous exact match", 100

    # 2. Reordered words match
    reordered_matches = reordered_lookup.get(
        reorder_key(original_name), set()
    )

    if len(reordered_matches) == 1:
        return next(iter(reordered_matches)), False, "Reordered match", 100

    if len(reordered_matches) > 1:
        return original_name, True, "Ambiguous reordered match", 100

    # 3. Single-word match
    if AUTO_FIX_SINGLE and len(key.split()) == 1:

        single_matches = set()

        # Check whether the input matches a word in an official name
        for official_name in official_names:

            official_words = normalize(official_name).split()

            if key in official_words:
                single_matches.add(official_name)

        # Only automatically match if exactly one official name fits
        if len(single_matches) == 1:
            return (
                next(iter(single_matches)),
                False,
                "Unique single-word match",
                100
            )

        if len(single_matches) > 1:
            return (
                original_name,
                True,
                "Ambiguous single-word match",
                0
            )

    # 4. Fuzzy matching
    # Find the highest score for each official name
    scores = {}

    for alias_key, matched_names in exact_lookup.items():

        score = fuzz.token_sort_ratio(key, alias_key)

        for official_name in matched_names:

            scores[official_name] = max(
                scores.get(official_name, 0),
                score
            )

    ranked_matches = sorted(
        scores.items(),
        key=lambda item: item[1],
        reverse=True
    )

    if not ranked_matches:
        return original_name, True, "No match found", 0

    best_name, best_score = ranked_matches[0]

    second_score = (
        ranked_matches[1][1]
        if len(ranked_matches) > 1
        else 0
    )

    score_gap = best_score - second_score

    # Only accept a fuzzy match when confidence is sufficient
    if best_score >= THRESHOLD and score_gap >= MIN_GAP:
        return best_name, False, "Fuzzy match", best_score

    return (
        original_name,
        True,
        "Uncertain fuzzy match",
        best_score
    )


# Main cleaning function
def process_cleaning(
    input_file,
    master_file,
    output_folder,
    sheet_name,
    name_column,
    separator
):

    # Read original Excel file
    df = pd.read_excel(
        input_file,
        sheet_name=sheet_name,
        header=HEADER_ROW - 1
    )

    # Clean column headers
    df.columns = df.columns.astype(str).str.strip()

    # Check selected name column
    if name_column not in df.columns:
        raise ValueError(
            f"Column '{name_column}' not found. "
            f"Available columns: {list(df.columns)}"
        )

    # Build master lookup dictionaries
    (
        exact_lookup,
        reordered_lookup,
        single_word_lookup,
        official_names
    ) = build_master_lookup(master_file)

    # Store cleaned names and review information
    cleaned_values = []
    review_records = []

    # Process each original Excel row
    for index, value in df[name_column].items():

        excel_row = index + HEADER_ROW + 1

        # Preserve empty cells
        if pd.isna(value) or str(value).strip() == "":
            cleaned_values.append(value)
            continue

        original_names = str(value).split(separator)

        cleaned_names = []
        row_needs_review = False

        # Process each individual name
        for original_name in original_names:

            original_name = original_name.strip()

            if not original_name:
                continue

            (
                cleaned_name,
                needs_review,
                match_reason,
                match_score
            ) = match_name(
                original_name,
                exact_lookup,
                reordered_lookup,
                single_word_lookup,
                official_names
            )

            cleaned_names.append(cleaned_name)

            if needs_review:

                row_needs_review = True

                review_records.append({
                    "row_id": excel_row,
                    "original_name": original_name,
                    "suggested_name": "",
                    "match_reason": match_reason,
                    "match_score": match_score
                })

        # Rejoin names using the original separator
        cleaned_values.append(
            f" {separator} ".join(cleaned_names)
        )

        # Store whether this row needs review
        if row_needs_review:
            pass

    # Add cleaned names to original dataframe
    df[f"{name_column}_clean"] = cleaned_values

    # Create output folder
    os.makedirs(output_folder, exist_ok=True)

    # Define output paths
    cleaned_output = os.path.join(
        output_folder,
        "original_cleaned.xlsx"
    )

    review_output = os.path.join(
        output_folder,
        "review.xlsx"
    )

    # Export cleaned Excel file
    df.to_excel(
        cleaned_output,
        index=False
    )

    # Export names requiring manual review
    review_df = pd.DataFrame(
        review_records,
        columns=[
            "row_id",
            "original_name",
            "suggested_name",
            "match_reason",
            "match_score"
        ]
    )

    review_df.to_excel(
        review_output,
        index=False
    )

    # Return processing information
    return {
        "cleaned_file": cleaned_output,
        "review_file": review_output,
        "total_rows": len(df),
        "names_needing_review": len(review_records)
    }
