# =====================================================================
# WHO ICD-11 MMS 2026-01
# COMPLETE CLINICAL DIAGNOSIS CLASSIFICATION DATABASE (PYTHON VERSION)
#
# SOURCE:
# WHO ICD-11 MMS SIMPLE TABULATION
#
# OUTPUT:
# WHO_ICD11_2026_Clinical_Master.xlsx
#
# WORKBOOK:
# 00. Overview_Hierarchy
# 01 onwards. One worksheet for each WHO chapter
# =====================================================================

import os
import re
import warnings
import zipfile
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import requests
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# =====================================================================
# HELPER FUNCTIONS
# =====================================================================

def clean_column_names(columns):
    """Replicate janitor::clean_names() with unique-name repair."""
    cleaned = []
    seen = {}
    for col in columns:
        name = str(col).strip()
        name = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", name)
        name = re.sub(r"([A-Z]+)([A-Z][a-z])", r"\1_\2", name)
        name = re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_").lower()
        if not name:
            name = "x"
        if name in seen:
            seen[name] += 1
            unique_name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
            unique_name = name
        cleaned.append(unique_name)
    return cleaned


def is_missing(val):
    """Return True if value is None, NaN, or empty string."""
    if val is None:
        return True
    if isinstance(val, float) and np.isnan(val):
        return True
    if isinstance(val, str) and val.strip() == "":
        return True
    return False


def unique_preserve_order(seq):
    """Return unique non-missing values preserving first-seen order."""
    seen = set()
    out = []
    for item in seq:
        if not is_missing(item) and item not in seen:
            seen.add(item)
            out.append(item)
    return out


def make_label(code, title):
    """Combine code and title into 'CODE - Title', handling missing values."""
    has_code = not is_missing(code)
    has_title = not is_missing(title)
    if has_code and has_title:
        return f"{code} - {title}"
    if has_code:
        return str(code)
    if has_title:
        return str(title)
    return None


def chapter_sort_key(val):
    """Sort numeric chapters first (ascending), then non-numeric alphabetically."""
    if is_missing(val):
        return (2, float("inf"), "")
    s = str(val).strip()
    try:
        return (0, float(s), s)
    except ValueError:
        return (1, float("inf"), s)


# =====================================================================
# 2. RELEASE AND DIRECTORY
# =====================================================================

release = "2026-01"
output_folder = Path.home() / "Documents" / "WHO_ICD11_2026"
output_folder.mkdir(parents=True, exist_ok=True)

print(f"\nWHO ICD-11 MMS RELEASE: {release}")
print(f"OUTPUT FOLDER: {output_folder}")


# =====================================================================
# 3. DOWNLOAD OFFICIAL WHO FILE
# =====================================================================

icd11_url = (
    f"https://icdcdn.who.int/static/releasefiles/"
    f"{release}/SimpleTabulation-ICD-11-MMS-en.zip"
)
icd11_zip = output_folder / "WHO_ICD11_MMS_2026.zip"

if not icd11_zip.exists() or icd11_zip.stat().st_size == 0:
    print(f"Downloading WHO ICD-11 ZIP from {icd11_url} ...")
    response = requests.get(icd11_url, stream=True, timeout=120)
    if response.status_code != 200:
        raise RuntimeError(
            f"WHO ICD-11 ZIP download failed (HTTP {response.status_code})."
        )
    with open(icd11_zip, "wb") as f:
        for chunk in response.iter_content(chunk_size=1024 * 64):
            if chunk:
                f.write(chunk)
else:
    print("Using the existing WHO ZIP file.")


# =====================================================================
# 4. CHECK AND EXTRACT WHO ZIP FILE
# =====================================================================

try:
    with zipfile.ZipFile(icd11_zip, "r") as zf:
        zip_names = zf.namelist()
        xlsx_matches = [
            name
            for name in zip_names
            if os.path.basename(name) == "SimpleTabulation-ICD-11-MMS-en.xlsx"
        ]
        if not xlsx_matches:
            raise FileNotFoundError(
                "The official WHO Excel file was not found in the ZIP."
            )
        target_member = xlsx_matches[0]
        zf.extract(target_member, path=output_folder)
except zipfile.BadZipFile as exc:
    raise RuntimeError(f"The WHO ZIP file is invalid: {exc}") from exc

icd11_excel_file = output_folder / target_member
if not icd11_excel_file.exists():
    raise RuntimeError("WHO Excel extraction failed.")


# =====================================================================
# 5. IMPORT WHO DATA
# =====================================================================

icd11 = pd.read_excel(
    icd11_excel_file,
    sheet_name=0,
    dtype=str,
    keep_default_na=False,
)
icd11.columns = clean_column_names(icd11.columns)

print(f"\nOriginal WHO source records: {len(icd11):,}")
print("\nSource columns:")
print(list(icd11.columns))


# =====================================================================
# 6. CHECK REQUIRED COLUMNS
# =====================================================================

required_columns = [
    "foundation_uri",
    "linearization_uri",
    "code",
    "block_id",
    "title",
    "class_kind",
    "depth_in_kind",
    "is_residual",
    "chapter_no",
    "browser_link",
    "is_leaf",
    "primary_tabulation",
    "grouping1",
    "grouping2",
    "grouping3",
    "grouping4",
    "grouping5",
    "coding_note",
    "parent",
]

for col_name in required_columns:
    if col_name not in icd11.columns:
        warnings.warn(f"Missing source column: {col_name}")
        icd11[col_name] = None


# =====================================================================
# 7. CLEAN SOURCE FIELDS
# =====================================================================

for col in icd11.columns:
    icd11[col] = icd11[col].map(lambda x: x.strip() if isinstance(x, str) else x)

icd11["class_kind"] = icd11["class_kind"].map(
    lambda x: x.lower() if isinstance(x, str) else x
)

icd11["title_clean"] = icd11["title"].map(
    lambda x: re.sub(r"\s+", " ", re.sub(r"^\s*(?:-\s*)+", "", x)).strip()
    if isinstance(x, str)
    else None
)

icd11["WHO_Source_Row"] = np.arange(1, len(icd11) + 1, dtype=int)

clean_fields = [
    "code",
    "block_id",
    "chapter_no",
    "foundation_uri",
    "linearization_uri",
    "parent",
    "browser_link",
    "coding_note",
    "title_clean",
    "grouping1",
    "grouping2",
    "grouping3",
    "grouping4",
    "grouping5",
]

for col_name in clean_fields:
    icd11[col_name] = icd11[col_name].map(lambda x: None if is_missing(x) else x)


# =====================================================================
# 8. SOURCE RECORD COUNTS
# =====================================================================

source_counts = (
    icd11.groupby("class_kind", dropna=False)
    .size()
    .reset_index(name="Number_of_Source_Records")
    .sort_values("class_kind", na_position="last")
)

print("\nWHO source record types:")
print(source_counts.to_string(index=False))

chapter_count = int((icd11["class_kind"] == "chapter").sum())
block_count = int((icd11["class_kind"] == "block").sum())
category_count = int((icd11["class_kind"] == "category").sum())
unique_block_count = int(
    icd11.loc[icd11["class_kind"] == "block", "block_id"].dropna().nunique()
)

print(f"\nWHO chapter records: {chapter_count}")
print(f"WHO block records: {block_count}")
print(f"Unique block IDs: {unique_block_count}")
print(f"WHO category records: {category_count}")

if category_count == 0:
    raise RuntimeError("No WHO category records were identified.")


# =====================================================================
# 9. CREATE CHAPTER LOOKUP
# =====================================================================

chapter_lookup = (
    icd11.loc[icd11["class_kind"] == "chapter"]
    .assign(
        Major_Group_Code=lambda d: d["code"].combine_first(d["chapter_no"]),
        Major_Group=lambda d: d["title_clean"],
        Chapter_Foundation_URI=lambda d: d["foundation_uri"],
        Chapter_Linearization_URI=lambda d: d["linearization_uri"],
        Chapter_Source_Row=lambda d: d["WHO_Source_Row"],
    )[
        [
            "chapter_no",
            "Major_Group_Code",
            "Major_Group",
            "Chapter_Foundation_URI",
            "Chapter_Linearization_URI",
            "Chapter_Source_Row",
        ]
    ]
    .dropna(subset=["chapter_no"])
    .drop_duplicates(subset=["chapter_no"], keep="first")
)

chapter_lookup = chapter_lookup.iloc[
    sorted(
        range(len(chapter_lookup)),
        key=lambda idx: chapter_sort_key(chapter_lookup["chapter_no"].iloc[idx]),
    )
].reset_index(drop=True)

if chapter_lookup.empty:
    raise RuntimeError("WHO chapters could not be identified.")

print(f"\nUnique WHO chapters: {len(chapter_lookup)}")


# =====================================================================
# 10. CREATE BLOCK LOOKUP
# =====================================================================

block_lookup = (
    icd11.loc[icd11["class_kind"] == "block"]
    .assign(
        Block_ID=lambda d: d["block_id"],
        Block_Title=lambda d: d["title_clean"],
        Block_Code=lambda d: d["code"],
        Block_Chapter_No=lambda d: d["chapter_no"],
        Block_Foundation_URI=lambda d: d["foundation_uri"],
        Block_Linearization_URI=lambda d: d["linearization_uri"],
        Block_Source_Row=lambda d: d["WHO_Source_Row"],
    )[
        [
            "Block_ID",
            "Block_Title",
            "Block_Code",
            "Block_Chapter_No",
            "Block_Foundation_URI",
            "Block_Linearization_URI",
            "Block_Source_Row",
        ]
    ]
    .dropna(subset=["Block_ID"])
    .drop_duplicates(subset=["Block_ID"], keep="first")
    .reset_index(drop=True)
)

print(f"\nUnique WHO block IDs: {len(block_lookup)}")


# =====================================================================
# 11. RETAIN ORIGINAL GROUPING1 TO GROUPING5
# =====================================================================

block_id_to_title = dict(
    zip(block_lookup["Block_ID"], block_lookup["Block_Title"])
)

for i in range(1, 6):
    id_col = f"grouping{i}"
    title_col = f"grouping{i}_title"
    icd11[title_col] = icd11[id_col].map(block_id_to_title)


# =====================================================================
# 12. CREATE PARENT URI LOOKUP
# =====================================================================

linearization_map = {}
for idx, uri in enumerate(icd11["linearization_uri"]):
    if not is_missing(uri) and uri not in linearization_map:
        linearization_map[uri] = idx

foundation_map = {}
for idx, uri in enumerate(icd11["foundation_uri"]):
    if not is_missing(uri) and uri not in foundation_map:
        foundation_map[uri] = idx

parent_source_index = []
for parent_uri in icd11["parent"]:
    if is_missing(parent_uri):
        parent_source_index.append(None)
    elif parent_uri in linearization_map:
        parent_source_index.append(linearization_map[parent_uri])
    elif parent_uri in foundation_map:
        parent_source_index.append(foundation_map[parent_uri])
    else:
        parent_source_index.append(None)

kinds_list = icd11["class_kind"].tolist()
category_source_index = [
    idx for idx, kind in enumerate(kinds_list) if kind == "category"
]
n_categories = len(category_source_index)

if n_categories == 0:
    raise RuntimeError("No ICD-11 category records were found.")

print(f"\nCategories to classify: {n_categories:,}")


# =====================================================================
# 13 & 14. RESOLVE ALL CATEGORY HIERARCHIES
# =====================================================================

def resolve_one(start_index, parent_index, kinds, max_depth=50):
    current_index = parent_index[start_index]
    visited = set()
    immediate_category = None
    highest_category = start_index
    block_rows = []
    steps = 0

    while (
        current_index is not None
        and 0 <= current_index < len(kinds)
        and steps < max_depth
    ):
        if current_index in visited:
            break
        visited.add(current_index)
        steps += 1

        current_kind = kinds[current_index]
        if is_missing(current_kind):
            break

        if current_kind == "category":
            if immediate_category is None:
                immediate_category = current_index
            highest_category = current_index
        elif current_kind == "block":
            block_rows.append(current_index)
        elif current_kind == "chapter":
            break

        current_index = parent_index[current_index]

    unique_blocks_reversed = list(reversed(unique_preserve_order(block_rows)))
    cycle_or_limit = current_index is not None and (
        current_index in visited or steps >= max_depth
    )

    return {
        "immediate": immediate_category,
        "root": highest_category,
        "blocks": unique_blocks_reversed,
        "traversal_steps": steps,
        "cycle_or_depth_limit": cycle_or_limit,
    }


hierarchy_results = [
    resolve_one(idx, parent_source_index, kinds_list, max_depth=50)
    for idx in category_source_index
]

immediate_category_index = [r["immediate"] for r in hierarchy_results]
main_group_source_index = [r["root"] for r in hierarchy_results]
hierarchy_steps = [r["traversal_steps"] for r in hierarchy_results]
hierarchy_cycle_or_limit = [r["cycle_or_depth_limit"] for r in hierarchy_results]


# =====================================================================
# 15, 16 & 17. BLOCK HIERARCHY, GROUPING FALLBACK, AND CLOSEST BLOCK
# =====================================================================

block_ids_all = icd11["block_id"].tolist()
titles_clean_all = icd11["title_clean"].tolist()
codes_all = icd11["code"].tolist()

grouping_titles_cols = [icd11[f"grouping{i}_title"].tolist() for i in range(1, 6)]
grouping_ids_cols = [icd11[f"grouping{i}"].tolist() for i in range(1, 6)]

ICD11_Block_Hierarchy = []
ICD11_Block_ID_Hierarchy = []
ICD11_Group_ID = []
ICD11_Group_Diagnosis = []

for pos, src_idx in enumerate(category_source_index):
    b_rows = hierarchy_results[pos]["blocks"]

    b_titles = unique_preserve_order([titles_clean_all[i] for i in b_rows])
    b_ids = unique_preserve_order([block_ids_all[i] for i in b_rows])

    block_hier = " > ".join(b_titles) if b_titles else None
    block_id_hier = " > ".join(b_ids) if b_ids else None

    row_g_titles = [grouping_titles_cols[g][src_idx] for g in range(5)]
    row_g_ids = [grouping_ids_cols[g][src_idx] for g in range(5)]

    if is_missing(block_hier):
        fb_titles = unique_preserve_order(row_g_titles)
        if fb_titles:
            block_hier = " > ".join(fb_titles)

    if is_missing(block_id_hier):
        fb_ids = unique_preserve_order(row_g_ids)
        if fb_ids:
            block_id_hier = " > ".join(fb_ids)

    grp_id = None
    grp_diag = None
    if b_rows:
        closest_b = b_rows[-1]
        grp_id = block_ids_all[closest_b]
        grp_diag = titles_clean_all[closest_b]

    if is_missing(grp_diag):
        valid_positions = [g for g, t in enumerate(row_g_titles) if not is_missing(t)]
        if valid_positions:
            last_pos = valid_positions[-1]
            grp_diag = row_g_titles[last_pos]
            grp_id = row_g_ids[last_pos]

    ICD11_Block_Hierarchy.append(block_hier)
    ICD11_Block_ID_Hierarchy.append(block_id_hier)
    ICD11_Group_ID.append(grp_id)
    ICD11_Group_Diagnosis.append(grp_diag)


# =====================================================================
# 18-27. BUILD FINAL COMPLETE DATABASE
# =====================================================================

diagnosis_group_source_index = [
    imm if imm is not None else src
    for imm, src in zip(immediate_category_index, category_source_index)
]

cat_df = icd11.iloc[category_source_index].copy().reset_index(drop=True)

chapter_map = chapter_lookup.set_index("chapter_no").to_dict(orient="index")
chapter_order_map = {
    ch: order for order, ch in enumerate(chapter_lookup["chapter_no"])
}

main_grp_codes = [codes_all[i] for i in main_group_source_index]
main_grp_diags = [titles_clean_all[i] for i in main_group_source_index]

diag_grp_codes = [codes_all[i] for i in diagnosis_group_source_index]
diag_grp_diags = [titles_clean_all[i] for i in diagnosis_group_source_index]

actual_codes = cat_df["code"].tolist()
actual_diags = cat_df["title_clean"].tolist()

ch_codes = [
    chapter_map[c]["Major_Group_Code"] if c in chapter_map else None
    for c in cat_df["chapter_no"]
]
ch_names = [
    chapter_map[c]["Major_Group"] if c in chapter_map else None
    for c in cat_df["chapter_no"]
]
ch_f_uris = [
    chapter_map[c]["Chapter_Foundation_URI"] if c in chapter_map else None
    for c in cat_df["chapter_no"]
]
ch_l_uris = [
    chapter_map[c]["Chapter_Linearization_URI"] if c in chapter_map else None
    for c in cat_df["chapter_no"]
]

final_icd11 = pd.DataFrame(
    {
        "Level_1_Chapter_Code": ch_codes,
        "Level_1_Disease_Chapter": ch_names,
        "Chapter_No": cat_df["chapter_no"].tolist(),
        "Level_2_Block_ID": ICD11_Group_ID,
        "Level_2_ICD11_Group_Diagnosis": ICD11_Group_Diagnosis,
        "Complete_Block_ID_Hierarchy": ICD11_Block_ID_Hierarchy,
        "Complete_Block_Diagnosis_Hierarchy": ICD11_Block_Hierarchy,
        "Level_3_Main_Group_Code": main_grp_codes,
        "Level_3_Main_Group": main_grp_diags,
        "Main_Group_Label": [
            make_label(c, t) for c, t in zip(main_grp_codes, main_grp_diags)
        ],
        "Level_4_Diagnosis_Group_Code": diag_grp_codes,
        "Level_4_WHO_Diagnosis_Group": diag_grp_diags,
        "WHO_Diagnosis_Group_Label": [
            make_label(c, t) for c, t in zip(diag_grp_codes, diag_grp_diags)
        ],
        "Level_5_WHO_ICD11_Code": actual_codes,
        "Level_5_WHO_ICD11_Diagnosis": actual_diags,
        "WHO_ICD11_Diagnosis_Label": [
            make_label(c, t) for c, t in zip(actual_codes, actual_diags)
        ],
        "WHO_ICD11_Browser": cat_df["browser_link"].tolist(),
        "Depth_In_Kind": cat_df["depth_in_kind"].tolist(),
        "Is_Residual": cat_df["is_residual"].tolist(),
        "Is_Leaf": cat_df["is_leaf"].tolist(),
        "Primary_Tabulation": cat_df["primary_tabulation"].tolist(),
        "Coding_Note": cat_df["coding_note"].tolist(),
        "Grouping1_ID": cat_df["grouping1"].tolist(),
        "Grouping1_Title": cat_df["grouping1_title"].tolist(),
        "Grouping2_ID": cat_df["grouping2"].tolist(),
        "Grouping2_Title": cat_df["grouping2_title"].tolist(),
        "Grouping3_ID": cat_df["grouping3"].tolist(),
        "Grouping3_Title": cat_df["grouping3_title"].tolist(),
        "Grouping4_ID": cat_df["grouping4"].tolist(),
        "Grouping4_Title": cat_df["grouping4_title"].tolist(),
        "Grouping5_ID": cat_df["grouping5"].tolist(),
        "Grouping5_Title": cat_df["grouping5_title"].tolist(),
        "Parent_URI": cat_df["parent"].tolist(),
        "Foundation_URI": cat_df["foundation_uri"].tolist(),
        "Linearization_URI": cat_df["linearization_uri"].tolist(),
        "Chapter_Foundation_URI": ch_f_uris,
        "Chapter_Linearization_URI": ch_l_uris,
        "Parent_Hierarchy_Status": [
            "Immediate category parent identified"
            if imm is not None
            else "No immediate category parent; category used as group"
            for imm in immediate_category_index
        ],
        "Block_Hierarchy_Status": [
            "Block hierarchy identified"
            if not is_missing(b)
            else "No block hierarchy identified"
            for b in ICD11_Group_Diagnosis
        ],
        "Chapter_Hierarchy_Status": [
            "Chapter identified" if not is_missing(ch) else "Chapter not matched"
            for ch in ch_names
        ],
        "Parent_URI_Status": [
            "Parent URI matched"
            if parent_source_index[src] is not None
            else "Parent URI not matched"
            for src in category_source_index
        ],
        "Hierarchy_Traversal_Status": [
            "Cycle or maximum depth reached" if flag else "Normal traversal"
            for flag in hierarchy_cycle_or_limit
        ],
        "Hierarchy_Traversal_Steps": hierarchy_steps,
        "WHO_Source_Row": cat_df["WHO_Source_Row"].tolist(),
    }
)


# =====================================================================
# 28. SORT FROM LARGEST TO SMALLEST HIERARCHY
# =====================================================================

final_icd11["_Chapter_Order"] = final_icd11["Chapter_No"].map(chapter_order_map)
final_icd11 = (
    final_icd11.sort_values(
        by=[
            "_Chapter_Order",
            "Complete_Block_Diagnosis_Hierarchy",
            "Level_3_Main_Group_Code",
            "Level_4_Diagnosis_Group_Code",
            "Level_5_WHO_ICD11_Code",
            "WHO_Source_Row",
        ],
        na_position="last",
    )
    .drop(columns=["_Chapter_Order"])
    .reset_index(drop=True)
)


# =====================================================================
# 29. VALIDATE ALL CATEGORY RECORDS
# =====================================================================

is_leaf_lower = final_icd11["Is_Leaf"].fillna("").str.lower()
leaf_count = int((is_leaf_lower == "true").sum())
non_leaf_count = int((is_leaf_lower == "false").sum())
unique_diag_codes = int(final_icd11["Level_5_WHO_ICD11_Code"].dropna().nunique())
missing_diag_codes = int(final_icd11["Level_5_WHO_ICD11_Code"].map(is_missing).sum())
missing_diag_titles = int(final_icd11["Level_5_WHO_ICD11_Diagnosis"].map(is_missing).sum())
missing_chapters = int(final_icd11["Level_1_Disease_Chapter"].map(is_missing).sum())
missing_blocks = int(final_icd11["Level_2_ICD11_Group_Diagnosis"].map(is_missing).sum())
with_imm_parent = sum(x is not None for x in immediate_category_index)
without_imm_parent = sum(x is None for x in immediate_category_index)
unmatched_parent_uris = sum(
    parent_source_index[src] is None for src in category_source_index
)

print("\n" + "=" * 60)
print("DATABASE VALIDATION")
print("=" * 60)
print(f"\nOriginal source records:             {len(icd11):,}")
print(f"WHO chapters:                        {len(chapter_lookup)}")
print(f"WHO block records:                   {block_count:,}")
print(f"Unique block IDs:                    {unique_block_count:,}")
print(f"WHO category records:                {category_count:,}")
print(f"Final category records:              {len(final_icd11):,}")
print(f"Unique diagnosis codes:              {unique_diag_codes:,}")
print(f"Missing diagnosis codes:             {missing_diag_codes}")
print(f"Missing diagnosis titles:            {missing_diag_titles}")
print(f"Missing chapter classifications:     {missing_chapters}")
print(f"Missing block classifications:       {missing_blocks}")
print(f"Categories with immediate parent:    {with_imm_parent:,}")
print(f"Categories without immediate parent: {without_imm_parent:,}")
print(f"Unmatched parent URIs:               {unmatched_parent_uris}")
print(f"Leaf categories:                     {leaf_count:,}")

if len(final_icd11) != category_count:
    raise ValueError("VALIDATION FAILED: WHO category records were lost.")
if final_icd11["WHO_Source_Row"].duplicated().any():
    raise ValueError("VALIDATION FAILED: duplicate source row identifiers.")
if missing_diag_codes > 0:
    raise ValueError(
        "VALIDATION FAILED: one or more category codes are missing. "
        "Inspect the WHO source before exporting."
    )
if missing_diag_titles > 0:
    warnings.warn("Some category titles are missing in the WHO source.")


# =====================================================================
# 30-33. CREATE SUMMARY TABLES
# =====================================================================

final_icd11["_is_leaf_true"] = is_leaf_lower == "true"
final_icd11["_is_leaf_false"] = is_leaf_lower == "false"
final_icd11["_missing_block"] = final_icd11["Level_2_ICD11_Group_Diagnosis"].map(
    is_missing
)

chapter_summary = (
    final_icd11.groupby(
        ["Level_1_Chapter_Code", "Level_1_Disease_Chapter", "Chapter_No"],
        dropna=False,
    )
    .agg(
        Total_Category_Records=("Level_5_WHO_ICD11_Code", "size"),
        Unique_Main_Groups=("Level_3_Main_Group_Code", "nunique"),
        Unique_Diagnosis_Groups=("Level_4_Diagnosis_Group_Code", "nunique"),
        Unique_Block_Groups=("Level_2_Block_ID", "nunique"),
        Leaf_Category_Records=("_is_leaf_true", "sum"),
        Non_Leaf_Category_Records=("_is_leaf_false", "sum"),
        Missing_Block_Hierarchy=("_missing_block", "sum"),
    )
    .reset_index()
)
chapter_summary["_Chapter_Order"] = chapter_summary["Chapter_No"].map(chapter_order_map)
chapter_summary = (
    chapter_summary.sort_values("_Chapter_Order", na_position="last")
    .drop(columns=["_Chapter_Order"])
    .reset_index(drop=True)
)

hierarchy_summary = (
    final_icd11.groupby(
        [
            "Level_1_Chapter_Code",
            "Level_1_Disease_Chapter",
            "Chapter_No",
            "Complete_Block_ID_Hierarchy",
            "Complete_Block_Diagnosis_Hierarchy",
            "Level_2_Block_ID",
            "Level_2_ICD11_Group_Diagnosis",
            "Level_3_Main_Group_Code",
            "Level_3_Main_Group",
            "Level_4_Diagnosis_Group_Code",
            "Level_4_WHO_Diagnosis_Group",
        ],
        dropna=False,
    )
    .agg(
        Number_of_WHO_ICD11_Categories=("Level_5_WHO_ICD11_Code", "size"),
        Number_of_Leaf_Categories=("_is_leaf_true", "sum"),
    )
    .reset_index()
)
hierarchy_summary["_Chapter_Order"] = hierarchy_summary["Chapter_No"].map(
    chapter_order_map
)
hierarchy_summary = (
    hierarchy_summary.sort_values(
        by=[
            "_Chapter_Order",
            "Complete_Block_Diagnosis_Hierarchy",
            "Level_3_Main_Group_Code",
            "Level_4_Diagnosis_Group_Code",
        ],
        na_position="last",
    )
    .drop(columns=["_Chapter_Order"])
    .reset_index(drop=True)
)

overall_summary = pd.DataFrame(
    {
        "Classification_Level": [
            "WHO Disease Chapters",
            "WHO Block Source Records",
            "Unique WHO Block IDs",
            "Unique Main Groups",
            "Unique WHO Diagnosis Groups",
            "All WHO ICD-11 Category Records",
            "Leaf-Level WHO ICD-11 Categories",
            "Non-Leaf WHO ICD-11 Categories",
        ],
        "Total": [
            len(chapter_lookup),
            block_count,
            unique_block_count,
            int(final_icd11["Level_3_Main_Group_Code"].dropna().nunique()),
            int(final_icd11["Level_4_Diagnosis_Group_Code"].dropna().nunique()),
            len(final_icd11),
            leaf_count,
            non_leaf_count,
        ],
    }
)

final_icd11 = final_icd11.drop(
    columns=["_is_leaf_true", "_is_leaf_false", "_missing_block"]
)


# =====================================================================
# 34. CREATE CHAPTER WORKSHEET DATA
# =====================================================================

clinical_columns = [
    "Level_1_Chapter_Code",
    "Level_1_Disease_Chapter",
    "Level_2_Block_ID",
    "Level_2_ICD11_Group_Diagnosis",
    "Complete_Block_ID_Hierarchy",
    "Complete_Block_Diagnosis_Hierarchy",
    "Level_3_Main_Group_Code",
    "Level_3_Main_Group",
    "Level_4_Diagnosis_Group_Code",
    "Level_4_WHO_Diagnosis_Group",
    "Level_5_WHO_ICD11_Code",
    "Level_5_WHO_ICD11_Diagnosis",
    "WHO_ICD11_Diagnosis_Label",
    "Is_Leaf",
    "Is_Residual",
    "Depth_In_Kind",
    "Primary_Tabulation",
    "WHO_ICD11_Browser",
    "Coding_Note",
    "Parent_Hierarchy_Status",
    "Block_Hierarchy_Status",
    "Parent_URI_Status",
    "WHO_Source_Row",
]

chapter_data = final_icd11[clinical_columns + ["Chapter_No"]].copy()


# =====================================================================
# 35-37. EXCEL WORKBOOK, STYLES, AND TABLE WRITER
# =====================================================================

output_file = output_folder / "WHO_ICD11_2026_Clinical_Master.xlsx"

wb = openpyxl.Workbook()
wb.properties.creator = "WHO ICD-11 MMS 2026-01"

font_title = Font(name="Arial", size=16, bold=True, color="FFFFFF")
font_subtitle = Font(name="Arial", size=10, color="404040")
font_section = Font(name="Arial", size=11, bold=True, color="FFFFFF")
font_header = Font(name="Arial", size=9, bold=True, color="FFFFFF")
font_body = Font(name="Arial", size=9, color="202020")
font_code = Font(name="Arial", size=9, bold=True, color="17365D")
font_link = Font(name="Arial", size=8, color="0563C1")

fill_title = PatternFill(start_color="17365D", end_color="17365D", fill_type="solid")
fill_subtitle = PatternFill(start_color="D9EAF7", end_color="D9EAF7", fill_type="solid")
fill_section = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

align_title = Alignment(horizontal="left", vertical="center")
align_subtitle = Alignment(horizontal="left", vertical="center", wrap_text=True)
align_section = Alignment(horizontal="left", vertical="center")
align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)
align_body = Alignment(vertical="top", wrap_text=True)
align_code = Alignment(vertical="top")

border_header = Border(bottom=Side(style="thin", color="FFFFFF"))


def style_banner(ws, row, start_col, end_col, text, font, fill, alignment, height=None):
    ws.merge_cells(
        start_row=row, start_column=start_col, end_row=row, end_column=end_col
    )
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        if col == start_col:
            cell.value = text
        cell.font = font
        cell.fill = fill
        cell.alignment = alignment
    if height is not None:
        ws.row_dimensions[row].height = height


def write_formatted_table(
    ws, df, start_row, start_col=1, add_filter=True, code_cols=None, link_cols=None
):
    if df.empty:
        return
    code_cols = set(code_cols or [])
    link_cols = set(link_cols or [])

    for c_offset, col_name in enumerate(df.columns):
        cell = ws.cell(row=start_row, column=start_col + c_offset, value=col_name)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_header
        cell.border = border_header
    ws.row_dimensions[start_row].height = 38

    col_names = list(df.columns)
    for r_offset, row_tuple in enumerate(df.itertuples(index=False, name=None), start=1):
        excel_row = start_row + r_offset
        for c_offset, val in enumerate(row_tuple):
            clean_val = None if is_missing(val) else val
            cell = ws.cell(
                row=excel_row, column=start_col + c_offset, value=clean_val
            )
            col_name = col_names[c_offset]
            if col_name in code_cols:
                cell.font = font_code
                cell.alignment = align_code
            elif col_name in link_cols:
                cell.font = font_link
                cell.alignment = align_body
            else:
                cell.font = font_body
                cell.alignment = align_body

    if add_filter:
        end_row = start_row + len(df)
        end_col = start_col + len(df.columns) - 1
        ws.auto_filter.ref = (
            f"{get_column_letter(start_col)}{start_row}:"
            f"{get_column_letter(end_col)}{end_row}"
        )


# =====================================================================
# 38-43. CREATE FIRST WORKSHEET: OVERVIEW_HIERARCHY
# =====================================================================

ws_overview = wb.active
ws_overview.title = "Overview_Hierarchy"
ws_overview.views.sheetView[0].showGridLines = False
ws_overview.sheet_properties.tabColor = "17365D"

overview_title = f"WHO ICD-11 MMS {release} COMPLETE CLINICAL HIERARCHY"
overview_subtitle = (
    f"Official WHO Simple Tabulation | "
    f"Chapters: {len(chapter_lookup)} | "
    f"Category records: {len(final_icd11):,} | "
    f"Leaf categories: {leaf_count:,}"
)

style_banner(
    ws_overview, 1, 1, 8, overview_title, font_title, fill_title, align_title, height=30
)
style_banner(
    ws_overview,
    2,
    1,
    8,
    overview_subtitle,
    font_subtitle,
    fill_subtitle,
    align_subtitle,
    height=25,
)

instructions = pd.DataFrame(
    {
        "Level": ["LEVEL 1", "LEVEL 2", "LEVEL 3", "LEVEL 4", "LEVEL 5"],
        "Classification": [
            "Disease Chapter",
            "ICD-11 Group Diagnosis",
            "Main Group",
            "WHO Diagnosis Group",
            "WHO ICD-11 Diagnosis",
        ],
        "Definition": [
            "Official WHO ICD-11 chapter.",
            "WHO block grouping and its parent block hierarchy.",
            "Highest category-level ancestor in the parent hierarchy.",
            "Immediate category-level parent.",
            "Actual WHO ICD-11 category, official code and title.",
        ],
        "Important_Note": [
            "Chapter is the highest classification level in this workbook.",
            "Blocks are grouping structures, not diagnosis codes.",
            "A category can be its own Main Group if no higher category parent exists.",
            "A category can be its own Diagnosis Group if no immediate category parent exists.",
            "All category records are retained, including non-leaf categories.",
        ],
    }
)

style_banner(
    ws_overview,
    4,
    1,
    8,
    "HOW TO READ THE CLASSIFICATION",
    font_section,
    fill_section,
    align_section,
)
write_formatted_table(ws_overview, instructions, start_row=5, add_filter=False)

overall_start = 13
style_banner(
    ws_overview,
    overall_start,
    1,
    8,
    "A. OVERALL CLASSIFICATION COUNTS",
    font_section,
    fill_section,
    align_section,
)
write_formatted_table(
    ws_overview, overall_summary, start_row=overall_start + 1, add_filter=False
)

chapter_start = overall_start + len(overall_summary) + 4
style_banner(
    ws_overview,
    chapter_start,
    1,
    8,
    "B. CHAPTER-WISE SUMMARY",
    font_section,
    fill_section,
    align_section,
)
write_formatted_table(
    ws_overview, chapter_summary, start_row=chapter_start + 1, add_filter=False
)

hierarchy_start = chapter_start + len(chapter_summary) + 4
style_banner(
    ws_overview,
    hierarchy_start,
    1,
    8,
    "C. COMPLETE HIERARCHY: CHAPTER TO DIAGNOSIS GROUP",
    font_section,
    fill_section,
    align_section,
)
write_formatted_table(
    ws_overview, hierarchy_summary, start_row=hierarchy_start + 1, add_filter=True
)

overview_widths = {1: 20, 2: 48, 3: 28, 4: 28, 5: 24, 6: 24, 7: 24, 8: 24}
for col_idx, width in overview_widths.items():
    ws_overview.column_dimensions[get_column_letter(col_idx)].width = width

ws_overview.freeze_panes = f"C{hierarchy_start + 2}"


# =====================================================================
# 44. CREATE ONE WORKSHEET FOR EACH WHO CHAPTER
# =====================================================================

code_column_set = {
    "Level_1_Chapter_Code",
    "Level_2_Block_ID",
    "Level_3_Main_Group_Code",
    "Level_4_Diagnosis_Group_Code",
    "Level_5_WHO_ICD11_Code",
}
link_column_set = {"WHO_ICD11_Browser"}

chapter_widths = [
    16, 42, 15, 40, 35, 65,
    18, 45, 20, 45, 22, 60,
    75, 12, 12, 12, 16, 50,
    60, 38, 35, 25, 15,
]

for row in chapter_lookup.itertuples(index=False):
    current_chapter_no = row.chapter_no
    current_chapter_code = row.Major_Group_Code
    current_chapter_title = row.Major_Group

    safe_no = re.sub(r"[^A-Za-z0-9]", "", str(current_chapter_no))
    chapter_sheet_name = f"Ch_{safe_no}"[:31]

    ws_ch = wb.create_sheet(title=chapter_sheet_name)
    ws_ch.views.sheetView[0].showGridLines = False
    ws_ch.sheet_properties.tabColor = "4472C4"

    current_data = (
        chapter_data.loc[chapter_data["Chapter_No"] == current_chapter_no, clinical_columns]
        .sort_values(
            by=[
                "Complete_Block_Diagnosis_Hierarchy",
                "Level_3_Main_Group_Code",
                "Level_4_Diagnosis_Group_Code",
                "Level_5_WHO_ICD11_Code",
                "WHO_Source_Row",
            ],
            na_position="last",
        )
        .reset_index(drop=True)
    )

    n_cols = len(current_data.columns)
    current_title = f"{current_chapter_code} - {current_chapter_title}"
    current_subtitle = (
        f"WHO ICD-11 MMS {release} | "
        f"Category records: {len(current_data):,} | "
        f"All categories retained"
    )

    style_banner(
        ws_ch, 1, 1, n_cols, current_title, font_title, fill_title, align_title, height=30
    )
    style_banner(
        ws_ch,
        2,
        1,
        n_cols,
        current_subtitle,
        font_subtitle,
        fill_subtitle,
        align_subtitle,
        height=25,
    )

    write_formatted_table(
        ws_ch,
        current_data,
        start_row=4,
        add_filter=True,
        code_cols=code_column_set,
        link_cols=link_column_set,
    )

    for col_idx in range(1, n_cols + 1):
        ws_ch.column_dimensions[get_column_letter(col_idx)].width = chapter_widths[
            col_idx - 1
        ]

    ws_ch.freeze_panes = "C5"

    print(
        f"Created: {chapter_sheet_name} | {current_chapter_title} | "
        f"{len(current_data):,} categories"
    )


# =====================================================================
# 45 & 46. SAVE AND VERIFY EXCEL WORKBOOK
# =====================================================================

wb.save(output_file)

if not output_file.exists() or output_file.stat().st_size == 0:
    raise RuntimeError("Excel workbook was not created or is empty.")

check_wb = openpyxl.load_workbook(output_file, read_only=True)
created_sheets = check_wb.sheetnames
check_wb.close()

print("\nWORKSHEET NAMES:")
print(created_sheets)

if len(created_sheets) != len(chapter_lookup) + 1:
    warnings.warn("Worksheet count differs from the expected chapter count.")

if not created_sheets or created_sheets[0] != "Overview_Hierarchy":
    raise RuntimeError("The first worksheet is not Overview_Hierarchy.")


# =====================================================================
# 47 & 48. VALIDATION REPORT & FINAL SUMMARY
# =====================================================================

file_size_mb = round(output_file.stat().st_size / (1024 ** 2), 2)

print("\n" + "=" * 60)
print("WHO ICD-11 MMS DATABASE SUCCESSFULLY EXPORTED")
print("=" * 60)
print(f"\nWHO release:                    {release}")
print(f"Original source records:        {len(icd11):,}")
print(f"WHO chapters:                   {len(chapter_lookup)}")
print(f"WHO block records:              {block_count:,}")
print(f"Unique block IDs:               {unique_block_count:,}")
print(f"WHO category records:           {category_count:,}")
print(f"Final exported category records:{len(final_icd11):,}")
print(f"Unique diagnosis codes:         {unique_diag_codes:,}")
print(f"Leaf categories:                {leaf_count:,}")
print(f"Worksheets:                     {len(created_sheets)}")
print(f"\nOUTPUT FILE:\n{output_file}")
print(f"\nFILE SIZE: {file_size_mb} MB")
print("\n" + "=" * 60)
print("PROCESS FINISHED")
print("=" * 60)
