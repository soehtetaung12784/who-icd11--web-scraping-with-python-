# WHO ICD-11 Web Scraping & Classification Pipeline (Python)

A Python pipeline that automatically downloads the official **WHO ICD-11 MMS (2026-01)** Simple Tabulation release from the WHO CDN, resolves the complete 5-level clinical hierarchy via parent URI traversal, validates record integrity, and exports a formatted multi-sheet Excel master workbook (`WHO_ICD11_2026_Clinical_Master.xlsx`).

## Classification Hierarchy

| Level | Field | Description |
| :--- | :--- | :--- |
| **Level 1** | Disease Chapter | Official WHO ICD-11 chapter |
| **Level 2** | ICD-11 Group Diagnosis | WHO block grouping and full block ancestry (`Grouping1`–`Grouping5` fallback retained) |
| **Level 3** | Main Group | Highest category-level ancestor |
| **Level 4** | WHO Diagnosis Group | Immediate category-level parent |
| **Level 5** | WHO ICD-11 Diagnosis | Actual WHO category code and official title (all leaf and non-leaf categories retained) |

## Workbook Structure

* **`Overview_Hierarchy`**: Classification guide, overall totals, chapter-wise summary, and complete Chapter-to-Diagnosis-Group hierarchy counts.
* **`Ch_01` onwards**: One formatted worksheet per WHO chapter with frozen headers, auto-filters, styled code columns, and official WHO browser links.

## Quick Start

1. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

2. **Run the pipeline**
   ```bash
   python build_who_icd11_master.py
   ```

3. **Output location**
   The script automatically downloads the official WHO ZIP file and saves the final workbook to:
   ```text
   ~/Documents/WHO_ICD11_2026/WHO_ICD11_2026_Clinical_Master.xlsx
   ```

## Dataset
See `data/README_DATA.md` for details on the official WHO ICD-11 MMS dataset source and automatic download behavior.

## License
MIT License — see `LICENSE` for details.
