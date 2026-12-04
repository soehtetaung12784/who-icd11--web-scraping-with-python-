# WHO ICD-11 MMS Dataset

This project uses the official **World Health Organization (WHO) ICD-11 MMS Simple Tabulation** (`2026-01` release):

- **Official URL:** `https://icdcdn.who.int/static/releasefiles/2026-01/SimpleTabulation-ICD-11-MMS-en.zip`
- **Included file:** `SimpleTabulation-ICD-11-MMS-en.xlsx`

Because the official WHO archive is large and updated periodically by WHO, it is not committed directly to this repository. Running `python build_who_icd11_master.py` automatically downloads, extracts, and validates the official dataset.
