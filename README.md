# Ni-kshay PHI District Extractor

This is a standalone Python utility for extracting PHI directory rows from the Ni-kshay public reports site for a district list maintained in Excel.

It does not require Codex.

## What it does

- Reads an Excel file with `State` and `Name of District` columns.
- Pulls PHI directory rows from `https://reports.ni-kshay.mohfw.gov.in/Reports/PhiDirectory`.
- Optionally reuses rows from an older CSV extract, so already-covered districts are not fetched again.
- Produces one Excel workbook with:
  - `PHI_Directory`
  - `Crosscheck`

## Requirements

- Python 3.10+
- `pandas`
- `openpyxl`
- `requests`

Install:

```bash
pip install -r requirements.txt
```

## Usage

```bash
python extract_phi_for_districts.py \
  --district-list "C:\Users\Dr Abijeet\Documents\TB List of districts.xlsx" \
  --existing-csv "E:\Resources\SecondBrain\phi_directory_jharkhand_odisha_chhattisgarh_andhra_pradesh.csv" \
  --output-xlsx "E:\Resources\SecondBrain\outputs\phi_requested_districts_standalone.xlsx" \
  --output-csv "E:\Resources\SecondBrain\outputs\phi_requested_districts_standalone.csv" \
  --summary-json "E:\Resources\SecondBrain\outputs\phi_requested_districts_standalone_summary.json"
```

If you do not have an older extract to reuse, leave out `--existing-csv`. The script will fetch all requested districts directly from Ni-kshay.

## Input format

The district list workbook should have:

- `State`
- `Name of District`

Blank state rows are allowed. The script carries forward the latest non-blank state value, matching the format used in your current list.

## Notes

- The script includes retry/backoff because the Ni-kshay report endpoints can time out intermittently.
- A few district-name aliases are handled internally for known naming differences such as:
  - `Alluri Sita Ramaraju` -> `Alluri Sitharama Raju`
  - `Parvathipuram` -> `Parvathipuram Manyam`
  - `Khargone (West Nimar)` -> `Khargone`
