# SODIC Availability Report Cleaner

A Python CLI tool that takes a raw Salesforce-exported Excel file for SODIC availability reports and outputs a clean, structured Excel table ready for analysis.

## The Problem

Salesforce exports come with 15 rows of metadata above the real headers, a blank leading column, Subtotal/Count rows between every project group, Grand Total and footer rows at the bottom, and Project Name only on the first unit row of each group — all of which need to be stripped out before the data is usable.

## What It Does

Runs 8 cleaning steps in order:

1. **Find the header row** — scans for "Project Name" regardless of which row it lands on
2. **Delete Subtotal / Count rows** — removes all `Subtotal + Sum` and `Count` rows between project groups
3. **Delete footer rows** — removes Grand Total, Confidential, and Copyright rows
4. **Delete metadata rows** — removes all rows above the true header
5. **Delete blank columns** — removes the empty leading column A and any trailing empty columns
6. **Fill Project Name down** — propagates the project name to every unit row in the group
7. **Clean headers** — strips the `↓` arrow and extra whitespace from column names
8. **Format as Excel Table** — applies `TableStyleMedium2`, bold headers, frozen first row, auto-fit columns, named `SODICAvailability`

## Output

A clean `.xlsx` file with:
- Row 1 = column headers at `A1`
- 30 columns (`A` → `AD`) matching the SODIC report structure
- Every unit row carrying its Project Name
- No junk rows anywhere
- Excel Table with auto-filters and frozen header

## Usage

```bash
# First run — wrapper auto-creates the virtual environment
./run.sh your_report.xlsx

# Optional: specify output file name
./run.sh your_report.xlsx clean_output.xlsx
```

Or call the script directly inside any Python 3 environment with `openpyxl` installed:

```bash
python cleaner.py your_report.xlsx
python cleaner.py your_report.xlsx clean_output.xlsx
```

## Installation

```bash
git clone https://github.com/samehfarrash/Sodic-sheet-cleaner.git
cd Sodic-sheet-cleaner
```

No manual setup needed — `run.sh` installs dependencies into a local `.venv` on first run.

To set up manually:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Requirements

- Python 3.10+
- `openpyxl` >= 3.1 (installed automatically by `run.sh`)

## File Structure

```
.
├── cleaner.py          # Main cleaning script
├── run.sh              # Convenience wrapper (manages venv)
├── requirements.txt    # Python dependencies
├── 01-Documentation.md # Input/output format reference
├── 02-Reusable-Prompt.md # Claude Office.js prompt for browser use
└── 03-Tips.md          # Tips for reuse on future exports
```

## Notes

- The script scans dynamically — it does **not** hard-code row numbers, so it adapts to any future Salesforce export with the same structure.
- If SODIC adds new projects, the fill-down logic handles them automatically.
- The only thing that could break it is if Salesforce changes the export structure (e.g. renames "Subtotal" or "Count" labels, or moves the header row).
