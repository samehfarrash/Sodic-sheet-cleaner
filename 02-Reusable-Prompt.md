# 🤖 Reusable Prompt for Claude

Copy and paste this entire prompt:

---

```
I have a raw Salesforce-exported Excel report on the active sheet.
Please clean it into a structured table by doing the following steps IN ORDER:

## Step 1 — Find the header row
Scan the sheet for the row containing "Project Name" (it may say "Project Name ↓").
This is the true header row. Note its row number (typically row 16).

## Step 2 — Identify and delete Subtotal/Sum/Count rows
Scan ALL rows in the sheet and collect row numbers where:
- Column B = "Subtotal" AND column C = "Sum"  → this is a Subtotal row
- Column B = "" AND column C = "Count"         → this is a Count row
- Column A = "Total" (grand total rows at the bottom)

Delete ALL of these rows. Delete from bottom to top to avoid row-shift errors.

## Step 3 — Delete footer rows
At the very bottom of the sheet, delete any rows containing:
- "Confidential Information"
- "Copyright"
- Blank "Total" rows with no data

## Step 4 — Delete header metadata rows
Delete all rows ABOVE the header row (rows 1 through headerRow-1).
After deletion, the column header row should be at row 1.

## Step 5 — Delete empty columns
- Delete the first column (column A) — it is blank throughout the entire sheet.
- Delete any trailing empty column at the far right.
After deletion, "Project Name" should be in column A.

## Step 6 — Fill Project Name down
Column A (Project Name) only has a value on the first unit row of each project group.
All subsequent rows in the group have a blank Project Name.
Fill blanks in column A downward so every unit row has its project name.

## Step 7 — Clean the header
- Remove the "↓" arrow and extra spaces from the "Project Name ↓" header → rename to "Project Name"

## Step 8 — Format as Excel Table
- Convert the entire used range to an Excel Table named "SODICAvailability"
- Use table style "TableStyleMedium2"
- Bold the header row
- Auto-fit all columns
- Freeze the first (header) row

## Implementation notes
- Use Office.js (execute_office_js) for all operations
- Suspend calculation mode (set to manual) during bulk row deletions, restore afterward
- Always delete rows from BOTTOM TO TOP to prevent row index shifting
- After all deletions, verify the final row count and that A1 contains "Project Name"
- Report: total data rows, total columns, list of projects found in column A

The expected result is a clean table with ~711 data rows, 30 columns (A through AD),
with every row having a Project Name and no summary/footer rows anywhere.
```
