# 📄 Documentation: SODIC Availability Report Cleaner

## Input Format

A raw Salesforce-exported Excel report with the following structure:

- **Rows 1–15**: Report metadata (title, timestamp, filter descriptions, blank rows)
- **Row 16**: Actual column headers (starts with "Project Name ↓" in col B, preceded by a blank col A)
- **Rows 17+**: Data rows, grouped by project, with:
  - Project name only in the **first row** of each project group (col B); subsequent units in the group have blank col B
  - A blank **column A** throughout
  - After each project group: a **Subtotal/Sum row** (col B = "Subtotal", col C = "Sum") + a **Count row** (col B = blank, col C = "Count")
- **Bottom of sheet**: A Grand Total row (col A = "Total", col B = "Sum") + 1–2 blank Total rows + a "Confidential" disclaimer row + a "Copyright © Salesforce" row

## Output Format

A clean, structured Excel Table with:

- Row 1 = column headers, starting at A1
- No blank/metadata rows above headers
- No blank leading column
- No Subtotal/Sum/Count rows between projects
- No footer rows
- **Project Name filled down** for every unit row
- Formatted as an Excel Table with auto-filters, frozen header row, bold headers

## Column Structure (30 columns, A–AD)

```
Project Name | Unit Name | Phase: Phase Name | Unit Status | Unit Price |
Finishing price | Final Total Unit Price | Unit Type | Specified Unit Type |
Design Type | Parcel Commercial Name: Block Name | Building Name |
Building Design | Finishing Type | Obligatory Unit Finishing Specs |
Number of rooms | Floor | Building Plot Area | Unit Gross Area | Land Area |
Open Roof Deck | Roof Annex Area | Terraces Area | Garden Area |
Basement Area | Sellable Unit Area | Maintenance Price Type |
Maintenance Fees per SQM | Amenities (Club) | Parking Price
```
