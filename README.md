# Customer Data Change Summary – Excel VBA

An Excel VBA automation tool designed to compare original and updated customer records, identify data changes, highlight modified information, and generate an automatic change summary for each customer.

The tool helps simplify customer data auditing by making it easy to identify changes to names, phone numbers, email addresses, personal IDs, and Magic Numbers.

---

## Features

| Feature | Description |
|---|---|
| Name Comparison | Detects customer name changes using Levenshtein distance. |
| Phone Comparison | Compares up to four original and four updated phone numbers, regardless of column position. |
| UAE Phone Standardization | Normalizes UAE phone numbers before comparison. |
| Email Comparison | Detects added, removed, and modified email addresses. |
| Personal ID Comparison | Identifies changes to customer Personal IDs. |
| Magic Number Comparison | Detects added, removed, and modified Magic Numbers. |
| Automatic Summary | Generates a detailed change summary in column S. |
| Cell Highlighting | Highlights affected cells in yellow. |
| Modified User Tracking | Includes the modified user's name in the change summary when available. |
| Performance Optimization | Uses Excel application settings to improve processing speed. |

---

## Excel Worksheet Layout

The macro expects customer information to follow this exact column structure:

| Column | Field | Description |
|:---:|---|---|
| A | Modified Date | Date the record was modified |
| B | Modified User | User who modified the record |
| C | Original Magic Number | Original customer Magic Number |
| D | Original Customer Name | Original customer name |
| E | Original Phone 1 | First original phone number |
| F | Original Phone 2 | Second original phone number |
| G | Original Phone 3 | Third original phone number |
| H | Original Phone 4 | Fourth original phone number |
| I | Original Email | Original email address |
| J | Original Personal ID | Original Personal ID |
| K | Updated Customer Name | Updated customer name |
| L | Updated Phone 1 | First updated phone number |
| M | Updated Phone 2 | Second updated phone number |
| N | Updated Phone 3 | Third updated phone number |
| O | Updated Phone 4 | Fourth updated phone number |
| P | Updated Email | Updated email address |
| Q | Updated Personal ID | Updated Personal ID |
| R | Updated Magic Number | Updated customer Magic Number |
| S | Change Summary | Automatically generated results |

**Important:**
- Headers must be on row 2.
- Customer records must start on row 3.
- The macro processes columns A:R and writes its results into column S.

---

## How to Use

### 1. Prepare Your Excel Workbook

Arrange your customer records according to the worksheet layout above.

Make sure:
- The original customer information is available.
- The updated customer information is available.
- Headers are on row 2.
- Customer records start on row 3.

### 2. Import the VBA Macro

1. Open your Excel workbook.
2. Press `ALT + F11` to open the Visual Basic Editor.
3. Click **Insert** in the top menu.
4. Select **Module**.
5. Paste the complete VBA code into the new module.
6. Save your workbook as an **Excel Macro-Enabled Workbook (.xlsm)**.

### 3. Run the Macro

1. Return to Excel.
2. Select the worksheet containing the customer records.
3. Press `ALT + F8`.
4. Select `PrintChangeSummary`.
5. Click **Run**.

### 4. Review the Results

Once processing is complete:

- Changed information is highlighted in yellow.
- Column S displays a summary of detected changes.
- Records without detected changes have their previous summary text cleared.
- A completion message displays the number of rows processed and the number of rows containing changes.

---

## Change Detection Logic

### Customer Names

The macro compares the original name in column D against the updated name in column K.

It uses the Levenshtein distance algorithm to measure differences between names.

The implemented threshold is 75% of the original name's length.

### Phone Numbers

The macro compares:
- Original phone numbers: E:H
- Updated phone numbers: L:O

Phone numbers are standardized before comparison.

Matching numbers are recognized even if their positions have changed.

Only unmatched original and updated phone cells are highlighted.

### UAE Phone Standardization

The macro recognizes common UAE phone formats, including:

- `05XXXXXXXX`
- `9715XXXXXXXX`
- `+9715XXXXXXXX`
- `009715XXXXXXXX`

The purpose is to prevent formatting differences from being incorrectly identified as customer data changes.

### Email Addresses

The macro compares original and updated email addresses without considering letter case.

It identifies:
- Email Added
- Email Removed
- Email Changed

### Personal ID

The macro compares column J against column Q.

It identifies:
- Personal ID Added
- Personal ID Removed
- Personal ID Changed

### Magic Number

The macro compares column C against column R.

It identifies:
- Magic No Added
- Magic No Removed
- Magic No Changed

---

## Example Change Summary

A customer record might produce the following result in column S:

`Name Changed; Phone Changed; Email Changed; Personal ID Changed; --------John Smith`

The summary combines all detected changes into one cell.

---

## Technical Information

| Property | Value |
|---|---|
| Language | VBA |
| Main Procedure | `PrintChangeSummary` |
| Comparison Algorithm | Levenshtein Distance |
| Phone Standardization | UAE Phone Number Normalization |
| Output Column | S |
| Highlight Colour | Yellow |
| Header Row | 2 |
| First Data Row | 3 |

---

## Important Notes

- The macro operates on the active workbook and active worksheet.
- Protected worksheets cannot be processed.
- The worksheet must follow the specified column structure.
- Existing formatting in the Change Summary column is preserved.
- The macro does not create or delete worksheets.
- The macro does not create additional workbooks.
- Excel calculation, screen updating, and events are restored after processing.

## License

Specify your preferred license before distributing or reusing this project.
