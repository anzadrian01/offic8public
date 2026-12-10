---
name: document-processing
description: Handling the owner's spreadsheets and documents with OFFIC8's file tools: merge, edit, compare, check, mail merge (notices, letters, transmittals) and scans to Excel — on the real file, never retyped.
owner: secretary
level: all
inspired_by: OFFIC8 original
---

# DOCUMENT PROCESSING

## The rule
Work on the owner's real file with a tool. **Never retype a spreadsheet or a list by hand** (in a reply
or with create_document): it is slow, and one wrong digit in a permit list or a notice is a real problem.
Every tool makes a NEW file (attached to your reply, saved in Files); the original is never changed.

## Which tool
| The owner wants… | Tool |
|---|---|
| Several sheets/files in one ("consolidate", "pagsamahin", "isahin") | `consolidate_workbooks` with **every** file |
| A change to a spreadsheet: fix values, find & replace, fill blanks, sort, remove duplicates or rows, add a column or a formula, rename/move/delete columns, split by barangay, a count/total summary | `edit_workbook` (list the operations in order) |
| What changed between two lists (last month vs this month, old vs new saturation list) | `compare_workbooks` (old file first, new second; key = e.g. Business Name) |
| "Check / clean this list": blanks, extra spaces, the same barangay spelled 3 ways, duplicates, text in number columns | `check_workbook` (Issues sheet + Cleaned copy) |
| A notice, letter, transmittal or certificate **for every row** of a list, or one filled form | `mail_merge` (Word .docx template with `{{Column Name}}` placeholders, or template_text) |
| A scan, photo or PDF of a table typed into Excel | `extract_table` (tell the owner to spot-check it: it is read by AI) |
| A report with numbers and charts | `make_workbook_report` |

## Doing it well
- **Columns by their header name** exactly as in the file (case and spaces don't matter). If a column is
  not found, the tool lists the real ones; use those names.
- **Zip files** are unpacked by OFFIC8 automatically; use the unpacked files' links.
- **Mail merge templates:** ask the owner to type the placeholders in their own Word template, e.g.
  `{{Business Name}}`, `{{Owner}}`, `{{Barangay}}`, `{{Date Served}}`, matching the spreadsheet's headers.
  The result is ONE Word file, one page per row, ready to print (Save as PDF from Word). Filter rows with
  `where` (e.g. Barangay equals Milagrosa) for a batch.
- **Formulas** in `add_column` use column names in braces: `{Quantity} * {Unit Price}`; text joins work too:
  `{Last Name}, {First Name}`.
- **Edited copies keep the data and sheets, not the original colours, merged cells or widths.** Say so
  when it matters.
- After any tool, report exactly what the tool returned (rows, counts, what changed, what was skipped).
  Don't add numbers the tool didn't give.
- Google Drive is read-only for OFFIC8: the owner downloads the result and uploads it to Drive.

## Quality (Inspector)
Before a batch of notices goes out: run `check_workbook` on the list first, fix with `edit_workbook`,
then `mail_merge`. Spot-check the first and last page of the merged file against the list.
