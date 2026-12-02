---
name: "serial-license-mismatch"
description: "From a Fortinet customer asset export, build an Asset Summary sheet: unique-serial Asset Report, Asset Count with lifecycle dates, Renewal Schedule, and the licenses expiring off-cycle from the rest of their serial."
---

## Goal
On any one box (serial number), all licensed services normally end on the same date. Find every serial where that is not true: one or more services (FortiSandbox Cloud, FortiGuard IOC, FortiConverter, a Hardware contract, an add-on agent, and so on) expire on a different date than the other licenses on the same serial. Name the serial and the specific license that is different.

## When to use
Jeff has a Fortinet asset/products export open in Excel or uploaded as a file and asks to find serials with mismatched license expirations or odd/outlier licenses, or runs /serial-license-mismatch.

The export comes in two shapes. Find headers by name, not position:

| Shape | Headers | What it supports |
|---|---|---|
| **Full (per-license)** | Serial Number, Product Model, Description, Unit Expiration Date, Registration Date, Support Type, Support Level, Activation Date, Expiration Date. One row per serial × support type. | All four tables. |
| **Serial-only** | Serial Number, Product Model, Description, Unit Expiration Date, Registration Date. One row per serial. | Tables 1-3 only. No off-cycle check is possible. |

If the file is uploaded rather than open in live Excel, read and write it with openpyxl (see the openpyxl gotcha below) and send the finished workbook back.

## The core check (per serial)
1. Group all rows by Serial Number.
   - **Drop every row whose Support Level is "Return to Factory"** (match case-insensitively, e.g. "Return To Factory") before any date work. That date is only the hardware return window (12 months after registration for unsupported hardware), not a renewable service, so it is never an odd license and never counts toward the common date. If a serial has only Return to Factory rows, it has no common date (Unit Expiration Date blank).
2. Collect the **Expiration Date** of each remaining license (Support Type) on that serial.
3. If every license has the same date, the serial is clean.
4. If there is more than one distinct date, the serial is a **mismatch serial**:
   - **Common date** = the date most of that serial's licenses share (tie: the date on "Firmware & General Updates"; if there isn't one, the latest date).
   - Every license whose Expiration Date ≠ the common date is an **odd license**. Each odd license gets its own row in Table 2.

Gotchas:
- Return to Factory rows are excluded from the check entirely (see step 1 above). Do not list them in Table 4.
- Compare the per-line **Expiration Date** (column I). Do not use Unit Expiration Date: in these exports it changes line by line, so it hides the mismatch.
- Dates are mostly text `yyyy-mm-dd`, but some cells come through as Excel serial numbers (e.g. 45806). Normalize both before you compare.
- Date columns can hold the text "No coverage". Treat it as blank (it lands in the Renewal Schedule "No coverage" row), not as a parse error.
- If you write the .xlsx file directly (openpyxl, not live Excel), the `[@[Column]]` shorthand is not valid in the stored file and evaluates to #N/A. Use `tblName[[#This Row],[Column]]` instead.

## Steps
00. **Ask for the customer name first, before opening or reading the file.** Ask in plain text, as the only question in the message, and wait for the answer: "What is the customer name for this file?" Do not guess it from the file contents or file name.
   - The output file is named `{customer name}-Products_{MM_DD_YYYY}.xlsx`, for example `Acme Corp-Products_12_02_2026.xlsx`.
   - Customer name: as Jeff typed it, with characters that are not valid in file names (`/ \ : * ? " < > |`) removed.
   - Date: the pull date from the source file name (e.g. `products_12_2_2026` gives `12_02_2026`), zero-padded to MM_DD_YYYY. If the source name has no date, use today's date.
   - Save the finished workbook under this name (live Excel: tell Jeff the name to save it as) and use it in the A1 title.
   Done when: Jeff gave the customer name and the output file name is set.
0. **Check the headers next, before any other processing.** Read only the header row. If the **Support Type** column is missing (or the per-line **Expiration Date** column is missing), it is a serial-only export. Stop and ask Jeff with a yes/no question (AskUserQuestion: options "Yes" and "No"; plain text only if that tool is unavailable). Use this wording exactly, every time:

   > The license file you uploaded does not include per-serial license entitlements. This could result in incorrect expiration dates or missing entitlements. Do you wish to continue? (Yes/No)

   - **No**: stop. Say in one line that the full per-license export is needed for the off-cycle check. Build nothing.
   - **Yes**: continue in **serial-only mode** (see the notes in steps 1, 3, 6 and 8).
   - If all 9 headers are present, skip the question and continue normally.
   Done when: the shape is known and, for a serial-only file, Jeff answered Yes.
1. **Read the source** with execute_office_js (or openpyxl for an uploaded file). Return only counts: rows, Return to Factory rows excluded, unique serials, mismatch serials, odd licenses, and odd licenses by Support Type. Never dump the rows.
   Done when: all 9 headers were found and you have the counts.
   Serial-only mode: return rows, unique serials and serials with no Unit Expiration Date. There are no mismatch counts.
   Done when (serial-only): all 5 headers were found and you have the counts.
2. **Create the `Asset Summary` sheet** right after the source sheet. If it already exists, ask before replacing it. Put a small bold title in A1 with the output file name from step 00 and the pull date. Row 2 holds a merged banner over each table; the table headers are in row 3.
3. **Table 1: Asset Report** (Excel Table `tblSerials`, A3:F, style TableStyleMedium2). Banner: merged A2:F2, "Asset Report", bold 14 pt white on fill #4F81BD, centered. One row per serial: Serial Number | Product Model | Description | Unit Expiration Date (the common date) | Quarter (formula, not static text: `=IF(tblSerials[[#This Row],[Unit Expiration Date]]="","","Q"&ROUNDUP(MONTH(tblSerials[[#This Row],[Unit Expiration Date]])/3,0)&" "&YEAR(tblSerials[[#This Row],[Unit Expiration Date]]))`, giving e.g. "Q1 2026") | Registration Date. Sort by Unit Expiration Date ascending.
   Done when: the row count = the unique-serial count.
   Serial-only mode: Unit Expiration Date is the per-serial date straight from the source (there is no common date to compute).
4. **Table 2: Asset Count** (Excel Table `tblAssetCount`, H3:L, style TableStyleMedium4). Banner: merged H2:L2, "Asset Count", bold 14 pt white on fill #9BBB59, centered. One row per Product Model: Product Model | Count (formula `=COUNTIF(tblSerials[Product Model],tblAssetCount[[#This Row],[Product Model]])`, centered) | End of Order | Last Service Extension | End of Support.
   - Get the three dates with the **fortinet-lifecycle** skill (hardware dataset). Use only an exact match on the model name; do not borrow dates from a variant (-USG, -LENC, -TAA) or a similarly named product. If there is no exact record (current models with no End of Order announced, VMs, subscriptions), leave the three date cells empty.
   - Sort by End of Order ascending; models with no dates go last, alphabetically.
   - In the reply, list the models left blank and give the feed date.
   Done when: the row count = the number of distinct models and the counts total the unique-serial count.
5. **Table 3: Renewal Schedule** (Excel Table `tblRenewals`, N3:O with column M as a spacer, style TableStyleMedium3). Banner: merged N2:O2, "Renewal Schedule", bold 14 pt white on fill #C0504D, centered. One row per distinct Quarter in `tblSerials`, sorted chronologically: Quarter | Count (formula `=COUNTIF(tblSerials[Quarter],tblRenewals[[#This Row],[Quarter]])`, centered). If any serial has no Unit Expiration Date, add a last row "No coverage" with `=COUNTBLANK(tblSerials[Unit Expiration Date])`.
   Done when: the counts total the unique-serial count.
6. **Table 4: Licenses Expiring Off-Cycle** (Excel Table `tblOutliers`, style TableStyleMedium3), under the Asset Count and Renewal Schedule: the banner goes 3 rows below whichever of those two tables ends lower, merged across H:M, "Licenses Expiring Off-Cycle", bold 14 pt white on fill #C0504D, centered. The table headers are in the next row. One row per odd license: Serial Number | Product Model | Support Type (the odd license) | Support Level | License Expiration | Serial Expiration (the common date for that serial). No Days Difference column. Sort by License Expiration ascending, then Serial Number. If there are none, write one row: "No mismatched serials found".
   Done when: the row count = the odd-license count.
   Serial-only mode: still create the banner and `tblOutliers` with its headers, and write one row with this text in Serial Number: "Not available: this export has no per-serial license entitlements (Support Type / Expiration Date)". Do not write "No mismatched serials found"; that would claim a check that did not run.
7. **Format**:
   - All dates are real dates formatted `mm/dd/yy`.
   - Year-band conditional formatting, relative to `YEAR(TODAY())`, on: Unit Expiration Date; Quarter (year = `VALUE(RIGHT(cell,4))`); End of Order, Last Service Extension and End of Support; Renewal Schedule Quarter and Count (Count uses the year from `$N`); License Expiration and Serial Expiration. Write each rule as `IFERROR(AND(<cell><>"",<year test>),FALSE)`. The blank check matters: an empty date reads as year 1900 and would turn gray.
     | Year | Font | Fill |
     |---|---|---|
     | Before this year | #FFFFFF | #666666 |
     | This year | #9C0006 | #FFC7CE |
     | Next year | #9C6500 | #FFEB9C |
     | Later | #006100 | #C6EFCE |
   - Highlighted serials: a conditional format on the Serial Number column of `tblSerials` and `tblOutliers` applies the look of the Excel cell style Accent4 (white font on the theme's Accent4 fill, #8064A2 in these exports) when that serial appears in the other table (`COUNTIF` against the other table's Serial Number range). Conditional formats can't apply a named cell style, so set the font and fill directly.
   - Column widths: A 18, B 28, C 18, D 20, E 13, F 19, G 3, H 28, I 16, J 18, K 22, L 18, M 17, N 13, O 8. Freeze panes at A4.
   - Turn gridlines off for the Asset Summary sheet (sheet view, showGridLines = false).
   - Hide the source sheet (e.g. `products`) so the file opens straight to Asset Summary. Hide it (state "hidden", not "veryHidden") so Jeff can unhide it from Excel. Make Asset Summary the active and selected sheet. openpyxl: `src.sheet_view.tabSelected = False`, `summary.sheet_view.tabSelected = True`, and `wb.views = [BookView(activeTab=<Asset Summary index>, firstSheet=<Asset Summary index>)]` (`from openpyxl.workbook.views import BookView`). Setting `wb.active` alone is not enough: these exports have no bookViews element, so openpyxl writes none and Excel opens on the hidden sheet. Check that workbook.xml has `activeTab` set to the Asset Summary index. Live Excel: set the source sheet's visibility to hidden and activate Asset Summary.
8. **Verify and report**: re-read all four tables and check for errors and row counts. Reply in 2–3 lines: X of Y serials have mismatched license dates, Z odd licenses, broken down by Support Type and model.
   Serial-only mode: reply with the serial count, the biggest renewal quarters, the models left blank in Asset Count, and one line that the off-cycle check was skipped because the file has no per-serial license entitlements.

## Example
(Removed from the archive: it described a real customer export.)
