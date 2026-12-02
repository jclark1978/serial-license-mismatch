---
name: serial-license-mismatch
description: Use when the user has a Fortinet asset or products export (.xlsx) and asks to find serials with mismatched license expiration dates, odd or outlier licenses, an asset count with lifecycle dates, or a renewal schedule, or runs /serial-license-mismatch. Builds an Asset Summary sheet with the unique-serial Asset Report, Asset Count, Renewal Schedule and Licenses Expiring Off-Cycle.
ftnt-ai-agent:
  format: 3
  autoLoad: true
---

# Serial License Mismatch

## Goal
On one box (serial number), all licensed services normally end on the same date. Find every serial where one or more services (FortiSandbox Cloud, FortiGuard IOC, a Hardware contract, an add-on agent, and so on) expire on a different date from the other licenses on that serial. Build an `Asset Summary` sheet with four tables: Asset Report, Asset Count (with lifecycle dates), Renewal Schedule and Licenses Expiring Off-Cycle.

All logic is in `scripts/slm.py`, which uses plain Python 3 and openpyxl. **Run the script. Do not rewrite it or generate your own version.**

## When to use
The user has a Fortinet asset/products export (.xlsx) and asks to find serials with mismatched license expirations or odd/outlier licenses, or runs /serial-license-mismatch.

**Live Excel (workbook open in the Excel add-in, no file on disk):** the script needs a file. Ask the user to save or upload the export. If they can't, follow the instruction-only procedure in `legacy/SKILL.v1.md` from this repo (https://raw.githubusercontent.com/jclark1978/serial-license-mismatch/main/legacy/SKILL.v1.md).

## Data handling
Asset exports contain customer serial numbers. Process them on the user's machine or in the agent's own sandbox only.
- The script's stdout holds counts only, never serial numbers. Do not print or read the table rows into the conversation.
- The only network call is a GET of Fortinet's public lifecycle CSV from `raw.githubusercontent.com/jclark1978/fortinet-eol`. No customer data is sent. Use `--lifecycle-csv` (local copy) or `--no-lifecycle` where outbound access isn't allowed.

## Steps
1. **Ask for the customer name** before you open the file. Ask in plain text, as the only question in the message: "What is the customer name for this file?" Wait for the answer. If the user already gave the name in the request, use it and do not ask again. Do not guess it from the file.
2. **Get and run the script in ONE shell command.** Use exactly one shell call for this step: do not check for the script or for openpyxl in separate calls first, and **do not search the disk for the skill folder**. Run it from the session's working folder. Fill in the `<...>` values and change nothing else. If you don't know this skill's folder, leave that placeholder as it is; the command then finds the script on its own. It looks in this order: `scripts/slm.py` in this skill's folder, then FortiAgent's active copy of this skill, then `./slm.py`, and it downloads the script from GitHub only if none of those exist. It installs openpyxl only if it is missing.
   ```
   S="<this skill's folder>/scripts/slm.py"; [ -f "$S" ] || S="$(python3 -c 'import json,os;h=os.path.expanduser("~/Library/Application Support/ftnt-ai-agent-harness/user-skills");g=json.load(open(h+"/active.json"))["skills"]["serial-license-mismatch"]["generationId"];print(os.path.join(h,"generations","serial-license-mismatch",g,"scripts","slm.py"))' 2>/dev/null)"; [ -f "$S" ] || { S=./slm.py; [ -f "$S" ] || curl -fsSL -o "$S" https://raw.githubusercontent.com/jclark1978/serial-license-mismatch/main/scripts/slm.py; }; python3 -c "import openpyxl" 2>/dev/null || pip install -q openpyxl || pip install -q --break-system-packages openpyxl; python3 "$S" "<source.xlsx>" --customer "<name>" --out-dir .
   ```
   It prints one JSON object. Act on `status`:

   | status (exit code) | Do this |
   |---|---|
   | `ok` (0) | Go to step 3. |
   | `serial_only` (3) | Ask the user this yes/no question (a Yes/No choice tool such as AskUserQuestion where available), using these exact words: *"The license file you uploaded does not include per-serial license entitlements. This could result in incorrect expiration dates or missing entitlements. Do you wish to continue? (Yes/No)"* If Yes, run the same command again with `--serial-only` added. If No, stop and say in one line that the full per-license export is needed for the off-cycle check. |
   | `sheet_exists` (4) | Ask whether to replace the existing Asset Summary sheet. If Yes, run the same command again with `--replace` added. |
   | `missing_headers` (2) | Tell the user the file is not a recognised Fortinet asset export and list `missing`. |
   | `verify_failed` (5) | Report `problems` and do not deliver the file. |

3. **Deliver** the workbook. The `output` value in the JSON is already an absolute path in the session's working folder, so do not copy or move the file and do not run `pwd`. Give the user the file in the way your platform lets them open it with one click: attach or send it if you can, otherwise give a markdown link whose target is the absolute `output` path, followed by the same path in backticks. Then reply in 2 to 3 lines from the JSON, with no em dashes:
   - Full export: `mismatch_serials` of `unique_serials` serials have mismatched license dates, `odd_licenses` odd licenses, broken down by `odd_by_support_type` and `odd_by_model`. List `models_without_lifecycle` (date cells left blank) and give `lifecycle_feed_date`.
   - Serial-only: `unique_serials`, `top_renewal_quarters`, `models_without_lifecycle`, and one line saying the off-cycle check was skipped because the file has no per-serial license entitlements.
   - If `lifecycle_status` is not `ok`, say the lifecycle dates could not be fetched and the Asset Count date columns are empty.

## What the script does (reference)
- **Export shapes.** It finds headers by name. *Full* export: Serial Number, Product Model, Description, Unit Expiration Date, Registration Date, Support Type, Support Level, Activation Date, Expiration Date. *Serial-only* export: the first five of those. Serial-only supports Tables 1 to 3 only.
- **Core check.** Group by serial. Drop rows whose Support Level is "Return to Factory" (case-insensitive). Compare the per-line **Expiration Date**, not Unit Expiration Date. The common date is the date most licenses share. On a tie, it uses the date on "Firmware & General Updates", or the latest date if that license isn't there. Every license on a different date is an odd license.
- **Dates.** It reads `yyyy-mm-dd` text, Excel serial numbers and real dates. "No coverage" counts as blank.
- **Tables.** `tblSerials` A3:F (Medium2, banner #4F81BD); `tblAssetCount` H3:L (Medium4, #9BBB59); `tblRenewals` N3:O (Medium3, #C0504D); `tblOutliers` H:M, 3 rows below the lower of tables 2 and 3 (Medium3, #C0504D). Formulas use `tbl[[#This Row],[Col]]`, never `[@[Col]]`.
- **Lifecycle.** Matches the model name exactly against Fortinet's hardware lifecycle feed. It never borrows dates from a variant (-USG, -LENC, -TAA) or a similar name. Models with no exact record get blank dates and sort last.
- **Formatting.** Dates use `mm/dd/yy`. Year-band conditional formats are relative to `YEAR(TODAY())`, with a blank-cell guard. Serials that appear in both tables get the Accent4 look (#8064A2). Column widths are fixed, panes freeze at A4 and gridlines are off. The source sheet is hidden and the workbook opens on Asset Summary.
- **Verify.** It checks table row counts, error values, that the source sheet is hidden, and that `activeTab` is set.

## Tests
`python3 tests/make_fixture.py /tmp/fx` generates synthetic exports with fake serials. Run the script on them to check behaviour. Never commit real customer exports.
