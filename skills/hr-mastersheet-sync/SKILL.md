---
name: hr-mastersheet-sync
description: Update an employee mastersheet from monthly payroll, Zoho People, Muqeem (Iqamas) and Qiwa (contracts) across several companies. Produces a difference report for approval and flags expiring Iqamas and contracts. Use for "update the mastersheet", "match the payroll", "whose Iqama expires soon", "add new joiners", "apply the approved changes".
---

# Mastersheet sync

Reply briefly, in the user's language. The mastersheet holds salaries and IBANs: never print whole rows in the chat, and never publish the report as a link. Deliver it as a file only.

## The rule
1. `plan` writes a difference report. **It never touches the master.**
2. The user chooses "Yes" in the **Approve?** column.
3. `apply` writes only the approved rows to a **new copy** and adds an "Update Log" sheet with before and after values.

Do not edit the master by hand, do not fill in "Yes" for the user, and do not delete rows. For a leaver, only the status changes.

## 1. Collect the sources
| Source | Where from | What it updates |
|---|---|---|
| Master | Excel file from the user or the company folder. Take the most recently modified one | The base |
| Payroll | Monthly file from the payroll team | Salary and allowances, bank, project, company, joiners, leavers |
| Zoho | Employee list in Zoho People, newest first | New joiners only |
| Muqeem | Export from muqeem.sa, **one file per company** | Iqama expiry dates, new residents, people no longer sponsored |
| Qiwa | Contracts export from Qiwa, **one file per establishment** | "Qiwa Contracts" sheet and expiry alerts |

- Muqeem and Qiwa: the user signs in and enters the verification code. Never ask for the code or type it. After sign-in, either the user exports the file or you read the list from the page and save it as JSON.
- Zoho in the browser: read the list as text and save JSON with the same English column names (`National ID/Iqama No.`, `EmployeeID`, `Date of joining`, `English Name (First Middle and Last)`, `Employee type`, `Employee status`...). Rely on the Iqama date in Zoho only if the company keeps it current.
- A source is missing? Continue with the rest. The report states what was not provided.

## 2. Create the report
```bash
python3 -I scripts/sync.py plan --config companies.json --master Mastersheet.xlsx --payroll payroll.xlsx --zoho zoho.json \
  --muqeem "Company A=muqeem_a.xlsx" --muqeem "Company B=muqeem_b.xlsx" \
  --qiwa "Establishment 1=qiwa_1.xlsx" --qiwa "Establishment 2=qiwa_2.xlsx" --out "Mastersheet sync report.xlsx"
```
- One Qiwa file with an establishment column: `--qiwa "*=qiwa.json"`. If it is old, add `--qiwa-alerts-only` to get alerts without writing contracts.
- If the script prints `STOP`, read the reason and tell the user. Do not change the script to get past it.
- After `plan` and `apply`, recalculate the workbook (for example with LibreOffice or the xlsx skill's `recalc.py`) so formula results are visible.

## 3. Rules the script enforces
- People are matched by ID or Iqama number only, never by name.
- **Partial months**: when `GROSS` differs from `SALARY MASTER`, the breakdown is not applied, because it contains missing days or arrears. Salary details come from full months only.
- IBANs are checked with mod-97 and always need a decision. Check bank clearance if a salary confirmation was issued.
- Missing from payroll does **not** mean resigned, since the file may cover only part of the staff. Leavers come from `Leaving Date` and are confirmed against the offboarding request.
- Zoho records without a Saudi ID or Iqama (overseas offices, shared accounts) are skipped.
- Hijri dates are converted when the `hijridate` package is installed. Otherwise they are flagged, never guessed.

## 4. Companies and establishments
The same company often has different names in each source. Copy `companies.example.json` to `companies.json`, fill it in with the user and pass it with `--config`:
- `companies`: the name used in the master, with every name it has in Muqeem, Qiwa and the tracker.
- `tracker_labels`: the name used in the Iqama Tracker sheet, if different.

For a new establishment, ask the user and add it to the file. Do not guess.

## 5. Deliver
Send the file, then at most four lines: changes ready to approve, changes needing a decision, the three most urgent alerts with name and date, and any missing source.

## 6. Apply the approved changes
```bash
python3 -I scripts/sync.py apply --config companies.json --master Mastersheet.xlsx --report report_approved.xlsx --out Mastersheet_new.xlsx
```
- Download the master again first. Any cell that changed after the report is skipped and listed under `skipped`.
- Check by running `plan` on the new copy: the approved changes should be gone.
- Replace the original only after clear approval, and keep a dated backup.

## Expected workbook layout
- Sheet ` Mastersheet` (the name starts with a space) with `National ID`, `Employee name`, `Company`, `Status`, `SALARY MASTER`, `GROSS`, `BASIC` and the other allowances.
- Sheet `Iqama Tracker` with the Iqama number in the second column, plus `Iqama Expiry Date` and `Master Status`.
- The payroll file needs a `MOLID` column with the ID number.

If the company's file differs, adjust the names at the top of the script together with the user.

## Schedule
- Weekly: Zoho, Iqamas and contracts. Monthly: when payroll arrives.
- A scheduled task runs `plan` only. Applying always needs a person's approval.
