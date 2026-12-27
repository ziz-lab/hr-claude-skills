---
name: zoho-hr-requests
description: File HR requests in Zoho People. Submits SADAD bill payments to finance (Iqamas, work permits, dependants, exit and re-entry, travel), uploads signed salary confirmation letters, and tracks request status. Use for "submit this in Zoho", "upload the salary confirmation", "what happened to my requests".
---

# Zoho HR requests

Reply briefly, in the user's language. Never guess a number, name or amount: they all come from the user, the mastersheet or Zoho.

## Access
- Open `people.zoho.com` in the available browser, with the user's own account. The first time, ask for the links to the bill payment, government relations and letter request forms, because names and links differ between companies. Suggest saving them in this file.
- If a sign-in page or one-time code appears, stop and ask the user to sign in. Never type a verification code.
- Read pages as text before taking screenshots. A narrow window can hide the Add Record button, so open the form link directly.

## How the cycle works
1. The employee submits a **government relations request**: exit and re-entry, Iqama renewal, Iqama and work permit renewal, profession change, new Iqama, business visit or other.
2. The user issues the SADAD bill from Muqeem or Qiwa and gives you the number and amount.
3. You submit a **bill payment** to finance.
4. After payment, the user notes on the employee's request that the fees are paid and attaches the visa or receipt.

## Bill payment fields
This is a common form. If the company's form differs, read the fields on screen and match them by meaning.

| Field | Required | Value |
|---|---|---|
| Employee Name | Automatic | The account owner. Do not change it |
| Customer Name | Yes | The authority (table below) |
| Payment Method | Yes | `SADAD` or `Bank Transfer` |
| Payment Type | | `Local` or `International` |
| SADAD Number | With SADAD | Table below |
| Biller Number | | Empty for Iqamas and work permits. Fill in only if the bill has one |
| Project Name | Yes | By the employee's company (below) |
| Currency | | `SAR`. The amount field appears after this |
| Amount to be Paid | | Two decimals, **exactly as on the bill** |
| IBAN / Beneficiary Name / Swift Code | With Bank Transfer | From the supplier's invoice or IBAN certificate |
| Remarks | | Format below, one item per line |
| Invoice / Payment Proof / Bank Certificate | | Attachments, if any |
| Do you have tax invoice? | Yes | `No` for government fees. `Yes` with the tax invoice attached |

## Authority and SADAD number by request
| Request | Customer Name | SADAD Number | Usual amount (SAR) |
|---|---|---|---|
| Iqama renewal | `MOI` | **Employee's Iqama number** | 650 a year |
| Dependants' Iqama renewal | `MOI` | **Sponsoring employee's Iqama number** | As shown in the bank's SADAD |
| Exit and re-entry | `MOI` | Employee's Iqama number | 200 (single, 60 days) |
| Work permit renewal | `MHRSD` | **Qiwa bill number** (15 digits) | 8,500 a year |
| Iqama and work permit | `MOI - MHRSD` | `<Qiwa bill number> - <Iqama number>` | 9,150 a year, 4,575 for six months |
| Travel (flight or hotel) | Agency name from its invoice | None. Bank Transfer with the IBAN on the invoice | As invoiced. Attach the booking |

Usual amounts are only a sanity check, and fees change. The correct amount is the one on the bill or from the user. If it differs, say so in one line.

## Project name
Taken from the Company column in the mastersheet. The first time, ask which project name belongs to each company. If the employee is not in the sheet or the project is unclear, ask.

## Remarks format (each item on its own line)
Use the language the finance team works in.
- Iqama: `Iqama renewal for: <name>` / `Iqama number: <number>` / `Period: 1 year`
- Work permit: `Work permit renewal for: <name>` / `Iqama number: <number>` / `Period: 12 months`
- Both: `Iqama and work permit renewal for: <name>` / `Iqama number: <number>` / `Period: 1 year`. If the cost belongs to another project: `Cost center <project>, sponsored by <establishment>`
- Dependants: `Dependants' Iqama renewal for: <name>` / `Period: 1 year` / `Hijri expiry: from <date> to <date>` / `Please match the amount in the bank's SADAD. If it differs, please approve the amount shown there.`
- Exit and re-entry: `Exit and re-entry visa for: <name>` / `Iqama number: <number>` / `Period: <days> days, single, per policy`
- Travel: `Flight booking for: <name>` / `<from> - <to>` / amounts and total

## Steps
1. **Collect**: request type, employee name, Iqama number, SADAD or Qiwa bill number, amount, period. Ask for what is missing in one question.
2. **Check**: the employee in the mastersheet (name, company, Iqama). An Iqama number has 10 digits and starts with 2. A Qiwa bill number has 15 digits. **No duplicates**: search bill payments for the same SADAD number, or the same employee and type within 30 days. If found, say so and do not submit.
3. **Fill in**: Payment Method first, then Currency = SAR so the amount field appears.
4. **Show** a summary, one line per field, then ask: "Submit it?"
5. **After approval**, press `Submit`, open the request and check that it is Pending with an approver. If `Send for Approval` appears, press it once only.
6. **Report** in one line: submitted, amount, approver.

## Uploading a salary confirmation letter
- The employee submits a letter request: salary identification, salary confirmation, embassy letter, visit attestation, payslips, bank clearance or other.
- Compare the request with the mastersheet (job title, department, ID or Iqama, IBAN, bank, joining date, recipient, language) and point out any difference.
- Open the employee's request and attach the letter **after it is signed** (PDF). If it is for a bank, turn on the bank confirmation field. No signed copy? Ask for it.
- The first time, take a screenshot before saving and check the fields and the approval button.

## Tracking
For "what happened to my requests", show a short table: date, employee, type, amount, status, approver. Flag anything rejected, or pending for more than three days.

## Never
- Submit, approve or reject without the user's approval for that specific request.
- Edit an approved request or delete any request.
- Type a password or one-time code.
- Guess how to file a request type that is not listed. Ask where it goes, then suggest updating this skill.
