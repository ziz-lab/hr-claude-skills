---
name: gov-support-tracker
description: Track Saudi government hiring support. Finds employees who may qualify for HRDF (Hadaf) Employment Support before their window closes, prepares the application data, and reconciles support invoices with bank deposits. Use for "who qualifies for Hadaf", "submit employees for support", "reconcile the support payments".
---

# Government support tracker (Employment Support and Tawteen)

Reply briefly, in the user's language. Never guess eligibility or amounts. The platform makes the final decision.

## Conditions (Employment Support page on hrdf.org.sa, read in December 2026)
- **Window: day 91 to day 180** after GOSI registration with the same establishment. After that the support is lost.
- Saudi, aged 18 to 60, full-time (not remote or part-time), registered on the HRDF platform and Jadarat.
- Basic salary plus housing, as registered with GOSI, between SAR 4,000 and 15,000.
- Not a student, trainee, retiree or business owner, and not registered with another establishment.
- Former employees of the same establishment: six months must have passed since GOSI removal.
- Support is 30% of the wage plus 10% for each qualifying category, up to 50% of the wage or SAR 3,000 a month, whichever is lower, for up to 24 months.
- Invoices are issued from the 21st to the 23rd, and paid on the 1st.

Conditions change. Open the page and check before the first application each month.

## 1. Find candidates
```bash
python3 -I scripts/eligible.py --master Mastersheet.xlsx --out "Employment Support candidates.xlsx"
```
- **Apply now**: looks eligible, closing soonest first. **Confirm data**: details are missing in the master. **Soon**: enters the window within 30 days.
- The script counts from the **hiring date**. Confirm the actual GOSI date before applying.
- Leave out anyone with an existing application: ask the user or read the list on the platform.

## 2. Apply
1. Open the platform in the browser. The user signs in and enters the verification code.
2. Choose the **correct establishment** first: the one the employee is registered with in GOSI.
3. Prepare for each employee: ID, name, establishment, GOSI date, basic salary, housing, job title.
4. Read the form on screen and fill in what is known. If a field is unclear, ask.
5. Show a summary and ask: "Submit this one?" Do not submit or accept terms without a yes for that employee.
6. Record the application number and date.

## 3. Reconcile invoices
- There are two separate types: **Employment Support** and **Wage Support Incentive (Tawteen)**. Do not mix them.
- The invoice log is an Excel file or a database the user keeps. Ask where it is the first time.
- Match each record with the payment breakdown: establishment, month, amount, number of employees. A deposit at the start of a month belongs to the previous month.
- If the type of a payment is unknown, mark it "to confirm on the platform". Do not infer it from the amount.

## Never
Submit or cancel without approval, type a password or verification code, or change a salary in the master to meet the conditions.
