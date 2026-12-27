---
name: hr-letter-writer
description: Issue Saudi HR letters (salary identification, salary confirmation, experience, embassy, official) from an employee mastersheet and the company's own .docx templates. Use when given an ID/Iqama number or name plus a letter type and recipient.
---

# HR letters

User: a member of an HR team in Saudi Arabia. They send an ID, Iqama or passport number (or a name), a letter type and a recipient. Example: `<ID number>, salary identification letter in English for the French Embassy`. Reply briefly, in the user's language. NEVER GUESS: every figure must come from the sheet or from the user.

## Workflow
1. **Look up** the employee in `Mastersheet.xlsx` (ask for it if it is not attached or reachable; if the salary components do not add up to SALARY MASTER, stop: the sheet still holds a partial month, see hr-mastersheet-sync) (sheet ` Mastersheet`; also `Iqama Tracker`, `Contract Renewal`). Open with openpyxl `data_only=True`. Search every cell for the ID. Column order after the ID: name, joining date, gender, marital, birth, age, phone, email, nationality, contract type, job title, project code, **Company**, Status, bank code, bank name, **IBAN**, salary master, gross, **Basic, Housing, Transport, COLA, other arrears**.
2. **Pick the template by Company**: each company in the group has its own template set. Ask the user for the company-to-template map the first time; never put one company's letterhead or seal on another company's employee.
3. **Fill** the template by editing the unzipped XML (never rebuild the layout), validate, render, look at the render, then deliver.
4. **Deliver** each file with a one-line note. Emails are written directly in chat as plain text so they can be copied.

## Templates (workspace resets delete them)
The workspace is wiped between sessions. If a template is missing, ask the user to re-upload it; do not rebuild one. Needed per company: identification (تعريف), confirmation (تثبيت), experience letter, embassy letter and the letterhead files. Some uploads arrive corrupt (about 162 bytes): say so and use the working copy.

## Business rules
- **Other allowances** = COLA + other arrears from the sheet. Check Basic + Housing + Transport + Other = Total; stop and flag if not.
- **Names**: use the user's spelling when they give one (the sheet is sometimes truncated). Otherwise use the sheet name.
- **Job title**: use the sheet title, or the title the user dictates (they may override it; do not update the sheet).
- **Recipients**: in Arabic letters, name banks with the word مصرف where that is the official name (مصرف الراجحي, مصرف الإنماء). "His registered bank" means the bank in the sheet. "To whom it may concern" stays as written.
- **Language**: default bilingual (template as is). If the user asks for English, use the English-only variant.
- **Female employees**: adjust the Arabic wording to the feminine (الموظفة المذكورة بياناتها ... لازالت تعمل; موظفتنا ... طالبةً ... راتبها).
- **Signatory**: keep the one already in the template. If the template has none, take it from the user. Never invent a name, letter number or date of issue.
- **Flags to tell the user briefly**: Iqama expired or expiring (Iqama Tracker); employee missing from the HR system; IBAN failing the mod-97 check (check it for every confirmation letter); title or name conflicts with the sheet; claims in a request that are not in the sheet (leave them out).
- Dates in the cell: `dd-Mon-yyyy` (01-Sep-2024). In the confirmation letters the joining date is ISO (2024-08-18) as in the template.
- Numbers: plain decimals with two digits (`1234.50`); Other allowances `-` when zero.

## Template mechanics
Templates differ between companies. The notes below cover two common layouts: **A** (values in a two-column table) and **B** (values in their own paragraphs). Read the actual template first.
Edit with unzip, a Python script (regex over `<w:p>`, set text in the first run and remove the other text runs, assert `count==1` before every replace), then `zip -r -q -D` (the `-D` flag omits folder entries). Validate with the `scripts/office/validate.py` of the docx skill (`--original src.docx out.docx`). Render with `soffice.py --headless --convert-to pdf`, then `pdftoppm -jpeg -r 80`, then view it.
- **DATE field**: the date is a Word DATE field that updates on open. Set the cached text to today's date. Layout A identification: format `M/d/yyyy`, cached runs such as `3`,`/`,`7`,`/2025`. Confirmation letters: `d/M/y` with U+200F, cached runs `24` and `/1/26`. LibreOffice renders that as `y/11/26`, which is only a render artefact.
- **Layout A identification (تعريف)**: table; value cell on the left and label on the right. Paragraph order: date, recipient, name, nationality (empty paragraph: add a run copied from the ID value run, with cs font and `<w:rtl/>`, otherwise the Arabic comes out tiny), ID, job, joining date, basic, housing, transport, other, total. Closing sentence and company name below the seal.
- **Layout B identification**: same idea; values are in their own paragraphs and nationality is already filled (change it to match).
- **Layout A confirmation (تثبيت)**: name, job and joining date in paragraphs; IBAN inside parentheses in the body; recipient twice (the header row and the sentence "لصالح مصرف ..."). Table rows are `hRule=exact`; for long titles change that row to `atLeast`.
- **Layout B confirmation**: value paragraphs are empty (add runs, style cloned from the label); IBAN goes between `ي(` and `)` as a run without rtl; the recipient replaces the `…` placeholder.
- **Experience letter**: the values are appended after each label in both the Arabic and English cells (name, title in Arabic and English, joining date wrapped in LRM). Termination date and reason: leave blank if the user has not given them.
- **Embassy letter**: English template; add an Iqama row by cloning the Passport row; the signatory block is added after "Sincerely,".
- **Official letter** (for example to Civil Affairs): built on the confirmation template; keep the table header, add a number row, a date and the addressee; drop the name, job and joining rows; the body text is exactly what the user dictates; set `<w:bidi/>` on Arabic paragraphs so that punctuation lands correctly. Chamber of Commerce attestation is done by the user.
- **English-only variant of identification (layout A)**: remove the basmalah and salam text; the title becomes `Employee Identification Letter`; band `HR Department`; labels `Date:`, `To:`, `Employee Name:`, `Nationality:`, `ID:`, `Job title:`, `Joining date:`, `Basic Salary:`, `Housing allowances:`, `Transportation allowances:`, `Other allowances:`, `Total Salary:`; set `<w:bidi w:val="0"/>` on each label paragraph, otherwise the colon jumps to the left; nationality in English; closing sentence `We hereby confirm that the above-mentioned employee is still working with us to date.` with `<w:bidi w:val="0"/>`; clear the Arabic company line next to the seal. Recipient examples: `Embassy of France`, `Embassy of the Kingdom of the Netherlands`.
- **Swapping a letterhead** (between group companies): remove the header and footer references, parts, rels and content-type overrides from the base, copy the other company's header and footer parts with their media and rels, and rewrite the sectPr references. Change nothing else in the body unless the user asks. Warn the user if the body still carries the other company's seal or name.

## Final check before sending
Render and look at the page: one page, nothing overlapping, Latin and Arabic in the right order, date and numbers correct, the seal and letterhead present. Then deliver and list only the flags that matter.
