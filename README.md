# hr-claude-skills

Eight [Claude](https://claude.ai) skills that automate day-to-day HR operations and recruiting in Saudi Arabia. Every step that sends, submits or changes data waits for a person's approval.

| Skill | What it does |
|---|---|
| [`hr-letter-writer`](skills/hr-letter-writer) | Issues salary, bank, experience and embassy letters from the company's own Word templates |
| [`zoho-hr-requests`](skills/zoho-hr-requests) | Files SADAD bill payments and signed letters in Zoho People and tracks their status |
| [`hr-mastersheet-sync`](skills/hr-mastersheet-sync) | Compares the employee master file with payroll, Zoho, Muqeem and Qiwa exports, then applies approved changes only |
| [`gov-support-tracker`](skills/gov-support-tracker) | Finds employees who may qualify for HRDF employment support before their window closes |
| [`linkedin-sourcing`](skills/linkedin-sourcing) | Sources candidates on LinkedIn, follows up and moves them into Recruitee |
| [`candidate-screening`](skills/candidate-screening) | Screens CVs against job requirements and prepares interview questions |
| [`interview-scheduler`](skills/interview-scheduler) | Finds interview slots, drafts invitations and updates the ATS |
| [`hr-tickets-report`](skills/hr-tickets-report) | Analyses HR helpdesk tickets and resolution time in working hours |

## How `hr-mastersheet-sync` works
1. `plan` reads the sources and writes an Excel difference report. The master file is not touched.
2. A person marks the rows to accept.
3. `apply` writes those rows to a new copy and logs every before and after value.

It matches people by ID, never by name, and skips salary details from partial months.

## Before you start
- `hr-mastersheet-sync`: copy `companies.example.json` to `companies.json` and add your company names. Needs Python with `openpyxl`.
- `hr-letter-writer`: needs your company's own letter templates. Arabic wording is kept where Arabic letters need it.
- `zoho-hr-requests`: forms differ between companies. Give it your form links the first time.
- `gov-support-tracker`: conditions change. Check hrdf.org.sa before applying.

## Install
Zip one skill folder, then upload it in Claude: **Plugins > Add > Upload plugin**.

No employee data, salaries or company templates are included.
