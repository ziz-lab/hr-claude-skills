#!/usr/bin/env python3
"""Lists possible candidates for HRDF Employment Support from the mastersheet (a first check only; the platform decides).
python3 -I eligible.py --master M.xlsx --out candidates.xlsx [--today YYYY-MM-DD] [--soon 30]
Window: day 91 to 180 after GOSI registration (day 1 = registration day). The hiring date stands in for it here, so confirm the GOSI date."""
import argparse, datetime as dt, re, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
p = argparse.ArgumentParser(); p.add_argument('--master', required=True); p.add_argument('--out', required=True); p.add_argument('--today'); p.add_argument('--soon', type=int, default=30); a = p.parse_args()
today = dt.date.fromisoformat(a.today) if a.today else dt.date.today()
ws = openpyxl.load_workbook(a.master, data_only=True)[' Mastersheet']; c = {x.value: i for i, x in enumerate(ws[1])}
D = lambda v: v.date() if isinstance(v, dt.datetime) else None
N = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
out = []; late = 0; nodata = 0
for r in ws.iter_rows(min_row=2, values_only=True):
    g = lambda n: r[c[n]]
    k = str(g('National ID') or '').strip()
    if str(g('Status') or '').strip() != 'Active' or not re.fullmatch(r'1\d{9}', k): continue
    h = D(g('Hiring Date\nMM/DD/YYYY'))
    if not h: nodata += 1; continue
    day = (today - h).days + 1
    if not 91 - a.soon <= day <= 180: continue
    wt = str(g('Work Type') or '').strip(); wage = N(g('BASIC')) + N(g('HOUSING ALLOWANCES')); full = abs(N(g('SALARY MASTER')) - sum(N(g(x)) for x in ('BASIC', 'HOUSING ALLOWANCES', 'TRANSPORT ALLOWANCE', 'COST OF LIVING ALLOWANCE'))) <= 1
    b = D(g('Birth Date')); why = []; ask = []
    if not wt: ask.append('Work type is empty in the master')
    elif not wt.lower().startswith(('full', 'definite', 'indefinite', 'unlimited')): why.append(f'Work type is "{wt}"')
    if not 4000 <= wage <= 15000: why.append(f'Basic + housing {wage:,.0f} is outside 4,000 to 15,000')
    if b and not 18 <= (today - b).days / 365.25 < 61: why.append('Age is outside 18 to 60')
    if not b: ask.append('Birth date is empty')
    if not full: ask.append('Salary components do not add up in the master')
    out.append([('Not eligible' if why else 'Confirm data' if ask else 'Apply now' if day >= 91 else 'Soon'), k, g('Employee name'), g('Company'), g('Costcentre'), h, h + dt.timedelta(90), h + dt.timedelta(179), (h + dt.timedelta(179) - today).days, round(wage, 2), ', '.join(why + ask) or 'Looks eligible'])
out.sort(key=lambda x: (['Apply now', 'Confirm data', 'Soon', 'Not eligible'].index(x[0]), x[8]))
wb = openpyxl.Workbook(); w = wb.active; w.title = 'Candidates'; w.sheet_view.rightToLeft = False; w.sheet_view.showGridLines = False
w.append(['Status', 'ID number', 'Name', 'Company', 'Project', 'Hiring date', 'Window opens', 'Last day to apply', 'Days left', 'Basic + housing', 'Note'])
for x in out: w.append(x)
for x in w[1]: x.font = Font('Arial', bold=True, color='FFFFFF'); x.fill = PatternFill('solid', fgColor='002D73'); x.alignment = Alignment('center', 'center', wrap_text=True)
for row in w.iter_rows(min_row=2):
    for x in row: x.font = Font('Arial', size=10); x.alignment = Alignment('left', 'center', wrap_text=True); x.border = Border(bottom=Side('thin', color='E4E3EC'))
    for i in (5, 6, 7): row[i].number_format = 'yyyy-mm-dd'
    row[9].number_format = '#,##0.00'
    if row[0].value == 'Apply now': row[0].font = Font('Arial', size=10, bold=True, color='742F8B')
for i, z in enumerate([14, 14, 34, 20, 16, 14, 14, 15, 11, 15, 50], 1): w.column_dimensions[openpyxl.utils.get_column_letter(i)].width = z
w.row_dimensions[1].height = 30; w.freeze_panes = 'A2'; w.auto_filter.ref = w.dimensions
n = wb.create_sheet('How to read'); n.sheet_view.rightToLeft = False; n.column_dimensions['A'].width = 110
for t in ['A first check from the mastersheet only. HRDF makes the final decision.', 'The hiring date is used in place of the GOSI registration date. Confirm the GOSI date before applying.', 'Not visible in the mastersheet: whether the person is a student, retired, owns a business, had support before, or already has an application.', 'Source of the conditions: the Employment Support page on hrdf.org.sa.']: n.append([t])
for x in n['A']: x.font = Font('Arial', size=11); x.alignment = Alignment('left', wrap_text=True)
wb.save(a.out); from collections import Counter
print(dict(Counter(x[0] for x in out)), 'no hiring date:', nodata); print('closing soonest:', [str(x[7]) for x in out if x[0] == 'Apply now'][:5])
