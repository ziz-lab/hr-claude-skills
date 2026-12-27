#!/usr/bin/env python3
"""Employee mastersheet sync.
plan : compares the master with payroll/Zoho/Muqeem/Qiwa and writes a difference report. Never touches the master.
apply: writes only the rows marked "Yes" to a new copy of the master.

python3 -I sync.py plan --master M.xlsx [--payroll P.xlsx] [--zoho Z.xlsx|csv|json]
        [--muqeem "Company A=file.xlsx"]... [--qiwa "Establishment 1=file.xlsx"]... --out report.xlsx [--today YYYY-MM-DD]
python3 -I sync.py apply --master M.xlsx --report report.xlsx --out Mastersheet_new.xlsx
"""
import argparse, copy, csv, datetime as dt, json, re, sys
from collections import Counter, defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

MS, IQ, QW, LOG = ' Mastersheet', 'Iqama Tracker', 'Qiwa Contracts', 'Update Log'
HIRE = 'Hiring Date\nMM/DD/YYYY'
MONEY = ['SALARY MASTER', 'GROSS', 'BASIC', 'HOUSING ALLOWANCES', 'TRANSPORT ALLOWANCE',
         'COST OF LIVING ALLOWANCE', 'OTHER ALLOW ARREARS']
PARTS = MONEY[2:6]
PAY2MS = {'Name': 'Employee name', 'Designation': 'Position', 'Nationality': 'Nationality', 'Gender': 'Gender',
          'Costcentre': 'Costcentre', 'Company': 'Company', 'Bank Code': 'Bank Code', 'IBANNO': 'IBANNO',
          'BankName': 'BankName', 'JoinDate': HIRE, 'Date Of Birth': 'Birth Date', 'Marital Status': 'Marital Status',
          **{m: m for m in MONEY}}
ZOHO2MS = {'EmployeeID': 'Employee ID', 'Date of joining': HIRE, 'Email ID': None, 'Employee type': 'Work Type',
           'Birth Date': 'Birth Date', 'Mobile Phone': 'Mobile Number', 'Marital status': 'Marital Status',
           'Gender': 'Gender', 'Job Title (English)': 'Position', 'Nationality': 'Nationality', 'IBAN': 'IBANNO',
           'Bank Name': 'BankName', 'Bank Code': 'Bank Code', 'Cost centre': 'Costcentre', 'Other Email': 'Personal Email'}
SYN = {  # header names seen in Muqeem and Qiwa exports (Arabic and English). First match wins.
    'id': ['رقم الإقامة', 'رقم الاقامة', 'رقم الهوية', 'iqama number', 'employee id (national/iqama)', 'national id', 'id number', 'nid'],
    'name': ['الاسم', 'اسم الموظف', 'employee name', 'name'],
    'expiry': ['تاريخ انتهاء الإقامة', 'تاريخ انتهاء الاقامة', 'انتهاء الإقامة', 'iqama expiry', 'تاريخ انتهاء العقد', 'تاريخ الانتهاء', 'expiry date', 'end date', 'exp'],
    'start': ['تاريخ بداية العقد', 'تاريخ البداية', 'start date'],
    'passport': ['رقم الجواز', 'passport'],
    'nationality': ['الجنسية', 'nationality'],
    'cid': ['رقم العقد', 'contract id', 'contract number', 'cid'],
    'status': ['حالة العقد', 'contract status', 'الحالة', 'cs'],
    'kind': ['نوع المدة', 'محدد', 'indefinite / definite', 'kind'],
    'est': ['المنشأة', 'establishment', 'company', 'co'],
}
EST, TRACK = {}, {}   # filled from --config (see companies.example.json)
def load(path):
    if not path: return
    c = json.load(open(path, encoding='utf-8')); EST.update({k: [x.lower() for x in v] for k, v in c.get('companies', {}).items()}); TRACK.update(c.get('tracker_labels', {}))
def canon(v):
    s = re.sub(r'\s+', ' ', str(v or '')).strip().lower()
    return next((k for k, al in EST.items() if s == k.lower() or s in al), None)
LIVE = ('active', 'ساري', 'سارية', 'نشط')

def nid(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = re.sub(r'\s', '', str(v)).upper()
    return s[:-2] if s.endswith('.0') else s
def is_ksa(k): return bool(re.fullmatch(r'[12]\d{9}', k))
def txt(v): return re.sub(r'\s+', ' ', str(v)).strip() if v not in (None, '') else ''
def num(v):
    try: return round(float(str(v).replace(',', '')), 2)
    except (TypeError, ValueError): return None
def date(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = txt(v).split(' 00:')[0]
    if not s: return None
    m = re.match(r'(1[34]\d\d)[-/](\d{1,2})[-/](\d{1,2})$', s)
    if m:
        try:
            from hijridate import Hijri
            return Hijri(*map(int, m.groups())).to_gregorian()
        except Exception: return None      # Hijri date that can't be converted: flagged, never guessed
    for f in ('%Y-%m-%d', '%Y/%m/%d', '%d-%b-%Y', '%d %b %Y', '%d/%m/%Y', '%d-%m-%Y'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None
def iban_ok(s):
    s = re.sub(r'\s', '', txt(s)).upper()
    if not re.fullmatch(r'SA\d{2}[0-9A-Z]{20}', s): return False
    return int(''.join(str(int(c, 36)) for c in s[4:] + s[:4])) % 97 == 1

def table(path):
    """Returns a list of dicts. Looks for the header row in the first 15 rows."""
    if path.endswith('.json'): return json.load(open(path, encoding='utf-8'))
    if path.endswith('.csv'):
        rows = list(csv.reader(open(path, encoding='utf-8-sig')))
    else:
        rows = [list(r) for r in openpyxl.load_workbook(path, data_only=True, read_only=True).worksheets[0].iter_rows(values_only=True)]
    if not rows: return []
    h = max(range(min(15, len(rows))), key=lambda i: sum(isinstance(c, str) and bool(c.strip()) for c in rows[i]))
    head = [txt(c) for c in rows[h]]
    return [dict(zip(head, r)) for r in rows[h + 1:] if any(c not in (None, '') for c in r)]
def pick(rows, need, path):
    head = {txt(k).lower(): k for k in rows[0]} if rows else {}
    m = {}
    for f, names in SYN.items():
        for n in names:
            hit = head.get(n) or next((o for k, o in head.items() if len(n) > 4 and n in k), None)
            if hit: m[f] = hit; break
    miss = [f for f in need if f not in m]
    if miss: sys.exit(f'STOP: {path}: columns not found: {miss}. Headers present: {list(head.values())}')
    return m

class Master:
    def __init__(s, path, values=True):
        s.wb = openpyxl.load_workbook(path, data_only=values)
        s.ws = s.wb[MS]; s.col = {c.value: c.column for c in s.ws[1] if c.value}
        for need in ('National ID', 'Employee name', 'Company', 'Status', *MONEY):
            if need not in s.col: sys.exit(f'STOP: column {need} is missing from the master. The file layout has changed.')
        s.row = {}; s.dup = []
        for r in range(2, s.ws.max_row + 1):
            k = nid(s.ws.cell(r, s.col['National ID']).value)
            if k: s.dup.append(k) if k in s.row else s.row.__setitem__(k, r)
        s.iq = s.wb[IQ]; s.icol = {c.value: c.column for c in s.iq[1] if c.value}
        s.irow = {nid(s.iq.cell(r, 2).value): r for r in range(2, s.iq.max_row + 1) if nid(s.iq.cell(r, 2).value)}
    def get(s, k, f): return s.ws.cell(s.row[k], s.col[f]).value
    def active(s): return [k for k in s.row if txt(s.get(k, 'Status')) == 'Active']

def plan(a):
    M = Master(a.master); today = date(a.today) if a.today else dt.date.today()
    ch, al, info = [], [], []
    def add(src, typ, k, name, sheet, field, old, new, dec, why):
        ch.append([src, typ, k, name, sheet, field, old, new, dec, why])
    def alert(src, lvl, k, name, msg): al.append([src, lvl, k, name, msg])
    new = {}
    def newbie(src, k, name, vals, why):
        if k in new: new[k].update({f: v for f, v in vals.items() if v not in (None, '') and not new[k].get(f)}); return
        new[k] = {f: v for f, v in vals.items() if v not in (None, '')}
        add(src, 'New employee', k, name, MS, 'Full row', None, new[k], 'Suggested' if vals.get('Company') else 'Needs decision', why)

    if a.payroll:
        rows = [r for r in table(a.payroll) if nid(r.get('MOLID'))]
        if not rows: sys.exit('STOP: the payroll file is empty or has no MOLID column')
        seen = set()
        for r in rows:
            k, name = nid(r['MOLID']), txt(r.get('Name'))
            if k in seen: alert('Payroll', 'Important', k, name, 'Duplicate in the payroll file'); continue
            seen.add(k)
            sm, gr = num(r['SALARY MASTER']), num(r['GROSS']); parts = sum(num(r[p]) or 0 for p in PARTS)
            left = date(r.get('Leaving Date')); full = sm is not None and gr is not None and abs(sm - gr) <= 1 and abs(parts - sm) <= 1
            if k not in M.row:
                v = {m: r.get(p) for p, m in PAY2MS.items()}; v['National ID'] = k; v['Status'] = 'Active'
                for f in (HIRE, 'Birth Date'): v[f] = str(date(v[f]) or '')
                why = 'In payroll but not in the master'
                if not full:
                    v['GROSS'] = sm; [v.pop(p, None) for p in PARTS + ['OTHER ALLOW ARREARS']]; why += '. Partial month, so the salary breakdown is left empty'
                if v.get('IBANNO') and not iban_ok(v['IBANNO']): why += '. IBAN fails the check'
                newbie('Payroll', k, name, v, why); continue
            if left:
                if txt(M.get(k, 'Status')) == 'Active':
                    add('Payroll', 'Leaver', k, name, MS, 'Status', 'Active', 'Resigned', 'Needs decision', f'Leaving date in payroll: {left}. Confirm against the offboarding request')
                continue
            if txt(M.get(k, 'Status')) != 'Active':
                alert('Payroll', 'Important', k, name, f'On payroll, but status in the master is "{txt(M.get(k, 'Status')) or 'empty'}"')
            for p in ('Company', 'Costcentre', 'IBANNO', 'BankName', 'Bank Code', 'Designation'):
                f = PAY2MS[p]; n, o = txt(r.get(p)), txt(M.get(k, f))
                if not n or n.lower() == o.lower(): continue
                dec, why = ('Suggested', 'Empty in the master') if not o else ('Needs decision', 'Differs from the master. Decide which is newer')
                if p == 'IBANNO':
                    dec = 'Needs decision'; why = ('IBAN is valid' if iban_ok(n) else 'IBAN fails the check') + '. Bank clearance is needed if a salary confirmation was issued'
                add('Payroll', 'Details', k, name, MS, f, o or None, n, dec, why)
            osm = num(M.get(k, 'SALARY MASTER'))
            if sm is not None and osm != sm:
                add('Payroll', 'Salary', k, name, MS, 'SALARY MASTER', osm, sm, 'Suggested' if osm is None else 'Needs decision',
                    'Empty in the master' if osm is None else 'Contract salary changed. Confirm with the amendment request')
            if full:
                op = [num(M.get(k, p)) for p in PARTS]
                partial = osm is not None and any(x is not None for x in op) and abs(sum(x or 0 for x in op) - osm) > 1
                for f in ['GROSS'] + PARTS:
                    o, n = num(M.get(k, f)), num(r[f])
                    if n is None or abs((o or 0) - n) <= 1 and o is not None: continue
                    add('Payroll', 'Salary', k, name, MS, f, o, n, 'Suggested' if partial or o is None or osm == sm else 'Needs decision',
                        'The master value came from a partial month or included arrears. This is a full month' if partial or osm == sm else 'Changed with the salary')
            else:
                info.append(('Partial month or arrears (breakdown not applied)', 1))
        act = set(M.active())
        info.append(('Employees in payroll', len(rows))); info.append(('Active in the master but not in this payroll (for information, the file may cover only part of the staff)', len(act - seen)))

    if a.zoho:
        rows = table(a.zoho); ext = 0
        for r in rows:
            k = nid(r.get('National ID/Iqama No.')); name = txt(r.get('English Name (First Middle and Last)')) or txt(f"{txt(r.get('First Name'))} {txt(r.get('Last Name'))}")
            if txt(r.get('Employee status')) not in ('', 'Active'):
                if k in M.row and txt(M.get(k, 'Status')) == 'Active':
                    add('Zoho', 'Leaver', k, name, MS, 'Status', 'Active', 'Resigned', 'Needs decision', f"Status in Zoho: {txt(r.get('Employee status'))}")
                continue
            if not is_ksa(k): ext += 1; continue
            if k not in M.row:
                v = {m: r.get(z) for z, m in ZOHO2MS.items() if m}; v.update({'National ID': k, 'Employee name': name, 'Status': 'Active'})
                for f in (HIRE, 'Birth Date'): v[f] = str(date(v.get(f)) or '')
                newbie('Zoho', k, name, v, 'Active in Zoho but not in the master. Company and salary are not available from Zoho')
            elif txt(M.get(k, 'Status')) not in ('Active',):
                alert('Zoho', 'Important', k, name, f'Active in Zoho, but status in the master is "{txt(M.get(k, 'Status')) or 'empty'}"')
        info.append(('Zoho records read', len(rows))); info.append(('Zoho records without a Saudi ID or Iqama (overseas offices and shared accounts, skipped)', ext))

    for spec in a.muqeem or []:
        comp, path = spec.split('=', 1); comp = canon(comp) or sys.exit(f'STOP: unknown company: {comp}. Configured: {list(EST)}'); rows = table(path); m = pick(rows, ['id', 'expiry'], path); got = set()
        for r in rows:
            k = nid(r[m['id']]); name = txt(r.get(m.get('name'))); e = date(r[m['expiry']])
            if not k: continue
            got.add(k)
            if not e: alert('Muqeem', 'Important', k, name, f'Unreadable expiry date: {r[m["expiry"]]}'); continue
            if k not in M.irow:
                add('Muqeem', 'New Iqama', k, name, IQ, 'Full row', None, {'Iqama Number': k, 'Employee Name': name, 'Nationality': txt(r.get(m.get('nationality'))), 'Company': TRACK.get(comp, comp), 'Passport Number': txt(r.get(m.get('passport'))), 'Iqama Expiry Date': str(e)}, 'Suggested', 'In Muqeem but not in the tracker')
            else:
                o = date(M.iq.cell(M.irow[k], M.icol['Iqama Expiry Date']).value)
                if o != e: add('Muqeem', 'Iqama', k, name, IQ, 'Iqama Expiry Date', o, e, 'Suggested' if not o or e > o else 'Needs decision', 'Iqama renewed' if o and e > o else 'Muqeem date is older than the tracker' if o else 'Empty in the tracker')
            if k in M.row and canon(M.get(k, 'Company')) not in (None, comp): alert('Muqeem', 'Important', k, name, f'Sponsored by {comp}, but the master says {txt(M.get(k, "Company"))}')
        for k, r in M.irow.items():
            if canon(M.iq.cell(r, M.icol['Company']).value) == comp and k not in got and txt(M.iq.cell(r, M.icol['Master Status']).value) != 'Resigned':
                alert('Muqeem', 'Important', k, txt(M.iq.cell(r, 3).value), f'In the tracker under {comp} but not in the Muqeem export. Possible transfer or final exit')

    act = M.active()
    if a.qiwa:
        by = defaultdict(list)
        for spec in a.qiwa:
            est, path = spec.split('=', 1); rows = table(path); m = pick(rows, ['id', 'status'], path)
            for r in rows:
                k = nid(r[m['id']]); est1 = txt(r.get(m.get('est'))) if est == '*' else est
                if k: by[k].append(dict(cid=txt(r.get(m.get('cid'))), st=txt(r[m['status']]), exp=date(r.get(m.get('expiry'))), kind=txt(r.get(m.get('kind'))), est=est1, name=txt(r.get(m.get('name')))))
        for k, cs in by.items():
            live = [c for c in cs if c['st'].lower().startswith(LIVE)]
            nm = txt(M.get(k, 'Employee name')) if k in M.row else cs[0]['name']
            if len({c['est'] for c in live}) > 1: alert('Qiwa', 'Important', k, nm, 'Active contract in more than one establishment: ' + ', '.join(sorted({c['est'] for c in live})))
            if not live: continue
            c = max(live, key=lambda c: (c['exp'] is None, c['exp'] or dt.date.min))
            if k not in M.row: alert('Qiwa', 'Info', k, nm, f"Active contract in {c['est']}, but the employee is not in the master"); continue
            if txt(M.get(k, 'Status')) == 'Resigned': alert('Qiwa', 'Important', k, nm, f"Resigned in the master, but the contract is still active in {c['est']}")
            mc = canon(M.get(k, 'Company'))
            if mc and canon(c['est']) and mc != canon(c['est']): alert('Qiwa', 'Important', k, nm, f"Contract is with {c['est']}, but the master says {txt(M.get(k, 'Company'))}")
            if c['exp'] and c['exp'] < today: alert('Qiwa', 'Important', k, nm, f"Contract {c['cid'] or '(no number)'} is marked active but ended {c['exp']}. Refresh the status from Qiwa")
            elif c['exp'] and (c['exp'] - today).days <= 60: alert('Qiwa', 'Urgent', k, nm, f"Contract {c['cid'] or '(no number)'} ends {c['exp']} ({(c['exp'] - today).days} days left)")
            if not a.qiwa_alerts_only: add('Qiwa', 'Contract', k, nm, QW, 'Full row', None, {'National ID': k, 'Employee name': nm, 'Company': txt(M.get(k, 'Company')), 'Qiwa establishment': c['est'], 'Contract number': c['cid'], 'Term': c['kind'], 'Contract status': c['st'], 'End Date': str(c['exp'] or '')}, 'Suggested', 'Latest active contract')
        nolive = [k for k in act if is_ksa(k) and k[0] == '2' and not any(c['st'].lower().startswith(LIVE) for c in by.get(k, []))]
        info.append(('Active residents without a confirmed active contract in the Qiwa source', len(nolive)))
        for k in nolive:
            alert('Qiwa', 'Important', k, txt(M.get(k, 'Employee name')), 'Active resident without a confirmed active contract in the Qiwa source')

    # internal checks on the master, run every time
    for k in set(M.dup): alert('Master', 'Important', k, '', 'Duplicate ID in the master')
    for k, r in M.irow.items():
        nm = txt(M.iq.cell(r, 3).value); e = date(M.iq.cell(r, M.icol['Iqama Expiry Date']).value); st = txt(M.iq.cell(r, M.icol['Master Status']).value)
        real = txt(M.get(k, 'Status')) if k in M.row else ''
        if real and st != real: add('Master', 'Status', k, nm, IQ, 'Master Status', st or None, real, 'Suggested', 'Tracker status does not match the main sheet')
        if not real: alert('Iqamas', 'Info', k, nm, 'In the tracker but not in the main sheet, so the status is unknown')
        if (real or st) in ('Active', '') and e:
            d = (e - today).days
            if d < 0: alert('Iqamas', 'Urgent', k, nm, f'Iqama expired on {e} ({-d} days ago)')
            elif d <= 30: alert('Iqamas', 'Urgent', k, nm, f'Expires {e} ({d} days left). Start renewal at least a month before')
            elif d <= 60: alert('Iqamas', 'Soon', k, nm, f'Expires {e} ({d} days left)')
    for k in act:
        sm, pt = num(M.get(k, 'SALARY MASTER')), sum(num(M.get(k, x)) or 0 for x in PARTS)
        if sm is None: alert('Master', 'Important', k, txt(M.get(k, 'Employee name')), 'Active with an empty salary in the master')
        elif abs(sm - pt) > 1: alert('Master', 'Important', k, txt(M.get(k, 'Employee name')), f'Components add up to {pt:,.2f}, not the salary {sm:,.2f}. Do not issue a salary letter before fixing this')
        if k[:1] == '2' and is_ksa(k) and k not in M.irow: alert('Iqamas', 'Important', k, txt(M.get(k, 'Employee name')), 'Active resident missing from the Iqama Tracker')

    ch.sort(key=lambda c: (c[8] != 'Needs decision', ['New employee', 'Leaver', 'Salary', 'Details', 'Iqama', 'New Iqama', 'Status', 'Contract'].index(c[1]), c[2]))
    al.sort(key=lambda x: (['Urgent', 'Important', 'Soon', 'Info'].index(x[1]), x[0], x[4]))
    cnt = Counter(); [cnt.update({k: v}) for k, v in info]
    write_report(a.out, ch, al, cnt, a, today)
    print(json.dumps({'changes': dict(Counter(f'{c[0]}/{c[1]}/{c[8]}' for c in ch)), 'alerts': dict(Counter(f'{x[0]}/{x[1]}' for x in al)), 'info': cnt}, ensure_ascii=False, indent=1))

NAVY, PUR, LINE = '002D73', '742F8B', 'E4E3EC'
def sheet(wb, title, head, rows, widths):
    ws = wb.create_sheet(title); ws.sheet_view.rightToLeft = False; ws.sheet_view.showGridLines = False
    ws.append(head)
    for c in ws[1]: c.font = Font('Arial', bold=True, color='FFFFFF', size=11); c.fill = PatternFill('solid', fgColor=NAVY); c.alignment = Alignment('center', 'center', wrap_text=True)
    ws.row_dimensions[1].height = 30
    for r in rows: ws.append(r)
    b = Border(bottom=Side('thin', color=LINE))
    for row in ws.iter_rows(min_row=2):
        for c in row: c.font = Font('Arial', size=10); c.border = b; c.alignment = Alignment('left', 'center', wrap_text=True)
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = f'A1:{L(len(head))}{max(ws.max_row, 1)}'
    return ws
def show(v):
    if isinstance(v, dict): return ' | '.join(f"{k.split(chr(10))[0]}: {x}" for k, x in v.items() if x not in (None, ''))
    return v
def write_report(out, ch, al, info, a, today):
    wb = openpyxl.Workbook(); s = wb.active; s.title = 'Summary'; s.sheet_view.rightToLeft = False; s.sheet_view.showGridLines = False
    n = len(ch) + 1; T, A = "'Changes'", "'Alerts'"; an = len(al) + 1
    rows = [('Mastersheet sync report', None), (f'Run date: {today}', None), (None, None), ('Changes', None),
            ('All changes', f'=COUNTA({T}!A2:A{max(n, 2)})'), ('Ready to approve (Suggested)', f'=COUNTIF({T}!J2:J{max(n, 2)},"Suggested")'),
            ('Need your decision', f'=COUNTIF({T}!J2:J{max(n, 2)},"Needs decision")'), ('Approved so far (Yes)', f'=COUNTIF({T}!A2:A{max(n, 2)},"Yes")')]
    rows[4] = ('All changes', f'=COUNTA({T}!B2:B{max(n, 2)})')
    rows += [(None, None), ('Alerts', None)] + [(l, f'=COUNTIF({A}!B2:B{max(an, 2)},"{l}")') for l in ('Urgent', 'Important', 'Soon', 'Info')]
    rows += [(None, None), ('Info', None)] + list(info.items())
    rows += [(None, None), ('How to approve', None), ('1. Open the Changes sheet and choose Yes in the Approve? column for each change you accept. Blank rows are not applied.', None),
             ('2. Start with Needs decision, then Suggested.', None), ('3. Give the file back to Claude and say: apply the approved changes. They are saved to a new copy with an update log.', None)]
    src = [('Master', a.master)] + [(t, p) for t, p in (('Payroll', a.payroll), ('Zoho', a.zoho)) if p] + [('Muqeem', x) for x in a.muqeem or []] + [('Qiwa', x) for x in a.qiwa or []]
    miss = [t for t, p in (('Payroll', a.payroll), ('Zoho', a.zoho), ('Muqeem', a.muqeem), ('Qiwa', a.qiwa)) if not p]
    rows += [(None, None), ('Sources', None), ('Read: ' + ', '.join(dict.fromkeys(t for t, _ in src)), None)] + ([('Not provided this time: ' + ', '.join(miss), None)] if miss else [])
    heads = {'Changes', 'Alerts', 'Info', 'How to approve', 'Sources'}
    for r in rows:
        s.append(r); x, y = s.cell(s.max_row, 1), s.cell(s.max_row, 2)
        x.font = Font('Arial', size=11); y.font = Font('Arial', size=12, bold=True, color=NAVY); x.alignment = Alignment('left', 'center', wrap_text=True); y.alignment = Alignment('center', 'center')
        if r[0] in heads and r[1] is None: x.font = Font('Arial', size=12, bold=True, color=PUR); x.border = y.border = Border(bottom=Side('medium', color=PUR))
    s['A1'].font = Font('Arial', size=18, bold=True, color=NAVY); s.row_dimensions[1].height = 32; s.column_dimensions['A'].width = 80; s.page_setup.fitToHeight = 0; s.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True); s.column_dimensions['B'].width = 14
    w = sheet(wb, 'Changes', ['Approve?', 'Source', 'Type', 'ID number', 'Name', 'Sheet', 'Field', 'Current value', 'New value', 'Decision', 'Reason', 'data'],
              [[None, c[0], c[1], c[2], c[3], c[4].strip(), c[5].split('\n')[0], c[6], show(c[7]), c[8], c[9], json.dumps({'k': c[2], 's': c[4], 'f': c[5], 'o': c[6], 'n': c[7]}, ensure_ascii=False, default=str)] for c in ch],
              [10, 11, 12, 14, 30, 15, 18, 20, 46, 13, 44, 4])
    w.column_dimensions['L'].hidden = True
    for r in range(2, n + 1):
        w.cell(r, 12).alignment = Alignment(wrap_text=False)
        w.row_dimensions[r].height = 15 * max(1, *(-(-len(str(w.cell(r, c).value or '')) // k) for c, k in ((5, 27), (9, 42), (11, 40)))) + 3
    dv = DataValidation('list', formula1='"Yes,No"', allow_blank=True); w.add_data_validation(dv); dv.add(f'A2:A{max(n, 2)}')
    for r in range(2, n + 1):
        w.cell(r, 1).fill = PatternFill('solid', fgColor='FFF9DB')
        if w.cell(r, 10).value == 'Needs decision': w.cell(r, 10).font = Font('Arial', size=10, bold=True, color='B42318')
    t = sheet(wb, 'Alerts', ['Source', 'Priority', 'ID number', 'Name', 'Alert'], al, [12, 11, 14, 34, 80])
    for r in range(2, an + 1):
        if t.cell(r, 2).value == 'Urgent': t.cell(r, 2).font = Font('Arial', size=10, bold=True, color='B42318')
    for ws in (w, t): ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    wb.save(out)

def clone(ws, src, dst, cols):
    for c in range(1, cols + 1):
        a, b = ws.cell(src, c), ws.cell(dst, c); b._style = copy.copy(a._style)
        if isinstance(a.value, str) and a.value.startswith('='): b.value = re.sub(r'(?<=[A-Z])%d\b' % src, str(dst), a.value)
    ws.row_dimensions[dst].hidden = False
def cast(f, v):
    if 'Date' in f or 'date' in f.lower():
        d = date(v); return dt.datetime(d.year, d.month, d.day) if d else None
    if f in MONEY: return num(v)
    return v
def last(ws, col):
    r = ws.max_row
    while r > 1 and ws.cell(r, col).value in (None, ''): r -= 1
    return r
def apply(a):
    M = Master(a.master, values=False); rep = openpyxl.load_workbook(a.report, data_only=True)['Changes']
    done, skip = [], []; stamp = dt.datetime.now().strftime('%Y-%m-%d %H:%M')
    for r in rep.iter_rows(min_row=2, values_only=True):
        if txt(r[0]) != 'Yes': continue
        d = json.loads(r[11]); k, sh, f, n = d['k'], d['s'], d['f'], d['n']
        if sh == QW:
            if QW not in M.wb.sheetnames:
                q = sheet(M.wb, QW, [*n, 'Days Remaining', 'State'], [], [14, 34, 20, 18, 14, 14, 16, 16, 14, 18])
            q = M.wb[QW]; head = {c.value: c.column for c in q[1]}; keys = {nid(q.cell(i, 1).value): i for i in range(2, q.max_row + 1)}
            i = keys.get(k) or q.max_row + 1
            for h, v in n.items(): q.cell(i, head[h]).value = cast(h, v)
            e = f'{L(head["End Date"])}{i}'; dl = f'{L(head["Days Remaining"])}{i}'
            q[e].number_format = 'yyyy-mm-dd'; q[dl] = f'=IF({e}="","",{e}-TODAY())'; q[dl].number_format = '0'
            q.cell(i, head['State']).value = f'=IF({e}="","Indefinite",IF({dl}<0,"Ended",IF({dl}<=60,"Ends within 60 days","Active")))'
            for c in q[i]: c.font = Font('Arial', size=10); c.alignment = Alignment('left', 'center')
            q.auto_filter.ref = f'A1:{L(q.max_column)}{q.max_row}'
        elif f == 'Full row':
            ws, col, idc, cols = (M.ws, M.col, M.col['National ID'], 37) if sh == MS else (M.iq, M.icol, 2, 10)
            idx = M.row if sh == MS else M.irow
            if k in idx: skip.append((k, 'already in the master')); continue
            p = last(ws, idc); i = p + 1; clone(ws, p, i, cols); idx[k] = i
            for h, v in n.items():
                if h in col: ws.cell(i, col[h]).value = cast(h, v)
            ws.auto_filter.ref = re.sub(r'\d+$', str(i), ws.auto_filter.ref) if ws.auto_filter.ref else None
        else:
            ws, r0, col = (M.ws, M.row.get(k), M.col) if sh == MS else (M.iq, M.irow.get(k), M.icol)
            if not r0: skip.append((k, 'not in the master')); continue
            c = ws.cell(r0, col[f]); cur, old = c.value, d['o']
            same = (num(cur) == num(old)) if f in MONEY else (date(cur) == date(old)) if 'Date' in f else txt(cur) == txt(old)
            if not same: skip.append((k, f'{f}: changed in the master after the report')); continue
            c.value = cast(f, n)
        done.append([stamp, r[1], r[2], k, r[4], r[5], r[6], show(d['o']), show(n)])
    if not done: sys.exit('No row is marked Yes. Nothing was saved.')
    if LOG not in M.wb.sheetnames: sheet(M.wb, LOG, ['Updated at', 'Source', 'Type', 'ID number', 'Name', 'Sheet', 'Field', 'Before', 'After'], [], [18, 11, 14, 14, 32, 16, 20, 22, 50])
    for r in done: M.wb[LOG].append(r)
    M.wb.calculation.fullCalcOnLoad = True; M.wb.save(a.out)
    print(json.dumps({'applied': len(done), 'skipped': skip}, ensure_ascii=False, indent=1))

p = argparse.ArgumentParser(); sp = p.add_subparsers(dest='cmd', required=True)
q = sp.add_parser('plan'); q.add_argument('--master', required=True); q.add_argument('--payroll'); q.add_argument('--zoho')
q.add_argument('--muqeem', action='append'); q.add_argument('--qiwa', action='append'); q.add_argument('--qiwa-alerts-only', action='store_true'); q.add_argument('--out', required=True); q.add_argument('--today')
q = sp.add_parser('apply'); q.add_argument('--master', required=True); q.add_argument('--report', required=True); q.add_argument('--out', required=True)
for q in sp.choices.values(): q.add_argument('--config')
if __name__ == '__main__':
    a = p.parse_args(); load(a.config); (plan if a.cmd == 'plan' else apply)(a)
