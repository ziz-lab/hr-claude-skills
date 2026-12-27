#!/usr/bin/env python3
"""مزامنة ماستر شيت الموظفين.
plan : يقارن الماستر مع البيرول/زوهو/مقيم/قوى ويطلع تقرير فروقات. لا يلمس الماستر.
apply: يطبق فقط الصفوف المكتوب فيها «نعم» على نسخة جديدة من الماستر.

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

MS, IQ, QW, LOG = ' Mastersheet', 'Iqama Tracker', 'عقود قوى', 'سجل التحديثات'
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
SYN = {  # مرادفات العناوين في ملفات مقيم وقوى. الأول المطابق يؤخذ.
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
EST, TRACK = {}, {}   # تتعبى من --config (شوف companies.example.json)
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
        except Exception: return None      # هجري غير قابل للتحويل: ينبه عليه ولا يُخمن
    for f in ('%Y-%m-%d', '%Y/%m/%d', '%d-%b-%Y', '%d %b %Y', '%d/%m/%Y', '%d-%m-%Y'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None
def iban_ok(s):
    s = re.sub(r'\s', '', txt(s)).upper()
    if not re.fullmatch(r'SA\d{2}[0-9A-Z]{20}', s): return False
    return int(''.join(str(int(c, 36)) for c in s[4:] + s[:4])) % 97 == 1

def table(path):
    """يرجع قائمة قواميس. يبحث عن صف العناوين في أول 15 صف."""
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
    if miss: sys.exit(f'STOP: {path}: ما لقيت أعمدة {miss}. العناوين الموجودة: {list(head.values())}')
    return m

class Master:
    def __init__(s, path, values=True):
        s.wb = openpyxl.load_workbook(path, data_only=values)
        s.ws = s.wb[MS]; s.col = {c.value: c.column for c in s.ws[1] if c.value}
        for need in ('National ID', 'Employee name', 'Company', 'Status', *MONEY):
            if need not in s.col: sys.exit(f'STOP: عمود {need} غير موجود في الماستر. تغيرت بنية الملف.')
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
        add(src, 'موظف جديد', k, name, MS, 'صف كامل', None, new[k], 'مقترح' if vals.get('Company') else 'يحتاج قرار', why)

    if a.payroll:
        rows = [r for r in table(a.payroll) if nid(r.get('MOLID'))]
        if not rows: sys.exit('STOP: ملف البيرول ما فيه عمود MOLID أو فاضي')
        seen = set()
        for r in rows:
            k, name = nid(r['MOLID']), txt(r.get('Name'))
            if k in seen: alert('البيرول', 'مهم', k, name, 'مكرر في ملف البيرول'); continue
            seen.add(k)
            sm, gr = num(r['SALARY MASTER']), num(r['GROSS']); parts = sum(num(r[p]) or 0 for p in PARTS)
            left = date(r.get('Leaving Date')); full = sm is not None and gr is not None and abs(sm - gr) <= 1 and abs(parts - sm) <= 1
            if k not in M.row:
                v = {m: r.get(p) for p, m in PAY2MS.items()}; v['National ID'] = k; v['Status'] = 'Active'
                for f in (HIRE, 'Birth Date'): v[f] = str(date(v[f]) or '')
                why = 'موجود في البيرول وغير موجود في الماستر'
                if not full:
                    v['GROSS'] = sm; [v.pop(p, None) for p in PARTS + ['OTHER ALLOW ARREARS']]; why += '. الشهر جزئي، فتفصيل البدلات متروك فاضي'
                if v.get('IBANNO') and not iban_ok(v['IBANNO']): why += '. الآيبان لا يجتاز الفحص'
                newbie('البيرول', k, name, v, why); continue
            if left:
                if txt(M.get(k, 'Status')) == 'Active':
                    add('البيرول', 'مغادر', k, name, MS, 'Status', 'Active', 'Resigned', 'يحتاج قرار', f'تاريخ المغادرة في البيرول {left}. أكده من طلب إنهاء الخدمة')
                continue
            if txt(M.get(k, 'Status')) != 'Active':
                alert('البيرول', 'مهم', k, name, f'يستلم راتب وحالته في الماستر «{txt(M.get(k, "Status")) or "فاضية"}»')
            for p in ('Company', 'Costcentre', 'IBANNO', 'BankName', 'Bank Code', 'Designation'):
                f = PAY2MS[p]; n, o = txt(r.get(p)), txt(M.get(k, f))
                if not n or n.lower() == o.lower(): continue
                dec, why = ('مقترح', 'فاضي في الماستر') if not o else ('يحتاج قرار', 'مختلف عن الماستر، حدد الأحدث')
                if p == 'IBANNO':
                    dec = 'يحتاج قرار'; why = ('الآيبان سليم' if iban_ok(n) else 'الآيبان لا يجتاز الفحص') + '. يلزم Bank Clearance إذا عنده تثبيت راتب'
                add('البيرول', 'بيانات', k, name, MS, f, o or None, n, dec, why)
            osm = num(M.get(k, 'SALARY MASTER'))
            if sm is not None and osm != sm:
                add('البيرول', 'راتب', k, name, MS, 'SALARY MASTER', osm, sm, 'مقترح' if osm is None else 'يحتاج قرار',
                    'فاضي في الماستر' if osm is None else 'تغير الراتب الأساسي المعتمد. أكده بطلب التعديل')
            if full:
                op = [num(M.get(k, p)) for p in PARTS]
                partial = osm is not None and any(x is not None for x in op) and abs(sum(x or 0 for x in op) - osm) > 1
                for f in ['GROSS'] + PARTS:
                    o, n = num(M.get(k, f)), num(r[f])
                    if n is None or abs((o or 0) - n) <= 1 and o is not None: continue
                    add('البيرول', 'راتب', k, name, MS, f, o, n, 'مقترح' if partial or o is None or osm == sm else 'يحتاج قرار',
                        'قيمة الماستر من شهر غير كامل أو فيه متأخرات. هذا شهر كامل' if partial or osm == sm else 'تغير مع الراتب')
            else:
                info.append(('شهر جزئي أو فيه متأخرات (بدلاته ما انعكست)', 1))
        act = set(M.active())
        info.append(('موظفين البيرول', len(rows))); info.append(('Active في الماستر وغير موجودين في هذا البيرول (للعلم، الملف قد يكون للمشاريع فقط)', len(act - seen)))

    if a.zoho:
        rows = table(a.zoho); ext = 0
        for r in rows:
            k = nid(r.get('National ID/Iqama No.')); name = txt(r.get('English Name (First Middle and Last)')) or txt(f"{txt(r.get('First Name'))} {txt(r.get('Last Name'))}")
            if txt(r.get('Employee status')) not in ('', 'Active'):
                if k in M.row and txt(M.get(k, 'Status')) == 'Active':
                    add('زوهو', 'مغادر', k, name, MS, 'Status', 'Active', 'Resigned', 'يحتاج قرار', f"حالته في زوهو {txt(r.get('Employee status'))}")
                continue
            if not is_ksa(k): ext += 1; continue
            if k not in M.row:
                v = {m: r.get(z) for z, m in ZOHO2MS.items() if m}; v.update({'National ID': k, 'Employee name': name, 'Status': 'Active'})
                for f in (HIRE, 'Birth Date'): v[f] = str(date(v.get(f)) or '')
                newbie('زوهو', k, name, v, 'Active في زوهو وغير موجود في الماستر. الشركة والراتب غير متوفرين في زوهو')
            elif txt(M.get(k, 'Status')) not in ('Active',):
                alert('زوهو', 'مهم', k, name, f'Active في زوهو وحالته في الماستر «{txt(M.get(k, "Status")) or "فاضية"}»')
        info.append(('سجلات زوهو المقروءة', len(rows))); info.append(('سجلات زوهو بلا هوية أو إقامة سعودية (مكاتب خارجية وحسابات عامة، متروكة)', ext))

    for spec in a.muqeem or []:
        comp, path = spec.split('=', 1); comp = canon(comp) or sys.exit(f'STOP: منشأة غير معرفة: {comp}. المعرف: {list(EST)}'); rows = table(path); m = pick(rows, ['id', 'expiry'], path); got = set()
        for r in rows:
            k = nid(r[m['id']]); name = txt(r.get(m.get('name'))); e = date(r[m['expiry']])
            if not k: continue
            got.add(k)
            if not e: alert('مقيم', 'مهم', k, name, f'تاريخ انتهاء غير مقروء: {r[m["expiry"]]}'); continue
            if k not in M.irow:
                add('مقيم', 'إقامة جديدة', k, name, IQ, 'صف كامل', None, {'Iqama Number': k, 'Employee Name': name, 'Nationality': txt(r.get(m.get('nationality'))), 'Company': TRACK.get(comp, comp), 'Passport Number': txt(r.get(m.get('passport'))), 'Iqama Expiry Date': str(e)}, 'مقترح', 'موجود في مقيم وغير موجود في التراكر')
            else:
                o = date(M.iq.cell(M.irow[k], M.icol['Iqama Expiry Date']).value)
                if o != e: add('مقيم', 'إقامة', k, name, IQ, 'Iqama Expiry Date', o, e, 'مقترح' if not o or e > o else 'يحتاج قرار', 'تجددت الإقامة' if o and e > o else 'تاريخ مقيم أقدم من التراكر' if o else 'فاضي في التراكر')
            if k in M.row and canon(M.get(k, 'Company')) not in (None, comp): alert('مقيم', 'مهم', k, name, f'على كفالة {comp} وفي الماستر على {txt(M.get(k, "Company"))}')
        for k, r in M.irow.items():
            if canon(M.iq.cell(r, M.icol['Company']).value) == comp and k not in got and txt(M.iq.cell(r, M.icol['Master Status']).value) != 'Resigned':
                alert('مقيم', 'مهم', k, txt(M.iq.cell(r, 3).value), f'في التراكر على {comp} وغير موجود في كشف مقيم. احتمال نقل كفالة أو خروج نهائي')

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
            if len({c['est'] for c in live}) > 1: alert('قوى', 'مهم', k, nm, 'له عقد ساري في أكثر من منشأة: ' + '، '.join(sorted({c['est'] for c in live})))
            if not live: continue
            c = max(live, key=lambda c: (c['exp'] is None, c['exp'] or dt.date.min))
            if k not in M.row: alert('قوى', 'للعلم', k, nm, f"عقد ساري في {c['est']} والموظف غير موجود في الماستر"); continue
            if txt(M.get(k, 'Status')) == 'Resigned': alert('قوى', 'مهم', k, nm, f"مستقيل في الماستر وعقده ساري في {c['est']}")
            mc = canon(M.get(k, 'Company'))
            if mc and canon(c['est']) and mc != canon(c['est']): alert('قوى', 'مهم', k, nm, f"عقده في منشأة {c['est']} وفي الماستر على {txt(M.get(k, 'Company'))}")
            if c['exp'] and c['exp'] < today: alert('قوى', 'مهم', k, nm, f"عقده {c['cid'] or 'المسجل'} مكتوب ساري وتاريخ انتهائه {c['exp']}. حدث الحالة من قوى")
            elif c['exp'] and (c['exp'] - today).days <= 60: alert('قوى', 'عاجل', k, nm, f"عقده {c['cid'] or 'المسجل'} ينتهي {c['exp']} (باقي {(c['exp'] - today).days} يوم)")
            if not a.qiwa_alerts_only: add('قوى', 'عقد', k, nm, QW, 'صف كامل', None, {'National ID': k, 'Employee name': nm, 'Company': txt(M.get(k, 'Company')), 'المنشأة في قوى': c['est'], 'رقم العقد': c['cid'], 'المدة': c['kind'], 'حالة العقد': c['st'], 'تاريخ الانتهاء': str(c['exp'] or '')}, 'مقترح', 'آخر عقد ساري')
        nolive = [k for k in act if is_ksa(k) and k[0] == '2' and not any(c['st'].lower().startswith(LIVE) for c in by.get(k, []))]
        info.append(('مقيمين Active بلا عقد ساري مؤكد في مصدر قوى', len(nolive)))
        for k in nolive:
            alert('قوى', 'مهم', k, txt(M.get(k, 'Employee name')), 'مقيم Active وما له عقد ساري مؤكد في مصدر قوى')

    # فحوصات داخلية للماستر، تشتغل كل مرة
    for k in set(M.dup): alert('الماستر', 'مهم', k, '', 'رقم الهوية مكرر في الماستر')
    for k, r in M.irow.items():
        nm = txt(M.iq.cell(r, 3).value); e = date(M.iq.cell(r, M.icol['Iqama Expiry Date']).value); st = txt(M.iq.cell(r, M.icol['Master Status']).value)
        real = txt(M.get(k, 'Status')) if k in M.row else ''
        if real and st != real: add('الماستر', 'حالة', k, nm, IQ, 'Master Status', st or None, real, 'مقترح', 'التراكر غير مطابق لورقة الماستر')
        if not real: alert('الإقامات', 'للعلم', k, nm, 'في التراكر وغير موجود في ورقة الماستر، فحالته غير معروفة')
        if (real or st) in ('Active', '') and e:
            d = (e - today).days
            if d < 0: alert('الإقامات', 'عاجل', k, nm, f'الإقامة منتهية من {e} ({-d} يوم)')
            elif d <= 30: alert('الإقامات', 'عاجل', k, nm, f'تنتهي {e} (باقي {d} يوم). هدف العمليات البدء قبل شهر')
            elif d <= 60: alert('الإقامات', 'قريب', k, nm, f'تنتهي {e} (باقي {d} يوم)')
    for k in act:
        sm, pt = num(M.get(k, 'SALARY MASTER')), sum(num(M.get(k, x)) or 0 for x in PARTS)
        if sm is None: alert('الماستر', 'مهم', k, txt(M.get(k, 'Employee name')), 'Active وراتبه فاضي في الماستر')
        elif abs(sm - pt) > 1: alert('الماستر', 'مهم', k, txt(M.get(k, 'Employee name')), f'مجموع البدلات {pt:,.2f} لا يساوي الراتب {sm:,.2f}. لا تصدر له خطاب راتب قبل التصحيح')
        if k[:1] == '2' and is_ksa(k) and k not in M.irow: alert('الإقامات', 'مهم', k, txt(M.get(k, 'Employee name')), 'مقيم Active وغير موجود في Iqama Tracker')

    ch.sort(key=lambda c: (c[8] != 'يحتاج قرار', ['موظف جديد', 'مغادر', 'راتب', 'بيانات', 'إقامة', 'إقامة جديدة', 'حالة', 'عقد'].index(c[1]), c[2]))
    al.sort(key=lambda x: (['عاجل', 'مهم', 'قريب', 'للعلم'].index(x[1]), x[0], x[4]))
    cnt = Counter(); [cnt.update({k: v}) for k, v in info]
    write_report(a.out, ch, al, cnt, a, today)
    print(json.dumps({'changes': dict(Counter(f'{c[0]}/{c[1]}/{c[8]}' for c in ch)), 'alerts': dict(Counter(f'{x[0]}/{x[1]}' for x in al)), 'info': cnt}, ensure_ascii=False, indent=1))

NAVY, PUR, LINE = '002D73', '742F8B', 'E4E3EC'
def sheet(wb, title, head, rows, widths):
    ws = wb.create_sheet(title); ws.sheet_view.rightToLeft = True; ws.sheet_view.showGridLines = False
    ws.append(head)
    for c in ws[1]: c.font = Font('Arial', bold=True, color='FFFFFF', size=11); c.fill = PatternFill('solid', fgColor=NAVY); c.alignment = Alignment('center', 'center', wrap_text=True)
    ws.row_dimensions[1].height = 30
    for r in rows: ws.append(r)
    b = Border(bottom=Side('thin', color=LINE))
    for row in ws.iter_rows(min_row=2):
        for c in row: c.font = Font('Arial', size=10); c.border = b; c.alignment = Alignment('right', 'center', wrap_text=True, readingOrder=2)
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = f'A1:{L(len(head))}{max(ws.max_row, 1)}'
    return ws
def show(v):
    if isinstance(v, dict): return ' | '.join(f"{k.split(chr(10))[0]}: {x}" for k, x in v.items() if x not in (None, ''))
    return v
def write_report(out, ch, al, info, a, today):
    wb = openpyxl.Workbook(); s = wb.active; s.title = 'الملخص'; s.sheet_view.rightToLeft = True; s.sheet_view.showGridLines = False
    n = len(ch) + 1; T, A = "'التغييرات'", "'التنبيهات'"; an = len(al) + 1
    rows = [('تقرير مزامنة الماستر شيت', None), (f'تاريخ التشغيل: {today}', None), (None, None), ('التغييرات', None),
            ('كل التغييرات', f'=COUNTA({T}!A2:A{max(n, 2)})'), ('جاهزة للاعتماد (مقترح)', f'=COUNTIF({T}!J2:J{max(n, 2)},"مقترح")'),
            ('تحتاج قرارك', f'=COUNTIF({T}!J2:J{max(n, 2)},"يحتاج قرار")'), ('المعتمد منها (نعم)', f'=COUNTIF({T}!A2:A{max(n, 2)},"نعم")')]
    rows[4] = ('كل التغييرات', f'=COUNTA({T}!B2:B{max(n, 2)})')
    rows += [(None, None), ('التنبيهات', None)] + [(l, f'=COUNTIF({A}!B2:B{max(an, 2)},"{l}")') for l in ('عاجل', 'مهم', 'قريب', 'للعلم')]
    rows += [(None, None), ('للعلم', None)] + list(info.items())
    rows += [(None, None), ('كيف تعتمد', None), ('1. افتح ورقة «التغييرات» واكتب «نعم» في عمود «موافق؟» قدام اللي تعتمده. الفاضي ما ينطبق.', None),
             ('2. ابدأ بـ «يحتاج قرار»، وبعدها «مقترح».', None), ('3. رجع الملف لكلود وقل «طبق المعتمد». ينحفظ في نسخة جديدة ومعها سجل التحديثات.', None)]
    src = [('الماستر', a.master)] + [(t, p) for t, p in (('البيرول', a.payroll), ('زوهو', a.zoho)) if p] + [('مقيم', x) for x in a.muqeem or []] + [('قوى', x) for x in a.qiwa or []]
    miss = [t for t, p in (('البيرول', a.payroll), ('زوهو', a.zoho), ('مقيم', a.muqeem), ('قوى', a.qiwa)) if not p]
    rows += [(None, None), ('المصادر', None), ('المقروء: ' + '، '.join(dict.fromkeys(t for t, _ in src)), None)] + ([('ما وصل هذي المرة: ' + '، '.join(miss), None)] if miss else [])
    heads = {'التغييرات', 'التنبيهات', 'للعلم', 'كيف تعتمد', 'المصادر'}
    for r in rows:
        s.append(r); x, y = s.cell(s.max_row, 1), s.cell(s.max_row, 2)
        x.font = Font('Arial', size=11); y.font = Font('Arial', size=12, bold=True, color=NAVY); x.alignment = Alignment('right', 'center', wrap_text=True, readingOrder=2); y.alignment = Alignment('center', 'center')
        if r[0] in heads and r[1] is None: x.font = Font('Arial', size=12, bold=True, color=PUR); x.border = y.border = Border(bottom=Side('medium', color=PUR))
    s['A1'].font = Font('Arial', size=18, bold=True, color=NAVY); s.row_dimensions[1].height = 32; s.column_dimensions['A'].width = 80; s.page_setup.fitToHeight = 0; s.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True); s.column_dimensions['B'].width = 14
    w = sheet(wb, 'التغييرات', ['موافق؟', 'المصدر', 'النوع', 'رقم الهوية', 'الاسم', 'الورقة', 'الحقل', 'القيمة الحالية', 'القيمة الجديدة', 'القرار', 'السبب', 'data'],
              [[None, c[0], c[1], c[2], c[3], c[4].strip(), c[5].split('\n')[0], c[6], show(c[7]), c[8], c[9], json.dumps({'k': c[2], 's': c[4], 'f': c[5], 'o': c[6], 'n': c[7]}, ensure_ascii=False, default=str)] for c in ch],
              [10, 11, 12, 14, 30, 15, 18, 20, 46, 13, 44, 4])
    w.column_dimensions['L'].hidden = True
    for r in range(2, n + 1):
        w.cell(r, 12).alignment = Alignment(wrap_text=False)
        w.row_dimensions[r].height = 15 * max(1, *(-(-len(str(w.cell(r, c).value or '')) // k) for c, k in ((5, 27), (9, 42), (11, 40)))) + 3
    dv = DataValidation('list', formula1='"نعم,لا"', allow_blank=True); w.add_data_validation(dv); dv.add(f'A2:A{max(n, 2)}')
    for r in range(2, n + 1):
        w.cell(r, 1).fill = PatternFill('solid', fgColor='FFF9DB')
        if w.cell(r, 10).value == 'يحتاج قرار': w.cell(r, 10).font = Font('Arial', size=10, bold=True, color='B42318')
    t = sheet(wb, 'التنبيهات', ['المصدر', 'الأهمية', 'رقم الهوية', 'الاسم', 'التنبيه'], al, [12, 11, 14, 34, 80])
    for r in range(2, an + 1):
        if t.cell(r, 2).value == 'عاجل': t.cell(r, 2).font = Font('Arial', size=10, bold=True, color='B42318')
    for ws in (w, t): ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    wb.save(out)

def clone(ws, src, dst, cols):
    for c in range(1, cols + 1):
        a, b = ws.cell(src, c), ws.cell(dst, c); b._style = copy.copy(a._style)
        if isinstance(a.value, str) and a.value.startswith('='): b.value = re.sub(r'(?<=[A-Z])%d\b' % src, str(dst), a.value)
    ws.row_dimensions[dst].hidden = False
def cast(f, v):
    if 'Date' in f or 'تاريخ' in f:
        d = date(v); return dt.datetime(d.year, d.month, d.day) if d else None
    if f in MONEY: return num(v)
    return v
def last(ws, col):
    r = ws.max_row
    while r > 1 and ws.cell(r, col).value in (None, ''): r -= 1
    return r
def apply(a):
    M = Master(a.master, values=False); rep = openpyxl.load_workbook(a.report, data_only=True)['التغييرات']
    done, skip = [], []; stamp = dt.datetime.now().strftime('%Y-%m-%d %H:%M')
    for r in rep.iter_rows(min_row=2, values_only=True):
        if txt(r[0]) != 'نعم': continue
        d = json.loads(r[11]); k, sh, f, n = d['k'], d['s'], d['f'], d['n']
        if sh == QW:
            if QW not in M.wb.sheetnames:
                q = sheet(M.wb, QW, [*n, 'الأيام المتبقية', 'الحالة'], [], [14, 34, 20, 18, 14, 14, 16, 16, 14, 18])
            q = M.wb[QW]; head = {c.value: c.column for c in q[1]}; keys = {nid(q.cell(i, 1).value): i for i in range(2, q.max_row + 1)}
            i = keys.get(k) or q.max_row + 1
            for h, v in n.items(): q.cell(i, head[h]).value = cast(h, v)
            e = f'{L(head["تاريخ الانتهاء"])}{i}'; dl = f'{L(head["الأيام المتبقية"])}{i}'
            q[e].number_format = 'yyyy-mm-dd'; q[dl] = f'=IF({e}="","",{e}-TODAY())'; q[dl].number_format = '0'
            q.cell(i, head['الحالة']).value = f'=IF({e}="","غير محدد المدة",IF({dl}<0,"منتهي",IF({dl}<=60,"ينتهي خلال 60 يوم","ساري")))'
            for c in q[i]: c.font = Font('Arial', size=10); c.alignment = Alignment('right', 'center')
            q.auto_filter.ref = f'A1:{L(q.max_column)}{q.max_row}'
        elif f == 'صف كامل':
            ws, col, idc, cols = (M.ws, M.col, M.col['National ID'], 37) if sh == MS else (M.iq, M.icol, 2, 10)
            idx = M.row if sh == MS else M.irow
            if k in idx: skip.append((k, 'موجود الحين في الماستر')); continue
            p = last(ws, idc); i = p + 1; clone(ws, p, i, cols); idx[k] = i
            for h, v in n.items():
                if h in col: ws.cell(i, col[h]).value = cast(h, v)
            ws.auto_filter.ref = re.sub(r'\d+$', str(i), ws.auto_filter.ref) if ws.auto_filter.ref else None
        else:
            ws, r0, col = (M.ws, M.row.get(k), M.col) if sh == MS else (M.iq, M.irow.get(k), M.icol)
            if not r0: skip.append((k, 'غير موجود في الماستر')); continue
            c = ws.cell(r0, col[f]); cur, old = c.value, d['o']
            same = (num(cur) == num(old)) if f in MONEY else (date(cur) == date(old)) if 'Date' in f else txt(cur) == txt(old)
            if not same: skip.append((k, f'{f}: تغيرت في الماستر بعد التقرير')); continue
            c.value = cast(f, n)
        done.append([stamp, r[1], r[2], k, r[4], r[5], r[6], show(d['o']), show(n)])
    if not done: sys.exit('ما فيه ولا صف معتمد بـ «نعم». ما انحفظ شي.')
    if LOG not in M.wb.sheetnames: sheet(M.wb, LOG, ['وقت التحديث', 'المصدر', 'النوع', 'رقم الهوية', 'الاسم', 'الورقة', 'الحقل', 'قبل', 'بعد'], [], [18, 11, 14, 14, 32, 16, 20, 22, 50])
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
