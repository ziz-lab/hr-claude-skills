#!/usr/bin/env python3
"""يطلع المرشحين لطلب «دعم التوظيف» من هدف بناءً على الماستر شيت (فحص أولي، والقرار للمنصة).
python3 -I eligible.py --master M.xlsx --out candidates.xlsx [--today YYYY-MM-DD] [--soon 30]
النافذة: اليوم 91 إلى 180 من التسجيل في التأمينات (اليوم الأول = يوم التسجيل). هنا نستخدم تاريخ المباشرة كبديل، فلازم تأكيد تاريخ التأمينات."""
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
    if not wt: ask.append('نوع الدوام فاضي في الماستر')
    elif not wt.lower().startswith(('full', 'definite', 'indefinite', 'unlimited')): why.append(f'نوع الدوام «{wt}»')
    if not 4000 <= wage <= 15000: why.append(f'الأساسي + السكن {wage:,.0f} خارج 4,000 إلى 15,000')
    if b and not 18 <= (today - b).days / 365.25 < 61: why.append('العمر خارج 18 إلى 60')
    if not b: ask.append('تاريخ الميلاد فاضي')
    if not full: ask.append('تفصيل الراتب في الماستر غير مطابق')
    out.append([('خارج الشروط' if why else 'أكد البيانات' if ask else 'ارفع الحين' if day >= 91 else 'قريب'), k, g('Employee name'), g('Company'), g('Costcentre'), h, h + dt.timedelta(90), h + dt.timedelta(179), (h + dt.timedelta(179) - today).days, round(wage, 2), '، '.join(why + ask) or 'مبدئياً مطابق'])
out.sort(key=lambda x: (['ارفع الحين', 'أكد البيانات', 'قريب', 'خارج الشروط'].index(x[0]), x[8]))
wb = openpyxl.Workbook(); w = wb.active; w.title = 'مرشحين دعم التوظيف'; w.sheet_view.rightToLeft = True; w.sheet_view.showGridLines = False
w.append(['الحالة', 'رقم الهوية', 'الاسم', 'المنشأة', 'المشروع', 'تاريخ المباشرة', 'بداية التقديم', 'آخر يوم للتقديم', 'أيام متبقية', 'الأساسي + السكن', 'الملاحظة'])
for x in out: w.append(x)
for x in w[1]: x.font = Font('Arial', bold=True, color='FFFFFF'); x.fill = PatternFill('solid', fgColor='002D73'); x.alignment = Alignment('center', 'center', wrap_text=True)
for row in w.iter_rows(min_row=2):
    for x in row: x.font = Font('Arial', size=10); x.alignment = Alignment('right', 'center', wrap_text=True); x.border = Border(bottom=Side('thin', color='E4E3EC'))
    for i in (5, 6, 7): row[i].number_format = 'yyyy-mm-dd'
    row[9].number_format = '#,##0.00'
    if row[0].value == 'ارفع الحين': row[0].font = Font('Arial', size=10, bold=True, color='742F8B')
for i, z in enumerate([14, 14, 34, 20, 16, 14, 14, 15, 11, 15, 50], 1): w.column_dimensions[openpyxl.utils.get_column_letter(i)].width = z
w.row_dimensions[1].height = 30; w.freeze_panes = 'A2'; w.auto_filter.ref = w.dimensions
n = wb.create_sheet('طريقة القراءة'); n.sheet_view.rightToLeft = True; n.column_dimensions['A'].width = 110
for t in ['فحص أولي من الماستر شيت فقط. القبول النهائي من منصة هدف.', 'تاريخ المباشرة مستخدم بدل تاريخ التسجيل في التأمينات. تأكد من تاريخ التأمينات قبل الرفع.', 'ما ينكشف من الماستر: هل الموظف طالب أو متقاعد أو عنده سجل تجاري، وهل استفاد من الدعم قبل، وهل طلبه مرفوع أصلاً.', 'مصدر الشروط: صفحة منتج دعم التوظيف في موقع صندوق تنمية الموارد البشرية hrdf.org.sa.']: n.append([t])
for x in n['A']: x.font = Font('Arial', size=11); x.alignment = Alignment('right', wrap_text=True)
wb.save(a.out); from collections import Counter
print(dict(Counter(x[0] for x in out)), 'بلا تاريخ مباشرة:', nodata); print('أقرب إغلاق:', [str(x[7]) for x in out if x[0] == 'ارفع الحين'][:5])
