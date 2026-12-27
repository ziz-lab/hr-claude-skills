# hr-claude-skills

Eight [Claude](https://claude.ai) skills that automate day-to-day HR operations and recruiting in Saudi Arabia. Instructions are mostly in Arabic. Every step that sends, submits or changes data waits for a person's approval.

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

## Install
Zip one skill folder, then upload it in Claude: **Plugins > Add > Upload plugin**. The sync skill needs Python with `openpyxl`, and a `companies.json` copied from the example file.

No employee data, salaries or company templates are included.

---

<div dir="rtl">

# بالعربي

سكيلز Claude لعمليات الموارد البشرية والتوظيف في السعودية.

| السكيل | وش يسوي |
|---|---|
| `hr-letter-writer` | خطابات التعريف والتثبيت والخبرة والسفارة من قوالب الشركة |
| `zoho-hr-requests` | رفع فواتير السداد وخطابات التثبيت في Zoho People ومتابعتها |
| `hr-mastersheet-sync` | مزامنة ماستر شيت الموظفين من البيرول وزوهو ومقيم وقوى، بتقرير فروقات وموافقة |
| `gov-support-tracker` | المؤهلين مبدئياً لدعم التوظيف من هدف ومهلة كل موظف، ومطابقة الفواتير |
| `linkedin-sourcing` | السورسينق على LinkedIn والمتابعة وإضافة المرشحين في Recruitee |
| `candidate-screening` | فرز السير الذاتية ورسائل المرشحين وأسئلة المقابلة |
| `interview-scheduler` | تنسيق المقابلات وتحديث Recruitee |
| `hr-tickets-report` | تحليل تذاكر الدعم وزمن الإغلاق بساعات العمل |

## التركيب
اضغط مجلد السكيل نفسه (مثل `skills/hr-letter-writer`) كملف ZIP، ثم ارفعه في Claude من **Plugins > Add > Upload plugin**.

## قبل الاستخدام
- `hr-mastersheet-sync`: انسخ `companies.example.json` باسم `companies.json` وعبّه بأسماء شركاتك. يحتاج `openpyxl`.
- `hr-letter-writer`: يحتاج قوالب خطابات شركتك.
- `zoho-hr-requests`: النماذج تختلف من شركة لشركة. أول مرة عطه روابط نماذجك.
- `gov-support-tracker`: الشروط تتغير. راجع موقع هدف قبل الرفع.

لا ترفع هنا بيانات موظفين ولا رواتب. ملفات Excel وWord وPDF مستثناة في `.gitignore`.

</div>
