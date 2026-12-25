"""
تحديث بيانات الموقع من ملفات Excel. يعمل على جهاز القسم فقط، لا على الموقع.

يقرأ من المجلد الذي يحوي هذا المستودع:
  - أحدث ملف  master*.xlsx              الدرجات، صفحة لكل مرحلة ودراسة
  - أحدث ملف  installment_status*.xlsx  الأقساط كما تُصدَّر من النظام المالي
  - ملف  الاستثناءات.xlsx               من تظهر نتيجته مهما كانت نسبة تسديده
  - مجلد «أكواد الطلبة»                  كود كل طالب (تُولَّد أكواد الطلبة الجدد تلقائياً)

ثم يكتب data.json مشفّراً ويرفعه إلى GitHub فيتحدّث الموقع.

    python publish.py            تحديث ورفع
    python publish.py --local    تحديث دون رفع (للتجربة)
"""

import json
import os
import re
import secrets
import subprocess
import sys
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from difflib import get_close_matches
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from slips import direct_link, make_slips
from vault import CODE_LENGTH, clean_code, seal

MIN_PERCENT = 25  # أقل نسبة تسديد لعرض النتيجة

REPO = Path(__file__).resolve().parent
BASE = REPO.parent
CODES_DIR = BASE / 'أكواد الطلبة'
EXCEPTIONS = BASE / 'الاستثناءات.xlsx'
REPORT = BASE / 'تقرير آخر تحديث.txt'

TERMS = {'ف1': 'الفصل الأول', 'ف2': 'الفصل الثاني'}
CODE_HEADERS = ['ت', 'اسم الطالب', 'الدراسة', 'الكود', 'الرابط المباشر', 'اسمه في ملف المدفوعات (إن اختلف)',
                'قصاصة في ملف منفصل (اسم الملف)']
EXCEPTION_HEADERS = ['اسم الطالب', 'سبب الاستثناء']


# ===================== الأسماء =====================
def name_words(name):
    """كلمات الاسم بعد توحيد الإملاء، مع اعتبار «عبد الله» و«نور الدين» كلمة واحدة"""
    name = re.sub(r'[\u064B-\u065F\u0670\u0640]', '', str(name))
    name = name.translate(str.maketrans('أإآىئؤة', 'اااييوه'))
    name = re.sub(r'\b(عبد|ابو)\s+|\s+(?=(?:الدين|الله)\b)', r'\1', name)
    return name.split()


def name_key(name):
    return ''.join(name_words(name))


# ===================== قراءة الملفات =====================
def newest(pattern, key):
    files = list(BASE.glob(pattern))
    if not files:
        sys.exit(f'❌ لا يوجد ملف باسم {pattern} في المجلد: {BASE}')
    return max(files, key=key)


def columns(header, wanted, file_name):
    """موقع كل عمود مطلوب حسب عنوانه"""
    header = [str(h).strip() if h is not None else '' for h in header]
    missing = [w for w in wanted if w not in header]
    if missing:
        sys.exit(f'❌ أعمدة غير موجودة في {file_name}: {"، ".join(missing)}')
    return [header.index(w) for w in wanted]


def read_payments(path):
    rows = load_workbook(path, data_only=True).active.iter_rows(values_only=True)
    wanted = ['اسم الطالب', 'المرحلة', 'القسط الكلي', 'المبلغ المدفوع', 'نسبة التسديد']
    name, stage, total, paid, percent = columns(next(rows), wanted, path.name)
    amount = lambda v: float(str(v).replace(',', ''))
    return [{'name': str(r[name]).strip(), 'stage': str(r[stage]).strip(),
             'total': amount(r[total]), 'paid': amount(r[paid]), 'percent': r[percent]}
            for r in rows if r[name]]


def read_grades(path):
    """
    صفحات «المرحلة ... - ف1 - صباحي»: الصف 1 أسماء المواد، والصف 3 عناوين الأعمدة.
    يُقرأ لكل مادة التقييم التكويني (40%) والنصفي (10%) فقط، فلا يصل النهائي ولا النتيجة إلى الموقع.
    """
    students = []
    for ws in load_workbook(path, data_only=True).worksheets:
        if not ws.title.startswith('المرحلة'):
            continue
        parts = [part.strip() for part in ws.title.split('-')]
        if len(parts) != 3:
            sys.exit(f'❌ اسم الصفحة «{ws.title}» يجب أن يكون بالشكل: المرحلة الثانية - ف1 - صباحي')
        stage, term, study = parts
        rows = [[(v.strip() or None) if isinstance(v, str) else v for v in r]
                for r in ws.iter_rows(values_only=True)]
        heads = [str(h or '') for h in rows[2]]

        subjects = [(str(rows[0][c]).strip(), c) for c, h in enumerate(heads) if '40%' in h]
        for subject, c in subjects:
            if '10%' not in ''.join(heads[c + 1:c + 2]):
                sys.exit(f'❌ عمود النصفي (10%) لا يلي عمود التكويني (40%) في مادة «{subject}»، صفحة «{ws.title}»')

        for row in rows[3:]:
            if row[0] is None or not row[1]:
                continue
            students.append({
                'name': str(row[1]).strip(), 'stage': stage, 'study': study,
                'term': TERMS.get(term, term),
                'subjects': [{'name': subject, 'work': row[c], 'mid': row[c + 1]} for subject, c in subjects],
            })
    return students


def dress(ws, widths):
    """مظهر موحّد للملفات التي تنشئها الأداة: من اليمين إلى اليسار، وصف عناوين ملوّن ثابت"""
    ws.sheet_view.rightToLeft = True
    ws.freeze_panes = 'A2'
    for cell in ws[1]:
        cell.font, cell.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='1A365D')
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for letter, width in zip('ABCDEFG', widths):
        ws.column_dimensions[letter].width = width


# ===================== الأكواد =====================
def slips_path(stage, apart):
    """ملف قصاصات المرحلة، أو الملف المنفصل المكتوب أمام الطالب في ملف الأكواد"""
    apart = re.sub(r'[\\/:*?"<>|]', ' ', str(apart or '')).strip()
    return CODES_DIR / (f'قصاصات {apart} - {stage}.pdf' if apart else f'قصاصات {stage}.pdf')


def assign_codes(students):
    """يضيف لكل طالب كوده، ويولّد كوداً لمن ليس له كود. يعيد (الجدد، أكواد بلا طالب)"""
    CODES_DIR.mkdir(exist_ok=True)
    stages, used, new, orphans = defaultdict(list), set(), [], []
    for s in students:
        stages[s['stage']].append(s)

    saved = {}
    for stage in stages:
        path = CODES_DIR / f'أكواد {stage} - سري.xlsx'
        saved[stage] = {}
        if path.exists():
            header, *rows = load_workbook(path).active.iter_rows(values_only=True)
            name, code, alias = columns(header, [CODE_HEADERS[i] for i in (1, 3, 5)], path.name)
            apart = header.index(CODE_HEADERS[6]) if CODE_HEADERS[6] in header else None  # عمود اختياري
            for r in rows:
                if r[name]:
                    saved[stage][name_key(r[name])] = (r[name], clean_code(r[code] or ''), r[alias],
                                                         r[apart] if apart else None)
                    used.add(clean_code(r[code] or ''))

    for stage, members in stages.items():
        known = saved[stage]
        for s in members:
            _, s['code'], s['alias'], s['apart'] = known.pop(name_key(s['name']), (None, '', None, None))
        without = [s for s in members if len(s['code']) != CODE_LENGTH]
        for s in without:
            s['code'] = new_code()
            while s['code'] in used:
                s['code'] = new_code()
            used.add(s['code'])

        codes_file, files = CODES_DIR / f'أكواد {stage} - سري.xlsx', defaultdict(list)
        for s in members:
            files[slips_path(stage, s['apart'])].append(s)
        # الأكواد الجديدة تُحفظ بعد قصاصاتها، فإن كان أحد الملفات مفتوحاً لم يُحفظ شيء وتُعاد كلها في المحاولة التالية
        if without and codes_file.exists():
            codes_file.open('r+b').close()
        for path, group in files.items():
            if not path.exists() or any(s in without for s in group):
                make_slips(group, path)
        if without:
            write_codes(codes_file, members, known.values())
        new += without
        orphans += [(stage, name) for name, *_ in known.values()]

    repeated = [code for code, n in Counter(s['code'] for s in students).items() if n > 1]
    if repeated:
        sys.exit(f'❌ كود مكرر لأكثر من طالب في ملفات الأكواد: {"، ".join(repeated)}')
    return new, orphans


def new_code():
    first = 10**(CODE_LENGTH - 1)  # لا يبدأ بصفر كي لا يضيع الصفر عند النسخ
    return str(first + secrets.randbelow(9 * first))


def write_codes(path, members, extra):
    wb = Workbook()
    ws = wb.active
    ws.title = 'الأكواد'
    ws.append(CODE_HEADERS)
    rows = [(s['name'], s['study'], s['code'], s['alias'], s['apart']) for s in members]
    rows += [(name, None, code, alias, apart) for name, code, alias, apart in extra]
    for i, (name, study, code, alias, apart) in enumerate(rows, 1):
        ws.append([i, name, study, code, direct_link(code), alias, apart])

    thin = Side(style='thin', color='BFC7D5')
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            cell.alignment = Alignment(horizontal='right' if cell.column in (2, 6, 7) else 'center')
    for cell in ws['D'][1:]:
        cell.font = Font(name='Consolas', size=12, bold=True)
        cell.number_format = '@'  # نص، كي لا يحوّله Excel إلى رقم مختصر
    dress(ws, (6, 38, 12, 20, 56, 36, 32))
    wb.save(path)


# ===================== مطابقة الأقساط =====================
def match_payments(students, payments):
    """
    يضيف لكل طالب سطره من ملف الأقساط (أو None)، ضمن المرحلة نفسها فقط:
    الاسم كاملاً، ثم الاسم الثلاثي إذا لم يتكرر في أي من الملفين (لاختلاف اللقب أو الاسم الرابع).
    """
    everyone = {name_key(p['name']): p for p in payments}

    loose = []
    for stage in {s['stage'] for s in students}:
        members = [s for s in students if s['stage'] == stage]
        free = {k: p for k, p in everyone.items() if 'المرحلة ' + p['stage'] == stage}
        for s in members:
            key = name_key(s['alias'] or s['name'])
            s['payment'] = free.pop(key, None) or (everyone.get(key) if s['alias'] else None)

        first3 = lambda name: tuple(name_words(name)[:3])
        left = [s for s in members if s['payment'] is None and not s['alias']]
        counts = Counter(first3(s['name']) for s in left) + Counter(first3(p['name']) for p in free.values())
        pay3 = {first3(p['name']): p for p in free.values()}
        for s in left:
            key = first3(s['name'])
            if len(key) == 3 and key in pay3 and counts[key] == 2:
                s['payment'] = pay3[key]
                free.pop(name_key(pay3[key]['name']))
                a, b = name_key(s['name']), name_key(pay3[key]['name'])
                if not (a.startswith(b) or b.startswith(a)):
                    loose.append((s['name'], pay3[key]['name'], stage))

        for s in members:
            if s['payment'] is None:
                close = get_close_matches(name_key(s['name']), list(free), 1, 0.7)
                s['closest'] = free[close[0]]['name'] if close else None
    return loose


# ===================== الاستثناءات =====================
def new_exceptions_file():
    wb = Workbook()
    ws = wb.active
    ws.title = 'الاستثناءات'
    ws.append(EXCEPTION_HEADERS)
    dress(ws, (40, 40, 3, 64))
    # التعليمات في صف العناوين الثابت، فتبقى ظاهرة ولا تُحذف مع سطر طالب
    ws['D1'] = ('1. اختر اسم الطالب من القائمة، أو اكتبه كما في ملف الدرجات.\n'
                '2. اختر السبب أو اكتب غيره. السبب لك فقط ولا يظهر في الموقع.\n'
                '3. احفظ الملف وأغلقه، ثم انقر مرتين على «تحديث الموقع.bat».\n'
                'لإلغاء الاستثناء امسح اسم الطالب ثم حدّث الموقع.')
    ws['D1'].alignment = Alignment(horizontal='right', vertical='center', wrap_text=True, readingOrder=2)
    ws.row_dimensions[1].height = 68

    # اسم معرّف للقائمة بدل الإشارة إلى صفحتها، لأن openpyxl لا يحفظ القوائم التي تشير إلى صفحة أخرى
    names = DataValidation(type='list', formula1='students', showErrorMessage=True, errorStyle='warning',
                           errorTitle='اسم غير معروف', error='هذا الاسم غير موجود في ملف الدرجات.')
    reasons = DataValidation(type='list', formula1='"إعفاء تام من القسط,عرض النتيجة بغض النظر عن القسط"',
                             showErrorMessage=False)
    names.add('A2:A500')
    reasons.add('B2:B500')
    ws.add_data_validation(names)
    ws.add_data_validation(reasons)
    return wb


def read_exceptions(students):
    """
    أسطر ملف الاستثناءات: [(الاسم، السبب)]. يُنشأ الملف إن لم يكن موجوداً،
    وتتجدد فيه القائمة المنسدلة كلما تغيّرت الأسماء في ملف الدرجات.
    """
    if EXCEPTIONS.exists():
        EXCEPTIONS.open('r+b').close()  # يفشل إن كان مفتوحاً في Excel، فقد تكون فيه أسماء لم تُحفظ بعد
        wb = load_workbook(EXCEPTIONS)
    else:
        wb = new_exceptions_file()

    names, listed = sorted((s['name'] for s in students), key=name_key), 'الطلبة'
    if listed not in wb.sheetnames or [c.value for c in wb[listed]['A']] != names:
        if listed in wb.sheetnames:
            del wb[listed]
        ws = wb.create_sheet(listed)
        ws.sheet_state = 'hidden'
        for name in names:
            ws.append([name])
        wb.defined_names['students'] = DefinedName('students', attr_text=f"'{listed}'!$A$1:$A${len(names)}")
        wb.save(EXCEPTIONS)

    rows = wb.worksheets[0].iter_rows(values_only=True)
    name, reason = columns(next(rows), EXCEPTION_HEADERS, EXCEPTIONS.name)
    return [(str(r[name]).strip(), str(r[reason] or 'بلا سبب مكتوب').strip()) for r in rows if str(r[name] or '').strip()]


def apply_exceptions(students, entries):
    """يضع سبب الاستثناء على كل طالب مذكور في الملف. يعيد الأسماء التي لم تُطبَّق مع توضيح"""
    known = []  # اسم الطالب كما في الدرجات، وكما في الأقساط
    for s in students:
        s['exception'] = None
        known += [(name_words(n), s) for n in {s['name'], (s['payment'] or s)['name']}]

    skipped = []
    for name, reason in entries:
        words = name_words(name)
        found = ([s for w, s in known if ''.join(w) == ''.join(words)]
                 or [s for w, s in known if len(words) >= 3 and w[:len(words)] == words])
        if len({s['code'] for s in found}) == 1:
            found[0]['exception'] = reason
        elif found:
            skipped.append(f'{name}   يطابق أكثر من طالب، اكتب الاسم كاملاً')
        else:
            close = get_close_matches(''.join(words), [''.join(w) for w, _ in known], 1, 0.7)
            hint = [s['name'] for w, s in known if ''.join(w) in close][:1]
            skipped.append(name + (f'   أقرب اسم: {hint[0]}' if hint else ''))
    return skipped


# ===================== البناء والرفع =====================
def record_for(s):
    """ما يصل إلى الموقع عن الطالب. درجات المحجوب لا تدخل السجل أصلاً، ولا يدخله ما يدل على الاستثناء."""
    record = {k: s[k] for k in ('name', 'stage', 'study', 'term')}
    p = s['payment']
    if p and p['paid'] * 100 >= p['total'] * MIN_PERCENT:
        return record | {'status': 'ok', 'percent': p['percent'], 'subjects': s['subjects']}
    if s['exception']:
        return record | {'status': 'ok', 'subjects': s['subjects']}
    if p:
        return record | {'status': 'low'} | {k: p[k] for k in ('total', 'paid', 'percent')}
    return record | {'status': 'unknown'}


def build(students, payments_file):
    salt = os.urandom(16)
    payloads = [json.dumps(record_for(s), ensure_ascii=False).encode() for s in students]
    width = max(map(len, payloads))  # طول موحّد كي لا يدل حجم السجل على حالة صاحبه
    with ThreadPoolExecutor(4) as pool:
        sealed = pool.map(lambda s, p: seal(s['code'], salt, p.ljust(width)), students, payloads)
    exported = re.search(r'\d{4}-\d\d-\d\d', payments_file.name)
    data = {
        'min_percent': MIN_PERCENT,
        'payments_date': exported.group().replace('-', '/') if exported else f'{datetime.now():%Y/%m/%d}',
        'updated': f'{datetime.now():%Y/%m/%d %H:%M}',
        'stages': list(dict.fromkeys(s['stage'].removeprefix('المرحلة ') for s in students)),
        'salt': salt.hex(),
        'records': dict(sorted(sealed)),
    }
    (REPO / 'data.json').write_text(json.dumps(data, ensure_ascii=False, indent=0), encoding='utf-8')


def report(students, new, orphans, loose, skipped, files):
    status = lambda s: record_for(s)['status']
    lines = [f'تقرير تحديث الموقع - {datetime.now():%Y-%m-%d %H:%M}', '',
             *(f'الملف المستخدم: {f.name}' for f in files), '']
    for stage in dict.fromkeys(s['stage'] for s in students):
        c = Counter(status(s) for s in students if s['stage'] == stage)
        lines.append(f'{stage}: {sum(c.values())} طالب | تظهر نتائجهم {c["ok"]} | '
                     f'أقل من {MIN_PERCENT}%: {c["low"]} | غير موجودين في ملف الأقساط: {c["unknown"]}')

    def section(title, items):
        if items:
            lines.extend(['', title, *(f'  - {i}' for i in items)])

    section('⚠️ أسماء في ملف الاستثناءات لم تُطبَّق، صحّحها ثم أعد التحديث:', skipped)
    section('مستثنون من شرط القسط (تظهر نتائجهم):',
            [f'{s["name"]} ({s["stage"]}): {s["exception"]}' for s in students if s['exception']])
    section('غير موجودين في ملف الأقساط (لن تظهر نتائجهم):',
            [f'{s["name"]} ({s["stage"]})' + (f'   أقرب اسم: {s["closest"]}' if s.get('closest') else '')
             for s in students if status(s) == 'unknown'])
    section('طوبقوا على الاسم الثلاثي رغم اختلاف ما بعده، للتأكد منهم:',
            [f'{a}  =  {b} ({stage})' for a, b, stage in loose])
    section('أكواد جديدة وُلّدت في هذا التحديث:',
            [f'{s["name"]} ({s["stage"]})' for s in new] if len(new) < 30 else [f'{len(new)} كود'])
    section('أكواد لا يوجد أصحابها في ملف الدرجات (ربما تغيّر الاسم):',
            [f'{name} ({stage})' for stage, name in orphans])
    text = '\n'.join(lines)
    REPORT.write_text(text, encoding='utf-8')
    print(text)


def git(*args):
    subprocess.run(['git', *args], cwd=REPO, check=True)


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding='utf-8')
    push = '--local' not in sys.argv
    if push:
        git('pull', '--rebase', '--autostash', '--quiet')

    grades_file = newest('master*.xlsx', key=lambda f: f.stat().st_mtime)
    payments_file = newest('installment_status*.xlsx', key=lambda f: f.name)  # التاريخ في الاسم
    students = read_grades(grades_file)
    exceptions = read_exceptions(students)
    new, orphans = assign_codes(students)
    loose = match_payments(students, read_payments(payments_file))
    skipped = apply_exceptions(students, exceptions)
    build(students, payments_file)
    report(students, new, orphans, loose, skipped, (grades_file, payments_file))

    if push:
        git('add', 'data.json')
        git('commit', '--quiet', '-m', f'تحديث البيانات ({payments_file.stem})')
        git('push', '--quiet')
        print('\n✅ تم الرفع، وسيتحدّث الموقع خلال دقائق.')
    if sys.stdout.isatty():
        os.startfile(REPORT)


if __name__ == '__main__':
    try:
        main()
    except subprocess.CalledProcessError:
        sys.exit('❌ تعذّر الرفع إلى GitHub. تحقق من الإنترنت ثم أعد المحاولة.')
    except PermissionError as error:
        sys.exit(f'❌ الملف مفتوح في برنامج آخر، احفظه وأغلقه ثم أعد المحاولة: {Path(error.filename).name}')
