"""
تحديث بيانات الموقع من ملفات Excel. يعمل على جهاز القسم فقط، لا على الموقع.

يقرأ من المجلد الذي يحوي هذا المستودع:
  - أحدث ملف  master*.xlsx              الدرجات، صفحة لكل مرحلة ودراسة
  - أحدث ملف  installment_status*.xlsx  الأقساط كما تُصدَّر من النظام المالي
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

from slips import direct_link, group_code, make_slips
from vault import CODE_LENGTH, clean_code, seal

MIN_PERCENT = 25  # أقل نسبة تسديد لعرض النتيجة

REPO = Path(__file__).resolve().parent
BASE = REPO.parent
CODES_DIR = BASE / 'أكواد الطلبة'
REPORT = BASE / 'تقرير آخر تحديث.txt'

TERMS = {'ف1': 'الفصل الأول', 'ف2': 'الفصل الثاني'}
CODE_HEADERS = ['ت', 'اسم الطالب', 'الدراسة', 'الكود', 'الرابط المباشر', 'اسمه في ملف المدفوعات (إن اختلف)']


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
    صفحات «المرحلة ... - ف1 - صباحي»: الصف 1 أسماء المواد، والصف 3 عناوين الأعمدة،
    ولكل مادة أربعة أعمدة متتالية: 40% ثم 10% ثم 50% ثم 100%، ثم النتيجة والمعدل.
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
            if not all(p in h for p, h in zip(('40%', '10%', '50%', '100%'), heads[c:c + 4])):
                sys.exit(f'❌ أعمدة مادة «{subject}» في صفحة «{ws.title}» ليست بالترتيب المتوقع')
        result, average = columns(heads, ['النتيجة', 'المعدل'], ws.title)

        for row in rows[3:]:
            if row[0] is None or not row[1]:
                continue
            students.append({
                'name': str(row[1]).strip(), 'stage': stage, 'study': study,
                'term': TERMS.get(term, term),
                'subjects': [dict(zip(('name', 'work', 'mid', 'final', 'total'),
                                      [subject, *row[c:c + 4]])) for subject, c in subjects],
                'result': row[result], 'average': row[average],
            })
    return students


# ===================== الأكواد =====================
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
            rows = load_workbook(path).active.iter_rows(values_only=True)
            name, code, alias = columns(next(rows), [CODE_HEADERS[i] for i in (1, 3, 5)], path.name)
            for r in rows:
                if r[name]:
                    saved[stage][name_key(r[name])] = (r[name], clean_code(r[code] or ''), r[alias])
                    used.add(clean_code(r[code] or ''))

    for stage, members in stages.items():
        known = saved[stage]
        for s in members:
            _, s['code'], s['alias'] = known.pop(name_key(s['name']), (None, '', None))
        without = [s for s in members if len(s['code']) != CODE_LENGTH]
        for s in without:
            s['code'] = new_code()
            while s['code'] in used:
                s['code'] = new_code()
            used.add(s['code'])
        if without:
            write_codes(CODES_DIR / f'أكواد {stage} - سري.xlsx', members, known.values())
        slips_file = CODES_DIR / f'قصاصات {stage}.pdf'
        if without or not slips_file.exists():
            make_slips(members, slips_file)
        new += without
        orphans += [(stage, name) for name, _, _ in known.values()]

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
    ws.sheet_view.rightToLeft = True
    ws.append(CODE_HEADERS)
    rows = [(s['name'], s['study'], s['code'], s['alias']) for s in members]
    rows += [(name, None, code, alias) for name, code, alias in extra]
    for i, (name, study, code, alias) in enumerate(rows, 1):
        ws.append([i, name, study, group_code(code), direct_link(code), alias])

    thin = Side(style='thin', color='BFC7D5')
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            cell.alignment = Alignment(horizontal='right' if cell.column in (2, 6) else 'center')
    for cell in ws[1]:
        cell.font, cell.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='1A365D')
    for cell in ws['D'][1:]:
        cell.font = Font(name='Consolas', size=12, bold=True)
    for letter, width in zip('ABCDEF', (6, 38, 12, 20, 56, 36)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = 'A2'
    try:
        wb.save(path)
    except PermissionError:
        sys.exit(f'❌ أغلق الملف في Excel ثم أعد المحاولة: {path.name}')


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


# ===================== البناء والرفع =====================
def record_for(s):
    """ما يصل إلى الموقع عن الطالب. درجات غير المسدد لا تدخل السجل أصلاً."""
    record = {k: s[k] for k in ('name', 'stage', 'study', 'term')}
    p = s['payment']
    if p is None:
        return record | {'status': 'unknown'}
    record |= {k: p[k] for k in ('total', 'paid', 'percent')}
    if p['paid'] * 100 < p['total'] * MIN_PERCENT:
        return record | {'status': 'low'}
    return record | {'status': 'ok'} | {k: s[k] for k in ('subjects', 'result', 'average')}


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


def report(students, new, orphans, loose, files):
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

    section('غير موجودين في ملف الأقساط (لن تظهر نتائجهم):',
            [f'{s["name"]} ({s["stage"]})' + (f'   أقرب اسم: {s["closest"]}' if s.get('closest') else '')
             for s in students if s['payment'] is None])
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
    new, orphans = assign_codes(students)
    loose = match_payments(students, read_payments(payments_file))
    build(students, payments_file)
    report(students, new, orphans, loose, (grades_file, payments_file))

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
