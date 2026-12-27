"""
قراءة تقسيم درجة التكويني من ملفات السعي. يعمل على جهاز القسم فقط، لا على الموقع.

كل صفحة فيها صف عناوين، وما بين عمود الاسم وعمود المجموع فيه فقرات الدرجة:
    ت | الطالب | الاختبارات (10%) | المختبر (15%) | الواجبات (5%) | الحضور (10%) | التقييم التكويني (40%)
يصح أن تأتي أسماء الفقرات ونسبها في الصفوف التي تلي العناوين، وأن تتكرر العناوين للدراسة المسائية.
"""

import re

from openpyxl import load_workbook

NAME = ('الطالب', 'اسم الطالب', 'الاسم')
TOTAL = ('التكويني', 'المجموع', 'السعي')


def read_breakdowns(path):
    """لكل صفحة فيها تقسيم: {اسم الطالب: (الفقرات، درجاته)}، والفقرات [[العنوان، الدرجة القصوى أو None]]"""
    sheets = load_workbook(path, data_only=True).worksheets
    return [found for ws in sheets if (found := read_sheet(list(ws.iter_rows(values_only=True))))]


def read_sheet(rows):
    # الخانة التي لا تحوي إلا فراغات تُعد فارغة
    rows = [[(' '.join(v.split()) or None) if isinstance(v, str) else v for v in row] for row in rows]
    found, name, parts, i = {}, 0, None, 0
    while i < len(rows):
        titled = [c for c, v in enumerate(rows[i]) if v in NAME]
        if titled:
            name, start = titled[0], i
            while i + 1 < len(rows) and rows[i + 1][name] is None:  # بقية صفوف العناوين، حتى أول اسم
                i += 1
            parts = read_parts(rows[start:i + 1], name)
        elif parts and isinstance(rows[i][name], str):
            found[rows[i][name]] = [part for _, part in parts], [rows[i][c] for c, _ in parts]
        i += 1
    return found


def read_parts(heads, name):
    """[(العمود، [العنوان، الدرجة القصوى])] من صفوف العناوين، أو None إن لم يوجد عمود المجموع"""
    parts = []
    for c in range(name + 1, len(heads[0])):
        cells = [row[c] for row in heads if row[c] is not None]
        titles = [i for i, v in enumerate(cells) if isinstance(v, str) and re.search('[ء-ي]', v)]
        if not titles:
            continue
        cells = cells[titles[-1]:]  # أقرب عنوان إلى الدرجات، فقد يعلوه عنوان يجمع الفقرات، وقد تأتي النسبة تحته
        label = re.sub(r'\s*\(?\d+\s*%\)?', '', cells[0])
        if any(word in label for word in TOTAL):
            return parts
        most = None
        for v in cells:
            if isinstance(v, str):
                percent = re.search(r'(\d+)\s*%', v)
                most = int(percent[1]) if percent else most
            else:
                most = round(v * 100) if v <= 1 else v
        parts.append((c, [label, most]))
    return None
