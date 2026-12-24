"""قصاصات الأكواد للطباعة: ملف PDF لكل مرحلة، ولكل طالب كوده ورمز QR يفتح نتيجته مباشرة."""

import subprocess
import tempfile
from html import escape
from itertools import groupby
from pathlib import Path

import segno

SITE = 'laser-results.streamlit.app'
EDGE = Path(r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe')
PER_PAGE = 14  # عمودان × 7 صفوف

STYLE = """
@page { size: A4; margin: 10mm }
* { box-sizing: border-box; margin: 0 }
body { font-family: "Segoe UI", Tahoma, sans-serif; color: #111 }
.page { display: grid; grid-template-columns: 1fr 1fr; grid-auto-rows: 39.5mm; break-after: page }
.page:last-child { break-after: auto }
.slip { border: 1px dashed #888; padding: 3mm 4mm; display: flex; justify-content: space-between; align-items: center; gap: 3mm; overflow: hidden }
.slip svg { width: 27mm; height: 27mm; flex: none }
.name { font-size: 12pt; font-weight: 700; line-height: 1.35 }
.small { font-size: 8.5pt; color: #333; line-height: 1.5 }
.code { font: 700 16pt Consolas, monospace; direction: ltr; text-align: right; margin: 1.5mm 0 }
"""


def direct_link(code):
    """رابط يفتح نتيجة صاحب الكود مباشرة"""
    return f'https://{SITE}/?c={code}'


def group_code(code):
    """1234 5678 9012 بمسافات غير قابلة للكسر: العادية تعكس ترتيب المجموعات داخل النص العربي"""
    return '\u00a0'.join(code[i:i + 4] for i in range(0, len(code), 4))


def slip(student):
    qr = segno.make(direct_link(student['code']), error='m').svg_inline(border=0, omitsize=True)
    return f"""<div class="slip"><div>
        <div class="name">{escape(student['name'])}</div>
        <div class="small">{student['stage']} - {student['study']}</div>
        <div class="code">{group_code(student['code'])}</div>
        <div class="small">امسح الرمز بكاميرا الهاتف، أو اكتب الكود في<br><b dir="ltr">{SITE}</b><br>الكود شخصي، لا تشاركه مع أحد.</div>
    </div>{qr}</div>"""


def make_slips(students, path):
    """يكتب ملف PDF لطلبة مرحلة واحدة، وكل دراسة تبدأ بصفحة جديدة"""
    pages = ''
    for _, group in groupby(students, key=lambda s: s['study']):
        group = list(group)
        for i in range(0, len(group), PER_PAGE):
            pages += f'<div class="page">{"".join(map(slip, group[i:i + PER_PAGE]))}</div>'
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        page, pdf = Path(tmp, 'slips.html'), Path(tmp, 'slips.pdf')
        page.write_text(f'<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8"><style>{STYLE}</style>{pages}',
                        encoding='utf-8')
        subprocess.run([EDGE, '--headless=new', '--disable-gpu', '--no-first-run', '--no-pdf-header-footer',
                        f'--user-data-dir={tmp}/profile', f'--print-to-pdf={pdf}', page.as_uri()],
                       check=True, capture_output=True, timeout=90)
        path.write_bytes(pdf.read_bytes())
