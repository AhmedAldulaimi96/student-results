"""
قصاصات الأكواد: ملف PDF لكل مرحلة، يصلح للطباعة وللإرسال إلى الهاتف.

الكود متصل بلا فراغات كي يُنسخ بضغطة واحدة، ورمز QR يُمسح بالكاميرا أو يُضغط عليه فيفتح النتيجة.
"""

import subprocess
import tempfile
from html import escape
from itertools import groupby
from pathlib import Path

import segno

SITE = 'ahmedaldulaimi96.github.io/student-results'
EDGE = Path(r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe')
PER_PAGE = 12  # عمودان × 6 صفوف

STYLE = """
@page { size: A4; margin: 10mm }
* { box-sizing: border-box; margin: 0 }
body { font-family: "Segoe UI", Tahoma, sans-serif; color: #111 }
.page { display: grid; grid-template-columns: 1fr 1fr; grid-auto-rows: 46mm; break-after: page }
.page:last-child { break-after: auto }
.slip { border: 1px dashed #888; padding: 2.5mm 4mm; display: flex; flex-direction: column; justify-content: space-between; overflow: hidden }
.top { display: flex; justify-content: space-between; align-items: center; gap: 3mm }
.slip svg { width: 27mm; height: 27mm; display: block }
.slip a { color: #1a365d; text-decoration: none; font-weight: 700 }
.name { font-size: 12pt; font-weight: 700; line-height: 1.35 }
.small { font-size: 8.5pt; color: #333; line-height: 1.5 }
.code { font: 700 17pt Consolas, monospace; direction: ltr; text-align: right; margin: 1.5mm 0 }
"""


def direct_link(code):
    """رابط يفتح نتيجة صاحب الكود مباشرة"""
    return f'https://{SITE}/?c={code}'


def slip(student):
    link = direct_link(student['code'])
    qr = segno.make(link, error='m').svg_inline(border=0, omitsize=True)
    return f"""<div class="slip">
        <div class="top"><div>
            <div class="name">{escape(student['name'])}</div>
            <div class="small">{student['stage']} - {student['study']}</div>
            <div class="code">{student['code']}</div>
            <div class="small">الكود شخصي، لا تشاركه مع أحد.</div>
        </div><a href="{link}">{qr}</a></div>
        <div class="small">امسح الرمز بالكاميرا أو اضغط عليه، أو انسخ الكود إلى الموقع:<br>
            <a href="https://{SITE}/" dir="ltr">{SITE}</a></div>
    </div>"""


def make_slips(students, path):
    """يكتب ملف PDF لطلبة مرحلة واحدة، وكل دراسة تبدأ بصفحة جديدة ما لم تتسع صفحة واحدة للجميع"""
    pages = ''
    for _, group in groupby(students, key=lambda s: len(students) > PER_PAGE and s['study']):
        group = list(group)
        for i in range(0, len(group), PER_PAGE):
            pages += f'<div class="page">{"".join(map(slip, group[i:i + PER_PAGE]))}</div>'
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        page, pdf = Path(tmp, 'slips.html'), Path(tmp, 'slips.pdf')
        page.write_text(f'<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8"><title>{path.stem}</title><style>{STYLE}</style>{pages}',
                        encoding='utf-8')
        subprocess.run([EDGE, '--headless=new', '--disable-gpu', '--no-first-run', '--no-pdf-header-footer',
                        f'--user-data-dir={tmp}/profile', f'--print-to-pdf={pdf}', page.as_uri()],
                       check=True, capture_output=True, timeout=90)
        path.write_bytes(pdf.read_bytes())
