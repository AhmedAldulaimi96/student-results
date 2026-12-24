"""
تطبيق Streamlit لعرض نتائج الطلاب.

يقرأ data.json الذي ينشئه publish.py من ملفي الدرجات والأقساط. الملف مشفّر:
سجل كل طالب لا يُفتح إلا بكوده، ودرجات من لم يسدد النسبة المطلوبة غير موجودة فيه أصلاً.

الدخول بكتابة الكود، أو بالرابط المباشر على قصاصة الطالب:  <الموقع>/?c=<الكود>
"""

import json
from html import escape
from pathlib import Path

import streamlit as st

from vault import CODE_LENGTH, clean_code, open_record

st.set_page_config(page_title='نظام عرض نتائج الطلاب', page_icon='🎓', layout='centered',
                   initial_sidebar_state='collapsed')

DATA = json.loads(Path(__file__).with_name('data.json').read_text(encoding='utf-8'))

# الألوان والخط الأساسيان في .streamlit/config.toml
STYLE = """
<style>
    .stApp { direction: rtl; }
    [data-testid="stHeader"], [data-testid="InputInstructions"] { display: none; }
    [data-testid="stMainBlockContainer"] { max-width: 640px; padding: 1rem 1rem 5rem; }
    [data-testid="stForm"] { background: #fff; }

    /* الكود أرقام، تُكتب من اليسار إلى اليمين */
    [data-testid="stTextInput"] input {
        direction: ltr; text-align: center; font-size: 1.35rem; font-weight: 700;
        letter-spacing: 0.04em; padding: 0.75rem;
    }
    [data-testid="stFormSubmitButton"] button { min-height: 3rem; }
    [data-testid="stFormSubmitButton"] button p { font-size: 1.1rem; font-weight: 700; }

    .hero {
        background: linear-gradient(135deg, #1a365d, #2d5a8e); color: #fff;
        border-radius: 14px; padding: 1.1rem 1rem; text-align: center;
    }
    .hero h1 { color: #fff; font-size: 1.45rem; font-weight: 800; padding: 0; margin: 0 0 0.25rem; }
    .hero p { margin: 0; font-size: 0.98rem; opacity: 0.92; }

    .lead h2 { font-size: 1.2rem; font-weight: 700; padding: 0; margin: 0 0 0.15rem; }
    .lead p { margin: 0; color: #5a6b82; font-size: 0.95rem; }

    .card { background: #fff; border: 1px solid #dbe4ef; border-radius: 12px; padding: 1rem; }
    .card h2 { font-size: 1.25rem; font-weight: 800; line-height: 1.5; padding: 0; margin: 0; }
    .card h3 { font-size: 1.05rem; font-weight: 700; line-height: 1.5; padding: 0; margin: 0; }
    .card dl { padding: 0 !important; }  /* يلغي هامشاً يضيفه Streamlit */
    .muted { color: #5a6b82; font-size: 0.95rem; margin: 0.1rem 0 0; }
    .paid { color: #1e6b37; font-weight: 700; font-size: 0.95rem; margin: 0.5rem 0 0; }

    /* بطاقة المادة: الاسم والمجموع في الأعلى، وتفصيل الدرجة تحتهما */
    .subject-head { display: flex; justify-content: space-between; align-items: center; gap: 1rem; }
    .total { white-space: nowrap; color: #1a365d; }
    .total b { font-size: 1.7rem; font-weight: 800; line-height: 1; }
    .total span { color: #5a6b82; font-size: 0.9rem; margin-right: 0.3rem; }
    .parts { display: grid; grid-template-columns: repeat(3, 1fr); margin: 0.8rem 0 0; border-top: 1px solid #e6ecf4; }
    .parts > div { padding: 0.7rem 0.6rem 0; border-right: 1px solid #e6ecf4; }
    .parts > div:first-child { border-right: 0; padding-right: 0; }
    .parts dt { color: #5a6b82; font-size: 0.85rem; font-weight: 400; }
    .parts dd { margin: 0; font-size: 1.1rem; font-weight: 700; }
    .parts dd span { color: #5a6b82; font-size: 0.82rem; font-weight: 400; }
    .pending ul { margin: 0.5rem 0 0; padding: 0 1.1rem 0 0; color: #3d4f68; }
    .pending li { margin: 0.15rem 0; font-size: 0.98rem; }

    .final { background: #1a365d; border-color: #1a365d; color: #fff; display: flex;
             justify-content: space-between; align-items: center; gap: 1rem; }
    .final h2 { color: #fff; }
    .final span { font-size: 1.1rem; font-weight: 700; }

    /* مقياس التسديد، يمتلئ من اليمين، والعلامة الداكنة عند النسبة المطلوبة */
    .blocked { border-right: 5px solid #c53030; }
    .meter { position: relative; height: 12px; border-radius: 6px; background: #f6dada; margin: 0.9rem 0 0.35rem; }
    .meter i { position: absolute; inset: 0 0 0 auto; border-radius: 6px; background: #c53030; }
    .meter b { position: absolute; top: -4px; bottom: -4px; width: 3px; border-radius: 2px; background: #1a2b45; }
    .amounts { margin: 0.8rem 0 0; }
    .amounts div { display: flex; justify-content: space-between; gap: 1rem; padding: 0.45rem 0; border-top: 1px solid #e6ecf4; }
    .amounts dt { font-weight: 400; color: #3d4f68; }
    .amounts dd { margin: 0; font-weight: 700; white-space: nowrap; }

    .notice { border-radius: 10px; padding: 0.8rem 1rem; background: #fdecec; color: #8f1d1d; font-weight: 500; }
    .foot { text-align: center; color: #5a6b82; font-size: 0.88rem; line-height: 1.9;
            border-top: 1px solid #dbe4ef; margin-top: 1rem; padding-top: 0.9rem; }
    .foot b { color: #2d5a8e; }
</style>
"""


@st.cache_data(max_entries=500, show_spinner=False)
def find_student(code, salt, _records):
    """سجل صاحب الكود أو None. يتجدد مع كل تحديث للبيانات لأن salt يتغيّر معه"""
    return open_record(code, bytes.fromhex(salt), _records)


# ===================== أجزاء الصفحة =====================
def show_hero():
    st.html(f"""
    <div class="hero">
        <h1>🎓 نظام عرض نتائج الطلاب</h1>
        <p>قسم هندسة الليزر والإلكترونيات البصرية</p>
        <p>المراحل: {'، '.join(DATA['stages'])}</p>
    </div>""")


def show_footer():
    st.html(f"""
    <div class="foot">
        آخر تحديث للبيانات: {DATA['updated']}<br>
        لأي استفسار يرجى مراجعة الشعبة المالية أو إدارة القسم<br>
        <b>تمت برمجة الموقع من قبل م. م. احمد هاشم</b>
    </div>""")


def show_login():
    """خانة الكود، ورسالة توضّح الخطأ إن كان الكود السابق غير صحيح"""
    def submit():
        st.session_state.code = clean_code(st.session_state.typed)

    with st.form('login'):
        st.html(f"""
        <div class="lead">
            <h2>أدخل الكود الخاص بك</h2>
            <p>{CODE_LENGTH} رقماً في القصاصة التي استلمتها من القسم</p>
        </div>""")
        st.text_input('الكود', key='typed', placeholder='0000 0000 0000', autocomplete='off',
                      label_visibility='collapsed')
        st.form_submit_button('عرض النتيجة', type='primary', width='stretch', on_click=submit)
    # لوحة الأرقام في الهاتف بدل لوحة الحروف (لا يوفرها st.text_input)
    st.html("""<script>(function wait() {
        const input = document.querySelector('[data-testid="stTextInput"] input');
        if (input) input.inputMode = 'numeric'; else setTimeout(wait, 100);
    })()</script>""", unsafe_allow_javascript=True)

    code = st.session_state.get('code')
    if code is None:
        return
    if not code:
        message = 'اكتب الكود أولاً.'
    elif len(code) != CODE_LENGTH:
        message = (f'الكود يتكوّن من {CODE_LENGTH} رقماً، والذي كتبته {len(code)}. '
                   'أكواد الفصل السابق لم تعد تعمل.')
    else:
        message = 'هذا الكود غير موجود. تأكد من الأرقام، أو راجع إدارة القسم.'
    st.html(f'<div class="notice" role="alert">{message}</div>')


def score(value, out_of):
    """درجة بصيغة «18 من 40»، أو «غائب»، أو أي رمز آخر كما ورد في الملف"""
    if value is None:
        return '<span>لم تُدخل</span>'
    if isinstance(value, str):
        return 'غائب' if value.startswith('غ') else escape(value)
    return f'{value:g} <span>من {out_of}</span>'


def show_subject(subject):
    """بطاقة مادة. قبل إدخال النهائي يظهر المجموع من 50، وبعده الدرجة الكاملة من 100"""
    work, mid, final = subject['work'], subject['mid'], subject['final']
    if final is None:
        total, out_of = sum(v for v in (work, mid) if isinstance(v, (int, float))), 50
    else:
        total, out_of = subject['total'], 100
    st.html(f"""
    <div class="card">
        <div class="subject-head">
            <h3>{escape(subject['name'])}</h3>
            <div class="total"><b>{total:g}</b><span>من {out_of}</span></div>
        </div>
        <dl class="parts">
            <div><dt>التكويني</dt><dd>{score(work, 40)}</dd></div>
            <div><dt>النصفي</dt><dd>{score(mid, 10)}</dd></div>
            <div><dt>النهائي</dt><dd>{score(final, 50)}</dd></div>
        </dl>
    </div>""")


def show_results(student):
    if student['result']:
        average = f"<span>المعدل {student['average']:g}</span>" if student['average'] else ''
        st.html(f'<div class="card final"><h2>النتيجة: {escape(student["result"])}</h2>{average}</div>')

    entered = [s for s in student['subjects'] if any(s[k] is not None for k in ('work', 'mid', 'final'))]
    pending = [s['name'] for s in student['subjects'] if s not in entered]
    for subject in entered:
        show_subject(subject)
    if pending:
        items = ''.join(f'<li>{escape(name)}</li>' for name in pending)
        st.html(f'<div class="card pending"><h3>مواد لم تُدخل درجاتها بعد ({len(pending)})</h3><ul>{items}</ul></div>')


def show_blocked(student):
    """الطالب لم يبلغ نسبة التسديد المطلوبة"""
    limit, total, paid = DATA['min_percent'], student['total'], student['paid']
    rows = (('المدفوع', paid), ('القسط الكلي', total), ('المطلوب دفعه لعرض النتيجة', total * limit / 100 - paid))
    st.html(f"""
    <div class="card blocked" role="alert">
        <h2>⚠️ النتيجة غير متاحة حالياً</h2>
        <p class="muted">تُعرض النتائج لمن سدد {limit}% من القسط على الأقل، ونسبة تسديدك {student['percent']}.</p>
        <div class="meter" role="img" aria-label="نسبة التسديد {student['percent']} والمطلوب {limit}%">
            <i style="width: {paid / total * 100:.1f}%"></i><b style="right: {limit}%"></b>
        </div>
        <p class="muted">العلامة الداكنة عند {limit}%</p>
        <dl class="amounts">{''.join(f'<div><dt>{label}</dt><dd>{amount:,.0f} د.ع</dd></div>' for label, amount in rows)}</dl>
        <p class="muted">بيانات التسديد لغاية {DATA['payments_date']}. إذا سددت بعد هذا التاريخ فستظهر نتيجتك
        مع التحديث القادم، وإذا وجدت خطأً في المبلغ فراجع الشعبة المالية.</p>
    </div>""")


def show_unknown():
    """اسم الطالب غير موجود في ملف الأقساط"""
    st.html("""
    <div class="card blocked" role="alert">
        <h2>⚠️ النتيجة غير متاحة حالياً</h2>
        <p class="muted">لا توجد معلومات أقساط باسمك. راجع الشعبة المالية أو إدارة القسم لتحديث بياناتك.</p>
    </div>""")


def show_student(student):
    stage = student['stage'].removeprefix('المرحلة ')
    paid = f'<p class="paid">✅ نسبة تسديد القسط {student["percent"]}</p>' if student['status'] == 'ok' else ''
    st.html(f"""
    <div class="card">
        <h2>{escape(student['name'])}</h2>
        <p class="muted">المرحلة {stage} ({student['study']})، {student['term']}</p>
        {paid}
    </div>""")
    {'ok': show_results, 'low': show_blocked, 'unknown': lambda _: show_unknown()}[student['status']](student)
    st.button('خروج', width='stretch', on_click=st.session_state.clear)


# ===================== الصفحة =====================
st.html(STYLE)

linked = clean_code(st.query_params.get('c', ''))
if linked:
    st.session_state.code = linked
    st.query_params.clear()  # كي لا يبقى الكود في شريط العنوان ويُرسل مع رابط الموقع

show_hero()
student = None
if len(st.session_state.get('code') or '') == CODE_LENGTH:
    with st.spinner('جاري فتح سجلك...'):
        student = find_student(st.session_state.code, DATA['salt'], DATA['records'])
if student:
    show_student(student)
else:
    show_login()
show_footer()
