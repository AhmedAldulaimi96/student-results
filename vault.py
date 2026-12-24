"""
تشفير سجلات الطلبة: كل سجل في data.json لا يُفتح إلا بكود صاحبه.

المستودع عام، فالحماية كلها في طول الكود (12 رقماً عشوائياً) وفي بطء scrypt
الذي يجعل تجربة الأكواد واحداً بعد الآخر غير عملية. لا تقصّر الكود.
"""

import base64
import hashlib
import json
import threading
import unicodedata

from cryptography.fernet import Fernet

CODE_LENGTH = 12

# كل عملية تحتاج 32 ميغابايت، والحد يمنع نفاد ذاكرة الخادم عند دخول طلبة كثيرين معاً
_slots = threading.Semaphore(4)


def clean_code(text):
    """يحوّل الأرقام العربية (٠-٩) إلى إنجليزية ويحذف المسافات والشرطات"""
    return ''.join(str(unicodedata.digit(c)) for c in str(text) if c.isdigit())


def _derive(code, salt):
    """من الكود: رقم السجل في الملف + مفتاح فتحه"""
    with _slots:
        raw = hashlib.scrypt(code.encode(), salt=salt, n=2**15, r=8, p=1,
                             maxmem=2**26, dklen=48)
    return raw[:16].hex(), base64.urlsafe_b64encode(raw[16:])


def seal(code, salt, payload):
    """يشفّر سجلاً (bytes) ويعيد (رقم السجل، النص المشفّر)"""
    record_id, key = _derive(code, salt)
    return record_id, Fernet(key).encrypt(payload).decode()


def open_record(code, salt, records):
    """يعيد سجل صاحب الكود، أو None إذا كان الكود غير موجود"""
    record_id, key = _derive(code, salt)
    if record_id not in records:
        return None
    return json.loads(Fernet(key).decrypt(records[record_id]))
