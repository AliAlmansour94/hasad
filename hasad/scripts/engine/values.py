"""تحويل ما كُتب في الخلية إلى قيمة: أرقام، تواريخ، نصوص. لا يعدّل الأصل."""
import calendar
import re
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation

from hijridate import Hijri

DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
TO_ARABIC = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
SEP = r"[\s\-]*"
MOBILE = re.compile(rf"(?<!\d)(?:(?:\+|00)?966{SEP}0?|0)5(?:{SEP}\d){{8}}(?!\d)")
EMAIL = re.compile(r"[\w.+\-]+@[\w\-]+\.[\w.\-]+")
ID_PLAIN = re.compile(r"(?<!\d)[12]\d{9}(?!\d)")
ID_SPACED = re.compile(rf"(?<!\d)[12](?:{SEP}\d){{9}}(?!{SEP}\d)")
DATES_YEARS = re.compile(r"(?<!\d)(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}|1[34]\d\d|19\d\d|20\d\d)(?!\d)")


def clean(s):
    """بلا محارف خفية ولا مسافات زائدة."""
    s = "".join(c for c in str(s) if unicodedata.category(c) != "Cf")
    return re.sub(r"\s+", " ", s).strip()


def as_text(v):
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, datetime):
        v = v.date()
    return clean(v)


def number(v):
    """(قيمة Decimal أو None، هل كانت نصًا)."""
    if isinstance(v, bool) or isinstance(v, (date, datetime)):
        return None, False
    if isinstance(v, (int, float)):
        d = Decimal(str(v))
        return (d if d.is_finite() else None), False
    t = clean(v).translate(DIGITS).replace("٬", "").replace("٫", ".").replace("−", "-")
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", t):
        t = t.replace(",", "")
    if not re.fullmatch(r"-?\d+(\.\d+)?", t):
        return None, True
    try:
        return Decimal(t), True
    except InvalidOperation:
        return None, True


def parse_date(v, cal):
    """(تاريخ ميلادي، رمز القاعدة عند الخطأ، السبب)."""
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        if cal is None:
            return None, "STR-015", "لم يُحدد هل هو ميلادي أو هجري"
        if cal == "hijri":
            return None, "STR-015", "اخترت «هجري» والمكتوب تاريخ ميلادي"
        return v, None, None
    m = re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", clean(v).translate(DIGITS))
    if not m:
        return None, "STR-009", "غير مفهوم"
    if cal is None:
        return None, "STR-015", "لم يُحدد هل هو ميلادي أو هجري"
    y, mo, d = map(int, m.groups())
    if cal == "gregorian":
        if y < 1900:
            return None, "STR-015", "اخترت «ميلادي» والمكتوب يشبه تاريخًا هجريًا"
        try:
            return date(y, mo, d), None, None
        except ValueError:
            return None, "STR-009", "غير موجود في التقويم"
    try:
        return Hijri(y, mo, d).to_gregorian(), None, None
    except (ValueError, OverflowError):
        return None, "STR-015", "يوم غير موجود في التقويم الهجري، أو سنة خارج المدى المدعوم"


def add_months(d, n):
    y, m = divmod(d.year * 12 + d.month - 1 + n, 12)
    return date(y, m + 1, min(d.day, calendar.monthrange(y, m + 1)[1]))


def day_before(d):
    return d - timedelta(days=1)


def has_contact(raw):
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return bool(re.fullmatch(r"5\d{8}|(?:966)5\d{8}", as_text(raw)))
    t = clean(raw).translate(DIGITS)
    return bool(MOBILE.search(t) or EMAIL.search(t))


def has_id(raw):
    t = as_text(raw).translate(DIGITS)
    return bool(ID_PLAIN.search(t) or ID_SPACED.search(DATES_YEARS.sub(" x ", t)))


def valid_iban(v):
    t = re.sub(r"\s", "", clean(v)).translate(DIGITS).upper()
    if not re.fullmatch(r"SA\d{22}", t):
        return False
    return int("".join(str(int(c, 36)) for c in t[4:] + t[:4])) % 97 == 1


def fmt(n):
    """رقم للعرض: فواصل آلاف، وبلا كسور زائدة."""
    n = Decimal(n)
    s = f"{n:,.2f}" if n != n.to_integral_value() else f"{n:,.0f}"
    if n and Decimal(s.replace(",", "")) != n:
        s = f"{n:,f}"
    return s


def arabic(text):
    """أرقام عربية للعرض، إلا داخل كلمة لاتينية مثل D12 أو M-1."""
    def one(m):
        w = m[0]
        if re.search(r"[A-Za-z]", w):
            return w
        return re.sub(r"(?<=\d),(?=\d)", "٬", re.sub(r"(?<=\d)\.(?=\d)", "٫", w)).translate(TO_ARABIC)
    return re.sub(r"[A-Za-z0-9.,\-_/:]+", one, str(text))
