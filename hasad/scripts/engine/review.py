"""ملف المراجعة review.xlsx: يُنشأ مع كل فحص، ويعبئه المراجع، ويُقرأ بـ --review."""
import hashlib
import io
import zipfile
from datetime import date, datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.datavalidation import DataValidation

from .values import as_text, clean

DECISIONS = ("مقبول", "مرفوض", "يحتاج إثبات")
LINE = Side(style="thin", color="D5DBDF")
NOTES = ["المعرّف", "الملاحظة", "الورقة", "الخلية", "رد الإدارة", "مرجع الدليل", "قرار المراجع", "دور من أغلقها", "تاريخ الإغلاق"]
EXC = ["رقم القاعدة", "النطاق", "السبب", "المبرر", "مرجع الدليل", "دور من وافق", "تاريخ الموافقة"]
SIGN = ["الإجراء", "الدور", "التاريخ", "مرجع المستند"]


class ReviewError(Exception):
    pass


def sheet(wb, title, heads, widths, sha):
    ws = wb.create_sheet(title)
    ws.sheet_view.rightToLeft = True
    ws["A1"], ws["B1"] = "HASAD_REVIEW", sha
    ws.row_dimensions[1].hidden = True
    for i, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(2, i, h)
        c.font, c.fill = Font(name="Segoe UI", bold=True, color="FFFFFF"), PatternFill("solid", start_color="1F5C4D")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "A3"
    ws.protection.sheet = True
    ws.protection.formatColumns = ws.protection.formatRows = False
    return ws


def unlock(ws, rows, cols):
    for r in rows:
        for c in cols:
            x = ws.cell(r, c)
            x.protection = Protection(locked=False)
            x.fill, x.border = PatternFill("solid", start_color="FFFBEA"), Border(left=LINE, right=LINE, top=LINE, bottom=LINE)
            x.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)


def build(path, sha, warnings):
    """warnings: [(معرّف، رسالة، ورقة، خلية)] للتنبيهات القابلة للإغلاق."""
    wb = Workbook()
    wb.remove(wb.active)
    ws = sheet(wb, "التنبيهات", NOTES, (4, 60, 26, 10, 40, 18, 16, 20, 16), sha)
    ws.column_dimensions["A"].hidden = True
    for r, row in enumerate(warnings, 3):
        for i, v in enumerate(row, 1):
            c = ws.cell(r, i, v)
            c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
    last = max(3, len(warnings) + 2)
    unlock(ws, range(3, last + 1), range(5, 10))
    dv = DataValidation(type="list", formula1='"' + ",".join(DECISIONS) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"G3:G{last}")
    ws = sheet(wb, "الاستثناءات", EXC, (14, 30, 40, 40, 18, 20, 16), sha)
    unlock(ws, range(3, 33), range(1, 8))
    ws = sheet(wb, "المراجعة والاعتماد", SIGN, (30, 26, 16, 30), sha)
    ws["A3"], ws["A4"] = "المراجعة البشرية", "اعتماد صاحب الصلاحية"
    unlock(ws, (3, 4), range(2, 5))
    wb.save(path)


def read(path, data_sha, roles=()):
    """يعيد الردود. إذا تغيّر ملف البيانات فهي للاطلاع فقط (٧.٥)."""
    blob = path.read_bytes()
    if blob[:4] == b"\xd0\xcf\x11\xe0":
        raise ReviewError("ملف المراجعة محمي بكلمة مرور")
    try:
        with zipfile.ZipFile(io.BytesIO(blob)) as z:
            if any("vbaProject" in n or "externalLinks/" in n for n in z.namelist()):
                raise ReviewError("في ملف المراجعة ماكرو أو ارتباط خارجي")
        wb = load_workbook(io.BytesIO(blob), keep_links=False)
        a, b, c = wb["التنبيهات"], wb["الاستثناءات"], wb["المراجعة والاعتماد"]
    except ReviewError:
        raise
    except Exception:  # noqa: BLE001
        raise ReviewError("ملف المراجعة تالف أو ليس من حصاد") from None
    if a["A1"].value != "HASAD_REVIEW":
        raise ReviewError("ملف المراجعة ليس من حصاد")
    formulas = 0

    def val(cell):
        nonlocal formulas
        if cell.data_type == "f":
            formulas += 1
            return None
        v = cell.value
        if isinstance(v, (datetime, date)):
            return as_text(v)
        return clean(v) or None if v is not None else None
    out = {"sha256": hashlib.sha256(blob).hexdigest(), "stale": a["B1"].value != data_sha, "closed": [], "responses": {}, "exceptions": []}
    for r in range(3, a.max_row + 1):
        fid, resp, ev, dec, role, when = (val(a.cell(r, i)) for i in (1, 5, 6, 7, 8, 9))
        if not fid:
            continue
        if resp or dec:
            out["responses"][fid] = {"response": resp, "evidence_ref": ev, "decision": dec, "role": role, "date": when}
        if dec == DECISIONS[0] and role and when and (not roles or role in roles):
            out["closed"].append(fid)
    for r in range(3, b.max_row + 1):
        row = [val(b.cell(r, i)) for i in range(1, 8)]
        if row[0] and all(row[2:]):
            out["exceptions"].append(dict(zip(("rule_id", "scope", "reason", "justification", "evidence_ref", "role", "date"), row)))
    for r, key in ((3, "human"), (4, "approval")):
        role, when, ev = (val(c.cell(r, i)) for i in (2, 3, 4))
        out[key] = {"role": role, "date": when, "evidence_ref": ev} if role and when else None
    out["ignored_formulas"] = formulas
    if out["stale"]:
        out.update(closed=[], exceptions=[], human=None, approval=None)
    return out
