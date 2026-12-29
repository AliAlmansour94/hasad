"""results.xlsx: ملخص، ثم ورقة لكل دور تُرسل لإدارته."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from engine.values import arabic

from .view import GROUPS, count

HEADS = (("النوع", 24), ("الورقة", 28), ("الخلية", 14), ("الملاحظة", 62), ("المطلوب", 52), ("الحالة", 14))
LINE = Side(style="thin", color="D5DBDF")
FILL = {"error": "FBECEC", "warning": "FFF5DC", "missing": "FFF5DC"}


def sheet(wb, title):
    ws = wb.create_sheet(title[:31].replace("/", "و"))
    ws.sheet_view.rightToLeft, ws.sheet_view.showGridLines = True, False
    return ws


def put(ws, r, c, v, bold=False, fill=None, color="1F2933"):
    x = ws.cell(r, c)
    x.value = v
    if isinstance(v, str):
        x.data_type = "s"      # نص المستخدم لا يصير معادلة
    x.font = Font(name="Segoe UI", bold=bold, color=color)
    x.alignment = Alignment(horizontal="right" if isinstance(v, str) else "center", vertical="center", wrap_text=True, readingOrder=2)
    x.border = Border(left=LINE, right=LINE, top=LINE, bottom=LINE)
    if fill:
        x.fill = PatternFill("solid", start_color=fill)


def build(path, v, cs, roles, meta):
    wb, names = Workbook(), dict(GROUPS)
    wb.remove(wb.active)
    ws = sheet(wb, "الملخص")
    for c, w in zip("ABCD", (34, 30, 14, 14)):
        ws.column_dimensions[c].width = w
    top = [("الحكم", v["label"]), *v["axes"].items(), ("الملف", meta["name"]), ("تاريخ الفحص", meta["date"]), ("بصمة الملف", meta["sha"]), ("بصمة ملف المراجعة", meta["review_sha"] or "لا يوجد")]
    for r, (k, x) in enumerate(top, 1):
        put(ws, r, 1, k, True, "EAF0EE")
        put(ws, r, 2, arabic(x) if k == "تاريخ الفحص" else x, r == 1)
    r = len(top) + 2
    for i, h in enumerate(("الإدارة", "أخطاء", "تنبيهات", "نواقص"), 1):
        put(ws, r, i, h, True, "1F5C4D", "FFFFFF")
    for role, name in roles.items():
        mine = [c for c in cs if c["role"] == role]
        if not mine:
            continue
        r, m = r + 1, count(mine)
        for i, x in enumerate((name, m["error"], m["warning"], m["missing"]), 1):
            put(ws, r, i, x)
        w = sheet(wb, name)
        for i, (h, width) in enumerate(HEADS, 1):
            put(w, 1, i, h, True, "1F5C4D", "FFFFFF")
            w.column_dimensions["ABCDEF"[i - 1]].width = width
        for q, c in enumerate(mine, 2):
            state = "أُغلق" if c["closed"] else "استثناء موثق" if c["exception"] else "مفتوح"
            for i, x in enumerate((names[c["group"]], c["sheet"], ", ".join(c["cells"][:6]), arabic(c["message"]), arabic(c["action"]), state), 1):
                put(w, q, i, x, fill=FILL.get(c["group"]) if i == 1 else None)
        w.freeze_panes = "A2"
        w.auto_filter.ref = f"A1:F{len(mine) + 1}"
    wb.save(path)
