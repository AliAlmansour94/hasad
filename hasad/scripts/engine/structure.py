"""قراءة ملف القالب: فحوص الملف (STR)، ثم تحويله إلى نموذج وجداول."""
import io
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

from . import values as V

MAX_UNZIPPED = 400 * 1024 * 1024
OLE = b"\xd0\xcf\x11\xe0"


@dataclass
class Cell:
    fid: str
    sheet: str
    coord: str
    raw: object = None
    value: object = None        # بعد التحويل، None إذا كانت فارغة أو مرفوضة
    state: str = "blank"        # blank | ok | rejected
    status: str = None
    status_coord: str = None
    na_reason: str = None
    number: Decimal = None      # للأعداد المرفوضة التي تفحصها BEN-005

    @property
    def blank(self):
        return self.state == "blank"

    @property
    def ok(self):
        return self.state == "ok"


@dataclass
class Row:
    sheet: str
    n: int
    cells: dict

    def __getitem__(self, fid):
        return self.cells[fid]

    def v(self, fid):
        return self.cells[fid].value


@dataclass
class Data:
    form: dict = field(default_factory=dict)
    tables: dict = field(default_factory=dict)
    issues: dict = field(default_factory=dict)      # رقم القاعدة ← ملاحظات البنية
    loose: list = field(default_factory=list)       # خلايا خارج أعمدة القالب
    ignored_sheets: list = field(default_factory=list)
    blocked: str = None                             # قاعدة أوقفت الفحص

    def issue(self, rule, cells, **ctx):
        self.issues.setdefault(rule, []).append((cells, ctx))


def version(s):
    try:
        return tuple(int(x) for x in str(s).split("."))
    except ValueError:
        return None


def read(path, schema, settings):
    """يعيد Data. إذا أوقفت قاعدة الفحص ففي blocked رقمها."""
    d, path = Data(), Path(path)

    def stop(rule, **ctx):
        d.issue(rule, [], **ctx)
        d.blocked = rule
        return d

    if path.suffix.lower() != ".xlsx":
        return stop("STR-001", reason="نوع الملف ليس xlsx")
    blob = path.read_bytes()
    if len(blob) > settings["max_file_mb"] * 1024 * 1024:
        return stop("STR-001", reason=f"حجمه أكبر من {settings['max_file_mb']} ميجابايت")
    if blob[:4] == OLE:
        return stop("STR-013")
    try:
        with zipfile.ZipFile(io.BytesIO(blob)) as z:
            names = z.namelist()
            if sum(i.file_size for i in z.infolist()) > MAX_UNZIPPED:
                return stop("STR-001", reason="محتواه أكبر من المسموح")
        ext = [n for n in names if "vbaProject" in n or "externalLinks/" in n or n.endswith("connections.xml")]
        wb = load_workbook(io.BytesIO(blob), keep_links=False)
    except Exception:  # noqa: BLE001 أي تلف في الملف
        return stop("STR-001", reason="الملف تالف أو ليس ملف Excel")
    if ext:
        d.issue("STR-004", [])
    if len(wb.sheetnames) > settings["max_sheets"]:
        return stop("STR-001", reason=f"عدد أوراقه أكثر من {settings['max_sheets']}")
    if sum(len(ws._cells) for ws in wb.worksheets) > settings["max_cells"]:
        return stop("STR-001", reason="عدد خلاياه أكبر من المسموح")

    found, dup = {}, None
    for ws in wb.worksheets:
        a1 = ws["A1"].value
        if isinstance(a1, str) and a1.startswith("__SHEET__:"):
            sid = a1.split(":", 1)[1].split("|")[0]
            dup = ws.title if sid in found else dup
            found[sid] = ws
        else:
            d.ignored_sheets.append(ws.title)
    if "SYSTEM" not in found:
        return stop("STR-002")
    meta = {r[0]: r[1] for r in found["SYSTEM"].iter_rows(min_row=2, max_col=2, values_only=True) if r[0]}
    have, want = version(meta.get("SYS_TEMPLATE_VERSION")), version(schema.dd["template_version"])
    if have is None or have > want:
        return stop("STR-002")
    if have < want:
        return stop("STR-014", found=meta["SYS_TEMPLATE_VERSION"], required=schema.dd["template_version"])
    if dup:
        return stop("STR-003", sheet=dup)
    form_first, table_first = int(meta["FORM_FIRST_ROW"]), int(meta["TABLE_FIRST_ROW"])
    header, example = int(meta["HEADER_ROW"]), int(meta["TABLE_EXAMPLE_ROW"])

    for sid, s in schema.sheets.items():
        if s["layout"] in ("start_here", "system"):
            continue
        ws = found.get(sid)
        if ws is None:
            return stop("STR-003", sheet=schema.tab(sid))
        ids = {c.column: str(c.value) for c in ws[1] if c.value is not None}
        ids[1] = ids[1].split("|")[-1]
        cols = {v: k for k, v in ids.items()}
        reader = Reader(d, schema, sid, ws)
        if s["layout"] == "form":
            want_cols, first = schema.dd["form_columns"], form_first
            rows = {ws.cell(r, 1).value: r for r in range(first, ws.max_row + 1) if ws.cell(r, 1).value}
            if set(want_cols) - set(cols) or {f["field_id"] for f in schema.by_sheet[sid]} - set(rows):
                return stop("STR-003", sheet=schema.tab(sid))
            for f in schema.by_sheet[sid]:
                at = {k: ws.cell(rows[f["field_id"]], cols[k]) for k in ("value", "calendar", "status", "na_reason")}
                d.form[f["field_id"]] = reader.cell(f, at)
            known = set(cols.values())
        else:
            first = table_first
            layout = {f["field_id"]: schema.columns(f) for f in schema.by_sheet[sid]}
            if {c for x in layout.values() for c in x} - set(cols):
                return stop("STR-003", sheet=schema.tab(sid))
            known = set(cols.values())
            d.tables[sid] = []
            for r in range(first, ws.max_row + 1):
                used = [ws.cell(r, c) for c in known if ids[c] != "_ROW"]
                if not any(c.value is not None and (not isinstance(c.value, str) or V.clean(c.value)) for c in used):
                    for c in used:
                        if c.value is not None:
                            d.issue("STR-010", [(sid, c.coordinate)])
                    continue
                cells = {fid: reader.cell(schema.fields[fid], {k: ws.cell(r, cols[c]) for c, k in cc.items()})
                         for fid, cc in layout.items()}
                d.tables[sid].append(Row(sid, r, cells))
        scan_layout(d, ws, sid, first, header, known, s["layout"])
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" and ws.title in d.ignored_sheets and any(c.value is not None for r in ws.iter_rows() for c in r):
            d.issue("STR-007", [], sheet=ws.title, cell="الورقة كلها")

    # الجمعيات فقط (STR-016)
    if d.form["ORG_LEGAL_FORM"].value == "foundation":
        return stop("STR-016")
    return d


def scan_layout(d, ws, sid, first, header, known, layout):
    """خلايا مدمجة، وبيانات مخفية، وأعمدة مضافة."""
    for m in ws.merged_cells.ranges:
        if m.max_row >= first and m.min_col <= max(known):
            d.issue("STR-006", [(sid, m.coord)])
    hidden_cols = {c for x in ws.column_dimensions.values() if x.hidden for c in range(x.min, x.max + 1)}
    fixed = {1, 2, 3, 8} if layout == "form" else {1}
    hidden = {}
    for row in ws.iter_rows(min_row=first):
        for c in row:
            if c.value is None or c.column in fixed or not str(c.value).strip():
                continue
            if ws.row_dimensions[c.row].hidden:
                hidden.setdefault(f"الصف {c.row}", []).append((sid, c.coordinate))
            elif c.column in hidden_cols:
                hidden.setdefault(f"العمود {c.column_letter}", []).append((sid, c.coordinate))
            if c.column not in known:
                d.loose.append((sid, c.coordinate, c.value, str(ws.cell(header, c.column).value or "")))
    for where, cells in hidden.items():
        d.issue("STR-007", cells[:1], cell=where)


class Reader:
    def __init__(self, d, schema, sid, ws):
        self.d, self.s, self.sid, self.ws = d, schema, sid, ws
        r = schema.rules
        # الأرقام التي لها قاعدة باسمها لا تُكرر في STR-011
        self.own = {**{f: "BEN" for f in r["BEN-005"]["params"]["fields"]}, **{f: "FIN" for f in r["FIN-002"]["params"]["fields"]}}
        self.labels = {k: {v: x for x, v in schema.enums[k].items()} for k in ("calendar", "data_status")}

    def side(self, f, c, kind):
        """عمود التقويم أو الحالة."""
        if c is None or c.value is None or not V.as_text(c.value):
            return None
        key = self.labels["calendar" if kind == "calendar" else "data_status"].get(V.as_text(c.value))
        if key is None or c.data_type == "f" or (kind == "status" and key not in f["allowed_statuses"]):
            self.d.issue("STR-011", [(self.sid, c.coordinate)], field=f["label_ar"], reason="ليست من القائمة")
            return "?"
        return key

    def cell(self, f, at):
        c = at["value"]
        out = Cell(f["field_id"], self.sid, c.coordinate, c.value)
        loc = [(self.sid, c.coordinate)]
        if f.get("input") is False:
            return out
        out.status = self.side(f, at.get("status"), "status") if f["status_column"] else None
        out.status_coord = at["status"].coordinate if f["status_column"] else None
        nr = at.get("na_reason")
        out.na_reason = V.as_text(nr.value) if f["status_column"] and nr is not None and nr.value is not None else None
        v = c.value
        if v is None:
            return out
        if c.data_type == "f":
            out.state, out.raw = "rejected", None
            self.d.issue("STR-005", loc, fid=f["field_id"], row=c.row)
            return out
        if isinstance(v, str) and not V.clean(v):
            self.d.issue("STR-010", loc)
            return out

        def reject(reason, rule="STR-011"):
            out.state = "rejected"
            self.d.issue(rule, loc, field=f["label_ar"], reason=reason)
            return out
        if c.data_type == "e":
            return reject("في الخلية خطأ من Excel")

        t, opt = f["type"], self.s.options(f)
        if opt:
            key = {V.clean(x): k for k, x in opt.items()}.get(V.as_text(v))
            if key is None:
                return reject("ليست من القائمة")
            out.value = key
        elif t in ("integer", "decimal", "currency"):
            n, text = V.number(v)
            own = self.own.get(f["field_id"])
            out.number = n
            if n is None:
                out.state = "rejected"
                return out if own else reject("ليست رقمًا")
            lo, hi = f["allowed_range"] or (None, None)
            bad = "يجب أن تكون عددًا صحيحًا" if t == "integer" and n != n.to_integral_value() else \
                f"أقل من {lo}" if lo is not None and n < lo else f"أكبر من {hi}" if hi is not None and n > hi else None
            if bad:
                out.state = "rejected"
                return out if own == "BEN" else reject(bad)
            if text:
                self.d.issue("STR-008", loc, converted=V.fmt(n))
            if n and out.status not in (None, "available", "under_review", "?"):
                return reject(f"فيها رقم، وحالتها «{self.s.enums['data_status'][out.status]}»")
            out.value = n
        elif t == "date":
            cal = self.side(f, at["calendar"], "calendar")
            if cal == "?":
                out.state = "rejected"
                return out
            out.value, rule, reason = V.parse_date(v, cal)
            if rule:
                return reject(reason, rule)
        else:
            out.value = V.as_text(v)
            if t == "url" and not V.re.match(r"(https?://)?[\w\-]+(\.[\w\-]+)+", out.value):
                return reject("ليست رابطًا")
        out.state = "ok"
        return out


__all__ = ["Cell", "Row", "Data", "read", "date", "datetime"]
