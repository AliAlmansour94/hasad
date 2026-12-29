"""يولّد قالب Excel من القاموس.

python hasad/scripts/build_template.py [--out ملف.xlsx]
البنية من data_dictionary.yaml، والنصوص من template_text.yaml. لا يُعدَّل القالب يدويًا.
"""
import argparse
import datetime
import re
import sys
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import column_index_from_string, get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

SCHEMA = Path(__file__).resolve().parent.parent / "schema"
OUT = SCHEMA.parent / "templates" / "hasad_template.xlsx"

# مواضع ثابتة يقرؤها المحرك من ورقة SYSTEM (D-02، D-30)
ID_ROW, HEADER_ROW, FORM_FIRST, EXAMPLE_ROW, TABLE_FIRST = 1, 2, 3, 3, 4
DEFAULT_ROWS = 100
NUMERIC = ("integer", "decimal", "currency")
LEVELS = {  # الرمز يحمل المعنى مع اللون (TR-03)
    "regulatory": ("★", "إفصاح نظامي", "يوجبه نص نافذ. لا يُترك فارغًا"),
    "operational": ("●", "لازم للفحص", "بدونه لا يكتمل الفحص"),
    "conditional": ("▲", "حسب الحالة", "يصير أصفر إذا صار مطلوبًا، ورماديًا إذا لم يكن مطلوبًا"),
    "optional": ("○", "اختياري", "اتركه فارغًا إن لم يلزمكم"),
}
INK, MUTED, BRAND = "1F2933", "6B7780", "1F5C4D"
ROLE_TAB = {"EXEC": "1F5C4D", "GOV_SEC": "3B5B8C", "PROGRAMS": "B7791F", "FINANCE": "7A4B7A", "ANY": "6B7780"}
FONT = "Segoe UI"


def font(**k):
    return Font(name=FONT, **{"size": 11, "color": INK, **k})


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


LINE = Side(style="thin", color="D5DBDF")
BOX = Border(left=LINE, right=LINE, top=LINE, bottom=LINE)
NEEDED, INACTIVE = fill("FFF3C4"), fill("ECEFF1")
WRAP = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
CENTER = Alignment(horizontal="center", vertical="center")
WIDTH = {"long_text": 40, "text": 26, "person_name": 24, "url": 34, "date": 15, "integer": 14, "decimal": 14,
         "currency": 18, "yes_no": 16, "enum": 20, "year_ref": 14, "reference": 18, "asset_ref": 24, "asset_ref_list": 28}


def load():
    def read(n):
        return yaml.safe_load((SCHEMA / n).read_text(encoding="utf-8"))
    dd, text = read("data_dictionary.yaml"), read("template_text.yaml")
    lead = next(o for o in read("legal_registry.yaml")["obligations"] if o["id"] == "R-REG-1-13")
    text["leadership"] = lead["summary_ar"].strip().removeprefix("الوظائف القيادية: ")
    return dd, text


class Builder:
    def __init__(self, dd, text):
        self.dd, self.text = dd, text
        self.fields = {f["field_id"]: {**dd["field_defaults"], **f} for f in dd["fields"]}
        self.sheets = {s["id"]: s for s in dd["sheets"]}
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.pos = {}    # field_id -> (اسم اللسان، حرف العمود، الصف أو None للجدول)
        self.lists = {}  # مفتاح القائمة -> القيم الظاهرة

    # ── مساعدات ──
    def tab(self, sid):
        return self.text["tabs"].get(sid, self.sheets[sid]["label_ar"])

    def rows(self, sid):
        return self.text["rows"].get(sid, DEFAULT_ROWS)

    def of(self, sid):
        return [f for f in self.fields.values() if f["sheet"] == sid]

    def level(self, f):
        # له قيمة افتراضية، أو يُملأ واحد من اثنين: لا يُلوَّن مطلوبًا وحده
        if f.get("default_from"):
            return "optional"
        return "conditional" if f.get("exactly_one_of") else f["requirement_level"]

    def options(self, f):
        """قاموس المفتاح ← الظاهر للحقول المغلقة، وإلا None."""
        if f["type"] == "yes_no":
            return self.dd["enums"]["yes_no"]
        if f.get("enum_values"):
            return {v: v for v in f["enum_values"]}
        if f["type"] == "enum":
            return self.dd["enums"][f["enum"]]

    def help(self, f):
        return self.text["help"].get(f["field_id"]) or f.get("warning_ar") or f.get("note_ar") or ""

    def list_name(self, key, values):
        self.lists.setdefault(key, list(values))
        return f"list_{key}"

    def source(self, f):
        """اسم النطاق الذي تُقرأ منه القائمة المنسدلة، وهل هو ملزم."""
        opt = self.options(f)
        if opt:
            key = "yes_no" if f["type"] == "yes_no" else f.get("enum") or f["field_id"]
            return self.list_name(key, opt.values()), True
        if f["type"] == "year_ref":
            return "keys_FY_ID", True
        if f.get("foreign_key"):
            return "keys_" + f["foreign_key"], True
        if f.get("suggest_from"):
            return "keys_" + f["suggest_from"], False
        return None, False

    def columns(self, f):
        """أعمدة الحقل في الجدول: القيمة ثم التقويم أو الحالة وسبب عدم الانطباق."""
        out = [(f["field_id"], "value")]
        if f["type"] == "date":
            out.append((f["field_id"] + "_CALENDAR", "calendar"))
        if f["status_column"]:
            out.append((f["field_id"] + "_STATUS", "status"))
            if "not_applicable" in f["allowed_statuses"]:
                out.append((f["field_id"] + "_NA_REASON", "na_reason"))
        return out

    # ── التخطيط: يُحسب قبل الكتابة لأن الشروط تشير بين الأوراق ──
    def layout(self):
        for sid, s in self.sheets.items():
            if s["layout"] == "form":
                r = FORM_FIRST
                for f in self.of(sid):
                    r += f["field_id"] in self.text["sections"]
                    self.pos[f["field_id"]] = (self.tab(sid), "D", r)
                    r += 1
            elif s["layout"] == "table":
                c = 2
                for f in self.of(sid):
                    self.pos[f["field_id"]] = (self.tab(sid), L(c), None)
                    c += len(self.columns(f))

    def ref(self, fid, row, tab):
        t, col, r = self.pos[fid]
        a = f"${col}${r}" if r else f"${col}{row}"
        return a if t == tab else f"'{t}'!{a}"

    def condition(self, f, row, tab):
        """شرط الإلزام من القاموس إلى صيغة Excel."""
        parts = []
        for p in f["condition"].split(" أو "):
            m = re.fullmatch(r"(\w+) (?:= (\w+)|مُدخل)", p)
            cell = self.ref(m[1], row, tab)
            parts.append(f'{cell}="{self.options(self.fields[m[1]])[m[2]]}"' if m[2] else f"LEN({cell})>0")
        return parts[0] if len(parts) == 1 else f"OR({','.join(parts)})"

    # ── خلية إدخال ──
    def style(self, c, f, kind):
        c.font, c.border, c.alignment = font(), BOX, WRAP
        if kind == "value" and f["type"] in (*NUMERIC, "date"):
            c.alignment = CENTER
        c.protection = Protection(locked=False)
        if kind == "value" and f["type"] in NUMERIC:
            c.number_format = {"integer": "#,##0", "currency": "#,##0.00"}.get(f["type"], "General")
        elif kind == "value" and f["type"] == "date":
            c.number_format = "yyyy-mm-dd"
        elif kind == "value" and f["type"] == "long_text":
            c.number_format = "General"
        else:
            c.number_format = "@"

    def validation(self, f, kind, cell):
        dv = DataValidation(allow_blank=True)
        strict = True
        if kind == "calendar":
            src = self.list_name("calendar", self.dd["enums"]["calendar"].values())
        elif kind == "status":
            st = self.dd["enums"]["data_status"]
            src = self.list_name("status_" + "_".join(x[0:3] for x in f["allowed_statuses"]),
                                 [st[x] for x in f["allowed_statuses"]])
        elif kind == "na_reason":
            return None
        else:
            src, strict = self.source(f)
        if src:
            dv.type, dv.formula1 = "list", "=" + src
            dv.errorTitle, dv.error = "اختر من القائمة", "هذه القيمة ليست في القائمة. اضغط السهم بجانب الخانة واختر."
        elif f["type"] in NUMERIC:
            lo, hi = f["allowed_range"] or (None, None)
            dv.type = "whole" if f["type"] == "integer" else "decimal"
            dv.operator, dv.formula1, dv.formula2 = "between", str(-10**12 if lo is None else lo), str(10**12 if hi is None else hi)
            rng = "" if lo is None else f" لا يقل عن {lo}" + (f" ولا يزيد على {hi}" if hi is not None else "")
            dv.errorTitle, dv.error = "رقم غير مقبول", f"اكتب رقمًا{' صحيحًا' if f['type'] == 'integer' else ''}{rng}، بلا كلمات."
        elif f["type"] == "date":
            dv.type = "custom"
            dv.formula1 = f'=OR(ISNUMBER({cell}),AND(LEN({cell})=10,MID({cell},5,1)="-",MID({cell},8,1)="-"))'
            dv.errorTitle, dv.error = "تاريخ غير مفهوم", "اكتب الميلادي تاريخًا، والهجري بهذا الشكل: 1447-08-18"
        h = self.help(f) if kind == "value" else ""
        if h:
            dv.promptTitle, dv.prompt, dv.showInputMessage = f["label_ar"][:32], h[:255], True
        if not (dv.type or h):
            return None
        dv.showErrorMessage = bool(dv.type) and strict
        return dv

    def add_rules(self, ws, f, rng, row, tab, row_used=None):
        """تلوين المطلوب الفارغ، وتظليل ما لا ينطبق."""
        cell = self.ref(f["field_id"], row, tab)
        blank = f"LEN({cell})=0"
        if f["status_column"]:
            blank += f",LEN({self.neighbour(f, row, 'status')})=0"
        level, used = self.level(f), f",{row_used}" if row_used else ""
        if f["requirement_level"] == "conditional":
            cond = self.condition(f, row, tab)
            ws.conditional_formatting.add(rng, FormulaRule([f"AND({blank},{cond}{used})"], fill=NEEDED, stopIfTrue=True))
            ws.conditional_formatting.add(rng, FormulaRule([f"AND({blank},NOT({cond}){used})"], fill=INACTIVE))
        elif f.get("exactly_one_of"):
            both = ",".join(f"LEN({self.ref(x, row, tab)})=0" for x in f["exactly_one_of"])
            ws.conditional_formatting.add(rng, FormulaRule([f"AND({both}{used})"], fill=NEEDED))
        elif level in ("regulatory", "operational"):
            ws.conditional_formatting.add(rng, FormulaRule([f"AND({blank}{used})"], fill=NEEDED))

    def neighbour(self, f, row, kind):
        t, col, r = self.pos[f["field_id"]]
        if r:
            return f"${ {'calendar': 'E', 'status': 'F', 'na_reason': 'G'}[kind] }${r}"
        i = [k for _, k in self.columns(f)].index(kind)
        return f"${L(column_index_from_string(col) + i)}{row}"

    def add_neighbour_rules(self, ws, f, rng, row, kind):
        t, col, r = self.pos[f["field_id"]]
        me = self.neighbour(f, row, kind)
        val = f"${col}${r}" if r else f"${col}{row}"
        if kind == "calendar":
            ws.conditional_formatting.add(rng, FormulaRule([f"AND(LEN({val})>0,LEN({me})=0)"], fill=NEEDED))
        if kind == "na_reason":
            na = self.dd["enums"]["data_status"]["not_applicable"]
            ws.conditional_formatting.add(rng, FormulaRule([f'AND({self.neighbour(f, row, "status")}="{na}",LEN({me})=0)'], fill=NEEDED))

    # ── الأوراق ──
    def sheet(self, sid):
        ws = self.wb.create_sheet(self.tab(sid))
        ws.sheet_view.rightToLeft = True
        ws.sheet_view.showGridLines = False
        role = self.sheets[sid].get("owner_role")
        ws.sheet_properties.tabColor = ROLE_TAB.get(role, BRAND)
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        return ws

    def protect(self, ws):
        # بلا كلمة مرور: الحماية من الخطأ لا من المستخدم
        p = ws.protection
        p.sheet, p.formatColumns, p.formatRows = True, False, False

    def id_row(self, ws, sid, ids):
        for i, x in enumerate(ids, 1):
            ws.cell(ID_ROW, i, f"__SHEET__:{sid}|{x}" if i == 1 else x)
        ws.row_dimensions[ID_ROW].hidden = True

    def header(self, ws, col, label, row=HEADER_ROW):
        c = ws.cell(row, col, label)
        c.font, c.fill, c.border = font(bold=True, color="FFFFFF"), fill(BRAND), BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)

    def form(self, sid):
        ws, tab = self.sheet(sid), self.tab(sid)
        fs = self.of(sid)
        self.id_row(ws, sid, self.dd["form_columns"])
        for i, h in enumerate(["المعرّف", "الإلزام", "الحقل", "الإجابة", "التقويم", "الحالة إن لم يوجد رقم", "سبب عدم الانطباق", "شرح"], 1):
            self.header(ws, i, h)
        for c, w in zip("ABCDEFGH", (4, 15, 42, 44, 13, 20, 26, 60)):
            ws.column_dimensions[c].width = w
        ws.column_dimensions["A"].hidden = True
        if not any(f["type"] == "date" for f in fs):
            ws.column_dimensions["E"].hidden = True
        if not any(f["status_column"] for f in fs):
            ws.column_dimensions["F"].hidden = True
        if not any("not_applicable" in f["allowed_statuses"] for f in fs):
            ws.column_dimensions["G"].hidden = True
        ws.row_dimensions[HEADER_ROW].height = 34
        for f in fs:
            r = self.pos[f["field_id"]][2]
            if f["field_id"] in self.text["sections"]:
                for i in range(2, 9):
                    ws.cell(r - 1, i).fill = fill("E3EEEA")
                c = ws.cell(r - 1, 2, self.text["sections"][f["field_id"]])
                c.font, c.alignment = font(bold=True, color=BRAND), Alignment(horizontal="right", vertical="center", readingOrder=2)
                ws.row_dimensions[r - 1].height = 26
            sym, name, _ = LEVELS[self.level(f)]
            ws.cell(r, 1, f["field_id"])
            for i, v in ((2, f"{sym} {name}"), (3, f["label_ar"]), (8, self.help(f))):
                c = ws.cell(r, i, v or None)
                c.font = font(color=MUTED, size=10) if i != 3 else font(bold=self.level(f) == "regulatory")
                c.alignment, c.border = WRAP, BOX
            v = ws.cell(r, 4)
            self.style(v, f, "value")
            if f.get("input") is False:
                b = self.tab("GOV43_09_BRANCHES")
                col = self.pos["BR_ID"][1]
                v.value = f"=COUNTA('{b}'!${col}${TABLE_FIRST}:${col}${TABLE_FIRST + self.rows('GOV43_09_BRANCHES') - 1})"
                v.protection, v.fill = Protection(locked=True), INACTIVE
            else:
                if f.get("default"):
                    v.value = f["default"]
                self.add_rules(ws, f, v.coordinate, r, tab)
                dv = self.validation(f, "value", v.coordinate)
                if dv:
                    ws.add_data_validation(dv)
                    dv.add(v.coordinate)
            for i, kind in ((5, "calendar"), (6, "status"), (7, "na_reason")):
                c = ws.cell(r, i)
                if kind in [k for _, k in self.columns(f)]:
                    self.style(c, f, kind)
                    self.add_neighbour_rules(ws, f, c.coordinate, r, kind)
                    dv = self.validation(f, kind, c.coordinate)
                    if dv:
                        ws.add_data_validation(dv)
                        dv.add(c.coordinate)
                else:
                    c.border, c.fill = BOX, fill("F7F9FA")
            chars = max(len(self.help(f)) / 62, len(f["label_ar"]) / 40)
            ws.row_dimensions[r].height = 60 if f["type"] == "long_text" else 24 + 17 * int(chars)
        ws.freeze_panes = "D3"
        self.protect(ws)

    def table(self, sid):
        ws, tab = self.sheet(sid), self.tab(sid)
        fs, n = self.of(sid), self.rows(sid)
        last = TABLE_FIRST + n - 1
        cols = [(f, i, k) for f in fs for i, k in self.columns(f)]
        self.id_row(ws, sid, ["_ROW"] + [i for _, i, _ in cols])
        self.header(ws, 1, "م")
        ws.column_dimensions["A"].width = 7
        ex, seen = self.text["examples"][sid], {"م"}
        end = L(len(cols) + 1)
        # عمود التعبئة المسبقة لا يجعل الصف مستخدمًا
        first_used = 3 if sid == "ROLE_MAP" else 2
        used = f"COUNTA(${L(first_used)}{TABLE_FIRST}:${end}{TABLE_FIRST})>0"
        if sid == "ROLE_MAP":
            used = f"LEN($B{TABLE_FIRST})>0"
        lines = 2
        for j, (f, cid, kind) in enumerate(cols, 2):
            col = L(j)
            label = {"value": f"{LEVELS[self.level(f)][0]} {f['label_ar']}", "calendar": f"تقويم {f['label_ar']}",
                     "status": f"حالة {f['label_ar']}", "na_reason": f"سبب عدم انطباق {f['label_ar']}"}[kind]
            assert label not in seen, (sid, label)
            seen.add(label)
            self.header(ws, j, label)
            w = WIDTH[f["type"]] if kind == "value" else {"calendar": 13, "status": 16, "na_reason": 24}[kind]
            ws.column_dimensions[col].width = w
            lines = max(lines, -(-len(label) // max(int(w * .8), 1)))
            # صف المثال
            v = None
            if f["field_id"] in ex:
                raw = ex[f["field_id"]]
                v = {"value": (self.options(f) or {}).get(raw, raw),
                     "calendar": self.dd["enums"]["calendar"]["gregorian"]}.get(kind)
            c = ws.cell(EXAMPLE_ROW, j, v)
            self.style(c, f, kind)
            c.font, c.fill, c.protection = font(italic=True, color=MUTED), fill("ECEFF1"), Protection(locked=True)
            # صفوف الإدخال
            for r in range(TABLE_FIRST, last + 1):
                self.style(ws.cell(r, j), f, kind)
            rng = f"{col}{TABLE_FIRST}:{col}{last}"
            if kind == "value":
                self.add_rules(ws, f, rng, TABLE_FIRST, tab, used)
            else:
                self.add_neighbour_rules(ws, f, rng, TABLE_FIRST, kind)
            dv = self.validation(f, kind, f"{col}{TABLE_FIRST}")
            if dv:
                ws.add_data_validation(dv)
                dv.add(rng)
        for r in range(EXAMPLE_ROW, last + 1):
            c = ws.cell(r, 1, "مثال" if r == EXAMPLE_ROW else r - TABLE_FIRST + 1)
            c.font, c.border, c.fill = font(color=MUTED, size=10), BOX, fill("ECEFF1" if r == EXAMPLE_ROW else "F7F9FA")
            c.alignment = Alignment(horizontal="center", vertical="center")
        if sid == "ROLE_MAP":
            for r, (k, name) in enumerate((x for x in self.dd["enums"]["roles"].items() if x[0] != "ANY"), TABLE_FIRST):
                ws.cell(r, 2, name)
        ws.row_dimensions[HEADER_ROW].height = 18 * min(lines, 5) + 8
        t = Table(displayName=f"tbl_{sid}", ref=f"A{HEADER_ROW}:{end}{last}")
        t.tableStyleInfo = TableStyleInfo(name=None, showRowStripes=False)
        ws.add_table(t)
        t._initialise_columns()
        for tc, cell in zip(t.tableColumns, ws[HEADER_ROW]):
            tc.name = cell.value
        t.autoFilter = None
        ws.freeze_panes = f"C{TABLE_FIRST}"
        self.protect(ws)

    def start(self):
        ws, T = self.sheet("START_HERE"), self.text["start_here"]
        self.id_row(ws, "START_HERE", ["_TEXT"])
        for c, w in zip("ABCDE", (3, 30, 26, 62, 26)):
            ws.column_dimensions[c].width = w
        r = 2

        def put(col, v, **k):
            c = ws.cell(r, col, v)
            c.font = font(**k)
            c.alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
            return c

        def title(v):
            nonlocal r
            r += 1
            put(2, v, bold=True, size=13, color=BRAND)
            ws.row_dimensions[r].height = 28
            r += 1

        put(2, T["title"], bold=True, size=24, color=BRAND)
        ws.row_dimensions[r].height = 42
        r += 1
        put(2, T["subtitle"], size=12, color=MUTED)
        r += 1
        title("كيف تعبئ الملف؟")
        for i, x in enumerate(T["steps"], 1):
            put(2, f"{i}. {x}")
            ws.row_dimensions[r].height = 21
            r += 1
        title("معنى الرموز")
        for sym, name, desc in LEVELS.values():
            put(2, f"{sym} {name}", bold=True)
            put(3, desc)
            ws.row_dimensions[r].height = 21
            r += 1
        for color, name, desc in ((NEEDED, "خانة صفراء", "مطلوبة ولم تُعبأ بعد"), (INACTIVE, "خانة رمادية", "غير مطلوبة الآن، أو مقفلة")):
            c = put(2, name, bold=True)
            c.fill, c.border = color, BOX
            put(3, desc)
            ws.row_dimensions[r].height = 21
            r += 1
        title("الأوراق ومن يعبئها")
        for i, h in enumerate(["الورقة (اضغط للانتقال)", "المسؤول", "ماذا تعبئ فيها", "التقدم"], 2):
            self.header(ws, i, h, r)
        r += 1
        roles = self.dd["enums"]["roles"]
        order = ["ORG_PROFILE", "ORG_FISCAL_YEARS", "EVIDENCE", "ROLE_MAP"]
        listed = [s for s in self.sheets.values() if s["layout"] in ("form", "table")]
        listed.sort(key=lambda s: (order.index(s["id"]) if s["id"] in order else 9, list(roles).index(s["owner_role"])))
        for s in listed:
            tab = self.tab(s["id"])
            c = put(2, tab, color="1F5C99", underline="single")
            c.hyperlink = f"#'{tab}'!{'D3' if s['layout'] == 'form' else 'B4'}"
            c.font = font(color="1F5C99", underline="single")
            put(3, roles[s["owner_role"]])
            put(4, self.text["purpose"][s["id"]])
            put(5, self.progress(s))
            for i in range(2, 6):
                ws.cell(r, i).border = BOX
                ws.cell(r, i).alignment = WRAP
            ws.row_dimensions[r].height = 24 if len(self.text["purpose"][s["id"]]) < 58 else 40
            r += 1
        for sec in T["sections"]:
            title(sec["title"])
            for x in sec["lines"]:
                x = self.text["leadership"] if x == "__LEADERSHIP__" else x
                for y in re.split(r"(?<=\.) (?=\S)", x) if len(x) > 130 else [x]:
                    put(2, y)
                    ws.row_dimensions[r].height = 21
                    r += 1
        r += 1
        put(2, f"إصدار القالب {self.dd['template_version']}", size=9, color=MUTED)
        self.protect(ws)

    def progress(self, s):
        """عدّاد حي: المطلوب الفارغ في النموذج، وعدد الصفوف في الجدول."""
        tab = self.tab(s["id"])
        if s["layout"] == "table":
            key = self.of(s["id"])[1 if s["id"] == "ROLE_MAP" else 0]
            col = self.pos[key["field_id"]][1]
            rng = f"'{tab}'!${col}${TABLE_FIRST}:${col}${TABLE_FIRST + self.rows(s['id']) - 1}"
            if key.get("exactly_one_of"):
                rng = rng.replace(f"${col}$", "$C$").replace(f"$C${TABLE_FIRST}:", f"$B${TABLE_FIRST}:")
                n = f"SUMPRODUCT(--(MMULT(--(LEN({rng})>0),{{1;1}})>0))"
            else:
                n = f"COUNTA({rng})"
            return f'=IF({n}=0,"فارغة","صفوف: "&{n})'
        terms = []
        for f in self.of(s["id"]):
            if f.get("input") is False or f["requirement_level"] == "optional":
                continue
            _, col, r = self.pos[f["field_id"]]
            a = f"'{tab}'!$D${r}"
            t = [f"LEN({a})=0"]
            if f["status_column"]:
                t.append(f"LEN('{tab}'!$F${r})=0")
            if f["requirement_level"] == "conditional":
                t.append(self.condition(f, r, None))
            terms.append(f"AND({','.join(t)})")
        if not terms:
            return "اختيارية"
        n = "+".join(terms)
        return f'=IF({n}=0,"لا مطلوب فارغ","مطلوب فارغ: "&({n}))'

    def system(self):
        ws = self.wb.create_sheet("SYSTEM")
        meta = {"SYS_TEMPLATE_VERSION": self.dd["template_version"], "SYS_SCHEMA_VERSION": self.dd["schema_version"],
                "ID_ROW": ID_ROW, "HEADER_ROW": HEADER_ROW, "FORM_FIRST_ROW": FORM_FIRST,
                "TABLE_EXAMPLE_ROW": EXAMPLE_ROW, "TABLE_FIRST_ROW": TABLE_FIRST}
        ws["A1"], ws["B1"] = "__SHEET__:SYSTEM|key", "value"
        for r, (k, v) in enumerate(meta.items(), 2):
            ws.cell(r, 1, k)
            ws.cell(r, 2, str(v))
        for j, (k, vals) in enumerate(sorted(self.lists.items()), 4):
            ws.cell(1, j, "list_" + k)
            for i, v in enumerate(vals, 2):
                ws.cell(i, j, v)
            self.name(f"list_{k}", f"SYSTEM!${L(j)}$2:${L(j)}${len(vals) + 1}")
        ws.sheet_state = "veryHidden"
        ws.protection.sheet = True

    def name(self, n, ref):
        self.wb.defined_names[n] = DefinedName(n, attr_text=ref)

    def key_names(self):
        keys = {f["foreign_key"] for f in self.fields.values() if f.get("foreign_key")}
        keys |= {f["suggest_from"] for f in self.fields.values() if f.get("suggest_from")} | {"FY_ID"}
        for k in sorted(keys):
            tab, col, _ = self.pos[k]
            a = f"'{tab}'!${col}${TABLE_FIRST}"
            rng = f"{a}:${col}${TABLE_FIRST + self.rows(self.fields[k]['sheet']) - 1}"
            self.name("keys_" + k, f"{a}:INDEX({rng},MAX(1,COUNTA({rng})))")

    def build(self):
        self.layout()
        for sid, s in self.sheets.items():
            {"start_here": lambda _: self.start(), "form": self.form, "table": self.table, "system": lambda _: self.system()}[s["layout"]](sid)
        self.key_names()
        p = self.wb.properties
        p.creator, p.title = "Hasad", "قالب حصاد"
        p.created = p.modified = datetime.datetime(2026, 1, 1)
        self.wb.active = 0
        return self.wb


def build():
    return Builder(*load())


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    a = argparse.ArgumentParser()
    a.add_argument("--out", type=Path, default=OUT)
    out = a.parse_args().out
    out.parent.mkdir(parents=True, exist_ok=True)
    b = build()
    b.build().save(out)
    print(f"{out}: {len(b.wb.sheetnames)} ورقة، {len(b.fields)} حقلًا")
