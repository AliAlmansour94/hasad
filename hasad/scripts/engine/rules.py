"""دوال القواعد. كل دالة مسجلة باسمها في rules.yaml (check)، ولا eval.

كل دالة تعيد Inst لكل موضع فُحص. نتيجة القاعدة: fail ثم not_evaluable ثم pass ثم not_applicable.
دالة لا تعيد شيئًا = pass.
"""
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal
from pathlib import PurePosixPath

from . import values as V

CHECKS = {}
ZERO = Decimal(0)
SEARCHED = ("text", "long_text")


@dataclass
class Inst:
    result: str
    cells: list = field(default_factory=list)   # [(معرّف الورقة، الخلية)]
    ctx: dict = field(default_factory=dict)
    reason: str = None
    kind: str = None          # missing = بيان ناقص
    severity: str = None
    fids: list = field(default_factory=list)
    calc: dict = None         # للتتبع (lineage)


def check(fn):
    CHECKS[fn.__name__] = fn
    return fn


def fail(cells=(), **k):
    known = {x: k.pop(x) for x in ("kind", "severity", "fids", "calc", "reason_ne") if x in k}
    known.pop("reason_ne", None)
    return Inst("fail", list(cells), k, **known)


def ok(calc=None):
    return Inst("pass", calc=calc)


def na(reason):
    return Inst("not_applicable", reason=reason)


def ne(reason, cells=(), fids=()):
    return Inst("not_evaluable", list(cells), reason=reason, fids=list(fids))


def at(*cells):
    return [(c.sheet, c.coord) for c in cells if c is not None]


class NotReady(Exception):
    """قيمة داخلة في الحساب غير متاحة."""
    def __init__(self, cell, why):
        self.cell, self.why = cell, why


class Ctx:
    """ما تحتاجه الدوال: البيانات والقاموس والإعدادات."""
    def __init__(self, data, schema, settings, assets=None, review=None):
        self.d, self.s, self.settings = data, schema, settings
        self.assets, self.review = assets, review
        self.F, self.form, self.T = schema.fields, data.form, data.tables

    def label(self, fid):
        return self.F[fid]["label_ar"].removeprefix("أو ")

    def v(self, fid):
        return self.form[fid].value

    def blank(self, c):
        """فارغ وبلا حالة تشرح الفراغ."""
        return c.blank and not c.status

    def cond(self, f, row=None):
        """هل تحقق شرط إلزام الحقل؟"""
        if not f.get("condition"):
            return True
        for fid, want in self.s.parse_condition(f["condition"]):
            c = row.cells.get(fid) if row else None
            c = c or self.form.get(fid)
            if c is None:
                raise KeyError(fid)
            if (want is None and not c.blank) or (want is not None and c.value == want):
                return True
        return False

    def level(self, f, row=None):
        lv = f["requirement_level"]
        return ("conditional_active" if self.cond(f, row) else "conditional_inactive") if lv == "conditional" else lv

    def num(self, c, blank_ok=False):
        """قيمة للحساب، أو None لغير المنطبق بسبب موثق، أو NotReady (٤.٣.١)."""
        st = self.s.enums["data_status"]
        if c.state == "rejected":
            raise NotReady(c, "قيمتها غير مقبولة")
        if c.ok:
            if c.status == "under_review":
                raise NotReady(c, "قيد التحقق")
            return c.value
        if c.status == "zero":
            return ZERO
        if c.status == "not_applicable" and c.na_reason:
            return None
        if c.status in ("unavailable", "not_measured", "under_review"):
            raise NotReady(c, st[c.status])
        if c.status == "not_applicable":
            raise NotReady(c, "غير منطبق بلا سبب")
        raise NotReady(c, "فارغة")

    def why(self, e):
        return ne(f"«{self.label(e.cell.fid)}»: {e.why}", at(e.cell), [e.cell.fid])

    def shown(self, c):
        """قيمة تصلح للعرض في الرسالة: لا أسماء ولا نص حر ولا ما يشبه بيانات شخص."""
        f = self.F[c.fid]
        v = c.value
        if v is None:
            return "القيمة"
        if f["type"] in ("person_name", "long_text") or f["classification"].startswith("personal"):
            return "الاسم" if f["type"] == "person_name" else "القيمة"
        if isinstance(v, Decimal):
            return V.fmt(v)
        if isinstance(v, date):
            return v.isoformat()
        opt = self.s.options(f)
        if opt:
            return opt[v]
        return "القيمة" if V.has_contact(v) or V.has_id(v) else v[:60]

    def keys(self, fid):
        return {r.v(fid) for r in self.T[self.F[fid]["sheet"]] if r[fid].ok}

    def years(self):
        """السنوات المالية مرتبة، المكتملة التواريخ فقط."""
        rows = [r for r in self.T["ORG_FISCAL_YEARS"] if r["FY_ID"].ok and r["FY_START"].ok and r["FY_END"].ok]
        return sorted(rows, key=lambda r: (r.v("FY_START"), r.v("FY_END"), r.n))

    def report_year(self):
        y = self.v("ORG_REPORT_YEAR")
        return next((r for r in self.years() if r.v("FY_ID") == y), None)

    def previous_year(self):
        ys, cur = self.years(), self.report_year()
        return ys[ys.index(cur) - 1] if cur is not None and ys.index(cur) else None

    def hist(self, fy):
        if fy is None:
            return None
        return next((r for r in self.T["FIN_HIST"] if r.v("FIN_HIST_YEAR") == fy.v("FY_ID")), None)

    def tol(self, *fids):
        return max(Decimal(str(self.F[f]["precision"] or 0)) / 2 for f in fids)

    def every(self, fid):
        """[(الصف أو None، الخلية)] لكل ظهور للحقل."""
        f = self.F[fid]
        if self.s.sheets[f["sheet"]]["layout"] == "form":
            return [(None, self.form[fid])]
        return [(r, r[fid]) for r in self.T[f["sheet"]]]


def calc(fn, inputs, **out):
    return {"function": fn, "inputs": [{"field": c.fid, "sheet": c.sheet, "cell": c.coord, "value": c.value if c.value is not None else c.status} for c in inputs], **out}


# ═══ STR ═══
def from_issues(*names):
    """قواعد تُكتشف أثناء القراءة."""
    def fn(x, rule):
        for cells, ctx in x.d.issues.get(rule["rule_id"], []):
            yield fail(cells, **ctx)
    for n in names:
        CHECKS[n] = fn


from_issues("file_limits", "template_version_known", "template_structure", "external_content", "no_merged_cells", "hidden_data",
            "number_as_text", "date_parseable", "whitespace_only", "type_and_range", "not_encrypted", "template_version_current", "calendar_valid")


@check
def supported_legal_form(x, rule):
    if x.d.issues.get("STR-016"):
        yield fail(at(x.form.get("ORG_LEGAL_FORM")))
    elif not x.form["ORG_LEGAL_FORM"].ok:
        yield ne("لم يُحدد الشكل النظامي", at(x.form["ORG_LEGAL_FORM"]), ["ORG_LEGAL_FORM"])


@check
def no_formula(x, rule):
    for cells, ctx in x.d.issues.get("STR-005", []):
        f = x.F[ctx["fid"]]
        row = next((r for r in x.T.get(f["sheet"], []) if r.n == ctx["row"]), None)
        yield fail(cells, severity=rule["params"]["severity_map"][x.level(f, row)], fids=[f["field_id"]])


@check
def duplicate_rows(x, rule):
    for sid, rows in x.T.items():
        seen = {}
        for r in rows:
            k = tuple((c.value, c.status, c.state) for c in r.cells.values())
            if k in seen:
                yield fail(at(next(iter(r.cells.values()))), row=r.n)
            seen[k] = r


def covered(x):
    """حقول تفحص فراغها قاعدة أخرى باسمها."""
    out = set()
    for r in x.s.rules.values():
        if r["check"] == "fields_present":
            out |= set(r["params"]["fields"])
    for fid, f in x.F.items():
        rules = f.get("related_rules", [])
        if f.get("foreign_key") == "EVIDENCE_ID" or f.get("exactly_one_of") or f.get("default_from"):
            out.add(fid)
        elif f["status_column"] and f["sheet"].startswith(("BEN_", "FIN_")):
            out.add(fid)
        elif f["legal_ref"] == "R-GOV-43" or any(q.startswith(("GOV43", "REP-")) for q in rules) and f["requirement_level"] != "operational":
            out.add(fid)
    return out | {"BEN_ALT_DEFINITION_TEXT", "FIN_AUDIT_RESERVATION"}


@check
def required_present(x, rule):
    skip = covered(x)
    for fid, f in x.F.items():
        if f["sheet"] == "SYSTEM" or f.get("input") is False:
            continue
        for row, c in x.every(fid):
            if c.status == "not_applicable" and not c.na_reason:
                yield fail([(c.sheet, c.status_coord)], field=f"سبب عدم انطباق {x.label(fid)}", kind="missing", fids=[fid])
            if fid not in skip and x.blank(c) and x.level(f, row) in rule["params"]["levels"]:
                yield fail(at(c), field=x.label(fid), kind="missing", fids=[fid])


@check
def references_and_keys(x, rule):
    for fid, f in x.F.items():
        target = "FY_ID" if f["type"] == "year_ref" else f.get("foreign_key")
        if not target:
            continue
        keys = x.keys(target)
        for _, c in x.every(fid):
            if c.ok and c.value not in keys:
                yield fail(at(c), value=x.shown(c), reason=f"غير موجود في ورقة «{x.s.tab(x.F[target]['sheet'])}»", fids=[fid])
    own = {s for r in x.s.rules.values() if r["check"] == "unique_key" for s in r["params"]["keys"]}
    for sid, rows in x.T.items():
        ks = [f["field_id"] for f in x.s.by_sheet[sid] if f.get("key")]
        if sid in own or not ks:
            continue
        for r, first in repeats(rows, ks):
            c = next(r[k] for k in ks if r[k].ok)
            yield fail(at(c), value=x.shown(c), reason=f"مكرر، وسبق في الصف {first.n}", fids=ks)


def repeats(rows, keys):
    seen = {}
    for r in rows:
        k = tuple(V.clean(r.v(q)) if isinstance(r.v(q), str) else r.v(q) for q in keys)
        if all(q is None for q in k):
            continue
        if k in seen:
            yield r, seen[k]
        else:
            seen[k] = r


@check
def exclusive_fields(x, rule):
    for f in x.F.values():
        pair = f.get("exactly_one_of") or ([f["field_id"], f["exclusive_with"]] if f.get("exclusive_with") else None)
        if not pair or pair[0] != f["field_id"] and pair[1] != f["field_id"] or f["field_id"] != min(pair):
            continue
        for r in x.T[f["sheet"]]:
            n = sum(not r[p].blank for p in pair)
            names = " و".join(f"«{x.label(p)}»" for p in pair)
            if n > 1:
                yield fail(at(*(r[p] for p in pair)), row=r.n, reason=f"{names} مملوءتان معًا", fids=pair)
            elif n == 0 and f.get("exactly_one_of"):
                yield fail(at(*(r[p] for p in pair)), row=r.n, reason=f"{names} فارغتان", kind="missing", fids=pair)


# ═══ مشتركة ═══
@check
def fields_present(x, rule):
    if rule["rule_id"] == "FIN-009" and x.v("FIN_STATEMENT_STATUS") != "audited":
        return (yield na("القوائم غير مدققة"))
    for fid in rule["params"]["fields"]:
        f = x.F[fid]
        for row, c in x.every(fid):
            if x.blank(c) and not f.get("default_from") and x.cond(f, row) and x.level(f, row) != "optional":
                item = x.shown(row["FIN_ITEM_NAME"]) if row and "FIN_ITEM_NAME" in row.cells else "القوائم المالية"
                yield fail(at(c), field=x.label(fid), item=item, kind="missing", fids=[fid])


@check
def conditional_present(x, rule):
    f = x.F[rule["params"]["field"]]
    if not x.cond(f):
        return (yield na("الشرط غير متحقق"))
    c = x.form[f["field_id"]]
    if c.blank:
        yield fail(at(c), kind="missing", fids=[f["field_id"]])


@check
def blank_not_zero(x, rule):
    for fid, f in x.F.items():
        if f["status_column"] and f["sheet"].startswith(rule["params"]["domain"] + "_") and f["requirement_level"] != "optional":
            for _, c in x.every(fid):
                if x.blank(c):
                    yield fail(at(c), field=x.label(fid), kind="missing", fids=[fid])


@check
def unique_key(x, rule):
    done = set()
    for sid, groups in rule["params"]["keys"].items():
        for ks in groups:
            rows = [r for r in x.T[sid]]
            for r, _ in repeats(rows, ks):
                if len(ks) == 2 and not r[ks[1]].ok or (sid, r.n) in done:
                    continue
                done.add((sid, r.n))
                name = ks[-1] if sid != "FIN_ITEMS" else "FIN_ITEM_NAME"
                yield fail(at(r[ks[-1]] if sid != "FIN_ITEMS" else r["FIN_ITEM_ID"]), value=x.shown(r[name]), item=x.shown(r[name]), fids=ks)


@check
def linear_equals(x, rule):
    p = rule["params"]
    if rule["rule_id"] == "FIN-005" and x.v("FIN_NET_BASIS_ALLOWS") != "yes":
        c = x.form["FIN_NET_BASIS_ALLOWS"]
        return (yield na("أساس العرض لا يسمح بالمقارنة") if c.ok else ne("لم يُجب عن أساس العرض", at(c), [c.fid]))
    left, plus, minus = x.form[p["left"]], [x.form[f] for f in p["plus"]], [x.form[f] for f in p["minus"]]
    used = [left, *plus, *minus]
    try:
        value = x.num(left)
        expected = sum((x.num(c) or ZERO for c in plus), ZERO) - sum((x.num(c) or ZERO for c in minus), ZERO)
    except NotReady as e:
        return (yield x.why(e))
    diff = value - expected
    k = calc("linear_equals", used, expected=expected, diff=diff)
    if abs(diff) <= x.tol(*(c.fid for c in used)):
        yield ok(k)
    else:
        yield fail(at(*used), value=V.fmt(value), expected=V.fmt(expected), diff=V.fmt(abs(diff)), calc=k, fids=[c.fid for c in used])


# ═══ BEN ═══
@check
def sum_equals(x, rule):
    total, parts = x.form[rule["params"]["total"]], [x.form[f] for f in rule["params"]["parts"]]
    try:
        t, s = x.num(total), sum((x.num(c) or ZERO for c in parts), ZERO)
    except NotReady as e:
        return (yield x.why(e))
    k = calc("sum_equals", [total, *parts], sum=s, diff=t - s)
    yield ok(k) if t == s else fail(at(total, *parts), total=V.fmt(t), sum=V.fmt(s), diff=V.fmt(abs(t - s)), calc=k, fids=[total.fid, *(c.fid for c in parts)])


def category_groups(x):
    """[(الاسم، الصفوف، شاملة، متبادلة)]، والمجموعة غير المتسقة أو الناقصة بـ None."""
    out = {}
    for r in x.T["BEN_CATEGORIES"]:
        if r["CAT_GROUP"].ok:
            out.setdefault(r.v("CAT_GROUP"), []).append(r)
    for name, rows in out.items():
        flags = [{r.v(k) for r in rows} for k in ("CAT_IS_EXHAUSTIVE", "CAT_IS_EXCLUSIVE")]
        yield name, rows, *(next(iter(f)) if len(f) == 1 else None for f in flags)


@check
def category_group_sum(x, rule):
    mode, n = rule["params"]["mode"], 0
    want = "yes" if mode == "equals" else "no"
    total = x.form["BEN_UNIQUE_TOTAL"]
    for name, rows, exh, exc in category_groups(x):
        if exh is None or exc is None:
            n += 1
            yield ne(f"تصنيف «{name}»: إجابتا «شاملة» و«متبادلة» ناقصتان أو مختلفتان", at(rows[0]["CAT_IS_EXHAUSTIVE"], rows[0]["CAT_IS_EXCLUSIVE"]))
        if (exh, exc) != (want, "yes"):
            continue
        n += 1
        cells = [r["CAT_COUNT"] for r in rows]
        try:
            t, s = x.num(total), sum((x.num(c) or ZERO for c in cells), ZERO)
        except NotReady as e:
            yield x.why(e)
            continue
        k = calc("category_group_sum", [total, *cells], sum=s, diff=t - s)
        good = s == t if mode == "equals" else s <= t
        yield ok(k) if good else fail(at(*cells), group=name, total=V.fmt(t), sum=V.fmt(s), diff=V.fmt(abs(t - s)), calc=k, fids=["CAT_COUNT", total.fid])
    if not n:
        yield na("لا يوجد تصنيف من هذا النوع")


def compare_each(x, items):
    """كل عنصر منفردًا لا يتجاوز الإجمالي."""
    total = x.form["BEN_UNIQUE_TOTAL"]
    for c, name, key in items:
        try:
            v, t = x.num(c), x.num(total)
        except NotReady as e:
            yield x.why(e)
            continue
        k = calc("at_most_total", [c, total], diff=t - (v or ZERO))
        yield ok(k) if v is None or v <= t else fail(at(c), **{key: name}, value=V.fmt(v), total=V.fmt(t), calc=k, fids=[c.fid, total.fid])


@check
def category_each_at_most(x, rule):
    items = [(r["CAT_COUNT"], x.shown(r["CAT_NAME"]), "category") for _, rows, _, exc in category_groups(x) if exc == "no" for r in rows]
    yield from compare_each(x, items) if items else [na("لا يوجد تصنيف متداخل")]


@check
def program_at_most_total(x, rule):
    fy, same = x.report_year(), rule["rule_id"] == "BEN-006"
    items = []
    for r in x.T["BEN_PROGRAMS"]:
        d = r.v("PRG_SAME_DEFINITION")
        s, e = r.v("PRG_PERIOD_START"), r.v("PRG_PERIOD_END")
        if d is None or fy is None or s is None or e is None:
            if same:
                yield ne(f"«{x.shown(r['PRG_NAME'])}»: التعريف أو الفترة ناقصة", at(r["PRG_SAME_DEFINITION"], r["PRG_PERIOD_START"], r["PRG_PERIOD_END"]))
            continue
        if (d == "yes" and (s, e) == (fy.v("FY_START"), fy.v("FY_END"))) == same:
            items.append((r["PRG_UNIQUE"], x.shown(r["PRG_NAME"]), "program"))
    yield from compare_each(x, items) if items else [na("لا يوجد برنامج بهذه الحالة")]


@check
def non_negative_integer(x, rule):
    for fid in rule["params"]["fields"]:
        for _, c in x.every(fid):
            if c.state == "rejected" and c.raw is not None and (c.number is None or c.number < 0 or c.number != c.number.to_integral_value()):
                yield fail(at(c), field=x.label(fid), value=V.fmt(c.number) if c.number is not None else "نص", fids=[fid])


# ═══ FIN ═══
@check
def numeric_value(x, rule):
    for fid in rule["params"]["fields"]:
        for _, c in x.every(fid):
            if c.state == "rejected" and c.raw is not None and c.number is None:
                yield fail(at(c), field=x.label(fid), fids=[fid])


def scope_key(r):
    return tuple(r.v(k) for k in ("FIN_ITEM_YEAR", "FIN_ITEM_SCOPE", "FIN_ITEM_BRANCH_ID", "FIN_ITEM_PROGRAM_ID"))


@check
def hierarchy_sum(x, rule):
    items, groups = x.T["FIN_ITEMS"], []
    for fid, name in x.s.enums["fin_form_totals"].items():
        kids = [r for r in items if r.v("FIN_ITEM_PARENT_TOTAL") == fid and r.v("FIN_ITEM_YEAR") == x.v("FIN_YEAR")]
        for r in kids:
            if r.v("FIN_ITEM_SCOPE") not in ("whole", None):
                yield ne(f"البند «{x.shown(r['FIN_ITEM_NAME'])}» مربوط بإجمالي الجمعية ونطاقه فرع أو برنامج", at(r["FIN_ITEM_PARENT_TOTAL"], r["FIN_ITEM_SCOPE"]))
        kids = [r for r in kids if r.v("FIN_ITEM_SCOPE") == "whole"]
        if kids:
            groups.append((x.form[fid], name, kids))
    for p in items:
        kids = [r for r in items if r is not p and p["FIN_ITEM_ID"].ok and r.v("FIN_ITEM_PARENT_ITEM") == p.v("FIN_ITEM_ID") and scope_key(r) == scope_key(p)]
        if kids:
            groups.append((p["FIN_ITEM_VALUE"], x.shown(p["FIN_ITEM_NAME"]), kids))
    for total, name, kids in groups:
        cells = [r["FIN_ITEM_VALUE"] for r in kids]
        try:
            t, s = x.num(total), sum((x.num(c) or ZERO for c in cells), ZERO)
        except NotReady as e:
            yield x.why(e)
            continue
        if t is None:
            continue
        k = calc("hierarchy_sum", [total, *cells], sum=s, diff=t - s)
        yield ok(k) if abs(t - s) <= x.tol("FIN_ITEM_VALUE") else fail(
            at(total, *cells), total_name=name, total=V.fmt(t), sum=V.fmt(s), diff=V.fmt(abs(t - s)), calc=k, fids=[total.fid, "FIN_ITEM_VALUE"])
    if not groups:
        yield na("لا بنود مربوطة بإجمالي")


HIST = {"FIN_REV_TOTAL": "FIN_HIST_REVENUE", "FIN_EXP_TOTAL": "FIN_HIST_EXPENSES", "FIN_NET_RESULT": "FIN_HIST_NET_RESULT"}


@check
def material_variance_explained(x, rule):
    pct, floor = x.settings["materiality_threshold_pct"], x.settings["materiality_threshold_abs"]
    now, prev = x.report_year(), x.previous_year()
    if now is not None and prev is None:
        return (yield na("لا توجد سنة سابقة"))
    if pct is None:
        return (yield ne("لم تُحدد نسبة الفرق الجوهري في إعدادات الفحص"))
    a, b = x.hist(now), x.hist(prev)
    pairs = []
    if a and b:
        pairs = [(a[h], b[h], x.label(t), "FIN_VAR_TOTAL", t) for t, h in HIST.items()]
    else:
        yield ne("نتائج السنة الحالية أو السابقة غير موجودة")
    if now is not None:
        old = {(r.v("FIN_ITEM_ID"), *scope_key(r)[1:]): r for r in x.T["FIN_ITEMS"] if r.v("FIN_ITEM_YEAR") == prev.v("FY_ID")}
        for r in x.T["FIN_ITEMS"]:
            q = old.get((r.v("FIN_ITEM_ID"), *scope_key(r)[1:]))
            if q and r.v("FIN_ITEM_YEAR") == now.v("FY_ID"):
                pairs.append((r["FIN_ITEM_VALUE"], q["FIN_ITEM_VALUE"], x.shown(r["FIN_ITEM_NAME"]), "FIN_VAR_ITEM_ID", r.v("FIN_ITEM_ID")))
    for c, p, name, col, key in pairs:
        try:
            cv, pv = x.num(c), x.num(p)
        except NotReady as e:
            yield x.why(e)
            continue
        if cv is None or pv is None or cv == pv:
            continue
        if pv == 0:
            told = any(r.v(col) == key and r["FIN_VAR_EXPLANATION"].ok for r in x.T["FIN_VARIANCE"])
            if not told:
                yield ne(f"«{name}» كان صفرًا في السنة السابقة، فالنسبة غير قابلة للحساب", at(c, p))
            continue
        share = abs(cv - pv) / abs(pv) * 100
        k = calc("variance_pct", [c, p], diff=cv - pv, pct=share)
        if share < Decimal(str(pct)) or (floor is not None and abs(cv - pv) < Decimal(str(floor))):
            yield ok(k)
        elif x.v("GOV43_11_EXISTS") != "no" and any(r.v(col) == key and r["FIN_VAR_EXPLANATION"].ok for r in x.T["FIN_VARIANCE"]):
            yield ok(k)
        else:
            yield fail(at(c, p), item=name, pct=V.fmt(round(share, 1).normalize()), calc=k, fids=[c.fid])


@check
def history_years(x, rule):
    now = x.report_year()
    if now is None:
        return (yield ne("سنة التقرير غير محددة أو تواريخها ناقصة", at(x.form["ORG_REPORT_YEAR"])))
    ended = [r.v("FY_ID") for r in x.years() if r.v("FY_END") <= now.v("FY_END")][-rule["params"]["max_years"]:]
    have = x.keys("FIN_HIST_YEAR")
    missing = [y for y in ended if y not in have]
    if missing:
        yield fail([("FIN_HIST", "B4")], found=str(len(ended) - len(missing)), required=str(len(ended)), missing="، ".join(missing), kind="missing", fids=["FIN_HIST_YEAR"])


@check
def audit_opinion_explicit(x, rule):
    if x.v("FIN_STATEMENT_STATUS") != "audited":
        return (yield na("القوائم غير مدققة"))
    o, r = x.form["FIN_AUDIT_OPINION"], x.form["FIN_AUDIT_RESERVATION"]
    must = "yes" if o.value in rule["params"]["requires_reservation"] else "no"
    if not o.ok or o.value == "unavailable" or r.value != must:
        yield fail(at(o, r), opinion=x.shown(o) if o.ok else "غير محدد", kind="missing" if o.blank or r.blank else None, fids=[o.fid, r.fid])


@check
def evidence_type_matches(x, rule):
    if x.v("FIN_STATEMENT_STATUS") != "audited":
        return (yield na("القوائم غير مدققة"))
    kinds = {r.v("EVIDENCE_ID"): r.v("EVIDENCE_TYPE") for r in x.T["EVIDENCE"]}
    for fid, want in rule["params"]["map"].items():
        c = x.form[fid]
        if not c.ok or kinds.get(c.value) != want:
            yield fail(at(c), field=x.label(fid), kind="missing" if c.blank else None, fids=[fid])


@check
def unaudited_data(x, rule):
    for fid in rule["params"]["fields"]:
        cells = [c for _, c in x.every(fid) if c.ok and c.value != "audited"]
        if cells:
            yield fail(at(*cells), field=f"{x.label(fid)} في ورقة «{x.s.tab(x.F[fid]['sheet'])}»", fids=[fid])


@check
def fiscal_years_consistent(x, rule):
    p, rows = rule["params"], x.T["ORG_FISCAL_YEARS"]
    lic, ys = x.form["ORG_LICENSE_DATE"], x.years()
    if not rows:
        return (yield fail([("ORG_FISCAL_YEARS", "B4")], reason="لم تُدخل أي سنة", kind="missing"))
    if len(ys) < len(rows):
        bad = next(r for r in rows if r not in ys)
        yield ne("سنة تاريخها ناقص أو غير مقبول", at(bad["FY_START"], bad["FY_END"]))
    checked = False
    for i, r in enumerate(ys):
        s, e, name, loc = r.v("FY_START"), r.v("FY_END"), r.v("FY_ID"), at(r["FY_START"], r["FY_END"])
        if e <= s:
            yield fail(loc, reason=f"نهاية سنة {name} قبل بدايتها")
            continue
        if i:
            checked = True
            gap = (s - ys[i - 1].v("FY_END")).days
            if gap != 1:
                yield fail(loc, reason=f"{'فجوة' if gap > 1 else 'تداخل'} بين سنة {ys[i - 1].v('FY_ID')} وسنة {name}")
        if r.v("FY_TYPE") == "regular":
            checked = True
            if e != V.day_before(V.add_months(s, p["regular_months"])):
                yield fail(loc, reason=f"سنة {name} «عادية» وليست اثني عشر شهرًا")
        elif r.v("FY_TYPE") == "transitional":
            checked = True
            if r.v("FY_BASIS") != "change_decision" or not r["FY_BASIS_REF"].ok:
                yield fail(at(r["FY_BASIS"], r["FY_BASIS_REF"]), reason=f"سنة {name} «انتقالية» بلا قرار تغيير أو مرجعه", kind="missing")
        elif r.v("FY_TYPE") == "first" and i:
            yield fail(at(r["FY_TYPE"]), reason=f"سنة {name} «أولى» وقبلها سنة أخرى")
    if len(rows) >= 5 or not ys:
        return
    if not lic.ok:
        yield ne("تاريخ الترخيص ناقص", at(lic), [lic.fid])
        return
    first = ys[0]
    if (first.v("FY_START") - lic.value) > timedelta(days=366):
        yield fail(at(first["FY_START"], lic), reason="السنوات أقل من خمس، وبين الترخيص وأول سنة مدخلة أكثر من سنة")
    if lic.value < date.fromisoformat(p["first_year_rule_from"]):
        if not checked:
            yield na("القاعدة التي كانت نافذة وقت الترخيص غير متحقق منها")
        return
    end = date(lic.value.year, 12, 31)
    if V.add_months(lic.value, p["min_first_year_months"]) > end + timedelta(days=1):
        end = date(lic.value.year + 1, 12, 31)
    if (first.v("FY_START"), first.v("FY_END")) != (lic.value, end):
        yield fail(at(first["FY_START"], first["FY_END"]), reason=f"السنة الأولى تبدأ من تاريخ الترخيص وتنتهي في {end.isoformat()}")


# ═══ GOV43 ═══
def incomplete(x, rows, extra=()):
    """حقول الإفصاح الناقصة في صفوف."""
    for r in rows:
        for fid, c in r.cells.items():
            f = x.F[fid]
            if fid not in extra and (f["legal_ref"] != "R-GOV-43" or f.get("foreign_key") == "EVIDENCE_ID" or f.get("exactly_one_of")):
                continue
            if x.level(f, r) in ("regulatory", "conditional_active") or fid in extra:
                if c.state == "rejected":
                    yield ne(f"«{x.label(fid)}»: قيمة غير مقبولة", at(c), [fid])
                elif c.blank and c.status != "zero":
                    yield miss(x, c)


def miss(x, c, why=None):
    return fail(at(c), reason=why or f"«{x.label(c.fid)}» فارغ", kind="missing", fids=[c.fid])


def empty(x, sid, why):
    f = x.s.by_sheet[sid][0]["field_id"]
    return fail([(sid, "B4")], reason=why, kind="missing", fids=[f])


def held(x, body, com=None):
    return [r for r in x.T["GOV43_MEETINGS"] if r.v("MTG_BODY") == body and r.v("MTG_HELD_STATUS") == "held" and com in (None, r.v("MTG_COMMITTEE_ID"))]


def attendance(x, meetings):
    for m in meetings:
        rows = [a for a in x.T["GOV43_ATTENDANCE"] if a["ATT_MTG_ID"].ok and a.v("ATT_MTG_ID") == m.v("MTG_ID")]
        if not rows:
            yield fail(at(m["MTG_ID"]), reason=f"لا حضور مسجل للاجتماع {x.shown(m['MTG_ID'])}", kind="missing", fids=["ATT_MTG_ID"])
        yield from incomplete(x, rows)


@check
def gov43_group(x, rule):
    gid = rule["params"]["group"]
    g, title = x.s.dd["gov43_groups"][gid], rule["title_ar"]
    for i in group_items(x, gid, g):
        i.ctx.setdefault("title", title)
        yield i


def group_items(x, gid, g):
    if gid == "GOV43_13":
        if x.v("FIN_STATEMENT_STATUS") != "audited":
            yield na("القوائم غير مدققة")
            return
    for fid in g.get("always_fields", []):
        if not x.form[fid].ok:
            yield miss(x, x.form[fid])
    q = x.form.get(g.get("exists_field") or "")
    if q is not None:
        if not q.ok:
            yield miss(x, q, "السؤال بلا إجابة")
            return
        if (q.value == "yes") == bool(g.get("exists_inverted")):
            return  # تصريح بعدم الوجود
    for fid in g.get("detail_fields", []):
        if not x.form[fid].ok:
            yield miss(x, x.form[fid])

    if gid == "GOV43_03":
        c = x.form["GOV43_03_DECLARED_COUNT"]
        if not c.ok:
            yield miss(x, c, "عدد اجتماعات المجلس غير مدخل")
            return
        rows = held(x, "board")
        if c.value and not rows:
            yield empty(x, "GOV43_MEETINGS", "لا اجتماعات منعقدة للمجلس في الجدول")
        yield from incomplete(x, rows)
        yield from attendance(x, rows)
    elif gid == "GOV43_04":
        coms = x.T["GOV43_04_COMMITTEES"]
        if not coms:
            yield empty(x, "GOV43_04_COMMITTEES", "صرّحت بوجود لجان ولم تُسجل")
        yield from incomplete(x, coms)
        for com in coms:
            if com["COM_ID"].ok and not any(m.v("COMM_COM_ID") == com.v("COM_ID") for m in x.T["GOV43_04_MEMBERS"]):
                yield fail(at(com["COM_ID"]), reason=f"لا أعضاء مسجلون للجنة {x.shown(com['COM_ID'])}", kind="missing", fids=["COMM_COM_ID"])
        yield from incomplete(x, x.T["GOV43_04_MEMBERS"])
        rows = held(x, "committee")
        yield from incomplete(x, rows)
        yield from attendance(x, rows)
    elif gid == "GOV43_08":
        rows = [r for r in x.T["GOV43_08_GA_MEETINGS"] if r.v("GA_MTG_HELD_STATUS") == "held"]
        if not rows:
            yield empty(x, "GOV43_08_GA_MEETINGS", "صرّحت بانعقادها ولا اجتماع منعقد في الجدول")
        yield from incomplete(x, rows)
        yield from incomplete(x, x.T["GOV43_08_DECISIONS"])
    elif gid == "GOV43_10":
        rows = x.T["FIN_HIST"]
        if not rows:
            yield empty(x, "FIN_HIST", "لا نتائج مدخلة")
        yield from incomplete(x, rows)
    else:
        for sid in g.get("detail_sheets", []):
            if not x.T[sid]:
                yield empty(x, sid, f"ورقة «{x.s.tab(sid)}» فارغة")
            yield from incomplete(x, x.T[sid])
    for fid, sheets in g.get("optional_exists", {}).items():
        c = x.form[fid]
        if not c.ok:
            yield miss(x, c, "السؤال بلا إجابة")
        elif c.value == "yes":
            for sid in sheets:
                if not x.T[sid]:
                    yield empty(x, sid, f"ورقة «{x.s.tab(sid)}» فارغة")
                yield from incomplete(x, x.T[sid])


# ═══ GOV ═══
@check
def approval_has_evidence(x, rule):
    a = (x.review or {}).get("approval")
    if not a:
        return (yield na("لا اعتماد مسجل"))
    if a.get("evidence_ref") not in x.keys("EVIDENCE_ID"):
        yield fail([], kind="missing")


@check
def evidence_linked(x, rule):
    skip = {"FY_BASIS_REF", "REP_GOV_SCORE_REF", *x.s.rules["FIN-012"]["params"]["map"]}
    needs = {"MTG_MINUTES_REF": "MTG_HELD_STATUS", "GA_MTG_MINUTES_REF": "GA_MTG_HELD_STATUS"}
    for fid, f in x.F.items():
        if f.get("foreign_key") != "EVIDENCE_ID" or fid in skip:
            continue
        for row, c in x.every(fid):
            if not c.blank or not x.cond(f, row):
                continue
            if fid in needs and row.v(needs[fid]) != "held" or fid == "GOV43_05_EVIDENCE_REF" and x.v("GOV43_05_EXISTS") != "yes":
                continue
            yield fail(at(c), field=x.label(fid), kind="missing", fids=[fid])


@check
def dates_in_report_year(x, rule):
    fy = x.report_year()
    if fy is None:
        return (yield ne("سنة التقرير غير محددة أو تواريخها ناقصة", at(x.form["ORG_REPORT_YEAR"])))
    for fid in rule["params"]["fields"]:
        st = "MTG_HELD_STATUS" if fid == "MTG_DATE" else "GA_MTG_HELD_STATUS"
        for r, c in x.every(fid):
            if c.ok and r.v(st) == "held" and not fy.v("FY_START") <= c.value <= fy.v("FY_END"):
                yield fail(at(c), value=c.value.isoformat(), fids=[fid])


@check
def declared_counts(x, rule):
    def one(c, found):
        if not c.ok:
            return None  # الفراغ تفحصه GOV43
        k = calc("count_rows", [c], found=found)
        return ok(k) if c.value == found else fail(at(c), field=x.label(c.fid), declared=V.fmt(c.value), found=str(found), calc=k, fids=[c.fid])
    out = [one(x.form["GOV43_03_DECLARED_COUNT"], len(held(x, "board")))]
    for r in x.T["GOV43_04_COMMITTEES"]:
        if r["COM_ID"].ok:
            out.append(one(r["COM_DECLARED_COUNT"], len(held(x, "committee", r.v("COM_ID")))))
    for r in x.T["GOV43_08_GA_MEETINGS"]:
        if r.v("GA_MTG_HELD_STATUS") == "held" and r["GA_MTG_ID"].ok:
            out.append(one(r["GA_MTG_DECISION_COUNT"], sum(d.v("GA_DEC_MTG_ID") == r.v("GA_MTG_ID") for d in x.T["GOV43_08_DECISIONS"])))
    yield from (i for i in out if i)


@check
def info_when(x, rule):
    if x.v("GOV43_06_PAID_EXISTS") != "yes":
        return (yield na("لا مكافآت مصروفة"))
    paid = [r["REM_AMOUNT"] for r in x.T["GOV43_06_REMUNERATION"] if r["REM_AMOUNT"].ok and r.v("REM_AMOUNT") > 0]
    if paid:
        yield fail(at(*paid), fids=["REM_AMOUNT"])


@check
def submission_timing(x, rule):
    s, d, fy = x.form["FIN_CENTER_SUBMISSION_STATUS"], x.form["FIN_CENTER_SUBMISSION_DATE"], x.report_year()
    if s.value == "not_done":
        return (yield fail(at(s), reason="لم يتم", fids=[s.fid]))
    if s.value != "done":
        return
    if fy is None or not d.ok:
        return (yield ne("تاريخ التزويد أو نهاية السنة غير متاح", at(d)))
    last = V.day_before(V.add_months(fy.v("FY_END") + timedelta(days=1), rule["params"]["months"]))
    if d.value > last:
        yield fail(at(d), reason=f"تم في {d.value.isoformat()}، بعد {last.isoformat()}", fids=[d.fid])


@check
def no_committee_proxy(x, rule):
    com = {r.v("MTG_ID") for r in x.T["GOV43_MEETINGS"] if r.v("MTG_BODY") == "committee"}
    for r in x.T["GOV43_ATTENDANCE"]:
        if r.v("ATT_STATUS") == "proxy" and r.v("ATT_MTG_ID") in com:
            yield fail(at(r["ATT_STATUS"]), fids=["ATT_STATUS"])


# ═══ XSH ═══
@check
def declaration_vs_rows(x, rule):
    def clash(q, value, sheets=(), fields=(), rows=None):
        c = x.form[q]
        if c.value != value:
            return
        full = [r for s in sheets for r in x.T[s]] if rows is None else rows
        filled = [x.form[f] for f in fields if not x.form[f].blank]
        if full or filled:
            where = f"ورقة «{x.s.tab(full[0].sheet)}» فيها صفوف" if full else f"«{x.label(filled[0].fid)}» مملوء"
            other = next(iter(full[0].cells.values())) if full else filled[0]
            yield fail(at(c, other), reason=f"الإجابة عن «{x.label(q)}» هي «{x.shown(c)}»، لكن {where}.", fids=[q])
    for gid, g in x.s.dd["gov43_groups"].items():
        q = g.get("exists_field")
        if gid == "GOV43_04":
            rows = x.T["GOV43_04_COMMITTEES"] + x.T["GOV43_04_MEMBERS"] + [r for r in x.T["GOV43_MEETINGS"] if r.v("MTG_BODY") == "committee"]
            yield from clash(q, "yes", rows=rows)
        elif q:
            more = ["GOV43_08_DECISIONS"] if gid == "GOV43_08" else []
            yield from clash(q, "no", g.get("detail_sheets", []) + more, g.get("detail_fields", []))
        for o, sheets in g.get("optional_exists", {}).items():
            yield from clash(o, "no", sheets)
    for name, rows, exh, exc in category_groups(x):
        for fid, v in (("CAT_IS_EXHAUSTIVE", exh), ("CAT_IS_EXCLUSIVE", exc)):
            if v is None and all(r[fid].ok for r in rows):
                yield fail(at(*(r[fid] for r in rows)), reason=f"إجابات «{x.label(fid)}» مختلفة داخل تصنيف «{name}».", fids=[fid])


@check
def same_year(x, rule):
    cells = [x.form[f] for f in rule["params"]["fields"]]
    base = cells[0]
    for c in cells[1:]:
        if base.ok and c.ok and base.value != c.value:
            yield fail(at(base, c), a=x.shown(base), b=x.shown(c), field=x.label(c.fid), fids=[base.fid, c.fid])
    for c in cells:
        if not c.ok:
            yield ne(f"«{x.label(c.fid)}» غير محددة", at(c), [c.fid])


@check
def names_in_people(x, rule):
    known = x.keys(rule["params"]["source"])
    for fid in rule["params"]["fields"]:
        for _, c in x.every(fid):
            if c.ok and c.value not in known:
                yield fail(at(c), fids=[fid])


@check
def history_matches_statements(x, rule):
    now, prev = x.hist(x.report_year()), x.hist(x.previous_year())
    pairs = []
    if now:
        pairs += [(x.form[t], now[h], x.label(t), x.v("ORG_REPORT_YEAR")) for t, h in HIST.items()]
    py = x.previous_year()
    for r in x.T["FIN_VARIANCE"]:
        t, i = r.v("FIN_VAR_TOTAL"), r.v("FIN_VAR_ITEM_ID")
        if t:
            pairs.append((x.form[t], r["FIN_VAR_CURRENT"], x.label(t), x.v("ORG_REPORT_YEAR")))
            if prev and t in HIST:
                pairs.append((prev[HIST[t]], r["FIN_VAR_PREVIOUS"], x.label(t), py.v("FY_ID")))
        elif i:
            for fy, col in ((x.report_year(), "FIN_VAR_CURRENT"), (py, "FIN_VAR_PREVIOUS")):
                m = [q for q in x.T["FIN_ITEMS"] if fy and q.v("FIN_ITEM_ID") == i and q.v("FIN_ITEM_YEAR") == fy.v("FY_ID") and q.v("FIN_ITEM_SCOPE") == "whole"]
                if m:
                    pairs.append((m[0]["FIN_ITEM_VALUE"], r[col], x.shown(m[0]["FIN_ITEM_NAME"]), fy.v("FY_ID")))
    for a, b, name, year in pairs:
        if x.blank(a) or x.blank(b):
            continue  # الفراغ تفحصه FIN-011
        try:
            av, bv = x.num(a), x.num(b)
        except NotReady as e:
            yield x.why(e)
            continue
        if av is None or bv is None:
            continue
        k = calc("equals", [a, b], diff=av - bv)
        yield ok(k) if abs(av - bv) <= x.tol(a.fid, b.fid) else fail(at(a, b), item=name, year=year, sa=x.s.tab(a.sheet), sb=x.s.tab(b.sheet), a=V.fmt(av), b=V.fmt(bv), calc=k, fids=[a.fid, b.fid])


# ═══ PII ═══
def text_cells(x, flag):
    """كل خلية نصية، ومعها ما كُتب خارج أعمدة القالب."""
    for fid, f in x.F.items():
        if f["sheet"] == "SYSTEM" or not x.s.dd["types"][f["type"]][flag]:
            continue
        for _, c in x.every(fid):
            if c.raw is not None:
                yield (c.sheet, c.coord), c.raw, fid
            if c.na_reason:
                yield (c.sheet, c.coord), c.na_reason, fid
    for sid, coord, v, _ in x.d.loose:
        yield (sid, coord), v, None
    for f in x.F.values():
        if f["status_column"]:
            for _, c in x.every(f["field_id"]):
                if c.na_reason:
                    yield (c.sheet, c.coord), c.na_reason, f["field_id"]


@check
def pii_contact(x, rule):
    for loc, v, fid in text_cells(x, "pii_contact"):
        if V.has_contact(v) and not (fid == "LINK_IBAN" and V.valid_iban(v)):
            yield fail([loc], fids=[fid] if fid else [])


@check
def pii_id(x, rule):
    for loc, v, fid in text_cells(x, "pii_id"):
        if V.has_id(v):
            yield fail([loc], fids=[fid] if fid else [])


@check
def pii_extra_column(x, rule):
    seen = set()
    for sid, coord, v, head in x.d.loose:
        col = coord.rstrip("0123456789")
        if (sid, col) not in seen and V.re.search(r"اسم|هوية|إقامة|جوال|هاتف|مستفيد|name|id\b", V.clean(head), V.re.I):
            seen.add((sid, col))
            yield fail([(sid, coord)])


# ═══ REP ═══
def asset_names(c):
    return [V.clean(p) for p in V.re.split(r"[،,]", c.value) if V.clean(p)] if c.ok else []


@check
def assets_exist(x, rule):
    have = {a.lower() for a in x.assets or []}
    for fid in rule["params"]["fields"]:
        for _, c in x.every(fid):
            for n in asset_names(c):
                if "/" in n or "\\" in n or ".." in n or PurePosixPath(n).suffix.lower().lstrip(".") not in rule["params"]["ext"] or n.lower() not in have:
                    yield fail(at(c), value=n if not V.has_contact(n) else "المذكور", fids=[fid])


@check
def attribution(x, rule):
    n = 0
    for q, src in rule["params"]["quotes"].items():
        if x.form[q].ok:
            n += 1
            if not x.form[src].ok:
                yield fail(at(x.form[q], x.form[src]), field=x.label(q), reason="لا رابط لمصدرها الرسمي", kind="missing", fids=[q])
    for q, (name, approved) in rule["params"]["messages"].items():
        if x.form[q].ok:
            n += 1
            why = "لا اسم لصاحبها" if not x.form[name].ok else "لم يُسجل اعتماد صاحبها لنصها" if x.v(approved) != "yes" else None
            if why:
                yield fail(at(x.form[q], x.form[name], x.form[approved]), field=x.label(q), reason=why, kind="missing", fids=[q])
    if not n:
        yield na("لا كلمات مدخلة")


@check
def image_consent(x, rule):
    rows = [r for r in x.T["BEN_PROGRAMS"] if r["PRG_IMAGES"].ok]
    if not rows:
        return (yield na("لا صور"))
    for r in rows:
        if r.v("PRG_IMAGES_CONSENT") != "yes":
            yield fail(at(r["PRG_IMAGES_CONSENT"]), program=x.shown(r["PRG_NAME"]), fids=["PRG_IMAGES_CONSENT"])


@check
def iban_sa(x, rule):
    rows = [r for r in x.T["REPORT_LINKS"] if r.v("LINK_TYPE") == "donation_account" or not r["LINK_IBAN"].blank]
    if not rows:
        return (yield na("لا حسابات"))
    for r in rows:
        if not r["LINK_IBAN"].ok or not V.valid_iban(r.v("LINK_IBAN")):
            yield fail(at(r["LINK_IBAN"]), label=x.shown(r["LINK_LABEL"]), fids=["LINK_IBAN"])


@check
def small_counts(x, rule):
    t = x.settings["privacy_threshold"]
    for fid in ("BEN_UNIQUE_TOTAL", "BEN_MALE_TOTAL", "BEN_FEMALE_TOTAL", "BEN_UNSPECIFIED_TOTAL", "CAT_COUNT", "PRG_UNIQUE"):
        for row, c in x.every(fid):
            if c.ok and 0 < c.value < t:
                name = x.shown(row["CAT_NAME" if fid == "CAT_COUNT" else "PRG_NAME"]) if row else x.label(fid)
                yield fail(at(c), field=name, threshold=str(t), fids=[fid])
