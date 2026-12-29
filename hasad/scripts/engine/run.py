"""تشغيل القواعد على ملف، وجمع نتائجها بترتيب ثابت."""
import hashlib
from collections import defaultdict

from .rules import CHECKS, Ctx, Inst
from .structure import read

ORDER = ("fail", "not_evaluable", "pass", "not_applicable")
OWNER = {"BEN": "PROGRAMS", "FIN": "FINANCE", "GOV": "GOV_SEC"}
GATES = ("STR-001", "STR-013", "STR-002", "STR-014", "STR-003", "STR-016")   # توقف الفحص


class Safe(defaultdict):
    def __missing__(self, k):
        return ""


def run_rule(x, rule):
    try:
        insts = list(CHECKS[rule["check"]](x, rule)) or [Inst("pass")]
    except Exception as e:  # noqa: BLE001 القسم ١٠: استثناء ← تعذر، برسالة بلا قيم
        insts = [Inst("not_evaluable", reason=f"خطأ داخلي في القاعدة ({type(e).__name__})")]
    return insts


def result_of(insts):
    return min((i.result for i in insts), key=ORDER.index)


def evaluate(data, schema, settings, stages=("file", "check"), assets=None, review=None):
    """{رقم القاعدة: {rule, result, insts}}."""
    x, out = Ctx(data, schema, settings, assets, review), {}
    for rid, rule in schema.rules.items():
        if rule["stage"] not in stages:
            continue
        if data.blocked and data.blocked != rid:
            done = rid in GATES and GATES.index(rid) < GATES.index(data.blocked)
            insts = [Inst("pass")] if done else [Inst("not_evaluable", reason="توقف الفحص قبلها")]
        else:
            insts = run_rule(x, rule)
        for i in insts:
            finish(i, rule, schema, x)
        out[rid] = {"rule": rule, "result": result_of(insts), "insts": insts}
    return out


def finish(i, rule, schema, x):
    """الرسالة والموقع ومعرّف ثابت للملاحظة."""
    i.severity = i.severity or rule["severity"]
    if i.result not in ("fail", "not_evaluable"):
        return
    sid, coord = i.cells[0] if i.cells else (None, None)
    ctx = Safe(str, {"cell": coord or "", "sheet": schema.tab(sid) if sid else "", **i.ctx})
    i.message = rule["message_ar"].format_map(ctx) if i.result == "fail" else f"تعذر فحص «{rule['title_ar']}»: {i.reason}."
    i.sheet_id, i.sheet = sid, ctx["sheet"]
    key = "|".join([rule["rule_id"], i.result, *(f"{s}!{c}" for s, c in i.cells), str(sorted(i.ctx.items())), i.reason or ""])
    i.fid_hash = hashlib.sha256(key.encode()).hexdigest()[:12]
    fids = [f for f in i.fids if f in schema.fields]
    i.role = schema.fields[fids[0]]["owner_role"] if fids else schema.sheets[sid].get("owner_role", "EXEC") if sid else OWNER.get(rule["rule_id"][:3], "EXEC")


def check_file(path, schema, settings, **k):
    data = read(path, schema, settings)
    return data, evaluate(data, schema, settings, **k)
