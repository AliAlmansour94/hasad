"""الحكم والمحاور الأربعة (القسم ٧). دالة حتمية من نتائج القواعد."""
VERDICTS = {
    "not_checked": "تعذّر فحص الملف",
    "not_ready": "غير جاهز للمراجعة",
    "ready_with_notes": "جاهز للمراجعة مع ملاحظات",
    "ready": "جاهز للمراجعة، بلا ملاحظات",
}
STOPPERS = ("STR-001", "STR-002", "STR-003", "STR-013", "STR-014", "STR-016", "XSH-002", "PII-001")


def declared_missing(data, schema):
    """حقول إلزامية من غير م٤٣ صُرّح بأنها غير متوفرة أو غير مقاسة (٧.٢/٢)."""
    cells = [*data.form.values(), *(c for rows in data.tables.values() for r in rows for c in r.cells.values())]
    return [c for c in cells if c.status in ("unavailable", "not_measured")
            and schema.fields[c.fid]["requirement_level"] == "regulatory" and schema.fields[c.fid]["legal_ref"] != "R-GOV-43"]


def verdict(results, blocked=None, review=None, limited=()):
    review = review or {}
    closed = set(review.get("closed", ()))
    n = {"errors": 0, "warnings": 0, "missing": 0, "not_evaluable": 0, "info": 0, "closed": 0}
    block = err_fail = err_ne = False
    notes = bool(limited)
    docs = True
    for rid, r in results.items():
        cls = r["rule"]["class"]
        for i in r["insts"]:
            if i.result not in ("fail", "not_evaluable"):
                continue
            is_fail = i.result == "fail"
            n["not_evaluable"] += not is_fail
            if rid in ("GOV-003", "FIN-012") and is_fail:
                docs = False
            if cls == "info":
                n["info"] += is_fail
                continue
            if cls == "warning":
                if i.fid_hash in closed:
                    n["closed"] += 1
                    notes |= rid == "FIN-013"
                    continue
                notes = True
                n["warnings"] += is_fail
                continue
            serious = i.severity in ("critical", "high", "by_requirement")
            block |= serious or (is_fail and rid in STOPPERS)
            notes = True
            err_fail |= is_fail
            err_ne |= not is_fail
            if is_fail:
                n["missing" if i.kind == "missing" else "errors"] += 1
    code = "not_checked" if blocked else "not_ready" if block else "ready_with_notes" if notes else "ready"
    approval = review.get("approval") and results.get("GOV-002", {}).get("result") == "pass"
    return {
        "code": code, "label": VERDICTS[code], "counts": n,
        "axes": {
            "التحقق الآلي": "تعذّر" if blocked else "لم يجتز" if err_fail else "تعذّر جزئيًا" if err_ne else "اجتاز",
            "التوثيق المستندي": "لم يُفحص" if blocked else "مكتمل" if docs else "غير مكتمل",
            "المراجعة البشرية": "تمت" if review.get("human") else "لم تتم",
            "اعتماد صاحب الصلاحية": "تم" if approval else "لم يتم",
        },
    }
