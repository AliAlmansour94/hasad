"""ترتيب الملاحظات للإنسان: ما يظهر في HTML وExcel."""
from engine.outputs import items

RANK = {"critical": 0, "high": 1, "by_requirement": 1, "medium": 2, "low": 3}
GROUPS = (("error", "أخطاء تحتاج تصحيحًا"), ("warning", "تنبيهات تحتاج مراجعة أو تفسيرًا"), ("missing", "بيانات ناقصة"),
          ("blocked", "فحوص تعذرت"), ("info", "للعلم"))


def group_of(rule, i):
    if i.result == "not_evaluable":
        return "blocked"
    if rule["class"] != "error":
        return rule["class"]
    return "missing" if i.kind == "missing" else "error"


def cards(results, schema, review=None):
    """قائمة مرتبة، والناقص نفسه من قاعدتين يظهر مرة واحدة."""
    review = review or {}
    out, seen = [], {}
    for rid, rule, i in items(results):
        g = group_of(rule, i)
        card = {"group": g, "rule_id": rid, "id": i.fid_hash, "severity": i.severity, "title": rule["title_ar"], "message": i.message,
                "action": rule["action_ar"] if i.result == "fail" else "تُفحص تلقائيًا بعد تصحيح السبب.", "sheet": i.sheet, "sheet_id": i.sheet_id,
                "cells": [c for _, c in i.cells], "where": [(schema.tab(s), c) for s, c in i.cells], "role": i.role, "also": [],
                "closed": i.fid_hash in review.get("closed", ()), "response": review.get("responses", {}).get(i.fid_hash),
                "exception": any(e["rule_id"] == rid for e in review.get("exceptions", ())) and i.result == "fail",
                "numeric": bool(i.calc)}
        key = (g, i.sheet_id, tuple(card["cells"])) if g == "missing" and card["cells"] else None
        if key and key in seen:
            seen[key]["also"].append(rid)
            continue
        if key:
            seen[key] = card
        out.append(card)
    order = [g for g, _ in GROUPS]
    out.sort(key=lambda c: (order.index(c["group"]), c["closed"], RANK[c["severity"]]))
    return out


def count(cs):
    return {g: sum(c["group"] == g and not c["closed"] for c in cs) for g, _ in GROUPS}
