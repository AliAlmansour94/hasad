"""الملفات التقنية: findings وlineage وmanifest وshareable."""
import hashlib
import json
from datetime import date
from decimal import Decimal

from .schema import allowlist

PROGRAM_VERSION = "0.9.0"
BEN = "BEN_"


def plain(v):
    if isinstance(v, Decimal):
        return format(v.normalize(), "f")
    if isinstance(v, date):
        return v.isoformat()
    raise TypeError(type(v).__name__)


def dumps(x):
    return json.dumps(x, ensure_ascii=False, indent=1, default=plain) + "\n"


def items(results):
    """كل ملاحظة في صف، بترتيب ثابت."""
    for rid, r in results.items():
        for i in r["insts"]:
            if i.result in ("fail", "not_evaluable"):
                yield rid, r["rule"], i


def findings(results, schema, sha, verdict):
    out = []
    for rid, r in results.items():
        out.append({
            "rule_id": rid, "version": r["rule"]["version"], "class": r["rule"]["class"], "result": r["result"],
            "reason": next((i.reason for i in r["insts"] if i.result == "not_applicable"), None) if r["result"] == "not_applicable" else None,
            "findings": [{
                "finding_id": i.fid_hash, "result": i.result, "severity": i.severity, "kind": i.kind, "message_ar": i.message,
                "action_ar": r["rule"]["action_ar"] if i.result == "fail" else None, "owner_role": i.role, "field_ids": i.fids,
                "locations": [{"sheet": s, "cell": c} for s, c in i.cells],
            } for i in r["insts"] if i.result in ("fail", "not_evaluable")]})
    return {"input_sha256": sha, "template_version": schema.dd["template_version"], "schema_version": schema.dd["schema_version"],
            "rules_version": schema.rules_version, "program_version": PROGRAM_VERSION,
            "verdict": {k: verdict[k] for k in ("code", "label", "counts", "axes")}, "rules": out}


def lineage(results):
    return [{"rule_id": rid, "rule_version": r["rule"]["version"], "result": i.result, **i.calc}
            for rid, r in results.items() for i in r["insts"] if i.calc]


def shareable(results, verdict, data, settings):
    """قائمة سماح فقط: لا نص حر، ولا رسالة كاملة، ولا عدد صغير (٣.١)."""
    allow = allowlist()
    small = settings["privacy_threshold"]
    out = []
    for rid, rule, i in items(results):
        inputs = (i.calc or {}).get("inputs", [])
        hide = any(str(q["field"]).startswith((BEN, "CAT_", "PRG_")) and isinstance(q["value"], Decimal) and 0 < q["value"] < small for q in inputs)
        full = {"finding_id": i.fid_hash, "rule_id": rid, "title_ar": rule["title_ar"], "action_ar": rule["action_ar"], "class": rule["class"],
                "severity": i.severity, "result": i.result, "kind": i.kind, "field_ids": i.fids, "owner_role": i.role, "sheet": i.sheet_id,
                "cells": [c for _, c in i.cells],
                "numbers": {} if hide or not i.calc else {k: v for k, v in i.ctx.items() if k in allow["numbers"]}}
        out.append({k: full[k] for k in allow["finding"]})
    return {"verdict": verdict["label"], "counts": verdict["counts"], "axes": verdict["axes"], "findings": out}


def manifest(results, verdict, schema, settings, sha, when, findings_text, review):
    tally = {k: sum(r["result"] == k for r in results.values()) for k in ("pass", "fail", "not_applicable", "not_evaluable")}
    return {"input_sha256": sha, "checked_at": when, "program_version": PROGRAM_VERSION,
            "template_version": schema.dd["template_version"], "schema_version": schema.dd["schema_version"], "rules_version": schema.rules_version,
            "settings": settings, "rules": {"total": len(results), **tally}, "counts": verdict["counts"], "verdict": verdict["code"],
            "findings_sha256": hashlib.sha256(findings_text.encode("utf-8")).hexdigest(),
            "review_file": {k: review[k] for k in ("sha256", "stale", "ignored_formulas")} if review else None}
