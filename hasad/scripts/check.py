"""يفحص قالب حصاد المعبأ ويكتب النتائج بجانبه.

python hasad/scripts/check.py ملف.xlsx [--review review.xlsx] [--materiality 10] [--out مجلد]
رمز الخروج: 0 جاهز (ولو مع ملاحظات)، 1 غير جاهز، 2 تعذّر الفحص.
"""
import argparse
import hashlib
import sys
import warnings
from datetime import datetime
from pathlib import Path

from hijridate import Gregorian

from engine import outputs, review as rev
from engine.run import check_file
from engine.schema import Schema, load_settings
from engine.values import arabic, has_contact, has_id
from engine.verdict import declared_missing, verdict
from report import html, view, xlsx


def free(path):
    """لا يكتب فوق ملف مراجعة عبأه أحد."""
    n, p = 2, path
    while p.exists():
        p, n = path.with_name(f"{path.stem}_{n}{path.suffix}"), n + 1
    return p


def check(file, out=None, review_path=None, settings=None, now=None):
    schema, settings = Schema(), settings or load_settings()
    file, now = Path(file), now or datetime.now().astimezone()
    out = Path(out) if out else file.with_name(f"نتائج_{file.stem}")
    sha = hashlib.sha256(file.read_bytes()).hexdigest()
    review, note = None, None
    if review_path:
        try:
            review = rev.read(Path(review_path), sha, settings["reviewer_roles"])
            if review["stale"]:
                note = "ملف المراجعة لنسخة سابقة من البيانات. الردود معروضة للاطلاع، وتحتاج تأكيدًا في ملف المراجعة الجديد."
        except rev.ReviewError as e:
            note = f"{e}. لم يُستخدم في هذه النتيجة."
    data, results = check_file(file, schema, settings, review=review)
    limited = [] if data.blocked else declared_missing(data, schema)
    v = verdict(results, data.blocked, review, limited)
    cs = view.cards(results, schema, review)

    out.mkdir(parents=True, exist_ok=True)
    text = outputs.dumps(outputs.findings(results, schema, sha, v))
    h = Gregorian(now.year, now.month, now.day).to_hijri()
    last = max(o["last_verified"] for o in schema.registry["obligations"])
    safe_name = "الملف" if has_contact(file.stem) or has_id(file.stem) else file.name
    meta = {"name": safe_name, "date": f"{now:%Y-%m-%d} ({h.isoformat()}هـ) {now:%H:%M}", "sha": sha, "review_sha": review and review["sha256"],
            "schema": schema.dd["schema_version"], "rules": schema.rules_version, "legal": last, "tabs": list(schema.sheets), "ignored": data.ignored_sheets,
            "limited": [f"{schema.fields[c.fid]['label_ar']} ({schema.enums['data_status'][c.status]})" for c in limited]}
    files = {
        "findings.json": text,
        "lineage.json": outputs.dumps(outputs.lineage(results)),
        "shareable.json": outputs.dumps(outputs.shareable(results, v, data, settings)),
        "audit_manifest.json": outputs.dumps(outputs.manifest(results, v, schema, settings, sha, now.isoformat(timespec="seconds"), text, review)),
        "results.html": html.render(v, cs, schema.enums["roles"], meta, note),
    }
    for name, body in files.items():
        (out / name).write_text(body, encoding="utf-8", newline="\n")
    xlsx.build(out / "results.xlsx", v, cs, schema.enums["roles"], meta)
    open_warnings = [(c["id"], arabic(c["message"]), c["sheet"], ", ".join(c["cells"][:3])) for c in cs if results[c["rule_id"]]["rule"]["class"] == "warning" and not c["closed"]]
    if not data.blocked:
        rev.build(free(out / "review.xlsx"), sha, open_warnings)
    return {"verdict": v, "cards": cs, "out": out, "results": results, "data": data, "note": note}


def main(argv=None):
    warnings.filterwarnings("ignore", module="openpyxl")   # تحذيرات تنسيق لا تخص المستخدم
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors="replace")
    a = argparse.ArgumentParser(description="فحص قالب حصاد")
    a.add_argument("file", type=Path)
    a.add_argument("--review", type=Path)
    a.add_argument("--out", type=Path)
    a.add_argument("--settings", type=Path)
    a.add_argument("--materiality", type=float, help="نسبة الفرق الجوهري المعتمدة عندكم، مثل 10")
    p = a.parse_args(argv)
    for f in (p.file, p.review):
        if f and not f.is_file():
            print(f"الملف غير موجود: {f}")
            return 2
    r = check(p.file, p.out, p.review, load_settings(p.settings, materiality_threshold_pct=p.materiality))
    n = view.count(r["cards"])
    print(r["verdict"]["label"])
    if r["verdict"]["code"] == "not_checked":
        print(r["cards"][0]["message"], r["cards"][0]["action"])
    else:
        print(f"أخطاء: {n['error']}، نواقص: {n['missing']}، تنبيهات: {n['warning']}، فحوص تعذرت: {n['blocked']}")
    if r["note"]:
        print(r["note"])
    print(f"النتيجة: {(r['out'] / 'results.html').resolve()}")
    return {"not_checked": 2, "not_ready": 1}.get(r["verdict"]["code"], 0)


if __name__ == "__main__":
    sys.exit(main())
