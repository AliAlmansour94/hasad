"""ينتج التقرير السنوي ملف Word من القالب المعبأ، بعد فحصه من جديد.

python hasad/scripts/build_report.py ملف.xlsx --assets مجلد_الصور [--logo شعار.png] [--color 1F5C4D]
رمز الخروج: 0 تقرير بلا علامة، 1 مسودة، 2 لم يُنتج.
"""
import argparse
import sys
import warnings
from datetime import datetime
from pathlib import Path

import check
from engine import outputs
from engine.run import evaluate
from engine.schema import Schema, load_settings
from report.annual import Annual

FORM = {"logo": "REP_LOGO", "org_chart": "REP_ORG_CHART", "color": "REP_COLOR_PRIMARY", "color2": "REP_COLOR_SECONDARY"}


def build(file, assets=None, out=None, review_path=None, settings=None, now=None, **override):
    """override: ما يقدمه المستخدم بعد الفحص بدل كتابته في القالب (الشعار، والهيكل، واللونان)."""
    settings, now, schema = settings or load_settings(), now or datetime.now().astimezone(), Schema()
    r = check.check(file, out, review_path, settings, now)
    if r["data"].blocked:
        return {**r, "report": None, "notes": []}
    form = r["data"].form
    for k, v in override.items():
        if v:
            c = form[FORM[k]]
            c.value, c.raw, c.state = v, v, "ok"
    names = [p.name for p in Path(assets).iterdir() if p.is_file()] if assets else []
    rules = evaluate(r["data"], schema, settings, stages=("report",), assets=names)
    a = Annual(r, rules, schema, settings, assets, now)
    path = check.free(r["out"] / "annual_report.docx")      # لا يكتب فوق تقرير عدّله أحد
    sections = a.build(path)
    path.with_name(path.stem + "_lineage.json").write_text(outputs.dumps(a.lineage), encoding="utf-8", newline="\n")
    return {**r, "report": path, "notes": list(dict.fromkeys(a.notes)), "sections": sections, "draft": a.draft, "lineage": a.lineage}


def main(argv=None):
    warnings.filterwarnings("ignore", module="openpyxl")
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors="replace")
    a = argparse.ArgumentParser(description="إنتاج التقرير السنوي")
    a.add_argument("file", type=Path)
    a.add_argument("--assets", type=Path, help="مجلد الشعار والصور")
    a.add_argument("--logo", help="اسم ملف الشعار داخل المجلد")
    a.add_argument("--org-chart", help="اسم ملف الهيكل التنظيمي داخل المجلد")
    a.add_argument("--color", help="اللون الأساسي، مثل 1F5C4D")
    a.add_argument("--color2", help="اللون الثانوي")
    a.add_argument("--review", type=Path)
    a.add_argument("--out", type=Path)
    a.add_argument("--settings", type=Path)
    a.add_argument("--materiality", type=float)
    p = a.parse_args(argv)
    for f, good in ((p.file, p.file.is_file()), (p.review, not p.review or p.review.is_file()), (p.assets, not p.assets or p.assets.is_dir())):
        if not good:
            print(f"غير موجود: {f}")
            return 2
    r = build(p.file, p.assets, p.out, p.review, load_settings(p.settings, materiality_threshold_pct=p.materiality),
              logo=p.logo, org_chart=p.org_chart, color=p.color, color2=p.color2)
    print(r["verdict"]["label"])
    if not r["report"]:
        print("لم يُنتج التقرير.", r["cards"][0]["message"], r["cards"][0]["action"])
        return 2
    print(f"التقرير{' (مسودة)' if r['draft'] else ''}: {r['report'].resolve()}")
    for n in r["notes"]:
        print("-", n)
    print("بعد مراجعته في Word: حدد الكل ثم F9 لتظهر أرقام الصفحات في المحتويات، ثم احفظه PDF.")
    return 1 if r["draft"] else 0


if __name__ == "__main__":
    sys.exit(main())
