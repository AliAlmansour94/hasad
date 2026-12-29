"""من الملف إلى المخرجات: الحكم، والثبات، والخصوصية، وملف المراجعة."""
import json
from datetime import datetime

import pytest
import yaml
from openpyxl import load_workbook

import fill

import check
from engine import review as rev, schema as sch, values as V, verdict as ver
from engine.rules import CHECKS, Inst

BASE = yaml.safe_load((fill.ROOT / "tests/fixtures/base.yaml").read_text(encoding="utf-8"))
NOW = datetime(2026, 1, 5, 9, 0)
PHONE, IQAMA, NAME = "0500000000", "1000000008", "شخص خارج القائمة"


def cfg():
    return sch.load_settings(**BASE["settings"])


@pytest.fixture(scope="module")
def files(tmp_path_factory):
    d = tmp_path_factory.mktemp("f")
    b, wb = fill.filled(rows=16)
    wb.save(d / "clean.xlsx")

    def put(fid, v, row=None):
        t, c, r = b.pos[fid]
        wb[t][f"{c}{r or row}"] = v
        return wb[t][f"{c}{r or row}"]
    put("MTG_MINUTES_REF", None, 4)
    wb.save(d / "warn.xlsx")
    put("BEN_MALE_TOTAL", 1)
    put("REP_CLOSING", f"للتواصل {PHONE}")
    put("REP_VISION", f"الهوية {IQAMA}")
    put("ATT_PERSON_NAME", NAME, 4)
    put("CAT_NAME", "<script>alert(1)</script>", 4)
    put("CAT_COUNT", 99999, 4)
    put("FIN_ITEM_NAME", "=1+1", 4).data_type = "s"
    put("FIN_ITEM_VALUE", 1, 4)
    wb.save(d / "bad.xlsx")
    return d


def go(files, name, out, **k):
    return check.check(files / name, out, settings=cfg(), now=NOW, **k)


def test_clean(files, tmp_path):
    r = go(files, "clean.xlsx", tmp_path)
    assert r["verdict"]["code"] == "ready" and not r["cards"]
    assert r["verdict"]["axes"] == {"التحقق الآلي": "اجتاز", "التوثيق المستندي": "مكتمل", "المراجعة البشرية": "لم تتم", "اعتماد صاحب الصلاحية": "لم يتم"}


def test_bad_file_blocks_and_stays_private(files, tmp_path):
    r = go(files, "bad.xlsx", tmp_path)
    assert r["verdict"]["code"] == "not_ready"
    assert {"BEN-002", "PII-001", "PII-001b", "XSH-003"} <= {c["rule_id"] for c in r["cards"]}
    for p in tmp_path.iterdir():
        text = "\n".join(str(c.value) for ws in load_workbook(p) for row in ws for c in row) if p.suffix == ".xlsx" else p.read_text(encoding="utf-8")
        assert PHONE not in text and IQAMA not in text and NAME not in text, p.name
    assert "<script>alert" not in (tmp_path / "results.html").read_text(encoding="utf-8")
    for ws in load_workbook(tmp_path / "results.xlsx"):
        assert not [c.coordinate for row in ws for c in row if c.data_type == "f"]
    ids = [f["finding_id"] for x in json.loads((tmp_path / "findings.json").read_text(encoding="utf-8"))["rules"] for f in x["findings"]]
    assert len(ids) == len(set(ids))


def test_shareable_is_allowlisted(files, tmp_path):
    go(files, "bad.xlsx", tmp_path)
    s = json.loads((tmp_path / "shareable.json").read_text(encoding="utf-8"))
    allow = sch.allowlist()
    assert set(s) == {"verdict", "counts", "axes", "findings"}
    for f in s["findings"]:
        assert set(f) == set(allow["finding"]) and set(f["numbers"]) <= set(allow["numbers"])
    ben = next(f for f in s["findings"] if f["rule_id"] == "BEN-002")
    assert ben["numbers"] == {}, "فيه عدد أقل من حد الخصوصية"


def test_same_file_same_result(files, tmp_path):
    a, b = (go(files, "bad.xlsx", tmp_path / x)["out"] for x in "ab")
    for n in ("findings.json", "lineage.json", "shareable.json", "results.html", "audit_manifest.json"):
        assert (a / n).read_bytes() == (b / n).read_bytes(), n


def answer(path, **cells):
    wb = load_workbook(path)
    for k, v in cells.items():
        wb["التنبيهات" if k[0] != "Z" else "المراجعة والاعتماد"][k.lstrip("Z")] = v
    wb.save(path)


def test_review_closes_only_when_accepted(files, tmp_path):
    r = go(files, "warn.xlsx", tmp_path)
    assert r["verdict"]["code"] == "ready_with_notes"
    p = tmp_path / "review.xlsx"
    answer(p, E3="المحضر محفوظ")
    assert go(files, "warn.xlsx", tmp_path, review_path=p)["verdict"]["code"] == "ready_with_notes"
    assert (tmp_path / "review_2.xlsx").exists() and load_workbook(p)["التنبيهات"]["E3"].value, "لا يُكتب فوق ملف معبأ"
    answer(p, G3="مقبول", H3="المراجع الداخلي", I3="2026-01-05")
    v = go(files, "warn.xlsx", tmp_path, review_path=p)["verdict"]
    assert v["code"] == "ready" and v["counts"]["closed"] == 1
    stale = go(files, "clean.xlsx", tmp_path / "x", review_path=p)
    assert "نسخة سابقة" in stale["note"]


def test_approval_needs_registered_document(files, tmp_path):
    go(files, "clean.xlsx", tmp_path)
    p = tmp_path / "review.xlsx"
    ev = BASE["tables"]["EVIDENCE"]
    good = ev["rows"][0][ev["cols"].index("EVIDENCE_ID")]
    for ref, want in ((None, "لم يتم"), ("لا يوجد", "لم يتم"), (good, "تم")):
        answer(p, ZB4="رئيس المجلس", ZC4="2026-01-05", ZD4=ref)
        assert go(files, "clean.xlsx", tmp_path, review_path=p)["verdict"]["axes"]["اعتماد صاحب الصلاحية"] == want


@pytest.mark.parametrize("blob", [b"\xd0\xcf\x11\xe0" + b"\0" * 600, b"nope"])
def test_bad_review_is_reported(files, tmp_path, blob):
    p = tmp_path / "r.xlsx"
    p.write_bytes(blob)
    with pytest.raises(rev.ReviewError):
        rev.read(p, "x")
    assert "لم يُستخدم" in go(files, "clean.xlsx", tmp_path / "o", review_path=p)["note"]


def one(cls, sev, result, rid="X-1"):
    i = Inst(result)
    i.severity, i.fid_hash = sev, "h"
    return {rid: {"rule": {"class": cls}, "result": result, "insts": [i]}}


@pytest.mark.parametrize("cls,sev,result,want,axis", [
    ("error", "critical", "fail", "not_ready", "لم يجتز"), ("error", "high", "not_evaluable", "not_ready", "تعذّر جزئيًا"),
    ("error", "medium", "fail", "ready_with_notes", "لم يجتز"), ("error", "low", "not_evaluable", "ready_with_notes", "تعذّر جزئيًا"),
    ("warning", "high", "fail", "ready_with_notes", "اجتاز"), ("warning", "low", "not_evaluable", "ready_with_notes", "اجتاز"),
    ("info", "low", "fail", "ready", "اجتاز"), ("error", "high", "pass", "ready", "اجتاز")])
def test_verdict_table(cls, sev, result, want, axis):
    v = ver.verdict(one(cls, sev, result))
    assert (v["code"], v["axes"]["التحقق الآلي"]) == (want, axis)


def test_unaudited_stays_noted_after_closing():
    assert ver.verdict(one("warning", "high", "fail", "FIN-013"), review={"closed": ["h"]})["code"] == "ready_with_notes"


def test_every_check_is_registered():
    assert {r["check"] for r in sch.Schema().rules.values()} <= set(CHECKS)


def test_rule_crash_is_not_success(files, tmp_path, monkeypatch):
    def boom(x, rule):
        raise ValueError(PHONE)
    monkeypatch.setitem(CHECKS, "sum_equals", boom)
    r = go(files, "clean.xlsx", tmp_path)
    assert r["results"]["BEN-002"]["result"] == "not_evaluable" and r["verdict"]["code"] == "not_ready"
    assert PHONE not in (tmp_path / "findings.json").read_text(encoding="utf-8")


def test_blocked_file(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_bytes(b"not excel")
    r = check.check(p, tmp_path / "o", settings=cfg(), now=NOW)
    assert r["verdict"]["code"] == "not_checked" and not (tmp_path / "o" / "review.xlsx").exists()


def test_values():
    assert V.number("١٬٢٣٤٫٥")[0] == V.Decimal("1234.5") and V.number("1.5e3")[0] is None
    assert V.has_contact("+966 50 000 0000") and not V.has_contact("1447-05-30")
    assert V.has_id("1 000 000 008") and not V.has_id("من 2024 إلى 2025")
    assert V.valid_iban("SA03 8000 0000 6080 1016 7519") and not V.valid_iban("SA0380000000608010167518")
    assert V.arabic("الخلية D12 فيها 1,234.5") == "الخلية D12 فيها ١٬٢٣٤٫٥"
