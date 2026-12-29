"""التقرير السنوي: ما يظهر، وما يُحجب، وما يُحذف."""
import json
import re
from datetime import datetime

import docx
import pytest
import yaml
from docx.oxml.ns import qn
from openpyxl import load_workbook
from PIL import Image

import fill

import build_report
from engine import schema as sch, values as V

BASE = yaml.safe_load((fill.ROOT / "tests/fixtures/base.yaml").read_text(encoding="utf-8"))
NOW = datetime(2026, 4, 1, 9, 0)
IBAN = "SA0380000000608010167519"


@pytest.fixture(scope="module")
def make(tmp_path_factory):
    """make(تغييرات) ← (نتيجة، مستند، نصه). الحقل، أو (الحقل، الصف) للجداول."""
    assets = tmp_path_factory.mktemp("assets")
    Image.new("RGBA", (300, 200), (30, 90, 70, 255)).save(assets / "logo.png")
    ex = Image.Exif()
    ex[0x010E], ex[0x8825] = "SECRET-EXIF", {2: (24.0, 0.0, 0.0)}
    Image.new("RGB", (2400, 1200), "#AAC").save(assets / "p.jpg", exif=ex)
    (assets / "bad.png").write_bytes(b"not an image")

    def go(changes=None, blank=False, **k):
        b, wb = fill.filled(rows=16)
        if blank:
            b = fill.bt.build()
            wb = b.build()
        e = b.dd["enums"]
        for key, v in (changes or {}).items():
            fid, row = key if isinstance(key, tuple) else (key, None)
            f = b.fields[fid]
            t, c, r = b.pos[fid]
            wb[t][f"{c}{r or row + 4}"] = (b.options(f) or {}).get(v, v)
            if f["type"] == "date":
                wb[t][b.neighbour(f, r or row + 4, "calendar").replace("$", "")] = e["calendar"]["gregorian"]
        d = tmp_path_factory.mktemp("r")
        wb.save(d / "f.xlsx")
        res = build_report.build(d / "f.xlsx", k.pop("assets", assets), settings=sch.load_settings(**BASE["settings"]), now=NOW, **k)
        doc = docx.Document(res["report"])
        return res, doc, "\n".join("".join(t.text or "" for t in p.iter(qn("w:t"))) for p in doc.element.body.iter(qn("w:p")))
    return go


@pytest.fixture(scope="module")
def clean(make):
    return make()


ALL14 = [f"المادة ٤٣، البند {V.arabic(n)}" for n in range(1, 15)]


def items(text):
    return {n for n in range(1, 15) if re.search(ALL14[n - 1] + r"(?![٠-٩])", text)}


def test_clean_report(clean):
    res, doc, text = clean
    assert not res["draft"] and items(text) == set(range(1, 15))
    assert "بيان ناقص" not in text and "مسودة" not in text and "معتمد" not in text
    assert "لا توجد أحكام تعذر تطبيقها." in text and "كلمة ولي العهد" not in text
    assert any("كلمة ولي العهد" in n for n in res["notes"])


def test_everything_is_rtl(clean):
    _, doc, _ = clean
    parts = [doc.element.body] + [x._element for s in doc.sections for x in (s.header, s.footer) if not x.is_linked_to_previous]
    for part in parts:
        for p in part.iter(qn("w:p")):
            if p.find(".//" + qn("w:t")) is not None:
                assert p.pPr.find(qn("w:bidi")) is not None
        for t in part.iter(qn("w:tbl")):
            assert t.tblPr.find(qn("w:bidiVisual")) is not None
    for s in doc.sections:
        assert s._sectPr.find(qn("w:bidi")) is not None


def test_every_number_has_a_source(clean):
    res, _, text = clean
    wb = load_workbook(res["report"].parent.parent / "f.xlsx")
    s, seen = sch.Schema(), set()
    raw = json.loads(res["report"].with_name("annual_report_lineage.json").read_text(encoding="utf-8"))
    assert raw
    for x in raw:
        seen.add(V.arabic(V.fmt(x["value"])))
        if x["function"] == "cell":
            c = x["inputs"][0]
            assert V.number(wb[s.tab(c["sheet"])][c["cell"]].value)[0] == V.Decimal(x["value"]), x
    shown = set(re.findall(r"[٠-٩]{1,3}(?:٬[٠-٩]{3})+", text))
    assert shown and shown <= seen


def test_toc_links_to_real_headings(clean):
    res, doc, _ = clean
    marks = {b.get(qn("w:name")) for b in doc.element.body.iter(qn("w:bookmarkStart"))}
    links = [h.get(qn("w:anchor")) for h in doc.element.body.iter(qn("w:hyperlink")) if h.get(qn("w:anchor"))]
    heads = ["".join(t.text for t in p._p.iter(qn("w:t"))) for p in doc.paragraphs if p.style.name == "Heading 1"]
    assert len(links) == len(res["sections"]) and set(links) <= marks and heads == res["sections"]


def test_draft_is_marked_and_private(make):
    res, doc, text = make({"GOV43_07_EXISTS": None, "REP_CLOSING": "للتواصل 0500000000", ("G02_EXPERIENCE", 1): None})
    assert res["draft"] and "ما يمنع جاهزية البيانات" in text and "بيان ناقص: السؤال بلا إجابة" in text
    assert items(text) == set(range(1, 15))
    assert "0500000000" not in text and "٠٥٠٠٠٠٠٠٠٠" not in text
    for s in doc.sections:
        assert "HasadDraft" in s.header._element.xml
    assert "مسودة" in "".join(p.text for p in doc.sections[-1].header.paragraphs)


def test_blank_template_shows_every_gap(make):
    res, _, text = make(blank=True)
    assert res["draft"] and items(text) == set(range(1, 15)) and text.count("بيان ناقص") > 15
    assert not re.search(r"لا توجد أحكام|لم تُصرف|لم تنعقد", text), "لا يُستنتج «لا يوجد» من الفراغ"


def test_blocked_file_gives_no_report(tmp_path):
    (tmp_path / "x.xlsx").write_bytes(b"nope")
    assert build_report.build(tmp_path / "x.xlsx", now=NOW)["report"] is None


def test_unsourced_and_unapproved_content_is_left_out(make):
    res, doc, text = make({"REP_KING_QUOTE": "كلمة بلا مصدر", "REP_CHAIR_MESSAGE": "كلمة بلا اعتماد", "REP_CHAIR_NAME": "العضو الأول", "REP_CHAIR_APPROVED": "no",
                           ("PRG_IMAGES", 0): "p.jpg", ("PRG_IMAGES_CONSENT", 0): "no", "REP_LOGO": "bad.png",
                           ("LINK_ID", 0): "L", ("LINK_TYPE", 0): "donation_account", ("LINK_LABEL", 0): "الحساب العام", ("LINK_IBAN", 0): IBAN[:-1] + "8"})
    assert "كلمة بلا" not in text and "الحساب العام" not in text and "SA03" not in text
    assert not doc.inline_shapes
    assert len([n for n in res["notes"] if "لم تُدرج" in n or "لم يُدرج" in n]) >= 5


def test_allowed_content_appears_clean(make):
    res, doc, text = make({"REP_KING_QUOTE": "كلمة منشورة", "REP_KING_SOURCE": "https://example.org/a", ("PRG_IMAGES", 0): "P.JPG", ("PRG_IMAGES_CONSENT", 0): "yes",
                           ("LINK_ID", 0): "L", ("LINK_TYPE", 0): "donation_account", ("LINK_LABEL", 0): "الحساب العام", ("LINK_IBAN", 0): IBAN,
                           "REP_VALUES": "الأمانة\nالإتقان"}, logo="logo.png", color="#8A1538")
    assert "كلمة منشورة" in text and "SA03 8000 0000 6080 1016 7519" in text and "•  الأمانة" in text
    assert len(doc.inline_shapes) == 3, "الشعار، والصورة، ورمز الحساب"
    blobs = [p.blob for p in doc.part.package.iter_parts() if p.partname.startswith("/word/media")]
    assert blobs and not any(b"SECRET-EXIF" in x or b"Exif" in x for x in blobs)
    assert 'w:fill="8A1538"' in doc.element.xml


def test_small_counts_cannot_be_deduced(make):
    _, _, text = make({"BEN_MALE_TOTAL": 317, "BEN_FEMALE_TOTAL": 3, ("CAT_COUNT", 0): 2, ("CAT_COUNT", 1): 318, ("PRG_UNIQUE", 1): 4})
    assert text.count("أقل من ٥") == 3 and text.count("محجوب") == 2
    assert "٣١٧" not in text and "٣١٨" not in text


def test_declared_details_appear(make):
    d = datetime(2025, 6, 1)
    res, _, text = make({
        "GOV43_01_EXISTS": "yes", ("G01_RULE_REF", 0): "حكم-أ", ("G01_REASON", 0): "سبب-أ",
        "GOV43_06_PAID_EXISTS": "yes", ("REM_ROLE", 0): "board", ("REM_TYPE", 0): "بدل حضور", ("REM_AMOUNT", 0): 12345,
        "GOV43_07_EXISTS": "yes", ("CASE_TYPE", 0): "penalty", ("CASE_AUTHORITY", 0): "جهة-أ", ("CASE_REASON", 0): "سبب-ب", ("CASE_REMEDIATION", 0): "علاج-ب", ("CASE_PREVENTION", 0): "منع-ب",
        "GOV43_12_EXISTS": "yes", ("CTR_PERSON_NAME", 0): "العضو الأول", ("CTR_RELATIONSHIP", 0): "عضو", ("CTR_NAME", 0): "عقد-أ", ("CTR_TYPE", 0): "توريد", ("CTR_TERMS", 0): "شروط-أ",
        ("CTR_DURATION_TYPE", 0): "fixed", ("CTR_START", 0): d, ("CTR_END", 0): d, ("CTR_AMOUNT_STATUS", 0): "fixed", ("CTR_AMOUNT", 0): 98765,
        "GOV43_14_EXISTS": "yes", ("CTR14_NAME", 0): "متطلب-أ", ("CTR14_SOURCE", 0): "تعميم", ("CTR14_RESPONSE", 0): "إفصاح-أ",
        "FIN_AUDIT_OPINION": "qualified", "FIN_AUDIT_RESERVATION": "yes", "GOV43_13_DESCRIPTION": "تحفظ-أ", "GOV43_13_REASON": "سبب-ج", "GOV43_13_REMEDIATION": "علاج-ج"})
    assert not res["draft"], [c["message"] for c in res["cards"]]
    for t in ("حكم-أ", "سبب-أ", "بدل حضور", "١٢٬٣٤٥", "عقوبة", "جهة-أ", "سبب-ب", "علاج-ب", "منع-ب", "عقد-أ", "شروط-أ", "٩٨٬٧٦٥", "متطلب-أ", "إفصاح-أ", "تحفظ-أ", "سبب-ج", "علاج-ج"):
        assert t in text, t
    assert "بيان ناقص" not in text


def test_contradiction_and_unaudited_are_visible(make):
    res, _, text = make({("G01_RULE_REF", 0): "حكم-أ", ("G01_REASON", 0): "سبب", "FIN_STATEMENT_STATUS": "unaudited"})
    assert "الإجابة «لا»، والجدول فيه بيانات" in text
    assert "حالة القوائم المالية «غير مدققة»" in text and "القوائم المالية غير مدققة، فلا يوجد تقرير مراجع" in text


def test_edited_report_is_not_overwritten(make, tmp_path):
    p = make()[0]["report"]
    a = build_report.build(p.parent.parent / "f.xlsx", settings=sch.load_settings(**BASE["settings"]), now=NOW)["report"]
    assert a.name == "annual_report_2.docx" and p.exists()
