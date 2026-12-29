"""الاختبار الشامل (١٤): ملفات كاملة سليمة، وأخطاء مزروعة بالخلية، والأمن، وحزمة السكيل."""
import re
import socket
import subprocess
import sys
import zipfile
from datetime import datetime
from pathlib import Path

import docx
import pytest
import yaml
from docx.oxml.ns import qn

import fill

import build_report
import check
from engine import schema as sch, values as V

sys.path.insert(0, str(fill.ROOT / "tools"))
import pack  # noqa: E402

FIX = fill.ROOT / "tests" / "fixtures"
NOW = datetime(2026, 4, 1, 9, 0)
FILES = sorted(p.relative_to(FIX).as_posix() for d in ("clean", "seeded") for p in (FIX / d).glob("*.yaml"))


def cfg():
    return sch.load_settings(materiality_threshold_pct=10)


@pytest.mark.parametrize("name", FILES)
def test_whole_file(name, tmp_path):
    """كل خطأ مزروع يظهر بقاعدته وخليته، ولا يظهر غيره. ثم يُبنى منه تقرير."""
    b, wb = fill.filled(name, rows=16)
    wb.save(tmp_path / "f.xlsx")
    want = []
    for e in yaml.safe_load((FIX / name).read_text(encoding="utf-8")).get("expected", []):
        rid, fid, *row = e.split()
        _, col, r = b.pos[fid]
        want.append((rid, b.fields[fid]["sheet"], f"{col}{r or int(row[0]) + 4}"))
    r = build_report.build(tmp_path / "f.xlsx", settings=cfg(), now=NOW)
    got = [(rid, *i.cells[0]) for rid, x in r["results"].items() for i in x["insts"] if i.result in ("fail", "not_evaluable")]
    assert sorted(got) == sorted(want)
    if name.startswith("clean/"):
        assert r["verdict"]["code"] == "ready"
    else:
        assert r["verdict"]["code"] == "not_ready"
    text = "\n".join("".join(t.text or "" for t in p.iter(qn("w:t"))) for p in docx.Document(r["report"]).element.body.iter(qn("w:p")))
    assert {n for n in range(1, 15) if re.search(f"المادة ٤٣، البند {V.arabic(n)}(?![٠-٩])", text)} == set(range(1, 15))
    assert ("بيان ناقص" in text) == (name == "seeded/people.yaml")


def test_runs_without_network(tmp_path, monkeypatch):
    def no(*a, **k):
        raise AssertionError("محاولة اتصال")
    monkeypatch.setattr(socket.socket, "connect", no)
    monkeypatch.setattr(socket, "getaddrinfo", no)
    _, wb = fill.filled("clean/health.yaml", rows=16)
    wb.save(tmp_path / "f.xlsx")
    assert build_report.build(tmp_path / "f.xlsx", settings=cfg(), now=NOW)["report"].exists()


def test_input_is_never_changed(tmp_path):
    _, wb = fill.filled("seeded/finance.yaml", rows=16)
    f = tmp_path / "f.xlsx"
    wb.save(f)
    before = f.read_bytes()
    build_report.build(f, settings=cfg(), now=NOW)
    assert f.read_bytes() == before


def rewrite(src, dst, change):
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for n in a.namelist():
            z.writestr(n, change(n, a.read(n)))


@pytest.mark.parametrize("entity", ["bomb", "file"])
def test_xml_entities_are_harmless(tmp_path, entity):
    """لا توسّع كيانات XML الذاكرة، ولا تُقرأ بها ملفات الجهاز."""
    secret = tmp_path / "secret.txt"
    secret.write_text("TOP-SECRET", encoding="utf-8")
    _, wb = fill.filled(rows=16)
    wb.save(tmp_path / "a.xlsx")
    if entity == "file":
        dtd = f'<!DOCTYPE x [<!ENTITY e SYSTEM "{secret.as_uri()}">]>'
    else:
        dtd = '<!DOCTYPE x [<!ENTITY a "aaaaaaaaaa">' + "".join(f'<!ENTITY {q} "{f"&{p};" * 10}">' for p, q in zip("abcdefghi", "bcdefghij")) + '<!ENTITY e "&j;">]>'

    def change(n, data):
        if n != "xl/sharedStrings.xml":
            return data
        t = re.sub(r"^<\?xml[^>]*\?>", "", data.decode("utf-8")).lstrip()
        assert "جمعية المثال الأهلية" in t
        return (dtd + t.replace("جمعية المثال الأهلية", "&e;", 1)).encode("utf-8")
    rewrite(tmp_path / "a.xlsx", tmp_path / "b.xlsx", change)
    code = "import sys,check;sys.exit(check.main(sys.argv[1:]))"
    subprocess.run([sys.executable, "-c", code, str(tmp_path / "b.xlsx"), "--out", str(tmp_path / "o")],
                   cwd=fill.ROOT / "hasad" / "scripts", timeout=60, capture_output=True, check=False)
    for p in (tmp_path / "o").glob("*"):
        assert b"TOP-SECRET" not in p.read_bytes()
    out = tmp_path / "o" / "findings.json"
    assert not out.exists() or '"code": "ready"' not in out.read_text(encoding="utf-8")


def test_printed_text_has_no_cell_content(tmp_path, capsys):
    """ما يطبعه الأمر قد يقرؤه Claude."""
    b, wb = fill.filled("clean/health.yaml", rows=16)

    def put(fid, v, row):
        t, c, r = b.pos[fid]
        wb[t][f"{c}{r or row}"] = v
    put("PRG_NAME", "برنامج فلان بن فلان", 4)
    put("PRG_IMAGES", "فلان بن فلان.jpg", 4)
    put("LINK_LABEL", "حساب فلان بن فلان", 5)
    put("LINK_IBAN", "SA0380000000608010167518", 5)
    wb.save(tmp_path / "f.xlsx")
    build_report.main([str(tmp_path / "f.xlsx"), "--materiality", "10"])
    text = capsys.readouterr().out
    assert "آيبان" in text and "فلان" not in text and "SA03" not in text


def test_packed_skill_works_elsewhere(tmp_path):
    """الحزمة وحدها تكفي: تُفك في مجلد اسمه عربي وفيه مسافة، ويُفحص منها القالب الفارغ."""
    z = pack.pack(tmp_path / "hasad.skill")
    home = tmp_path / "مجلد السكيل"
    with zipfile.ZipFile(z) as a:
        names = a.namelist()
        a.extractall(home)
    assert {"hasad/SKILL.md", "hasad/LICENSE", "hasad/requirements.txt", "hasad/templates/hasad_template.xlsx"} <= set(names)
    assert not [n for n in names if "__pycache__" in n or n.startswith("tests")]
    s = home / "hasad"
    r = subprocess.run([sys.executable, str(s / "scripts" / "build_report.py"), str(s / "templates" / "hasad_template.xlsx"), "--out", str(tmp_path / "o")],
                       capture_output=True, timeout=100, check=False)
    assert r.returncode == 1, r.stderr.decode("utf-8", "replace")
    assert (tmp_path / "o" / "annual_report.docx").exists()


def test_skill_file_matches_the_program():
    text = (fill.ROOT / "hasad" / "SKILL.md").read_text(encoding="utf-8")
    head = yaml.safe_load(text.split("---")[1])
    assert head["name"] == "hasad" and len(head["description"]) <= 1024
    used = set(re.findall(r"(--[a-z][a-z0-9-]*)", text))
    src = "".join((fill.ROOT / "hasad" / "scripts" / n).read_text(encoding="utf-8") for n in ("check.py", "build_report.py"))
    assert used and all(f'"{o}"' in src for o in used)
    for p in re.findall(r"<S>/([\w/.]+)", text):
        assert (fill.ROOT / "hasad" / p).exists(), p
