"""يفحص القالب المولَّد مقابل القاموس (TR-01 إلى TR-04)."""
import re
from datetime import date

import pytest
from openpyxl import load_workbook

import fill

bt = fill.bt


@pytest.fixture(scope="module")
def built():
    b = bt.build()
    return b, b.build()


@pytest.fixture(scope="module")
def committed():
    return load_workbook(bt.OUT)


def test_committed_template_is_current(built, committed):
    """القالب المنشور = ما يولده القاموس الآن."""
    wb = built[1]
    assert committed.sheetnames == wb.sheetnames
    for ws in wb:
        other = committed[ws.title]
        for a, c in zip(ws.iter_rows(max_row=70), other.iter_rows(max_row=70)):
            for x, y in zip(a, c):
                v = y.value.date() if hasattr(y.value, "date") else y.value
                assert x.value == v, (ws.title, x.coordinate)


def test_every_field_has_a_place(built):
    b, wb = built
    for fid, f in b.fields.items():
        if b.sheets[f["sheet"]]["layout"] == "system":
            continue
        tab, col, row = b.pos[fid]
        ws = wb[tab]
        if row:
            assert ws[f"A{row}"].value == fid
        else:
            assert ws[f"{col}{bt.ID_ROW}"].value == fid
            assert ws[f"{col}{bt.HEADER_ROW}"].value.endswith(f["label_ar"])
        locked = ws[f"{col}{row or bt.TABLE_FIRST}"].protection.locked
        assert locked == (f.get("input") is False), fid


def test_sheets(built):
    b, wb = built
    assert wb.sheetnames[0] == "ابدأ من هنا" and wb["SYSTEM"].sheet_state == "veryHidden"
    for ws in wb:
        assert len(ws.title) <= 31 and not re.search(r"[\\/?*\[\]:]", ws.title)
        assert ws["A1"].value.startswith("__SHEET__:") and ws.protection.sheet
        assert not ws.merged_cells.ranges
        if ws.title != "SYSTEM":
            assert ws.row_dimensions[1].hidden and ws.sheet_view.rightToLeft


def test_only_expected_formulas(built):
    b, wb = built
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f":
                    assert ws.title == "ابدأ من هنا" or c.protection.locked, (ws.title, c.coordinate)


def test_closed_fields_have_lists(built):
    """TR-02: كل قائمة أو مرجع قائمة منسدلة."""
    b, wb = built
    for fid, f in b.fields.items():
        if f.get("input") is False or fid not in b.pos:
            continue
        name, strict = b.source(f)
        if not name:
            continue
        assert name in wb.defined_names, name
        tab, col, row = b.pos[fid]
        cell = f"{col}{row or bt.TABLE_FIRST}"
        dv = [d for d in wb[tab].data_validations.dataValidation if cell in d.sqref]
        assert len(dv) == 1 and dv[0].formula1 == "=" + name, fid
        assert bool(dv[0].showErrorMessage) == strict, fid


def test_validation_limits(built):
    for ws in built[1]:
        for d in ws.data_validations.dataValidation:
            assert len(d.prompt or "") <= 255 and len(d.promptTitle or "") <= 32
            assert len(d.error or "") <= 255 and len(d.errorTitle or "") <= 32


def test_examples(built):
    """TR-04: صف مثال مقفل في كل جدول، وفيه كل حقل لازم."""
    b, wb = built
    for sid, s in b.sheets.items():
        if s["layout"] != "table":
            continue
        ex, ws = b.text["examples"][sid], wb[b.tab(sid)]
        assert set(ex) <= {f["field_id"] for f in b.of(sid)}
        for f in b.of(sid):
            if b.level(f) in ("regulatory", "operational"):
                assert f["field_id"] in ex, f["field_id"]
            if f["field_id"] in ex and b.options(f):
                assert ex[f["field_id"]] in b.options(f)
            if f["field_id"] in ex and f["type"] == "date":
                assert isinstance(ex[f["field_id"]], date)
        assert all(c.protection.locked for c in ws[bt.EXAMPLE_ROW])


def test_text_keys(built):
    b = built[0]
    for k in ("tabs", "rows", "purpose", "examples"):
        assert set(b.text[k]) <= set(b.sheets), k
    for k in ("help", "sections"):
        assert set(b.text[k]) <= set(b.fields), k


def test_no_technical_ids_shown(built):
    """الموظف لا يرى معرّفات تقنية ولا أرقام قرارات."""
    b, wb = built
    bad = re.compile(r"\b[A-Z]{2,}\d*_[A-Z]|\bD-\d\d|\b(STR|FIN|GOV|BEN|XSH|PII|REP)-\d|\b(info|not_\w+|yes|no|null)\b")
    for ws in wb:
        if ws.title == "SYSTEM":
            continue
        form = ws["A2"].value == "المعرّف"
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, str) and c.data_type != "f" and not (form and c.column == 1):
                    assert not bad.search(c.value), (ws.title, c.coordinate, c.value)
        for d in ws.data_validations.dataValidation:
            assert not bad.search((d.prompt or "") + (d.error or "")), d.prompt


def test_fill_with_fictional_association():
    """كل قيمة في الجمعية الوهمية لها خلية مفتوحة في القالب."""
    b, wb = fill.filled()
    assert wb["المالية"][f"D{b.pos['FIN_REV_TOTAL'][2]}"].value == 5000000
