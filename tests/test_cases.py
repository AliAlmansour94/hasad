"""ينفذ كل حالات tests/cases على المحرك، من ملف Excel فعلي لكل حالة."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
import yaml
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import column_index_from_string, get_column_letter

import fill

from engine import run, schema as sch  # noqa: E402 المسار من fill

S = sch.Schema()
BASE = yaml.safe_load((fill.ROOT / "tests/fixtures/base.yaml").read_text(encoding="utf-8"))
CASES = [(rid, *c) for p in sorted((fill.ROOT / "tests/cases").glob("*.yaml"))
         for rid, cs in yaml.safe_load(p.read_text(encoding="utf-8")).items() for c in cs]


@pytest.fixture(scope="module")
def base():
    b, wb = fill.filled(rows=16)
    for ws in wb:   # التلوين والقوائم لا يقرؤها المحرك، وحذفها يسرّع
        ws.conditional_formatting = ConditionalFormattingList()
        ws.data_validations.dataValidation = []
    return b, wb


class Patch:
    """يغيّر خلايا المصنف المشترك ثم يعيدها."""
    def __init__(self, b, wb):
        self.b, self.wb, self.old, self.undo = b, wb, [], []

    def cell(self, ws, addr, v):
        c = ws[addr]
        self.old.append((c, c.value, c.data_type))
        kind = next(iter(v)) if isinstance(v, dict) else None
        c.value = v[kind] if kind else v
        if kind == "text":
            c.data_type = "s"

    def put(self, key, v, row=None):
        fid, _, suf = key.partition("@")
        f = self.b.fields[fid]
        tab, col, r = self.b.pos[fid]
        ws, r = self.wb[tab], r or row
        e = self.b.dd["enums"]
        if suf:
            v = {"status": e["data_status"], "calendar": e["calendar"]}.get(suf, {}).get(v, v)
            return self.cell(ws, self.b.neighbour(f, r, suf).replace("$", ""), v)
        if not isinstance(v, dict):
            v = (self.b.options(f) or {}).get(v, v)
        self.cell(ws, f"{col}{r}", v)
        if f["type"] == "date" and v is not None:
            self.cell(ws, self.b.neighbour(f, r, "calendar").replace("$", ""), e["calendar"]["gregorian"])

    def rows(self, sid):
        first = self.b.of(sid)[0]["field_id"]
        ws, col = self.wb[self.b.tab(sid)], self.b.pos[first][1]
        n = fill.bt.TABLE_FIRST
        while any(ws.cell(n, c).value is not None for c in range(2, ws.max_column + 1)):
            n += 1
        return ws, n, col

    def drop(self, sid, which):
        ws, end, _ = self.rows(sid)
        first = fill.bt.TABLE_FIRST
        for i in range(end - first) if which == "all" else which:
            for c in range(2, ws.max_column + 1):
                if ws.cell(first + i, c).value is not None:
                    self.cell(ws, ws.cell(first + i, c).coordinate, None)

    def file(self, spec):
        wb, b = self.wb, self.b
        for k, v in spec.items():
            if k == "template_version" and v != "current":
                self.cell(wb["SYSTEM"], "B2", v)
            elif k == "rename_id":
                for fid, new in v.items():
                    self.cell(wb[b.pos[fid][0]], f"{b.pos[fid][1]}1", new)
            elif k == "rename_tab":
                for sid, new in v.items():
                    ws, old = wb[b.tab(sid)], b.tab(sid)
                    ws.title = new
                    self.undo.append(lambda ws=ws, old=old: setattr(ws, "title", old))
            elif k == "drop_sheet":
                ws = wb[b.tab(v) if v != "SYSTEM" else v]
                i = wb.index(ws)
                wb._sheets.remove(ws)
                self.undo.append(lambda: wb._sheets.insert(i, ws))
            elif k in ("merge", "merge_title"):
                sid, (r1, r2) = next(iter(v.items())) if k == "merge" else (v, (-2, -2))
                ws = wb[b.tab(sid)]
                ref = f"B{r1 + 4}:B{r2 + 4}" if k == "merge" else "B2:C2"
                for row in ws[ref]:
                    for c in row:
                        self.old.append((c, c.value, c.data_type))
                keep = {c.coordinate: c for row in ws[ref] for c in row}
                ws.merge_cells(ref)

                def back(ws=ws, ref=ref, keep=keep):
                    ws.unmerge_cells(ref)
                    for c in keep.values():
                        ws._cells[(c.row, c.column)] = c
                self.undo.append(back)
            elif k == "hide_row":
                for sid, i in v.items():
                    dim = wb[b.tab(sid)].row_dimensions[i + 4]
                    dim.hidden = True
                    self.undo.append(lambda dim=dim: setattr(dim, "hidden", False))
            elif k == "add_column":
                for sid, a in v.items():
                    ws = wb[b.tab(sid)]
                    col = get_column_letter(max(column_index_from_string(b.pos[f["field_id"]][1]) for f in b.of(sid)) + 6)
                    self.cell(ws, f"{col}2", a["header"])
                    for i, x in enumerate(a["values"]):
                        self.cell(ws, f"{col}{4 + i}", x)

    def restore(self):
        for c, v, t in reversed(self.old):
            c.value = v
            if v is not None:
                c.data_type = t
        for u in reversed(self.undo):
            u()


def write(p, wb, path, spec):
    """حفظ الملف مع ما لا يمكن عمله داخل openpyxl."""
    if spec.get("ext"):
        path = path.with_suffix("." + spec["ext"])
    if spec.get("corrupt"):
        path.write_bytes(b"PK\x03\x04 not a workbook")
    elif spec.get("password"):
        path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 512)   # توقيع حاوية Excel المشفرة
    else:
        wb.save(path)
    if spec.get("macro"):
        with zipfile.ZipFile(path, "a") as z:
            z.writestr("xl/vbaProject.bin", b"x")
    if spec.get("size_mb"):
        body, want = path.read_bytes(), int(spec["size_mb"] * 1024 * 1024)
        n = want - len(body) - 200
        for _ in range(2):     # الأولى تقيس الزيادة الثابتة، والثانية تضبط الحجم
            path.write_bytes(body)
            with zipfile.ZipFile(path, "a", zipfile.ZIP_STORED) as z:
                z.writestr("pad.bin", b"\0" * n)
            n += want - path.stat().st_size
        assert path.stat().st_size == want
    return path


@pytest.mark.parametrize("rid,cid,kind,expect,changes", CASES, ids=[f"{c[0]}-{c[1]}" for c in CASES])
def test_case(base, tmp_path, rid, cid, kind, expect, changes):
    b, wb = base
    p = Patch(b, wb)
    settings = sch.load_settings(**BASE["settings"])
    try:
        for k, v in changes.items():        # الحذف قبل الإضافة
            if k.startswith("-"):
                p.drop(k[1:], v)
        for k, v in changes.items():
            m = re.fullmatch(r"(\w+)\[#(\d+)\]\.([\w@]+)", k)
            if m:
                p.put(m[3], v, int(m[2]) + fill.bt.TABLE_FIRST)
            elif k.startswith("+"):
                for row in v:
                    n = p.rows(k[1:])[1]
                    for f, x in row.items():
                        p.put(f, x, n)
            elif k[0] not in "@-":
                p.put(k, v)
        spec = changes.get("@file", {})
        p.file(spec)
        settings.update(changes.get("@settings", {}))
        path = write(p, wb, tmp_path / "t.xlsx", spec)
    finally:
        p.restore()
    _, res = run.check_file(path, S, settings, stages=("file", "check", "report"),
                            assets=changes.get("@assets", BASE["assets"]), review=changes.get("@review"))
    got = res[rid]
    detail = [(i.result, i.cells, i.ctx, i.reason) for i in got["insts"]]
    assert got["result"] == expect, detail
    for r in res.values():
        for i in r["insts"]:
            assert "خطأ داخلي" not in (i.reason or ""), (r["rule"]["rule_id"], i.reason)
            if i.result == "fail" and r["rule"]["stage"] != "file" and r["rule"]["rule_id"] not in ("GOV-002", "STR-004"):
                assert i.cells or i.ctx.get("cell"), r["rule"]["rule_id"]


def test_clean_file_has_no_findings(base, tmp_path):
    """الملف السليم لا يُرفض منه شيء (١٤.١/٤)."""
    b, wb = base
    wb.save(tmp_path / "c.xlsx")
    _, res = run.check_file(tmp_path / "c.xlsx", S, sch.load_settings(**BASE["settings"]), stages=("file", "check", "report"), assets=BASE["assets"])
    bad = {k: [(i.message, i.cells) for i in r["insts"] if i.result in ("fail", "not_evaluable")] for k, r in res.items() if r["result"] in ("fail", "not_evaluable")}
    assert not bad
