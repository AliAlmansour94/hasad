"""يعبئ القالب ببيانات fixture. يُستخدم في الاختبارات فقط."""
import copy
import sys
from datetime import date
from pathlib import Path

import yaml
from hijridate import Gregorian

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "hasad" / "scripts"))
import build_template as bt  # noqa: E402


def filled(fixture="base.yaml", rows=None):
    """fixture: base.yaml، أو ملف يغيّر فوقه: form تُدمج، وكل جدول مذكور يُستبدل."""
    read = lambda f: yaml.safe_load((ROOT / "tests" / "fixtures" / f).read_text(encoding="utf-8"))  # noqa: E731
    data = read("base.yaml")
    if fixture != "base.yaml":
        over = read(fixture)
        data["form"].update(over.get("form", {}))
        data["tables"].update(copy.deepcopy(over.get("tables", {})))
        data["calendar_default"] = over.get("calendar_default", "gregorian")
    b = bt.build()
    if rows:  # قالب مصغر لتسريع الاختبار
        b.rows = lambda sid: rows
    wb = b.build()

    def put(fid, row, v):
        if v is None:
            return
        f = b.fields[fid]
        tab, col, r = b.pos[fid]
        ws, r = wb[tab], r or row
        assert not ws[f"{col}{r}"].protection.locked, fid
        if isinstance(v, date) and data["calendar_default"] == "hijri":
            v = Gregorian(v.year, v.month, v.day).to_hijri().isoformat()
        ws[f"{col}{r}"] = (b.options(f) or {}).get(v, v)
        if f["type"] == "date":
            ws[b.neighbour(f, r, "calendar").replace("$", "")] = b.dd["enums"]["calendar"][data["calendar_default"]]

    for k, v in data["form"].items():
        put(k, None, v)
    for t in data["tables"].values():
        for i, row in enumerate(t["rows"]):
            for c, v in zip(t["cols"], row):
                put(c, bt.TABLE_FIRST + i, v)
    return b, wb
