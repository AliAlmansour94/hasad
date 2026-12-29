"""يعبئ القالب ببيانات fixture. يُستخدم في الاختبارات فقط."""
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "hasad" / "scripts"))
import build_template as bt  # noqa: E402


def filled(fixture="base.yaml", rows=None):
    data = yaml.safe_load((ROOT / "tests" / "fixtures" / fixture).read_text(encoding="utf-8"))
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
