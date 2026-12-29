"""يبني hasad.skill (ملف zip) من مجلد hasad. python tools/pack.py [المسار]"""
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def pack(out):
    files = sorted(p for p in (ROOT / "hasad").rglob("*") if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".pyc")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for p in files:
            z.write(p, p.relative_to(ROOT).as_posix())
        z.write(ROOT / "LICENSE", "hasad/LICENSE")
    return out


if __name__ == "__main__":
    print(pack(Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "hasad.skill")))
