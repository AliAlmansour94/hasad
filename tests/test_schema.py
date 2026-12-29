"""يفحص القاموس والقواعد والسجل والحالات نفسها. لا يحتاج المحرك."""
import glob, os, re
import pytest, yaml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
def load(*p):
    with open(os.path.join(ROOT, *p), encoding="utf-8") as f:
        return yaml.safe_load(f)

DD = load("hasad", "schema", "data_dictionary.yaml")
RULES = load("hasad", "schema", "rules.yaml")
REG = load("hasad", "schema", "legal_registry.yaml")
BASE = load("tests", "fixtures", "base.yaml")
F = {f["field_id"]: f for f in DD["fields"]}
SHEETS = {s["id"]: s for s in DD["sheets"]}
R = {r["rule_id"]: r for r in RULES["rules"]}
OBL = {o["id"]: o for o in REG["obligations"]}
CASES = {}
for p in sorted(glob.glob(os.path.join(ROOT, "tests", "cases", "*.yaml"))):
    for k, v in load(p).items():
        assert k not in CASES, k
        CASES[k] = v
SUFFIX = ("status", "calendar", "na_reason")


def options(f):
    if f["type"] == "yes_no": return set(DD["enums"]["yes_no"])
    if f.get("enum_values"): return set(f["enum_values"])
    if f["type"] == "enum": return set(DD["enums"][f["enum"]])


def check_value(fid, v, where):
    if v is None or isinstance(v, dict): return
    opt = options(F[fid])
    if opt: assert v in opt, (where, fid, v)
    if F[fid]["type"] == "date": assert not isinstance(v, str), (where, fid, v)


def check_key(key, v, where, sheet=None):
    fid, _, suf = key.partition("@")
    assert fid in F, (where, key)
    if sheet: assert F[fid]["sheet"] == sheet, (where, key)
    else: assert SHEETS[F[fid]["sheet"]]["layout"] == "form", (where, key)
    if suf: assert suf in SUFFIX, (where, key)
    if suf == "status": assert v is None or v in F[fid]["allowed_statuses"], (where, key, v)
    elif not suf: check_value(fid, v, where)


def test_ids_unique():
    assert len(F) == len(DD["fields"]) and len(R) == len(RULES["rules"])
    assert len(SHEETS) == len(DD["sheets"]) <= 40


def test_no_yaml_boolean_keys():
    def walk(x):
        if isinstance(x, dict):
            assert not any(isinstance(k, bool) for k in x), x
            for v in x.values(): walk(v)
        elif isinstance(x, list):
            for v in x: walk(v)
    for d in (DD, RULES, REG, BASE, CASES): walk(d)


@pytest.mark.parametrize("fid", list(F))
def test_field(fid):
    f = F[fid]
    assert f["sheet"] in SHEETS and f["type"] in DD["types"]
    assert f.get("requirement_level", "operational") in DD["enums"]["requirement_level"]
    assert f.get("classification", "internal") in DD["enums"]["classification"]
    if f["type"] == "enum": assert f.get("enum") in DD["enums"] or f.get("enum_values")
    # GOV-006: كل مرجع نظامي من السجل ومتحقق منه
    if f.get("legal_ref"): assert OBL[f["legal_ref"]]["status"] == "verified"
    if f.get("requirement_level") == "regulatory": assert f.get("legal_ref"), "نظامي بلا مرجع"
    if f.get("requirement_level") == "conditional": assert f.get("condition")
    for k in ("foreign_key", "suggest_from", "exclusive_with"):
        if f.get(k): assert f[k] in F
    for part in re.split(" أو ", f.get("condition") or ""):
        if not part: continue
        m = re.fullmatch(r"(\w+) (?:= (\w+)|مُدخل)", part)
        assert m and m[1] in F, part
        if m[2]: assert m[2] in options(F[m[1]]), part
    for r in f.get("related_rules", []): assert r in R, r


@pytest.mark.parametrize("rid", list(R))
def test_rule(rid):
    r = R[rid]
    assert r["class"] in ("error", "warning", "info")
    assert r["severity"] in ("critical", "high", "medium", "low", "by_requirement")
    assert re.fullmatch(r"[a-z_0-9]+", r["check"]) and r["title_ar"] and r["message_ar"] and r["action_ar"]
    assert r.get("stage", "check") in RULES["stages"]
    if r.get("legal_ref"): assert OBL[r["legal_ref"]]["status"] == "verified"
    # الرسالة للمستخدم: لا معرّفات تقنية
    for k in ("title_ar", "message_ar", "action_ar"):
        assert not re.search(r"[A-Z]{2,}\d*_|not_evaluable|\b(null|yes|no)\b", re.sub(r"\{\w+\}", "", r[k])), r[k]
    def walk(x):
        if isinstance(x, dict):
            for k, v in x.items(): walk(k); walk(v)
        elif isinstance(x, list):
            for v in x: walk(v)
        elif isinstance(x, str) and re.fullmatch(r"[A-Z][A-Z0-9]*(_[A-Z0-9]+)+", x):
            assert x in F or x in SHEETS or x in DD["gov43_groups"] or x in DD["enums"]["roles"], x
    walk(r.get("params", {}))


@pytest.mark.parametrize("rid", list(R))
def test_cases(rid):
    cs = CASES[rid]
    kinds = {c[1] for c in cs}
    assert {"fail", "boundary"} <= kinds and kinds & {"pass", "not_applicable"}
    assert len({c[0] for c in cs}) == len(cs)
    for cid, kind, expect, ch in cs:
        w = f"{rid}/{cid}"
        assert expect in ("pass", "fail", "not_applicable", "not_evaluable"), w
        if kind != "boundary": assert kind == expect, w
        for k, v in ch.items():
            if k.startswith("@"):
                assert k in ("@file", "@settings", "@review", "@assets"), w; continue
            m = re.fullmatch(r"(\w+)\[#(\d+)\]\.([\w@]+)", k)
            if m:
                t = BASE["tables"][m[1]]
                assert int(m[2]) < len(t["rows"]), w
                check_key(m[3], v, w, m[1])
            elif k[0] == "+":
                for row in v:
                    for c, x in row.items(): check_key(c, x, w, k[1:])
            elif k[0] == "-":
                assert v == "all" or max(v) < len(BASE["tables"][k[1:]]["rows"]), w
            else: check_key(k, v, w)


def test_all_cases_have_rules():
    assert set(CASES) == set(R)


def test_spec_matches_rules():
    spec = open(glob.glob(os.path.join(ROOT, "docs", "SPEC_v*.md"))[0], encoding="utf-8").read()
    rows = {}
    for m in re.finditer(r"^\| ((?:STR|BEN|FIN|GOV|XSH|PII|REP)-\d+[bc]?) \|(.*)$", spec, re.M):
        rows[m[1]] = m[2]
    assert set(rows) == {x for x in R if not x.startswith("GOV43")}
    for rid, text in rows.items():
        m = re.search(r"\b(error|warning|info)/(critical|high|medium|low)\b", text)
        if m: assert (R[rid]["class"], R[rid]["severity"]) == (m[1], m[2]), rid


def test_base_fixture():
    for k, v in BASE["form"].items(): check_key(k, v, "base")
    vals = {}
    for sh, t in BASE["tables"].items():
        assert len(set(t["cols"])) == len(t["cols"])
        for row in t["rows"]:
            assert len(row) == len(t["cols"]), (sh, row)
            for c, v in zip(t["cols"], row):
                check_key(c, v, "base", sh); vals.setdefault(c, set()).add(v)
    # المراجع كلها موجودة
    def ref(fid, v):
        t = "FY_ID" if F[fid]["type"] == "year_ref" else F[fid].get("foreign_key")
        if t and v is not None: assert v in vals[t], (fid, v)
    for k, v in BASE["form"].items(): ref(k, v)
    for c, vs in vals.items():
        for v in vs: ref(c, v)


def test_report_covers_article_43():
    got = set()
    for s in DD["report_sections"]: got |= set(s.get("gov43", []))
    assert got == set(range(1, 15))
