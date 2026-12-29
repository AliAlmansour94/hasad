"""القاموس والقواعد والإعدادات، مقروءة مرة واحدة."""
import re
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[2]


def _read(*p):
    return yaml.safe_load(ROOT.joinpath(*p).read_text(encoding="utf-8"))


class Schema:
    def __init__(self):
        self.dd = _read("schema", "data_dictionary.yaml")
        self.text = _read("schema", "template_text.yaml")
        r = _read("schema", "rules.yaml")
        self.rules_version = r["rules_version"]
        self.rules = {x["rule_id"]: {**r["rule_defaults"], **x} for x in r["rules"]}
        self.registry = _read("schema", "legal_registry.yaml")
        self.fields = {f["field_id"]: {**self.dd["field_defaults"], **f} for f in self.dd["fields"]}
        self.sheets = {s["id"]: s for s in self.dd["sheets"]}
        self.by_sheet = {s: [f for f in self.fields.values() if f["sheet"] == s] for s in self.sheets}
        self.enums = self.dd["enums"]

    def tab(self, sid):
        return self.text["tabs"].get(sid, self.sheets[sid]["label_ar"])

    def options(self, f):
        if f["type"] == "yes_no":
            return self.enums["yes_no"]
        if f.get("enum_values"):
            return {v: v for v in f["enum_values"]}
        if f["type"] == "enum":
            return self.enums[f["enum"]]

    def columns(self, f):
        """معرّفات أعمدة الحقل في الجدول ← نوعها."""
        out = {f["field_id"]: "value"}
        if f["type"] == "date":
            out[f["field_id"] + "_CALENDAR"] = "calendar"
        if f["status_column"]:
            out[f["field_id"] + "_STATUS"] = "status"
            if "not_applicable" in f["allowed_statuses"]:
                out[f["field_id"] + "_NA_REASON"] = "na_reason"
        return out

    @staticmethod
    def parse_condition(text):
        """«A = x أو B مُدخل» ← [(A, x), (B, None)]."""
        out = []
        for p in text.split(" أو "):
            m = re.fullmatch(r"(\w+) (?:= (\w+)|مُدخل)", p)
            out.append((m[1], m[2]))
        return out


def load_settings(path=None, **override):
    s = _read("config", "settings.yaml")
    if path:
        s.update(yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {})
    s.update({k: v for k, v in override.items() if v is not None})
    if s["privacy_threshold"] is None or s["privacy_threshold"] < 3:
        raise ValueError("privacy_threshold لا يقل عن 3")
    return s


def allowlist():
    return _read("config", "allowlist.yaml")
