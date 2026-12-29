"""محتوى التقرير السنوي من بيانات القالب (القسم ٨.٢).

النص كما أدخلته الجمعية، والرقم من خلية أو من دالة مسجلة في lineage. لا نص يُؤلَّف هنا
إلا العناوين وعبارات «لا يوجد» التي تقابل إجابة صريحة بـ«لا».
"""
import re
from decimal import Decimal
from pathlib import Path

from hijridate import Gregorian

from engine import values as V
from engine.rules import Ctx, category_groups, held

from .word import CENTER, MISSING, MUTED, WIDTH, Word, on, safe_image, tint

GREEN, GOLD = "1F5C4D", "B8923A"
MONTHS = "يناير فبراير مارس أبريل مايو يونيو يوليو أغسطس سبتمبر أكتوبر نوفمبر ديسمبر".split()
HIDDEN = "محجوب"
CLASH = f"{MISSING}: الإجابة «لا»، والجدول فيه بيانات"
REMOVED = f"{MISSING}: حُجب نص فيه ما يشبه بيانات شخصية"
DRAFT = "مسودة"


def color(c, default):
    m = re.fullmatch(r"#?([0-9A-Fa-f]{6})", c or "")
    return m[1].upper() if m else default


class Annual:
    def __init__(self, checked, report_rules, schema, settings, assets, now):
        self.data, self.s, self.now = checked["data"], schema, now
        self.x = Ctx(self.data, schema, settings)
        self.T, self.form = self.x.T, self.x.form
        self.limit = settings["privacy_threshold"]
        self.draft = checked["verdict"]["code"] == "not_ready"
        self.cards = checked["cards"]
        self.assets = {p.name.lower(): p for p in Path(assets).iterdir() if p.is_file()} if assets else {}
        self.notes, self.lineage, self.section = [], [], None
        closed = {c["id"] for c in self.cards if c["closed"]}
        self.private = {loc for rid in ("PII-001", "PII-001b") for i in checked["results"][rid]["insts"]
                        if i.result == "fail" and i.fid_hash not in closed for loc in i.cells}
        # ما منعته قواعد التقرير: كلمة بلا مصدر، وصورة بلا موافقة، وآيبان غير صحيح
        self.barred = {loc for rid in ("REP-002", "REP-003", "REP-004") for i in report_rules[rid]["insts"] if i.result == "fail" for loc in i.cells}
        for rid in ("REP-001", "REP-002", "REP-003", "REP-004", "REP-006"):
            for i in report_rules[rid]["insts"]:
                if i.result == "fail":      # تُطبع وقد يقرؤها Claude: المكان بدل ما كُتب في الخلية
                    where = self.where(i.cells[0])
                    self.notes.append(report_rules[rid]["rule"]["message_ar"].format_map({**i.ctx, "value": where, "program": where, "label": where}))
        self.year = V.arabic(self.x.v("ORG_REPORT_YEAR") or "")
        self.name = self.text("ORG_NAME") or MISSING
        for k in ("REP_COLOR_PRIMARY", "REP_COLOR_SECONDARY"):
            if self.form[k].ok and not color(self.form[k].value, None):
                self.notes.append(f"«{self.x.label(k)}» ليس رمز لون صحيحًا، فاستُخدم اللون الافتراضي. الصيغة: #1F5C4D.")
        self.title = self.text("REP_TITLE") or "التقرير السنوي"
        self.w = Word(color(self.form["REP_COLOR_PRIMARY"].value, GREEN), color(self.form["REP_COLOR_SECONDARY"].value, GOLD),
                      f"{self.title} {self.year}", self.name, now)

    def where(self, loc):
        return f"المذكور في {loc[1]} بورقة {self.s.tab(loc[0])}"

    # ═══ القيم ═══
    def at(self, c):
        return (c.sheet, c.coord)

    def track(self, value, cells, label, fn="cell"):
        self.lineage.append({"section": self.section, "label": label, "value": value, "function": fn,
                             "inputs": [{"field": c.fid, "sheet": c.sheet, "cell": c.coord} for c in cells]})

    def lines(self, c):
        """النص كما كُتب، سطرًا سطرًا."""
        if c is None or not c.ok:
            return []
        if self.at(c) in self.private:
            return [REMOVED]
        return [V.arabic(t) for t in (V.clean(q) for q in str(c.raw).splitlines()) if t]

    def text(self, fid):
        return "\n".join(self.lines(self.form[fid]))

    def show(self, c, blank=MISSING):
        """قيمة خلية للعرض. الفارغ = blank."""
        if c.status in ("unavailable", "not_measured", "under_review", "not_applicable"):
            return self.s.enums["data_status"][c.status]
        if c.status == "zero" and c.blank:
            self.track(Decimal(0), [c], self.x.label(c.fid))
            return "٠"
        if c.state == "rejected":
            return MISSING
        if not c.ok:
            return blank
        if self.at(c) in self.private:
            return REMOVED
        f, v = self.x.F[c.fid], c.value
        if isinstance(v, Decimal):
            self.track(v, [c], self.x.label(c.fid))
            return V.arabic(V.fmt(v))
        if f["type"] == "date":
            h = Gregorian(v.year, v.month, v.day).to_hijri()
            return f"{V.arabic(v.day)} {MONTHS[v.month - 1]} {V.arabic(v.year)}م\n{V.arabic(f'{h.year}/{h.month}/{h.day}')}هـ"
        opt = self.s.options(f)
        if opt:
            return opt[v]
        if f["type"] == "year_ref":
            return V.arabic(v)
        return "\n".join(self.lines(c))

    def day(self, c):
        """تاريخ في سطر واحد."""
        t = self.show(c)
        return t.replace("\n", " (") + ")" if "\n" in t else t

    def counts(self, cells, complete=False):
        """أعداد أشخاص بحجب الصغير. في مجموعة مجموعها معروف يُحجب عدد ثانٍ حتى لا يُستنتج الأول."""
        v = [c.value if c.ok and c.status in (None, "available") else None for c in cells]
        small = [q is not None and 0 < q < self.limit for q in v]
        second = None
        if complete and sum(small) == 1:
            rest = [i for i, q in enumerate(v) if q and not small[i]]
            second = min(rest, key=lambda i: v[i], default=None)
        out = []
        for i, c in enumerate(cells):
            if small[i]:
                out.append((None, f"أقل من {V.arabic(self.limit)}"))
            elif i == second:
                out.append((None, HIDDEN))
            else:
                out.append((v[i], self.show(c)))
        return out

    # ═══ القطع ═══
    def rows(self, sid):
        return self.T[sid]

    def table(self, rows, cols, blank="لم يُذكر", **k):
        """cols: [(الحقل، العنوان، العرض)]. الإلزامي الفارغ «بيان ناقص»، والاختياري blank، والعمود الاختياري الفارغ كله يُحذف."""
        keep = [c for c in cols if self.x.F[c[0]]["requirement_level"] in ("regulatory", "operational") or any(not r[c[0]].blank for r in rows)]
        body = []
        for r in rows:
            line = []
            for fid, _, _ in keep:
                must = self.x.level(self.x.F[fid], r) in ("regulatory", "operational", "conditional_active")
                line.append(self.show(r[fid], MISSING if must else blank))
            body.append(line)
        num = [i for i, c in enumerate(keep) if self.x.F[c[0]]["type"] in ("currency", "integer", "decimal")]
        self.w.table([c[1] for c in keep], body, [c[2] for c in keep], num)

    def fields(self, *fids):
        """حقول نموذج: عنوان ثم نص."""
        for fid in fids:
            c = self.form[fid]
            t = self.show(c, MISSING if self.x.level(self.x.F[fid]) != "optional" else "")
            if t:
                self.w.para(self.x.label(fid), size=10, bold=True, color=MUTED, after=0, keep=True)
                self.prose(t.split("\n") if self.x.F[fid]["type"] != "date" else [self.day(c)])

    def prose(self, lines, size=None):
        for t in lines:
            miss = t.startswith(MISSING)
            self.w.para(t, size=size, **({"bold": True, "color": "A4262C"} if miss else {}))

    def miss(self, why=None):
        self.prose([f"{MISSING}: {why}" if why else MISSING])

    def item(self, n, title):
        self.w.heading(title, 2, f"المادة ٤٣، البند {V.arabic(n)}")

    def declared(self, fid, none, sheets, inverted=False):
        """إجابة نعم/لا. تعيد True إذا كان بعدها تفصيل يُعرض."""
        c = self.form[fid]
        filled = any(self.T[s] for s in sheets)
        if not c.ok:
            self.miss("السؤال بلا إجابة")
            return False
        if (c.value == "yes") == inverted:
            self.prose([CLASH if filled else none])
            return False
        if sheets and not filled:
            self.miss("الجدول فارغ")
            return False
        return True

    def image(self, fid_cell, limit=None):
        """[(الاسم، صورة)] لما وُجد وسُمح به."""
        out = []
        if fid_cell is None or not fid_cell.ok or self.at(fid_cell) in self.private:
            return out
        for n in [V.clean(q) for q in re.split("[،,]", fid_cell.value)][:limit]:
            p = self.assets.get(n.lower())
            if p is None or p.suffix.lower() not in (".png", ".jpg", ".jpeg"):
                continue     # REP-001 ذكرته
            try:
                out.append((n, safe_image(p)))
            except Exception:  # noqa: BLE001 أي تلف في الصورة
                self.notes.append(f"الصورة «{self.where(self.at(fid_cell))}» تالفة أو ليست صورة، فلم تُدرج.")
        return out

    # ═══ الأقسام ═══
    def build(self, path):
        self.section = "cover"
        self.cover()
        sec = self.w.body_section(f"{self.name} | {self.title} {self.year}", "مسودة: البيانات غير جاهزة للمراجعة" if self.draft else None)
        if self.draft:
            for s in self.w.d.sections:
                self.w.watermark(s, DRAFT)
            self.blockers()
        self.w.para("بسم الله الرحمن الرحيم", align=CENTER, before=250, size=30, bold=True, color=self.w.head)
        p = self.w.para("المحتويات", before=0, after=14, size=22, bold=True, color=self.w.head)
        p.paragraph_format.page_break_before = True
        end = self.w.para()._p
        titles = []
        for s in self.s.dd["report_sections"][3:]:
            fn = getattr(self, "s_" + s["id"])
            self.section, before = s["id"], len(self.w.d.element.body)
            title = s["title_ar"]
            h = self.w.heading(title)
            size = len(self.w.d.element.body)
            fn()
            if len(self.w.d.element.body) == size:
                assert s["basis"] == "editorial", s["id"]
                h._p.getparent().remove(h._p)
                self.w.marks -= 1
                assert len(self.w.d.element.body) == before
                self.notes.append(f"قسم «{title}» حُذف لأنه بلا بيانات.")
            else:
                titles.append(title)
        self.w.toc(titles, end)
        del sec
        self.w.save(path)
        return titles

    def cover(self):
        w, c1 = self.w, self.w.primary
        t = w.grid(4, [21])
        for r, h in zip(t.rows, (11, 11.5, .45, 4.6)):
            w.height(r, h)
        cells = [r.cells[0] for r in t.rows]
        logo = self.image(self.form["REP_LOGO"], 1)
        p = w.cell(cells[0], align=CENTER)
        if logo:
            w.picture(p, logo[0][1], 8, 6.5, "شعار الجمعية")
        else:
            w.run(p, self.name, size=26, bold=True, color=w.head)
            if self.form["REP_LOGO"].blank:
                self.notes.append("الغلاف بلا شعار. ضع ملفه في مجلد الصور واكتب اسمه في ورقة «محتوى التقرير»، أو مرره بـ --logo.")
        ink = on(c1)
        w.cell(cells[1], self.title, fill=c1, pad=(0, 900), size=36, bold=True, color=ink)
        w.para(self.year, where=cells[1], after=6, size=30, color=ink).paragraph_format.right_indent = None
        if logo:
            w.para(self.name, where=cells[1], after=0, size=16, color=ink)
        w.cell(cells[2], fill=w.secondary, pad=(0, 0), size=1)
        reg = self.show(self.form["ORG_REGISTRATION_NO"])
        w.cell(cells[3], f"رقم التسجيل: {V.arabic(reg)}" if not reg.startswith(MISSING) else f"{MISSING}: رقم التسجيل", pad=(0, 900), size=12, color=MUTED)
        fy = self.x.report_year()
        if fy:
            w.para(f"للسنة المالية من {self.show(fy['FY_START']).split(chr(10))[0]} إلى {self.show(fy['FY_END']).split(chr(10))[0]}", where=cells[3], after=0, size=12, color=MUTED)

    def blockers(self):
        w = self.w
        w.para("ما يمنع جاهزية البيانات", size=20, bold=True, color="A4262C")
        w.para("هذه الصفحة وعلامة «مسودة» للعمل الداخلي. لا تختفيان إلا بتصحيح ملف Excel ثم إنتاج التقرير من جديد.", color=MUTED)
        bad = [c for c in self.cards if c["group"] in ("error", "missing", "blocked")]
        w.table(["الورقة", "الخلية", "الملاحظة"], [[c["sheet"] or "الملف", "، ".join(c["cells"][:3]), V.arabic(c["message"])] for c in bad[:40]], [4, 2.4, 10])
        if len(bad) > 40:
            w.para(f"و{V.arabic(len(bad) - 40)} غيرها في results.html.", color=MUTED)
        w.para().paragraph_format.page_break_before = True

    def quote(self, fid, name=None, source=None):
        c = self.form[fid]
        if not c.ok or self.at(c) in self.barred:
            return
        for t in self.lines(c):
            p = self.w.para(t, size=14, after=10)
            p.paragraph_format.line_spacing = 1.5
        if name:
            self.w.para(self.show(self.form[name]), before=14, size=13, bold=True, color=self.w.head)
        if source:
            url = self.form[source].value
            p = self.w.para("المصدر: ", before=8, size=9, color=MUTED)
            self.w.link(p, url, url=self.url(url), ltr=True, size=9, color=MUTED)

    @staticmethod
    def url(u):
        return u if re.match("https?://", u) else "https://" + u

    def s_king(self):
        self.quote("REP_KING_QUOTE", source="REP_KING_SOURCE")

    def s_crown_prince(self):
        self.quote("REP_CROWN_PRINCE_QUOTE", source="REP_CROWN_PRINCE_SOURCE")

    def s_honorary(self):
        self.quote("REP_HONORARY_MESSAGE", name="REP_HONORARY_NAME")

    def s_chair(self):
        self.quote("REP_CHAIR_MESSAGE", name="REP_CHAIR_NAME")

    def s_about(self):
        for fid in ("REP_VISION", "REP_MISSION", "REP_PRINCIPLES", "REP_VALUES", "REP_GOALS", "REP_TARGET_GROUP"):
            q = self.lines(self.form[fid])
            if q:
                self.w.heading(self.x.label(fid), 2)
                if len(q) == 1:
                    self.prose(q)
                else:
                    for t in q:
                        self.w.bullet(re.sub(r"^\s*[-•*]\s*", "", t))

    def s_org_chart(self):
        for n, im in self.image(self.form["REP_ORG_CHART"], 1):
            self.w.picture(self.w.para(align=CENTER), im, WIDTH, 20, "الهيكل التنظيمي")

    def committee(self, c):
        return next((self.show(r["COM_NAME"]) for r in self.T["GOV43_04_COMMITTEES"] if c.ok and r.v("COM_ID") == c.value), self.show(c))

    def s_board(self):
        self.item(2, "أعضاء المجلس واللجان والقيادات")
        people = self.T["GOV43_02_PEOPLE"]
        if not people:
            self.miss("لم تُدخل بيانات المجلس")
        rows = []
        for r in people:
            role = self.show(r["G02_ROLE"])
            if r.v("G02_ROLE") == "committee_member":
                role += f"\n{self.committee(r['G02_COMMITTEE'])}"
            rows.append([f"{self.show(r['G02_PERSON_NAME'])}", role] + [self.show(r[f]) for f in ("G02_CURRENT_POSITIONS", "G02_PREVIOUS_POSITIONS", "G02_QUALIFICATIONS", "G02_EXPERIENCE")])
        if rows:
            self.w.table(["الاسم", "الصفة", "الوظائف الحالية", "الوظائف السابقة", "المؤهلات", "الخبرات"], rows, [3.2, 2.6, 3, 3, 2.6, 2.6])
        self.item(4, "اللجان المنبثقة عن المجلس")
        if self.declared("GOV43_04_NO_COMMITTEES", "لا توجد لجان منبثقة عن المجلس.", ["GOV43_04_COMMITTEES"], True):
            rows = []
            for r in self.T["GOV43_04_COMMITTEES"]:
                mem = [self.show(m["COMM_PERSON_NAME"]) for m in self.T["GOV43_04_MEMBERS"] if r["COM_ID"].ok and m.v("COMM_COM_ID") == r.v("COM_ID")]
                rows.append([self.show(r["COM_NAME"]), self.show(r["COM_CHAIR_NAME"]), "\n".join(mem) or MISSING, self.show(r["COM_DECLARED_COUNT"])])
            self.w.table(["اللجنة", "رئيسها", "أعضاؤها", "الاجتماعات المنعقدة"], rows, [5, 4, 5, 3], [3])

    def s_activities(self):
        self.item(9, "الأنشطة الرئيسة")
        rows = self.T["GOV43_09_ACTIVITIES"]
        if rows:
            self.table(rows, [("ACT_NAME", "النشاط", 4), ("ACT_DESCRIPTION", "الوصف", 9.5), ("ACT_STATUS", "الحالة", 2.5)])
        else:
            self.miss("لم تُدخل الأنشطة")
        self.w.heading("الفروع", 2)
        if self.declared("GOV43_09_BRANCHES_EXIST", "لا توجد فروع للجمعية.", ["GOV43_09_BRANCHES"]):
            self.table(self.T["GOV43_09_BRANCHES"], [("BR_NAME", "الفرع", 6), ("BR_LOCATION", "الموقع", 7), ("BR_STATUS", "الحالة", 3)])

    def programs(self, kinds):
        for r in self.T["BEN_PROGRAMS"]:
            if r.v("PRG_KIND") not in kinds:
                continue
            self.w.heading(self.show(r["PRG_NAME"]), 2)
            for t in self.lines(r["PRG_DESCRIPTION"]):
                self.w.para(t)
            k = [(t, n) for (_, t), n in zip(self.counts([r["PRG_UNIQUE"]]), ["مستفيد"]) if t != MISSING]
            if r["PRG_SERVICE_COUNT"].ok:
                k.append((self.show(r["PRG_SERVICE_COUNT"]), "خدمة مقدمة"))
            if k:
                self.w.kpis(k)
            pics = [] if self.at(r["PRG_IMAGES_CONSENT"]) in self.barred else self.image(r["PRG_IMAGES"], 2)
            if pics:
                t = self.w.grid(1, [WIDTH / len(pics)] * len(pics))
                self.w.solid(t.rows[0])
                for c, (_, im) in zip(t.rows[0].cells, pics):
                    self.w.picture(self.w.cell(c, align=CENTER), im, WIDTH / len(pics) - .5, 8, f"صورة من {self.show(r['PRG_NAME'])}")
                self.w.gap()

    def s_programs(self):
        self.programs(("core",))

    def s_seasonal(self):
        self.programs(("initiative", "seasonal"))

    def s_beneficiaries(self):
        w, total = self.w, self.form["BEN_UNIQUE_TOTAL"]
        extra = [(self.show(self.form[f]), n) for f, n in (("BEN_SERVICE_TOTAL", "خدمة مقدمة"), ("BEN_VISIT_TOTAL", "زيارة أو جلسة")) if self.form[f].ok]
        if total.blank and not total.status and not extra and not self.T["BEN_CATEGORIES"]:
            return
        w.kpis([(self.counts([total])[0][1], "مستفيد"), *extra])
        d = self.form["BEN_UNIQUE_DEFINITION"]
        if d.ok:
            text = self.text("BEN_ALT_DEFINITION_TEXT") or MISSING if d.value == "alternative" else self.show(d).split(": ", 1)[-1]
            w.para(f"تعريف المستفيد: {text}", size=10, color=MUTED)
        sex = [self.form[f] for f in ("BEN_MALE_TOTAL", "BEN_FEMALE_TOTAL", "BEN_UNSPECIFIED_TOTAL")]
        if any(c.ok for c in sex):
            w.heading("حسب الجنس", 2)
            shown = [(self.x.label(c.fid), v, t) for c, (v, t) in zip(sex, self.counts(sex, True)) if not (c.fid == "BEN_UNSPECIFIED_TOTAL" and v == 0)]
            w.bars(shown)
        for name, rows, exh, exc in category_groups(self.x):
            w.heading(f"حسب {V.clean(name)}" if self.at(rows[0]["CAT_GROUP"]) not in self.private else REMOVED, 2)
            cells = [r["CAT_COUNT"] for r in rows]
            w.bars([(self.show(r["CAT_NAME"]), v, t) for r, (v, t) in zip(rows, self.counts(cells, (exh, exc) == ("yes", "yes")))])
            if exc == "no":
                w.para("قد يُحسب المستفيد في أكثر من فئة، فلا تُجمع هذه الأعداد.", size=9, color=MUTED)
            elif exh == "no":
                w.para("هذه الفئات لا تشمل كل المستفيدين.", size=9, color=MUTED)

    def stats(self, kinds):
        rows = [r for r in self.T["REPORT_STATS"] if r.v("STAT_TYPE") in kinds]
        for r in rows:
            c = r["STAT_VALUE"]
            unit = self.show(r["STAT_UNIT"], "")
            v = self.show(c)
            pct = unit in ("%", "٪", "نسبة", "نسبة مئوية")
            self.w.kpis([(v + "٪" if pct and v != MISSING else v, self.show(r["STAT_NAME"]) + ("" if pct or not unit else f" ({unit})"))])
            m = self.show(r["STAT_METHOD"], MISSING if r.v("STAT_TYPE") == "satisfaction" else "")
            if m:
                self.w.para(f"طريقة القياس: {m}", size=10, color=MUTED)

    def s_satisfaction(self):
        self.stats(("satisfaction",))

    def s_stats(self):
        self.stats(("volunteering", "partnership", "other"))

    def s_finance(self):
        w, F = self.w, self.form
        w.para(f"السنة المالية {self.show(F['FIN_YEAR'])}، والمبالغ بـ{'الريال السعودي' if F['ORG_CURRENCY'].value in (None, 'SAR') else self.show(F['ORG_CURRENCY'])}.", color=MUTED)
        if F["FIN_STATEMENT_STATUS"].value != "audited":
            st = self.show(F["FIN_STATEMENT_STATUS"])
            self.prose([f"تنبيه: حالة القوائم المالية «{st}»." if st != MISSING else f"{MISSING}: حالة القوائم المالية"])
        w.kpis([(self.show(F[f]), self.x.label(f)) for f in ("FIN_REV_TOTAL", "FIN_EXP_TOTAL", "FIN_NET_RESULT")])
        w.kpis([(self.show(F[f]), self.x.label(f)) for f in ("FIN_TOTAL_ASSETS", "FIN_TOTAL_LIABILITIES", "FIN_NET_ASSETS")])
        for total, title in (("FIN_REV_TOTAL", "مصادر الإيرادات"), ("FIN_EXP_TOTAL", "أوجه الصرف")):
            rows = [r for r in self.T["FIN_ITEMS"] if r.v("FIN_ITEM_PARENT_TOTAL") == total and r.v("FIN_ITEM_SCOPE") == "whole" and r.v("FIN_ITEM_YEAR") == F["FIN_YEAR"].value]
            if rows:
                rows.sort(key=lambda r: -(r.v("FIN_ITEM_VALUE") or 0))
                w.heading(title, 2)
                w.bars([(self.show(r["FIN_ITEM_NAME"]), r.v("FIN_ITEM_VALUE"), self.show(r["FIN_ITEM_VALUE"])) for r in rows])

        self.item(10, "نتائج الأعمال للسنوات")
        order = {r.v("FY_ID"): i for i, r in enumerate(self.x.years())}
        rows = sorted(self.T["FIN_HIST"], key=lambda r: order.get(r.v("FIN_HIST_YEAR"), 99))
        if rows:
            second = tint(w.primary, .45)
            w.legend([("الإيرادات", w.primary), ("المصروفات", second)])
            bars = []
            for r in rows:
                for f, c in (("FIN_HIST_REVENUE", w.primary), ("FIN_HIST_EXPENSES", second)):
                    bars.append((self.show(r["FIN_HIST_YEAR"]) if f == "FIN_HIST_REVENUE" else "", r.v(f), self.show(r[f]), c))
            w.bars(bars)
            self.table(rows, [("FIN_HIST_YEAR", "السنة", 2), ("FIN_HIST_REVENUE", "الإيرادات", 3), ("FIN_HIST_EXPENSES", "المصروفات", 3), ("FIN_HIST_NET_RESULT", "صافي النتيجة", 3),
                              ("FIN_HIST_SOURCE_TYPE", "نوع المصدر", 2.6), ("FIN_HIST_CHANGE_REASON", "سبب تغيير العرض", 4)], blank="لم يتغير")
        else:
            self.miss("لم تُدخل نتائج الأعمال")

        self.item(11, "الفروقات المالية الجوهرية")
        if self.declared("GOV43_11_EXISTS", "لا توجد فروقات مالية جوهرية عن السنة السابقة.", ["FIN_VARIANCE"]):
            names = {r.v("FIN_ITEM_ID"): self.show(r["FIN_ITEM_NAME"]) for r in self.T["FIN_ITEMS"] if r["FIN_ITEM_ID"].ok}
            out = []
            for r in self.T["FIN_VARIANCE"]:
                a, b = r["FIN_VAR_CURRENT"], r["FIN_VAR_PREVIOUS"]
                name = self.show(r["FIN_VAR_TOTAL"]) if r["FIN_VAR_TOTAL"].ok else names.get(r.v("FIN_VAR_ITEM_ID"), MISSING)
                pct = MISSING if not (a.ok and b.ok) else "لا تُحسب"
                if a.ok and b.ok and b.value:
                    q = round((a.value - b.value) / abs(b.value) * 100, 1)
                    self.track(q, [a, b], "نسبة التغير", "variance_pct")
                    pct = f"{V.arabic(V.fmt(q.normalize() if q else q)).replace('-', '−')}٪"
                out.append([name, self.show(b), self.show(a), pct, self.show(r["FIN_VAR_EXPLANATION"])])
            w.table(["البند", "السنة السابقة", "السنة الحالية", "التغير", "التفسير"], out, [3.4, 2.8, 2.8, 2, 5.6], [1, 2, 3])

        self.item(13, "مراجع الحسابات وتحفظاته")
        if F["FIN_STATEMENT_STATUS"].value != "audited":
            self.prose(["القوائم المالية غير مدققة، فلا يوجد تقرير مراجع يُفصح عن تحفظاته." if F["FIN_STATEMENT_STATUS"].ok else MISSING])
            return
        w.table(["مراجع الحسابات", "تاريخ التقرير", "نوع الرأي"], [[self.show(F[f]) for f in ("FIN_AUDITOR_NAME", "FIN_AUDIT_REPORT_DATE", "FIN_AUDIT_OPINION")]], [6, 5, 5])
        if self.declared("FIN_AUDIT_RESERVATION", "لا توجد تحفظات في تقرير المراجع.", []):
            self.fields("GOV43_13_DESCRIPTION", "GOV43_13_REASON", "GOV43_13_REMEDIATION")

    def s_governance(self):
        w, F = self.w, self.form
        if F["REP_GOV_SCORE"].ok:
            w.kpis([(self.show(F["REP_GOV_SCORE"]), f"نتيجة تقييم الحوكمة، سنة التقييم: {V.arabic(self.show(F['REP_GOV_SCORE_YEAR']))}")])
        self.item(1, "أحكام تعذر تطبيقها")
        if self.declared("GOV43_01_EXISTS", "لا توجد أحكام تعذر تطبيقها.", ["GOV43_01_ITEMS"]):
            self.table(self.T["GOV43_01_ITEMS"], [("G01_RULE_REF", "الحكم", 5), ("G01_REASON", "سبب التعذر", 6), ("G01_REMEDIATION", "خطة المعالجة", 6)])
        self.item(5, "تقييم أداء المجلس واللجان")
        if self.declared("GOV43_05_EXISTS", "لم يعتمد المجلس وسائل لتقييم أدائه وأداء لجانه.", []):
            self.fields("GOV43_05_SCOPE", "GOV43_05_METHOD", "GOV43_05_DATE", "GOV43_05_PROVIDER")
        self.item(6, "سياسة المكافآت وتفاصيلها")
        p = F["GOV43_06_POLICY_EXISTS"]
        self.prose([{"yes": "لدى الجمعية سياسة مكافآت.", "no": "لا توجد لدى الجمعية سياسة مكافآت."}.get(p.value, f"{MISSING}: سياسة المكافآت")])
        if self.declared("GOV43_06_PAID_EXISTS", "لم تُصرف مكافآت لأعضاء المجلس أو اللجان خلال السنة.", ["GOV43_06_REMUNERATION"]):
            self.table(self.T["GOV43_06_REMUNERATION"], [("REM_ROLE", "الصفة", 2.5), ("REM_PERSON_NAME", "الاسم", 4), ("REM_TYPE", "نوع المكافأة", 5), ("REM_AMOUNT", "المبلغ", 3), ("REM_PAYMENT_DATE", "تاريخ الصرف", 4)])
        self.item(7, "الأحكام والقرارات والعقوبات")
        if self.declared("GOV43_07_EXISTS", "لم يُفرض على الجمعية حكم أو قرار أو عقوبة أو تدبير.", ["GOV43_07_CASES"]):
            for r in self.T["GOV43_07_CASES"]:
                w.table([self.show(r["CASE_TYPE"]), " "], [["الجهة", self.show(r["CASE_AUTHORITY"])], *([["التاريخ", self.show(r["CASE_DATE"])]] if r["CASE_DATE"].ok else []),
                        *[[n, self.show(r[f])] for f, n in (("CASE_REASON", "سبب المخالفة"), ("CASE_REMEDIATION", "سبل العلاج"), ("CASE_PREVENTION", "تفادي التكرار"))]], [4, 12.6])
        self.item(8, "اجتماعات الجمعية العمومية وقراراتها")
        if self.declared("GOV43_08_EXISTS", "لم تنعقد الجمعية العمومية خلال السنة.", ["GOV43_08_GA_MEETINGS"]):
            rows = [r for r in self.T["GOV43_08_GA_MEETINGS"] if r.v("GA_MTG_HELD_STATUS") == "held"]
            if not rows:
                self.miss("لا اجتماع منعقد في الجدول")
            for r in rows:
                w.heading(f"اجتماع {self.day(r['GA_MTG_DATE'])}" + (f": {self.show(r['GA_MTG_TYPE'])}" if r["GA_MTG_TYPE"].ok else ""), 3)
                dec = [d for d in self.T["GOV43_08_DECISIONS"] if r["GA_MTG_ID"].ok and d.v("GA_DEC_MTG_ID") == r.v("GA_MTG_ID")]
                if dec:
                    w.table(["رقم القرار", "نص القرار", "حالته"], [[V.arabic(self.show(d["GA_DEC_ID"])), self.show(d["GA_DEC_TEXT"]), self.show(d["GA_DEC_STATUS"])] for d in dec], [2.4, 11.4, 2.8])
                else:
                    self.prose(["لم تصدر قرارات في هذا الاجتماع." if r.v("GA_MTG_DECISION_COUNT") == 0 else MISSING])
        self.item(12, "الأعمال والعقود ذات المصلحة")
        if self.declared("GOV43_12_EXISTS", "لا توجد أعمال أو عقود فيها مصلحة لعضو أو قيادي أو ذي علاقة.", ["GOV43_12_CONTRACTS"]):
            for r in self.T["GOV43_12_CONTRACTS"]:
                end = self.day(r["CTR_END"]) if r.v("CTR_DURATION_TYPE") == "fixed" else None
                start = f"من {self.day(r['CTR_START'])}" if r["CTR_START"].ok else ""
                span = " ".join(q for q in (self.show(r["CTR_DURATION_TYPE"]), start, f"إلى {end}" if end and end != MISSING else end or "") if q)
                money = {"fixed": "CTR_AMOUNT", "variable": "CTR_AMOUNT_BASIS"}.get(r.v("CTR_AMOUNT_STATUS"))
                w.table([self.show(r["CTR_NAME"]), " "], [["صاحب المصلحة", self.show(r["CTR_PERSON_NAME"])], ["صفته أو علاقته", self.show(r["CTR_RELATIONSHIP"])], ["طبيعة العمل", self.show(r["CTR_TYPE"])],
                        ["الشروط", self.show(r["CTR_TERMS"])], ["المدة", span], ["المبلغ", self.show(r[money]) if money else self.show(r["CTR_AMOUNT_STATUS"])]], [4, 12.6])
        self.item(14, "ما طلبه المركز من إفصاحات")
        if self.declared("GOV43_14_EXISTS", "لم يطلب المركز متطلبات أو إفصاحات إضافية.", ["GOV43_14_ITEMS"]):
            self.table(self.T["GOV43_14_ITEMS"], [("CTR14_NAME", "المتطلب", 4), ("CTR14_SOURCE", "مصدره", 3.6), ("CTR14_DATE", "تاريخه", 3.4), ("CTR14_RESPONSE", "الإفصاح", 6)])

    def s_closing(self):
        self.quote("REP_CLOSING")

    def s_contact(self):
        w = self.w
        rows = list(self.T["REPORT_LINKS"])
        groups = (("القنوات والروابط", ("website", "map", "social", "other")), ("التراخيص", ("license",)), ("حسابات التبرع", ("donation_account",)))
        site = self.form["ORG_WEBSITE"]
        for title, kinds in groups:
            items = []
            if title == "القنوات والروابط" and site.ok and not any(r.v("LINK_URL") == site.value for r in rows):
                items.append(("الموقع الإلكتروني", site.value, None))
            for r in rows:
                if r.v("LINK_TYPE") not in kinds:
                    continue
                bad = self.at(r["LINK_IBAN"]) in self.barred
                iban = re.sub(r"\s", "", r.v("LINK_IBAN")).translate(V.DIGITS).upper() if r["LINK_IBAN"].ok and not bad else None
                if iban or r["LINK_URL"].ok:
                    items.append((self.show(r["LINK_LABEL"]), r.v("LINK_URL"), iban))
                elif not bad:
                    self.notes.append(f"صف {V.arabic(r.n)} في ورقة «{self.s.tab('REPORT_LINKS')}» بلا رابط ولا آيبان، فلم يُدرج.")
            if not items:
                continue
            w.heading(title, 2)
            t = w.grid(len(items), [3, WIDTH - 3])
            for row, (label, url, iban) in zip(t.rows, items):
                w.solid(row)
                p = w.cell(row.cells[0], line="D9DFE2", align=CENTER)
                w.picture(p, w.qr(self.url(url) if url else iban), 2.4, 2.4, f"رمز {label}")
                w.cell(row.cells[1], label, line="D9DFE2", size=12, bold=True)
                if iban:
                    w.para(" ".join(iban[i:i + 4] for i in range(0, 24, 4)), where=row.cells[1], after=0, size=11, ltr=True)
                if url:
                    w.link(w.para(where=row.cells[1], after=0), url, url=self.url(url), ltr=True, size=9.5, color=MUTED)
            w.gap()

    def meetings(self, body, title, declared, com=None):
        w = self.w
        n = self.show(declared)
        w.para(f"عدد الاجتماعات المنعقدة خلال السنة: {n}", bold=n == MISSING or None, color="A4262C" if n == MISSING else None, keep=True)
        rows = sorted(held(self.x, body, com), key=lambda r: (r.v("MTG_DATE") is None, r.v("MTG_DATE") or self.now.date(), r.n))
        if not rows:
            if declared.value != 0:
                self.miss("لا اجتماعات منعقدة في الجدول")
            return
        att = {(a.v("ATT_MTG_ID"), a.v("ATT_PERSON_NAME")): self.show(a["ATT_STATUS"]) for a in self.T["GOV43_ATTENDANCE"] if a["ATT_PERSON_NAME"].ok}
        ids = {r.v("MTG_ID") for r in rows if r["MTG_ID"].ok}
        people = {}
        for a in self.T["GOV43_ATTENDANCE"]:
            if a.v("ATT_MTG_ID") in ids and a["ATT_PERSON_NAME"].ok:
                people.setdefault(a.v("ATT_PERSON_NAME"), self.show(a["ATT_PERSON_NAME"]))
        for k in range(0, len(rows), 5):
            part = rows[k:k + 5]
            heads = ["العضو"] + [f"الاجتماع {V.arabic(k + i + 1)}\n{self.show(r['MTG_DATE'])}" for i, r in enumerate(part)]
            body_rows = [[shown] + [att.get((r.v("MTG_ID"), p), "غير مسجل") for r in part] for p, shown in people.items()]
            w.table(heads, body_rows or [[MISSING] + [""] * len(part)], [4] + [2.6] * len(part), range(1, len(part) + 1))

    def s_appendix(self):
        self.item(3, "اجتماعات مجلس الإدارة وحضورها")
        self.meetings("board", "مجلس الإدارة", self.form["GOV43_03_DECLARED_COUNT"])
        self.item(4, "اجتماعات اللجان وحضورها")
        c = self.form["GOV43_04_NO_COMMITTEES"]
        if c.value == "yes":
            self.prose(["لا توجد لجان منبثقة عن المجلس."])
        elif not self.T["GOV43_04_COMMITTEES"]:
            self.miss("اللجان غير مدخلة")
        else:
            for r in self.T["GOV43_04_COMMITTEES"]:
                self.w.heading(self.show(r["COM_NAME"]), 3)
                self.meetings("committee", "", r["COM_DECLARED_COUNT"], r.v("COM_ID") or "؟")
