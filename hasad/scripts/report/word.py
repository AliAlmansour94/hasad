"""أدوات Word: فقرات وجداول وأعمدة بيانية من اليمين لليسار. لا يعرف شيئًا عن حصاد."""
import io
import re

import qrcode
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageOps

FONT = "Segoe UI"
INK, MUTED, LINE, BAD = "1F2933", "5D6B75", "D9DFE2", "A4262C"
WIDTH = 16.6          # عرض النص بالسنتيمتر
MISSING = "بيان ناقص"
CENTER = WD_ALIGN_PARAGRAPH.CENTER
ILLEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
# ترتيب العناصر داخل الفقرة والجدول كما يشترطه Word
P_AFTER_BIDI = ("w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:jc", "w:textDirection",
                "w:textAlignment", "w:outlineLvl", "w:rPr", "w:sectPr")


def el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def tint(color, share):
    """يمزج اللون بالأبيض."""
    return "".join(f"{round(int(color[i:i + 2], 16) * share + 255 * (1 - share)):02X}" for i in (0, 2, 4))


def contrast(a, b):
    def lum(c):
        x = [int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        x = [v / 12.92 if v <= .03928 else ((v + .055) / 1.055) ** 2.4 for v in x]
        return .2126 * x[0] + .7152 * x[1] + .0722 * x[2]
    hi, lo = sorted((lum(a), lum(b)), reverse=True)
    return (hi + .05) / (lo + .05)


def on(color):
    """لون نص مقروء فوق الخلفية."""
    return "FFFFFF" if contrast(color, "FFFFFF") >= 4.5 else INK


def safe_image(path, limit=1600):
    """يعيد ترميز الصورة: بلا بيانات الموقع والكاميرا، وبحجم معقول. يرفع OSError إذا كانت تالفة."""
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        im.thumbnail((limit, limit))
        alpha = im.mode in ("RGBA", "LA", "P")
        im = im.convert("RGBA" if alpha else "RGB")
        clean = Image.new(im.mode, im.size)
        clean.paste(im)
    out = io.BytesIO()
    clean.save(out, "PNG") if alpha else clean.save(out, "JPEG", quality=88)
    out.seek(0)
    return out, clean.size


def fit(size, w, h):
    """(عرض، ارتفاع) بالسنتيمتر داخل الإطار بلا تشويه."""
    k = min(w / size[0], h / size[1])
    return Cm(size[0] * k), Cm(size[1] * k)


class Word:
    def __init__(self, primary, secondary, title, author, now):
        self.primary, self.secondary = primary, secondary
        # لون العناوين على الأبيض: الأساسي إن كان مقروءًا
        self.head = primary if contrast(primary, "FFFFFF") >= 4.5 else INK
        self.d = Document()
        self.marks = 0
        p = self.d.core_properties
        p.title, p.author, p.last_modified_by, p.comments, p.language = title, author, author, "", "ar-SA"
        p.created = p.modified = now.replace(tzinfo=None)
        self.d.settings.element.find(qn("w:zoom")).set(qn("w:percent"), "100")
        self.styles()
        self.page(self.d.sections[0], margins=0)

    def styles(self):
        for name, size, before, after, color in (("Normal", 11, 0, 6, INK), ("Heading 1", 22, 0, 12, self.head), ("Heading 2", 15, 16, 6, self.head), ("Heading 3", 12, 10, 3, INK), ("toc 1", 13, 5, 5, INK)):
            try:
                s = self.d.styles[name]
            except KeyError:
                s = self.d.styles.add_style(name, 1, builtin=True)
                s.base_style = self.d.styles["Normal"]
            s.font.size, s.font.bold, s.font.italic = Pt(size), name.startswith("Heading"), False
            s.font.color.rgb = RGBColor.from_string(color)
            r = s.element.get_or_add_rPr()
            for old in [e for t in ("rFonts", "bCs", "iCs", "szCs") for e in r.findall(qn("w:" + t))]:
                r.remove(old)
            r.insert(0, el("w:rFonts", ascii=FONT, hAnsi=FONT, cs=FONT, eastAsia=FONT))
            r.find(qn("w:sz")).addnext(el("w:szCs", val=size * 2))
            if name.startswith("Heading"):
                r.find(qn("w:b")).addnext(el("w:bCs"))
            f = s.paragraph_format
            f.space_before, f.space_after, f.line_spacing = Pt(before), Pt(after), 1.15
            f.keep_with_next = name.startswith("Heading")
            self.bidi(s.element.get_or_add_pPr())

    @staticmethod
    def bidi(ppr):
        if ppr.find(qn("w:bidi")) is None:
            ppr.insert_element_before(el("w:bidi"), *P_AFTER_BIDI)

    def page(self, s, margins=2.2):
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(margins)
        s.header_distance = s.footer_distance = Cm(1 if margins else 0)
        x = s._sectPr
        if x.find(qn("w:bidi")) is None:
            x.insert_element_before(el("w:bidi"), "w:rtlGutter", "w:docGrid", "w:printerSettings")

    # ── نص ──
    def run(self, p, text, size=None, bold=None, color=None, ltr=False):
        r = p.add_run(ILLEGAL.sub("", str(text)))
        f = r.font
        if size:
            f.size = Pt(size)
        if bold is not None:
            f.bold = bold
        if color:
            f.color.rgb = RGBColor.from_string(color)
        x = r._r.get_or_add_rPr()
        if bold:
            x.insert_element_before(el("w:bCs"), "w:i", "w:iCs", "w:color", "w:sz", "w:szCs", "w:rtl", "w:lang")
        if size:
            x.insert_element_before(el("w:szCs", val=round(size * 2)), "w:rtl", "w:lang")
        if not ltr:
            x.insert_element_before(el("w:rtl"), "w:cs", "w:lang")
        return r

    def para(self, text="", where=None, style=None, align=None, before=None, after=None, keep=False, **k):
        p = (where or self.d).add_paragraph(style=style)
        self.bidi(p._p.get_or_add_pPr())
        if align is not None:
            p.alignment = align
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if keep:
            p.paragraph_format.keep_with_next = True
        if text:
            self.run(p, text, **k)
        return p

    def heading(self, text, level=1, tag=None):
        p = self.para(text, style=f"Heading {level}")
        if level == 1:
            p.paragraph_format.page_break_before = True
            p._p.get_or_add_pPr().insert_element_before(
                parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="6" w:color="{self.secondary}"/></w:pBdr>'),
                "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:bidi")
            self.marks += 1
            a, b = el("w:bookmarkStart", id=self.marks, name=f"_Toc_h{self.marks}"), el("w:bookmarkEnd", id=self.marks)
            p._p.insert(1, a)
            p._p.append(b)
        if tag:
            self.run(p, "   " + tag, size=9, bold=False, color=MUTED)
        return p

    def bullet(self, text):
        p = self.para(after=3)
        p.paragraph_format.right_indent = None
        ind = el("w:ind", left=360, hanging=260)
        p._p.get_or_add_pPr().insert_element_before(ind, "w:contextualSpacing", "w:mirrorIndents", "w:jc", "w:outlineLvl", "w:rPr", "w:sectPr")
        self.run(p, "•  ", color=self.head, bold=True)
        self.run(p, text)

    def link(self, p, text, url=None, anchor=None, ltr=False, **k):
        h = OxmlElement("w:hyperlink")
        if url:
            h.set(qn("r:id"), p.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True))
        else:
            h.set(qn("w:anchor"), anchor)
        r = self.run(p, text, ltr=ltr, **k)._r
        p._p.append(h)
        h.append(r)

    def field(self, p, code, shown="", **k):
        for kind in ("begin", None, "separate", "text", "end"):
            r = self.run(p, shown if kind == "text" else "", **k)
            if kind is None:
                t = OxmlElement("w:instrText")
                t.set(qn("xml:space"), "preserve")
                t.text = f" {code} "
                r._r.append(t)
            elif kind != "text":
                r._r.append(el("w:fldChar", fldCharType=kind))

    def toc(self, titles, at):
        """فهرس Word حقيقي، محتواه جاهز بلا أرقام صفحات؛ تظهر بتحديثه (F9)."""
        for i, t in enumerate(titles, 1):
            p = self.para(style="toc 1")
            if i == 1:
                for kind in ("begin", "code", "separate"):
                    r = self.run(p, "")
                    if kind == "code":
                        x = OxmlElement("w:instrText")
                        x.set(qn("xml:space"), "preserve")
                        x.text = ' TOC \\o "1-1" \\h \\z '
                        r._r.append(x)
                    else:
                        r._r.append(el("w:fldChar", fldCharType=kind))
            self.link(p, t, anchor=f"_Toc_h{i}")
            if i == len(titles):
                self.run(p, "")._r.append(el("w:fldChar", fldCharType="end"))
            at.addprevious(p._p)

    # ── جداول ──
    def grid(self, rows, widths, where=None):
        t = (where or self.d).add_table(rows, len(widths))
        t.alignment, t.autofit = WD_TABLE_ALIGNMENT.CENTER, False
        x = t._tbl.tblPr
        x.insert_element_before(el("w:bidiVisual"), "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW", "w:jc", "w:tblCellSpacing",
                                "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
        for c, w in zip(t.columns, widths):
            c.width = Cm(w)
        for r in t.rows:
            for c, w in zip(r.cells, widths):
                c.width = Cm(w)
        return t

    def cell(self, c, text="", fill=None, line=None, pad=(90, 110), align=None, ltr=False, **k):
        x = c._tc.get_or_add_tcPr()
        for old in x.findall(qn("w:shd")) + x.findall(qn("w:tcBorders")) + x.findall(qn("w:tcMar")):
            x.remove(old)
        order = ("w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")
        if line:
            x.insert_element_before(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="0" w:color="{line}"/></w:tcBorders>'), "w:shd", *order)
        if fill:
            x.insert_element_before(el("w:shd", val="clear", color="auto", fill=fill), *order)
        v, h = pad
        x.insert_element_before(parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{v}" w:type="dxa"/><w:left w:w="{h}" w:type="dxa"/><w:bottom w:w="{v}" w:type="dxa"/><w:right w:w="{h}" w:type="dxa"/></w:tcMar>'), *order[2:])
        x.append(el("w:vAlign", val="center"))
        p = c.paragraphs[0]
        self.bidi(p._p.get_or_add_pPr())
        p.paragraph_format.space_after = Pt(0)
        if align is not None:
            p.alignment = align
        for i, part in enumerate(str(text).split("\n") if text != "" else []):
            if i:
                p = self.para(where=c, after=0, align=align)
            miss = part.startswith(MISSING)
            self.run(p, part, ltr=ltr, **({**k, "color": BAD, "bold": True} if miss else k))
        return p

    @staticmethod
    def solid(row, head=False):
        """لا ينقسم الصف بين صفحتين، والعنوان يتكرر."""
        x = row._tr.get_or_add_trPr()
        x.append(el("w:cantSplit"))
        if head:
            x.append(el("w:tblHeader"))

    def table(self, heads, rows, widths=None, numeric=()):
        n = len(heads)
        widths = widths or [1] * n
        widths = [w * WIDTH / sum(widths) for w in widths]
        t = self.grid(len(rows) + 1, widths)
        self.solid(t.rows[0], True)
        for i, (c, h) in enumerate(zip(t.rows[0].cells, heads)):
            self.cell(c, h, align=CENTER if i in numeric else None, fill=self.primary, size=10, bold=True, color=on(self.primary))
        for r, row in zip(list(t.rows)[1:], rows):
            self.solid(r)
            for i, (c, v) in enumerate(zip(r.cells, row)):
                self.cell(c, v, line=LINE, size=10, bold=True if i == 0 else None, align=CENTER if i in numeric else None)
        self.gap()
        return t

    def gap(self, size=6):
        p = self.para(after=0)
        p.paragraph_format.line_spacing = Pt(size)

    def kpis(self, items):
        """بطاقات أرقام، أربع في الصف."""
        for k in range(0, len(items), 4):
            part = items[k:k + 4]
            gaps = len(part) - 1
            w = (WIDTH - .3 * gaps) / len(part)
            t = self.grid(1, [x for i in range(len(part)) for x in ([.3, w] if i else [w])])
            self.solid(t.rows[0])
            for i, (value, label) in enumerate(part):
                c = t.rows[0].cells[i * 2]
                small = len(str(value)) > 11
                self.cell(c, value, fill=tint(self.primary, .1), pad=(160, 80), align=CENTER, size=13 if small else 20, bold=True, color=self.head)
                self.para(label, where=c, after=0, align=CENTER, size=9.5, color=MUTED)
            self.gap()

    def bars(self, items, color=None):
        """أعمدة أفقية من خلايا جدول: (الاسم، القيمة أو None، النص، لون اختياري)."""
        units, top = 60, max((abs(v) for _, v, *_ in items if v is not None), default=0)
        label_w, value_w = 4.6, 3.2
        unit = (WIDTH - label_w - value_w) / units
        t = self.grid(len(items), [label_w, *[unit] * units, value_w])
        for r, (name, v, text, *own) in zip(t.rows, items):
            self.solid(r)
            cells = list(r.cells)
            self.cell(cells[0], name, pad=(50, 60), size=10)
            self.cell(cells[-1], text, pad=(50, 60), size=10, bold=True)
            n = 0 if v is None or not top else max(1 if v else 0, round(abs(v) / top * units))
            for a, b, fill in ((1, n, own[0] if own else color or self.primary), (n + 1, units, None)):
                if a <= b:
                    m = cells[a].merge(cells[b]) if a < b else cells[a]
                    x = m._tc.get_or_add_tcPr()
                    self.cell(m, fill=fill, pad=(0, 0))
                    # فراغ أبيض بين الأعمدة
                    x.insert_element_before(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="single" w:sz="36" w:space="0" w:color="FFFFFF"/><w:bottom w:val="single" w:sz="36" w:space="0" w:color="FFFFFF"/></w:tcBorders>'), "w:shd", "w:noWrap", "w:tcMar", "w:vAlign")
        self.gap()

    def legend(self, items):
        p = self.para(after=4, keep=True)
        for name, color in items:
            self.run(p, "■ ", color=color, size=11)
            self.run(p, name + "     ", size=10, color=MUTED)

    # ── صور ──
    def picture(self, p, image, w, h, alt):
        stream, size = image
        stream.seek(0)
        a, b = fit(size, w, h)
        pic = p.add_run().add_picture(stream, a, b)
        pic._inline.docPr.set("descr", alt)

    @staticmethod
    def qr(text):
        im = qrcode.make(text, box_size=8, border=2).get_image().convert("RGB")
        out = io.BytesIO()
        im.save(out, "PNG")
        out.seek(0)
        return out, im.size

    # ── الصفحات ──
    def body_section(self, name, draft):
        s = self.d.add_section(WD_SECTION.NEW_PAGE)
        self.page(s)
        for part in (s.header, s.footer):
            part.is_linked_to_previous = False
            self.bidi(part.paragraphs[0]._p.get_or_add_pPr())
        self.run(s.header.paragraphs[0], name, size=9, color=MUTED)
        if draft:
            self.run(s.header.paragraphs[0], "   |   " + draft, size=9, bold=True, color=BAD)
        f = s.footer.paragraphs[0]
        f.alignment = CENTER
        self.field(f, "PAGE", "1", size=9, color=MUTED)
        x = s._sectPr
        x.insert_element_before(el("w:pgNumType", start=1), "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid")
        return s

    def watermark(self, section, text):
        """علامة مائلة خلف النص في رأس القسم."""
        section.header.is_linked_to_previous = False
        p = section.header.paragraphs[0]
        n = len(self.d.sections)
        p._p.append(parse_xml(
            f'<w:r {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:pict>'
            '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/></v:formulas><v:path textpathok="t" o:connecttype="rect"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
            f'<v:shape id="HasadDraft{n}" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:380pt;height:150pt;rotation:315;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:page;mso-position-vertical:center;mso-position-vertical-relative:page" fillcolor="#c9c9c9" stroked="f"><v:fill opacity=".45"/><v:textpath style="font-family:&quot;{FONT}&quot;;font-size:1pt;font-weight:bold" string="{text}"/></v:shape>'
            '</w:pict></w:r>'))

    def height(self, row, cm):
        row.height, row.height_rule = Cm(cm), WD_ROW_HEIGHT_RULE.EXACTLY

    def save(self, path):
        self.d.save(path)
