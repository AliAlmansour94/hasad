"""شاشة النتائج: ملف واحد مستقل، بلا إنترنت (٨.١)."""
from html import escape

from engine.values import arabic

from .view import GROUPS, count

PRIVACY = ("الفحص نفسه لا يحتاج إرسال ملف Excel إلى أي جهة. تشغيله داخل موقع Claude أو تطبيقه يعني رفع الملف إلى خوادم Anthropic، فشغّله على جهازك. "
           "وإذا أردت شرح النتائج فأعطِ Claude ملف shareable.json فقط.")
STATE = {"not_checked": "bad", "not_ready": "bad", "ready_with_notes": "warn", "ready": "good"}
ICON = {"bad": "✕", "warn": "!", "good": "✓"}
CSS = """
:root{--ink:#1f2933;--muted:#5d6b75;--line:#dde3e6;--bg:#f5f7f7;--card:#fff;--brand:#1f5c4d;--bad:#a4262c;--badbg:#fbecec;--warn:#8a5a00;--warnbg:#fff5dc;--good:#1f6b45;--goodbg:#e8f4ed;--blue:#2c5a8c}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.7 "Segoe UI",Tahoma,"Noto Sans Arabic",sans-serif}
main{max-width:960px;margin:auto;padding:28px 18px 60px}h1{font-size:30px;margin:0;line-height:1.35}h2{font-size:20px;margin:38px 0 12px}
.top{color:var(--muted);margin-bottom:14px}.top b{color:var(--brand)}
.hero{border-radius:14px;padding:24px;border:1px solid}.hero p{margin:8px 0 0;max-width:62ch}
.bad{background:var(--badbg);border-color:#e6b9bb}.warn{background:var(--warnbg);border-color:#ecd9a4}.good{background:var(--goodbg);border-color:#b5d9c4}
.bad h1{color:var(--bad)}.warn h1{color:var(--warn)}.good h1{color:var(--good)}
.axes{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:1px;background:var(--line);border:1px solid var(--line);border-radius:12px;overflow:hidden;margin-top:16px}
.axes div{background:var(--card);padding:12px 16px}.axes span{display:block;color:var(--muted);font-size:14px}.axes b{font-size:17px}
table{width:100%;border-collapse:collapse;background:var(--card);border:1px solid var(--line)}th,td{padding:9px 12px;border-bottom:1px solid var(--line);text-align:right;vertical-align:top}
th{background:#eaf0ee;font-size:14px}td.n{font-variant-numeric:tabular-nums}.wrap{overflow-x:auto}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin:22px 0 0}.filters button{font:inherit;font-size:15px;border:1px solid var(--line);background:var(--card);color:var(--ink);border-radius:8px;padding:6px 14px;cursor:pointer}
.filters button[aria-pressed=true]{background:var(--brand);border-color:var(--brand);color:#fff}.filters button:focus-visible,summary:focus-visible{outline:3px solid #8db9ab;outline-offset:2px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px;margin-bottom:10px}.card h3{margin:0 0 4px;font-size:17px}.card p{margin:4px 0}
.where{color:var(--blue);font-size:15px}.do{font-weight:600}.tag{display:inline-block;font-size:13px;border-radius:6px;padding:1px 8px;margin-inline-start:6px;font-weight:400;border:1px solid}
.tag.error{color:var(--bad);background:var(--badbg)}.tag.warning{color:var(--warn);background:var(--warnbg)}.tag.done{color:var(--good);background:var(--goodbg)}
.note,.card small,details{color:var(--muted);font-size:14px}details{margin-top:6px}.closed{opacity:.72}bdi{unicode-bidi:isolate}
footer{margin-top:44px;border-top:1px solid var(--line);padding-top:16px;color:var(--muted);font-size:14px;overflow-wrap:anywhere}[hidden]{display:none!important}
@media print{.filters{display:none}body{background:#fff}.card{break-inside:avoid}}
"""
JS = """
const bs=[...document.querySelectorAll('.filters button')];
bs.forEach(b=>b.onclick=()=>{bs.forEach(x=>x.setAttribute('aria-pressed',x===b));const r=b.dataset.role;
document.querySelectorAll('[data-r]').forEach(e=>e.hidden=r&&e.dataset.r!==r);
document.querySelectorAll('section.g').forEach(s=>s.hidden=![...s.querySelectorAll('[data-r]')].some(e=>!e.hidden))});
"""


def t(x):
    return arabic(escape(str(x)))


def place(c, limit=6):
    """«ورقة: خلية، خلية»."""
    by = {}
    for s, a in c["where"]:
        by.setdefault(s, []).append(a)
    out = []
    for s, a in by.items():
        more = f" و{len(a) - limit} غيرها" if len(a) > limit else ""
        out.append(f"ورقة «{t(s)}»: <bdi dir=ltr>{escape(', '.join(a[:limit]))}</bdi>{t(more)}")
    return " · ".join(out)


def lead(v, n, blocked_msg):
    c = v["code"]
    if c == "not_checked":
        return blocked_msg
    if c == "not_ready":
        parts = [f"{name}: {n[g]}" for g, name in (("error", "أخطاء"), ("missing", "بيانات ناقصة"), ("blocked", "فحوص تعذرت")) if n[g]]
        return "الموجود الآن: " + "، ".join(parts) + ". صححوا الملف في Excel ثم أعيدوا الفحص."
    if c == "ready_with_notes":
        return "لا خطأ يمنع المراجعة. راجعوا الملاحظات أدناه قبل إعداد التقرير."
    return "البيانات مكتملة ومتسقة حسب قواعد حصاد. هذا ليس حكمًا بالالتزام بالأنظمة ولا اعتمادًا للتقرير."


def render(v, cs, roles, meta, review_note=None):
    n, used = count(cs), [r for r in roles if any(c["role"] == r for c in cs)]
    blocked_msg = cs[0]["message"] + " " + cs[0]["action"] if cs and v["code"] == "not_checked" else ""
    if v["code"] == "not_checked":
        cs = [c for c in cs if c["group"] != "blocked"]
    s = STATE[v["code"]]
    h = [f"<!doctype html><html lang=ar dir=rtl><head><meta charset=utf-8><meta name=viewport content='width=device-width,initial-scale=1'><title>{t('نتيجة حصاد')}</title><style>{CSS}</style></head><body><main>",
         f"<div class=top><b>حصاد</b> · <bdi>{t(meta['name'])}</bdi> · {t(meta['date'])} · بصمة الملف <bdi dir=ltr>{meta['sha'][:8]}</bdi></div>",
         f"<div class='hero {s}'><h1><span aria-hidden=true>{ICON[s]}</span> {t(v['label'])}</h1><p>{t(lead(v, n, blocked_msg))}</p></div><div class=axes>"]
    for k, val in v["axes"].items():
        extra = f" <small>(فحوص تعذرت: {t(v['counts']['not_evaluable'])})</small>" if k == "التحقق الآلي" and v["counts"]["not_evaluable"] and v["code"] != "not_checked" else ""
        h.append(f"<div><span>{k}</span><b>{t(val)}</b>{extra}</div>")
    h.append("</div>")
    if review_note:
        h.append(f"<p class=note>{t(review_note)}</p>")
    if meta["limited"]:
        h.append(f"<p class=note>بيانات صرّحتم بأنها غير متاحة: {t('، '.join(meta['limited']))}</p>")
    if meta["ignored"]:
        h.append(f"<p class=note>أوراق مضافة لم تُقرأ: {t('، '.join(meta['ignored']))}</p>")
    if used and v["code"] != "not_checked":
        h.append("<h2>المطلوب من كل إدارة</h2><div class=wrap><table><tr><th>الإدارة<th>أخطاء<th>تنبيهات<th>نواقص</tr>")
        for r in used:
            m = count([c for c in cs if c["role"] == r])
            h.append(f"<tr><td>{t(roles[r])}<td class=n>{t(m['error'])}<td class=n>{t(m['warning'])}<td class=n>{t(m['missing'])}</tr>")
        h.append("</table></div><div class=filters><button aria-pressed=true data-role=''>الكل</button>")
        h += [f"<button aria-pressed=false data-role={r}>{t(roles[r])}</button>" for r in used]
        h.append("</div>")
    for g, title in GROUPS:
        part = [c for c in cs if c["group"] == g]
        if not part:
            continue
        h.append(f"<section class=g><h2>{title} ({t(n[g])})</h2>")
        if g in ("missing", "blocked"):
            if g == "blocked":
                h.append("<p class=note>التعذر ليس نجاحًا. أغلبها يُفحص تلقائيًا بعد تكملة الناقص.</p>")
            h.append("<div class=wrap><table><tr><th>الورقة<th>الخلية<th>" + ("المطلوب" if g == "missing" else "السبب") + "</tr>")
            part.sort(key=lambda c: [r for r in meta["tabs"]].index(c["sheet_id"]) if c["sheet_id"] else -1)
            for c in part:
                h.append(f"<tr data-r={c['role']}><td>{t(c['sheet'])}<td><bdi dir=ltr>{escape(', '.join(c['cells'][:4]))}</bdi><td>{t(c['message'])}" + (f"<br><small class=note>{t(c['action'])}</small>" if g == "missing" else "") + "</tr>")
            h.append("</table></div>")
        else:
            for c in part:
                tag = "<span class='tag done'>أُغلق</span>" if c["closed"] else "<span class='tag warning'>استثناء موثق</span>" if c["exception"] else ""
                h.append(f"<article class='card{' closed' if c['closed'] else ''}' data-r={c['role']}><h3>{t(c['message'])}{tag}</h3>" + (f"<p class=where>{place(c)}</p>" if c["where"] else "") +
                         f"<p class=do>{t(c['action'])}</p>" + ("<small>حصاد لا يعدّل الرقم.</small>" if c["numeric"] and g == "error" and "حصاد" not in c["action"] else ""))
                if c["response"]:
                    h.append(f"<p class=note>رد الإدارة: {t(c['response']['response'] or 'بلا رد')} · قرار المراجع: {t(c['response']['decision'] or 'لم يُحدد')}</p>")
                h.append(f"<details><summary>تفاصيل تقنية</summary>القاعدة: {t(c['title'])} · <bdi dir=ltr>{c['rule_id']} · {c['id']}</bdi></details></article>")
        h.append("</section>")
    h.append(f"<footer><p>{PRIVACY}</p><p>هذه النتيجة للملف كما كان وقت الفحص. أي تعديل بعده يحتاج فحصًا جديدًا.</p><p>إصدار القاموس <bdi>{meta['schema']}</bdi> · القواعد <bdi>{meta['rules']}</bdi> · آخر تحقق من السجل النظامي {t(meta['legal'])}</p>"
             f"<p>بصمة الملف: <bdi dir=ltr>{meta['sha']}</bdi>" + (f"<br>بصمة ملف المراجعة: <bdi dir=ltr>{meta['review_sha']}</bdi>" if meta["review_sha"] else "") + f"</p></footer></main><script>{JS}</script></body></html>")
    return "".join(h)
