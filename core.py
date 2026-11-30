"""Shared model + two renderers (HTML preview, .docx) for the email-style notice."""
import re, io, html
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

LINK = RGBColor(0x1A, 0x55, 0xC8)
GREY = RGBColor(0x55, 0x55, 0x55)
EMAIL_RE = re.compile(r"(<[^<>@\s]+@[^<>\s]+>)")
BOLD_RE = re.compile(r"(\*\*.+?\*\*)")

DEFAULTS = dict(
    header_right="Your Name <your.name@example.edu>",
    subject="Notice: Subject goes here",
    msg_label="1 message",
    fwd_name="Director Office", fwd_email="director@example.edu",
    time_text="Mon, Dec 1, 2026 at 10:15 AM",
    to_line="All Staff <allstaff@example.edu>",
    show_fwd=True,
    f_from="Registrar Office <registrar@example.edu>",
    f_date="Mon, Dec 1, 2026 at 9:40 AM",
    f_subject="Notice: Subject goes here",
    f_to="Recipient Name <recipient@example.edu>",
    f_cc="",
    body=("Dear Recipient,\n\nThis is to inform you that the **event** has been scheduled "
          "as per the details given below:\n\n**Date:** 5th Dec 2026\n**Time:** 11:30 AM onwards\n"
          "**Venue:** Seminar Hall\n\nKindly note the following instructions:\n\n"
          "1. First instruction.\n2. Second instruction.\n3. Third instruction.\n\nRegards,"),
    signature="Registrar (Academic),\nExample University,\nCity, State\nwww.example.edu",
    footer_text="",
    font="Arial", size=10.5,
)

# ---------- parsing ----------
def parse_body(text):
    """-> list of ('p'|'num'|'bul'|'gap', payload)."""
    out = []
    for ln in text.split("\n"):
        s = ln.rstrip()
        if not s.strip():
            out.append(("gap", ""))
        elif (m := re.match(r"^\s*(\d+)[.)]\s+(.*)", s)):
            out.append(("num", (m.group(1), m.group(2))))
        elif (m := re.match(r"^\s*[-*•]\s+(.*)", s)):
            out.append(("bul", m.group(1)))
        else:
            out.append(("p", s))
    return out

def split_bold(t):
    return [(p[2:-2], True) if p.startswith("**") and p.endswith("**") and len(p) > 4 else (p, False)
            for p in BOLD_RE.split(t) if p]

def split_email(t):
    return [(p, bool(EMAIL_RE.fullmatch(p))) for p in EMAIL_RE.split(t) if p]

# ---------- HTML preview ----------
def _h_inline(t):
    s = html.escape(t)
    s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
    return re.sub(r"(&lt;[^&@\s]+@[^&\s]+?&gt;)", r'<span class="lk">\1</span>', s)

def render_html(d):
    f, sz = d["font"], d["size"]
    rows = []
    if d["show_fwd"]:
        lines = [f"From: <b>{_h_inline(d['f_from'])}</b>", f"Date: {html.escape(d['f_date'])}",
                 f"Subject: {html.escape(d['f_subject'])}", f"To: {_h_inline(d['f_to'])}"]
        if d["f_cc"].strip():
            lines.append(f"Cc: {_h_inline(d['f_cc'])}")
        rows.append('<div class="fwd">---------- Forwarded message ---------<br>' + "<br>".join(lines) + "</div>")
    body, in_list = [], None
    for kind, v in parse_body(d["body"]):
        if kind == "num":
            body.append(f'<div class="li"><span class="n">{v[0]}.</span><span>{_h_inline(v[1])}</span></div>')
        elif kind == "bul":
            body.append(f'<div class="li"><span class="n">•</span><span>{_h_inline(v)}</span></div>')
        elif kind == "gap":
            body.append('<div style="height:.7em"></div>')
        else:
            body.append(f"<div>{_h_inline(v)}</div>")
    sig = "<br>".join(html.escape(x) for x in d["signature"].split("\n"))
    foot = f'<div class="foot">{html.escape(d["footer_text"])}</div>' if d["footer_text"].strip() else ""
    return f"""<style>
body{{background:#e6e8eb;margin:0;padding:18px}}
.page{{background:#fff;width:720px;max-width:100%;margin:auto;padding:38px 42px;box-shadow:0 2px 10px #0003;
font-family:{f},Arial,sans-serif;font-size:{sz+2}px;color:#111;line-height:1.45;box-sizing:border-box;min-height:1000px}}
.hr{{border-top:1px solid #999;margin:6px 0}} .right{{text-align:right;font-weight:bold;font-size:{sz+1}px;margin-bottom:10px}}
h1{{font-size:{sz+6}px;margin:6px 0 0}} .sub{{color:#444;font-size:{sz}px}}
.meta{{display:flex;justify-content:space-between;font-size:{sz+1}px;margin:6px 0 18px}}
.fwd{{font-size:{sz+.5}px;margin:0 0 22px 28px;line-height:1.35}} .lk{{color:#1a55c8}}
.li{{display:flex;gap:10px;margin:3px 0 3px 22px}} .n{{min-width:18px}}
.sig{{margin-top:28px;font-size:{sz-1}px;color:#555;font-style:italic}} .foot{{margin-top:30px;border-top:1px solid #bbb;padding-top:6px;font-size:{sz-2}px;color:#777}}
</style><div class="page">
<div class="right">{_h_inline(d['header_right'])}</div><div class="hr"></div>
<h1>{html.escape(d['subject'])}</h1><div class="sub">{html.escape(d['msg_label'])}</div><div class="hr"></div>
<div class="meta"><div><b>{html.escape(d['fwd_name'])}</b> &lt;{html.escape(d['fwd_email'])}&gt;<br>To: {_h_inline(d['to_line'])}</div>
<div>{html.escape(d['time_text'])}</div></div>
{''.join(rows)}{''.join(body)}<div class="sig">--<br>{sig}</div>{foot}</div>"""

# ---------- DOCX ----------
def _border(p, side="bottom"):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement("w:pBdr"); e = OxmlElement(f"w:{side}")
    for k, v in (("val", "single"), ("sz", "6"), ("space", "1"), ("color", "999999")):
        e.set(qn(f"w:{k}"), v)
    b.append(e); pPr.append(b)

def _fmt(p, before=0, after=0, left=None, hang=None, line=1.15):
    pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(before), Pt(after), line
    if left is not None: pf.left_indent = Cm(left)
    if hang is not None: pf.first_line_indent = Cm(-hang)

def _run(p, text, font, size, bold=False, italic=False, color=None):
    r = p.add_run(text); r.bold, r.italic = bold, italic
    r.font.name = font; r.font.size = Pt(size)
    r._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    if color: r.font.color.rgb = color
    return r

def _rich(p, text, font, size, base_bold=False, color=None):
    for chunk, b in split_bold(text):
        for piece, is_mail in split_email(chunk):
            _run(p, piece, font, size, bold=b or base_bold, color=LINK if is_mail else color)

def build_docx(d) -> bytes:
    f, sz = d["font"], float(d["size"])
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(1.8); s.top_margin = s.bottom_margin = Cm(1.5)
    doc.styles["Normal"].font.name = f; doc.styles["Normal"].font.size = Pt(sz)
    width = s.page_width - s.left_margin - s.right_margin

    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT; _fmt(p, 0, 4)
    _rich(p, d["header_right"], f, sz, base_bold=True); _border(p)

    p = doc.add_paragraph(); _fmt(p, 6, 0); _run(p, d["subject"], f, sz + 4, bold=True)
    p = doc.add_paragraph(); _fmt(p, 0, 4); _run(p, d["msg_label"], f, sz - 1, color=GREY); _border(p)

    p = doc.add_paragraph(); _fmt(p, 4, 0)
    p.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)
    _run(p, d["fwd_name"], f, sz - 1, bold=True); _run(p, f" <{d['fwd_email']}>", f, sz - 1)
    _run(p, "\t" + d["time_text"], f, sz - 1)
    p = doc.add_paragraph(); _fmt(p, 0, 14); _run(p, "To: ", f, sz - 1); _rich(p, d["to_line"], f, sz - 1)

    if d["show_fwd"]:
        items = [("", "---------- Forwarded message ---------"), ("From: ", d["f_from"]),
                 ("Date: ", d["f_date"]), ("Subject: ", d["f_subject"]), ("To: ", d["f_to"])]
        if d["f_cc"].strip(): items.append(("Cc: ", d["f_cc"]))
        for i, (lab, val) in enumerate(items):
            p = doc.add_paragraph(); _fmt(p, 0, 12 if i == len(items) - 1 else 0, left=0.7, line=1.05)
            _run(p, lab, f, sz - 1)
            _rich(p, val, f, sz - 1, base_bold=(lab == "From: "))

    for kind, v in parse_body(d["body"]):
        p = doc.add_paragraph()
        if kind == "gap": _fmt(p, 0, 0); p.paragraph_format.line_spacing = 0.7; continue
        if kind in ("num", "bul"):
            _fmt(p, 1, 1, left=1.3, hang=0.6)
            _run(p, (v[0] + "." if kind == "num" else "•") + "\t", f, sz)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(1.3))
            _rich(p, v[1] if kind == "num" else v, f, sz)
        else:
            _fmt(p, 0, 0); _rich(p, v, f, sz)

    p = doc.add_paragraph(); _fmt(p, 22, 0); _run(p, "--", f, sz - 2, italic=True, color=GREY)
    for ln in d["signature"].split("\n"):
        p = doc.add_paragraph(); _fmt(p, 0, 0, line=1.0); _run(p, ln, f, sz - 2, italic=True, color=GREY)

    if d["footer_text"].strip():
        fp = s.footer.paragraphs[0]; _run(fp, d["footer_text"], f, sz - 3, color=GREY)

    buf = io.BytesIO(); doc.save(buf); return buf.getvalue()
