import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

SAMPLE = len(sys.argv) > 2 and sys.argv[2] == "sample"
OUT = sys.argv[1]
NAVY = RGBColor(0x0B, 0x3D, 0x6B); RED = RGBColor(0xB3, 0x26, 0x1E); INK = RGBColor(0x1A, 0x1A, 0x1A)
GREY = RGBColor(0x33, 0x33, 0x33); TRACK = RGBColor(0xE3, 0xE8, 0xEE); WHITE = RGBColor(0xFF, 0xFF, 0xFF)

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
s = prs.slides.add_slide(prs.slide_layouts[6])
s.background.fill.solid(); s.background.fill.fore_color.rgb = WHITE

def text(name, x, y, w, h, t, size, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tb.name = name
    tf = tb.text_frame; tf.word_wrap = True; tf.auto_size = None; tf.vertical_anchor = anchor
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, side, 0)
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = t; f = r.font; f.name = "Arial"; f.size = Pt(size); f.bold = bold; f.color.rgb = color
    return tb

def rect(name, x, y, w, h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h)); r.name = name
    r.fill.solid(); r.fill.fore_color.rgb = fill; r.line.fill.background(); r.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: r.adjustments[0] = 0.12
    st_el = r._element.find(qn("p:style"))
    if st_el is not None: r._element.remove(st_el)
    return r

# Sample numbers only for the preview image
S = {1: [39, 54, 86, 73], 2: [78, 103, 56, 15]} if SAMPLE else {1: [0]*4, 2: [0]*4}
voters = 63 if SAMPLE else 0

text("LP_Title", 0.6, 0.35, 9.4, 0.8, "How to Kill Micromanagement", 36, bold=True)
text("LP_Voters", 10.4, 0.2, 2.33, 0.75, str(voters), 44, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
text("LP_VotersLabel", 9.4, 0.95, 3.33, 0.35, "responses", 16, color=GREY, align=PP_ALIGN.RIGHT)
line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0), Inches(1.42), Inches(13.333), Inches(1.42))
line.name = "LP_Rule"; line.line.color.rgb = NAVY; line.line.width = Pt(3)

LAB = ["Never", "Rarely", "Sometimes", "Often"]
HEAD = {1: ("I OBSERVE", "Micromanagement experienced from a supervisor"), 2: ("I AM", "Micromanagement done as a supervisor")}
for n, x0 in ((1, 0.6), (2, 6.95)):
    head, sub = HEAD[n]
    pill = rect(f"LP_S{n}_Head", x0, 1.7, 2.45 if n == 1 else 1.35, 0.6, NAVY)
    tf = pill.text_frame; tf.margin_left = tf.margin_right = Inches(0.15); tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = head
    r.font.name = "Arial"; r.font.size = Pt(26); r.font.bold = True; r.font.color.rgb = WHITE
    text(f"LP_S{n}_Sub", x0, 2.42, 5.8, 0.42, sub, 18, color=INK)
    c = S[n]; tot = sum(c); hi = round((c[2] + c[3]) / tot * 100) if tot else 0
    hl = text(f"LP_S{n}_Headline", x0, 2.88, 5.8, 0.72, f"{hi}%", 36, bold=True, color=RED)
    r3 = hl.text_frame.paragraphs[0].add_run(); r3.text = " answered Sometimes or Often"
    r3.font.name = "Arial"; r3.font.size = Pt(18); r3.font.bold = False; r3.font.color.rgb = INK
    mx = max(c)
    for i, lab in enumerate(LAB, start=1):
        y = 3.78 + (i - 1) * 0.74
        text(f"LP_S{n}_Label{i}", x0, y, 1.85, 0.55, lab, 22, bold=True, align=PP_ALIGN.RIGHT)
        tr = rect(f"LP_S{n}_Track{i}", x0 + 2.0, y, 2.45, 0.55, TRACK)
        frac = (c[i-1] / tot) if tot else 0
        b = rect(f"LP_S{n}_Bar{i}", x0 + 2.0, y, max(2.45 * frac, 0.05), 0.55, RED if (mx and c[i-1] == mx) else NAVY)
        if not frac:  # start hidden; the macro shows bars once votes arrive
            b._element.find(qn("p:nvSpPr")).find(qn("p:cNvPr")).set("hidden", "1")
        pct = round(frac * 100)
        v = text(f"LP_S{n}_Val{i}", x0 + 4.6, y, 1.5, 0.55, f"{pct}%", 22, bold=True)
        r2 = v.text_frame.paragraphs[0].add_run(); r2.text = f" ({c[i-1]})"
        r2.font.name = "Arial"; r2.font.size = Pt(16); r2.font.bold = False; r2.font.color.rgb = GREY
    text(f"LP_S{n}_Note", x0, 6.75, 5.8, 0.32, f"{tot} answers across 4 questions", 14, color=GREY)

st = text("LP_Status", 0.6, 7.08, 7.5, 0.3, "Live · updated 9:41:07 AM" if SAMPLE else "Click here to start live results", 14, color=GREY)
# Clicking the status line runs the macro (fallback if the automatic start does not fire)
cNvPr = st._element.find(qn("p:nvSpPr")).find(qn("p:cNvPr"))
h = etree.SubElement(cNvPr, qn("a:hlinkClick")); h.set(qn("r:id"), ""); h.set("action", "ppaction://macro?name=StartLiveResults")

notes = s.notes_slide.notes_text_frame
notes.text = ("Live poll results. Updates every 3 seconds during the slide show (needs the LivePollResults macro module "
              "and the file saved as .pptm). If the numbers do not move, click the small status line at the bottom left.")
prs.save(OUT)
print("saved", OUT)
