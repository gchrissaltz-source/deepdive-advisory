#!/usr/bin/env python3
"""Generate a 5-slide Flash Financials business-plan summary deck (16:9) with visuals."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn

# ---------- palette ----------
NAVY   = RGBColor(0x0F, 0x1E, 0x3D)   # deep background
BLUE   = RGBColor(0x1B, 0x4F, 0xA0)   # primary
SKY    = RGBColor(0x3E, 0x8E, 0xDE)   # light blue
AMBER  = RGBColor(0xF5, 0xA6, 0x23)   # "flash" accent
AMBERL = RGBColor(0xFC, 0xD8, 0x8E)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
INK    = RGBColor(0x22, 0x2A, 0x38)
GREY   = RGBColor(0x5B, 0x66, 0x77)
LGREY  = RGBColor(0xEC, 0xEF, 0xF4)
RED    = RGBColor(0xD4, 0x4A, 0x3A)
GREEN  = RGBColor(0x2E, 0x9E, 0x6B)
CARD   = RGBColor(0xF6, 0xF8, 0xFB)

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]

def slide():
    return prs.slides.add_slide(BLANK)

def rect(s, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, line_w=1.0, shadow=False):
    sp = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    if shadow:
        el = sp._element.spPr
        ef = el.makeelement(qn('a:effectLst'), {}); el.append(ef)
        sh = ef.makeelement(qn('a:outerShdw'),
            {'blurRad':'90000','dist':'40000','dir':'5400000','rotWithShape':'0'})
        ef.append(sh)
        clr = sh.makeelement(qn('a:srgbClr'), {'val':'1A2640'}); sh.append(clr)
        a = clr.makeelement(qn('a:alpha'), {'val':'30000'}); clr.append(a)
    return sp

def txt(s, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
        space_after=4, line_spacing=1.0):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left=0; tf.margin_right=0; tf.margin_top=0; tf.margin_bottom=0
    if isinstance(runs[0], tuple): runs = [runs]
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment = align; p.space_after = Pt(space_after); p.space_before = Pt(0)
        p.line_spacing = line_spacing
        for (t, sz, c, b) in para:
            r = p.add_run(); r.text = t
            r.font.size = Pt(sz); r.font.color.rgb = c; r.font.bold = b
            r.font.name = "Calibri"
    return tb

def header(s, num, title, subtitle):
    rect(s, 0, 0, 13.333, 1.18, NAVY)
    rect(s, 0, 1.18, 13.333, 0.06, AMBER)
    # number chip
    rect(s, 0.55, 0.30, 0.62, 0.62, AMBER, shape=MSO_SHAPE.OVAL)
    txt(s, 0.55, 0.30, 0.62, 0.62, [[(num, 26, NAVY, True)]],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, 1.35, 0.22, 10.8, 0.5, [[(title, 30, WHITE, True)]], anchor=MSO_ANCHOR.MIDDLE)
    txt(s, 1.37, 0.74, 11.4, 0.4, [[(subtitle, 13.5, AMBERL, False)]])
    # brand tag
    txt(s, 10.7, 0.30, 2.2, 0.6, [[("FLASH FINANCIALS", 11, SKY, True)]],
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

def arrow(s, x, y, w, h, color=AMBER):
    return rect(s, x, y, w, h, color, shape=MSO_SHAPE.RIGHT_ARROW)

def footer(s, n):
    txt(s, 0.55, 7.06, 8, 0.3, [[("Flash Financials — Construction Financial Data Standardization", 9, GREY, False)]])
    txt(s, 12.0, 7.06, 0.9, 0.3, [[(f"{n} / 5", 9, GREY, True)]], align=PP_ALIGN.RIGHT)

# =====================================================================
# SLIDE 1 — PROBLEM
# =====================================================================
s = slide()
rect(s, 0, 0, 13.333, 7.5, WHITE)
header(s, "1", "The Problem", "Mid-sized contractors never got the standardization layer that public companies received for free")

txt(s, 0.55, 1.45, 12.2, 0.7,
    [[("Public companies report once in a machine-readable standard (XBRL). Private mid-market contractors must hand-key the ", 13.5, INK, False),
      ("same underlying truth into three contradictory versions", 13.5, RED, True),
      (" — nothing forces consistency, so they quietly disagree.", 13.5, INK, False)]],
    line_spacing=1.05)

# central source box
rect(s, 0.95, 2.95, 2.7, 1.7, BLUE, shadow=True)
txt(s, 0.95, 3.1, 2.7, 0.5, [[("ONE SET OF NUMBERS", 11.5, WHITE, True)]], align=PP_ALIGN.CENTER)
txt(s, 0.95, 3.6, 2.7, 1.0,
    [[("Revenue · Cost · WIP", 12, AMBERL, False)],
     [("Backlog · Equity", 12, AMBERL, False)],
     [("(trapped in the ERP)", 10.5, SKY, False)]],
    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=3)

# manual re-key label
arrow(s, 3.75, 3.55, 0.95, 0.5, RED)
txt(s, 3.55, 3.05, 1.5, 0.5, [[("manual", 10, RED, True)],[("re-keying", 10, RED, True)]],
    align=PP_ALIGN.CENTER, space_after=0)

# three consumers
consumers = [
    ("BANK", "Credit lines & covenant ratios", 2.18),
    ("CPA", "Review & tax filing", 3.23),
    ("SURETY", "Bond underwriting capacity", 4.28),
]
CH = 0.92
for name, use, yy in consumers:
    rect(s, 4.95, yy, 3.05, CH, CARD, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
    rect(s, 4.95, yy, 0.13, CH, AMBER)
    txt(s, 5.22, yy+0.14, 2.7, 0.4, [[(name, 14, BLUE, True)]])
    txt(s, 5.22, yy+0.52, 2.7, 0.45, [[(use, 11.5, GREY, False)]], line_spacing=0.95)
    rect(s, 8.15, yy+0.18, 1.55, 0.56, RGBColor(0xFB,0xE7,0xE4),
         line=RGBColor(0xE7,0xB4,0xAC), line_w=1.0)
    txt(s, 8.15, yy+0.18, 1.55, 0.56, [[("contradicts", 10.5, RED, True)]],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# brace-ish connectors
for _, _, yy in consumers:
    rect(s, 3.72, yy+CH/2-0.02, 1.23, 0.04, RGBColor(0xC2,0xCC,0xDA))

# evidence strip
rect(s, 10.05, 2.18, 2.73, 3.06, NAVY, shadow=True)
txt(s, 10.25, 2.34, 2.4, 0.4, [[("EVIDENCE — Couts sample", 11, AMBER, True)]])
ev = [("$136M", "total contract value"),
      ("8", "report types incl. WIP & profit-fade"),
      ("605", "active jobs (28+45+532)"),
      ("3", "business units, multiple ERPs")]
yy = 2.78
for big, lab in ev:
    txt(s, 10.25, yy, 2.4, 0.42, [[(big, 19, WHITE, True)]])
    txt(s, 10.25, yy+0.40, 2.4, 0.42, [[(lab, 10, SKY, False)]], line_spacing=0.95)
    yy += 0.62

# bottom takeaway
rect(s, 0.55, 5.55, 12.23, 1.0, LGREY, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
rect(s, 0.55, 5.55, 0.14, 1.0, RED)
txt(s, 0.85, 5.62, 12.0, 0.9,
    [[("Why it hurts:  ", 13.5, RED, True),
      ("WIP / percent-complete / profit-fade are the hardest, most error-prone financials in any industry — and lending to contractors is one of the highest-default domains. The bank can't read or query what sits as PDFs in a credit file. This is a painkiller, not a vitamin.", 13.5, INK, False)]],
    anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.04)
footer(s, 1)

# =====================================================================
# SLIDE 2 — SOLUTION
# =====================================================================
s = slide()
rect(s, 0, 0, 13.333, 7.5, WHITE)
header(s, "2", "The Solution", "Move standardization to the source — build the contractor's own “XBRL,” then generate every view from it")

txt(s, 0.55, 1.42, 12.2, 0.55,
    [[("One canonical data spine, ", 13.5, INK, False),
      ("standardized at the source", 13.5, BLUE, True),
      (" straight from the ERP. Every report becomes a generated ", 13.5, INK, False),
      ("view", 13.5, BLUE, True),
      (" of that single source — inherently consistent, on-demand, and traceable.", 13.5, INK, False)]],
    line_spacing=1.03)

# pipeline: ERPs -> spine -> views
rect(s, 0.55, 2.35, 2.15, 2.5, CARD, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
txt(s, 0.55, 2.5, 2.15, 0.4, [[("ERP SOURCES", 11, BLUE, True)]], align=PP_ALIGN.CENTER)
for i, erp in enumerate(["Foundation", "Spectrum", "Vista / Sage", "(direct connect)"]):
    c = INK if i<3 else GREY
    txt(s, 0.7, 2.95+i*0.42, 1.9, 0.4, [[(erp, 12 if i<3 else 10.5, c, i<3)]], align=PP_ALIGN.CENTER)

arrow(s, 2.78, 3.35, 0.7, 0.55, SKY)

# spine
rect(s, 3.55, 2.35, 3.15, 2.5, BLUE, shadow=True)
txt(s, 3.55, 2.5, 3.15, 0.4, [[("CANONICAL SPINE", 11.5, AMBER, True)]], align=PP_ALIGN.CENTER)
txt(s, 3.7, 2.92, 2.85, 1.95,
    [[("job × metric × period", 12.5, WHITE, True)],
     [("cost-to-date · billed-to-date", 10.5, AMBERL, False)],
     [("ETC / EAC · % complete", 10.5, AMBERL, False)],
     [("over/under-billing · retention", 10.5, AMBERL, False)],
     [("backlog · covenant ratios", 10.5, AMBERL, False)],
     [("traceable to WIP + GL", 10.5, SKY, True)]],
    align=PP_ALIGN.CENTER, space_after=4, line_spacing=1.0)

arrow(s, 6.78, 3.35, 0.7, 0.55, SKY)

# views
views = [("Bank package (+13-wk cash flow)", AMBER),
         ("CPA WIP schedule", SKY),
         ("Surety work-on-hand", SKY),
         ("GC pre-qual package", SKY)]
for i,(v,c) in enumerate(views):
    yy = 2.35 + i*0.625
    rect(s, 7.58, yy, 5.2, 0.52, CARD, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
    rect(s, 7.58, yy, 0.11, 0.52, c)
    txt(s, 7.82, yy, 4.9, 0.52, [[(v, 12.5, INK, True)]], anchor=MSO_ANCHOR.MIDDLE)

# 5 capability steps
txt(s, 0.55, 5.05, 6, 0.35, [[("How it works — 5 layers", 13, BLUE, True)]])
steps = [
    ("1 Standardize", "unified tags at the source"),
    ("2 Address", "job × metric × period"),
    ("3 Query trends", "margin fade · WIP drift · backlog"),
    ("4 AI layer", "deterministic rules; LLM narrates only"),
    ("5 Views", "generated per audience, on demand"),
]
cw = 2.43
for i,(t,d) in enumerate(steps):
    x = 0.55 + i*cw
    rect(s, x, 5.45, cw-0.13, 1.05, NAVY)
    rect(s, x, 5.45, cw-0.13, 0.06, AMBER)
    txt(s, x+0.13, 5.55, cw-0.35, 0.4, [[(t, 12.5, WHITE, True)]])
    txt(s, x+0.13, 5.95, cw-0.35, 0.5, [[(d, 10.5, SKY, False)]], line_spacing=0.95)

# one spine two views note
txt(s, 0.55, 6.6, 12.2, 0.4,
    [[("One spine, two views:  ", 12, AMBER, True),
      ("the same data serves the contractor's internal drill-down and the bank's published subset. ", 12, INK, False),
      ("“Publishing” is the boundary — turning a compelled data source into a voluntary one.", 12, INK, False)]])
footer(s, 2)

# =====================================================================
# SLIDE 3 — GO-TO-MARKET
# =====================================================================
s = slide()
rect(s, 0, 0, 13.333, 7.5, WHITE)
header(s, "3", "Go-to-Market Strategy", "The credit-bureau model: Plaid’s architecture + a credit bureau’s GTM — the lender pays, the lender compels")

# dual wedge
txt(s, 0.55, 1.4, 6, 0.35, [[("A double wedge cracks the cold start", 14, BLUE, True)]])
rect(s, 0.55, 1.82, 5.95, 1.12, RGBColor(0xFD,0xF3,0xDF), line=AMBER, line_w=1.25)
txt(s, 0.75, 1.92, 5.6, 0.4, [[("①  Compulsion", 13, RGBColor(0xB9,0x7A,0x12), True)]])
txt(s, 0.75, 2.30, 5.6, 0.6,
    [[("Banks already require borrowers to file WIP. We become the channel: ", 11.5, INK, False),
      ("“submit here — stop sending Excel.”", 11.5, INK, True)]], line_spacing=0.98)
rect(s, 0.55, 3.04, 5.95, 1.12, RGBColor(0xE8,0xF1,0xFB), line=SKY, line_w=1.25)
txt(s, 0.75, 3.14, 5.6, 0.4, [[("②  Standalone value", 13, BLUE, True)]])
txt(s, 0.75, 3.52, 5.6, 0.6,
    [[("ERPs can’t produce clean financials — automated reports + covenant ratios are ", 11.5, INK, False),
      ("worth using even before any network forms.", 11.5, INK, True)]], line_spacing=0.98)

# anchor closed-loop diagram (right)
txt(s, 7.0, 1.4, 6, 0.35, [[("One bank = a closed two-sided market", 14, BLUE, True)]])
# bank
rect(s, 9.55, 1.95, 2.95, 0.95, BLUE, shadow=True)
txt(s, 9.55, 1.95, 2.95, 0.95, [[("ANCHOR BANK", 13, WHITE, True)],[("payer · compels submission", 10, AMBERL, False)]],
    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=2)
# contractors
rect(s, 6.95, 4.65, 2.7, 0.95, CARD, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
txt(s, 6.95, 4.65, 2.7, 0.95, [[("CONTRACTOR BORROWERS", 11.5, INK, True)],[("data source · publish rights", 9.5, GREY, False)]],
    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=2)
# platform center
rect(s, 9.95, 3.45, 2.15, 0.85, AMBER, shape=MSO_SHAPE.ROUNDED_RECTANGLE, shadow=True)
txt(s, 9.95, 3.45, 2.15, 0.85, [[("FLASH", 13, NAVY, True)],[("standard spine", 9.5, NAVY, False)]],
    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space_after=1)
# arrows of the loop
arrow(s, 8.0, 3.6, 1.0, 0.5, SKY)         # contractors -> platform (up-ish)
txt(s, 7.75, 4.18, 1.9, 0.35, [[("publish standardized data", 9, GREY, True)]])
a2 = s.shapes.add_shape(MSO_SHAPE.LEFT_ARROW, Inches(10.55), Inches(2.95), Inches(0.9), Inches(0.45))
a2.fill.solid(); a2.fill.fore_color.rgb = SKY; a2.line.fill.background(); a2.shadow.inherit=False
txt(s, 9.5, 3.0, 2.0, 0.35, [[("portfolio insight", 9, GREY, True)]], align=PP_ALIGN.RIGHT)
a3 = s.shapes.add_shape(MSO_SHAPE.LEFT_ARROW, Inches(9.7), Inches(4.95), Inches(1.0), Inches(0.45))
a3.fill.solid(); a3.fill.fore_color.rgb = AMBER; a3.line.fill.background(); a3.shadow.inherit=False
txt(s, 9.75, 5.42, 2.6, 0.35, [[("bank compels “submit here”", 9, RGBColor(0xB9,0x7A,0x12), True)]])

# buyer priority strip
txt(s, 0.55, 4.55, 6, 0.35, [[("Buyer priority", 14, BLUE, True)]])
buyers = [("BANK", "best entry · payer", AMBER, NAVY),
          ("SURETY", "fast-follow consumer", SKY, WHITE),
          ("GC", "3rd consumer", SKY, WHITE),
          ("CPA", "co-opt or bypass", GREY, WHITE)]
for i,(n,d,c,tc) in enumerate(buyers):
    x = 0.55 + i*1.52
    rect(s, x, 4.98, 1.4, 0.95, c)
    txt(s, x, 5.06, 1.4, 0.4, [[(n, 13, tc, True)]], align=PP_ALIGN.CENTER)
    txt(s, x, 5.46, 1.4, 0.45, [[(d, 9.5, tc, False)]], align=PP_ALIGN.CENTER, line_spacing=0.92)
    if i < 3:
        txt(s, x+1.40, 5.18, 0.18, 0.4, [[("›", 16, GREY, True)]], align=PP_ALIGN.CENTER)

# make-or-break
rect(s, 0.55, 6.18, 12.23, 0.78, NAVY)
rect(s, 0.55, 6.18, 0.14, 0.78, AMBER)
txt(s, 0.85, 6.18, 11.9, 0.78,
    [[("The single make-or-break play:  ", 13, AMBER, True),
      ("get one bank to make “submit through Flash” a requirement for its contractor borrowers. Everything else is downstream.", 13, WHITE, False)]],
    anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
footer(s, 3)

# =====================================================================
# SLIDE 4 — TAM
# =====================================================================
s = slide()
rect(s, 0, 0, 13.333, 7.5, WHITE)
header(s, "4", "Market Opportunity (TAM)", "Bottom-up, on a “bank monitors one borrower” basis — order-of-magnitude estimates")

# funnel (left)
funnel = [
    ("TAM", "$120M–$240M ARR", "All US mid-market contractors ($10M–$500M rev) — ~50k–100k firms × ~$2,400/borrower/yr", BLUE, 6.4),
    ("SAM", "$48M–$96M ARR", "Those on construction ERPs & reachable via regional banks — ~20k–40k firms", SKY, 5.0),
    ("SOM", "$3M–$10M ARR", "A few anchor banks + their portfolios within 3 yrs (e.g. 20 banks × 60 borrowers)", AMBER, 3.6),
]
yy = 1.65
for name, val, desc, c, w in funnel:
    x = 0.55 + (6.7 - w)/2 - 3.35 + 3.35  # center within left column start 0.55
    x = 0.55 + (6.6 - w)/2
    rect(s, x, yy, w, 1.18, c, shape=MSO_SHAPE.TRAPEZOID if False else MSO_SHAPE.RECTANGLE, shadow=True)
    tc = NAVY if c==AMBER else WHITE
    sub = NAVY if c==AMBER else AMBERL
    txt(s, x+0.2, yy+0.12, w-0.4, 0.4, [[(name+"   ", 15, tc, True),(val, 15, tc, True)]])
    txt(s, x+0.2, yy+0.55, w-0.4, 0.55, [[(desc, 10.5, sub, False)]], line_spacing=0.95)
    yy += 1.34

txt(s, 0.55, 5.72, 6.6, 0.9,
    [[("Upside not in the funnel:  ", 11, AMBER, True),
      ("“publish once, consume many” (+surety/GC seats) ×1.5–2.5 per tier; contractor freemium second line; adjacent Flash modules (AP, Time Card) → wallet share.", 11, INK, False)]],
    line_spacing=1.0)

# unit economics (right)
rect(s, 7.5, 1.55, 5.28, 4.05, CARD, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
txt(s, 7.75, 1.7, 4.9, 0.4, [[("Unit economics (per anchor bank)", 14, BLUE, True)]])
ue = [("Per-bank ACV", "~$144k", "60-borrower example", GREEN),
      ("Gross margin", "70–80%", "SaaS + data ops", GREEN),
      ("Per-bank CAC", "$30–60k", "sales cycle + pilot", INK),
      ("Payback", "< 1 year", "~0.4 yrs", GREEN),
      ("NDR target", "> 120%", "borrowers + seats + freemium", GREEN)]
yy = 2.25
for lab, val, note, vc in ue:
    rect(s, 7.75, yy, 4.78, 0.58, WHITE, line=RGBColor(0xE2,0xE7,0xEF), line_w=1.0)
    txt(s, 7.92, yy, 2.3, 0.58, [[(lab, 12, INK, True)]], anchor=MSO_ANCHOR.MIDDLE)
    txt(s, 9.9, yy, 1.25, 0.58, [[(val, 14, vc, True)]], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
    txt(s, 11.25, yy, 1.25, 0.58, [[(note, 9, GREY, False)]], anchor=MSO_ANCHOR.MIDDLE, line_spacing=0.9)
    yy += 0.66

# verdict bar
rect(s, 7.5, 5.78, 5.28, 0.82, NAVY)
rect(s, 7.5, 5.78, 0.13, 0.82, AMBER)
txt(s, 7.75, 5.78, 4.9, 0.82,
    [[("Focused vertical infrastructure: ", 11.5, AMBER, True),
      ("healthy economics, low churn from standard lock-in. Risk & upside both live in GTM execution.", 11.5, WHITE, False)]],
    anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)

txt(s, 0.55, 6.66, 12.2, 0.35,
    [[("⚠  All figures are order-of-magnitude assumptions to frame scale — not due-diligence-grade; to be replaced by primary data.", 9.5, GREY, False)]])
footer(s, 4)

# =====================================================================
# SLIDE 5 — YEAR 1 EXECUTION
# =====================================================================
s = slide()
rect(s, 0, 0, 13.333, 7.5, WHITE)
header(s, "5", "Year 1 Execution Plan", "Single-account closed loop → system of record → second node & the network seed")

# timeline baseline
rect(s, 0.7, 2.05, 11.95, 0.05, RGBColor(0xC8,0xD1,0xDE))
phases = [
    ("P0", "Months 0–2", "Anchor + paid design partnership",
     ["Sign 1 design-partner bank (LOI / small paid pilot)",
      "Get borrower roster, exact covenants, cadence",
      "Prioritize direct ERP extraction",
      "Co-define canonical model with credit team"],
     "Gate:  ≥ 10 real borrower financial packages", BLUE),
    ("P1", "Months 2–5", "Single-account closed loop",
     ["Onboard first 10–20 borrowers via compelled submission",
      "Deliver data + covenant tracking + dashboard + PDF",
      "Run one real reporting cycle on it"],
     "Gate:  credit officer prefers it over Excel", SKY),
    ("P2", "Months 5–8", "Become the bank’s system of record",
     ["Onboard all remaining contractor borrowers",
      "Launch “query across customers” portfolio view",
      "Convert pilot to paid annual contract"],
     "Gate:  paid contract + mandatory for new loans", BLUE),
    ("P3", "Months 8–12", "Second node + seed the network",
     ["Win bank #2 and/or surety #1",
      "Introduce give-to-get: anonymized benchmarks",
      "Credit-bureau moat starts compounding"],
     "Gate:  benchmark opened to data contributors", AMBER),
]
cw = 3.02
for i,(p, when, title, items, gate, c) in enumerate(phases):
    x = 0.7 + i*cw
    # node dot
    rect(s, x+0.0, 1.88, 0.4, 0.4, c, shape=MSO_SHAPE.OVAL, shadow=True)
    txt(s, x-0.5, 1.9, 1.4, 0.36, [[(p, 14, c, True)]], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x+0.42, 1.9, 2.4, 0.36, [[(when, 11.5, GREY, True)]], anchor=MSO_ANCHOR.MIDDLE)
    # card
    tc = NAVY if c==AMBER else WHITE
    rect(s, x, 2.5, cw-0.22, 0.62, c)
    txt(s, x+0.14, 2.5, cw-0.45, 0.62, [[(title, 12, tc, True)]], anchor=MSO_ANCHOR.MIDDLE, line_spacing=0.95)
    rect(s, x, 3.12, cw-0.22, 2.2, CARD, line=RGBColor(0xD6,0xDD,0xE8), line_w=1.0)
    runs = []
    for it in items:
        runs.append([("•  ", 11, c, True),(it, 10.5, INK, False)])
    txt(s, x+0.14, 3.24, cw-0.5, 2.0, runs, space_after=5, line_spacing=0.97)
    # gate
    rect(s, x, 5.42, cw-0.22, 0.78, RGBColor(0xEA,0xF4,0xEC), line=GREEN, line_w=1.0)
    txt(s, x+0.14, 5.42, cw-0.5, 0.78, [[("✅ ", 10.5, GREEN, True),(gate, 10.5, RGBColor(0x1E,0x6B,0x49), True)]],
        anchor=MSO_ANCHOR.MIDDLE, line_spacing=0.95)

# bottom: business model + KPI
rect(s, 0.55, 6.42, 12.23, 0.62, NAVY)
rect(s, 0.55, 6.42, 0.14, 0.62, AMBER)
txt(s, 0.85, 6.42, 11.9, 0.62,
    [[("Model:  ", 12, AMBER, True),
      ("bank pays (platform fee + per monitored borrower); contractor free in v1.   ", 12, WHITE, False),
      ("North-star KPI:  ", 12, AMBER, True),
      ("onboarding conversion — share of compelled borrowers who actually submit standardized data.", 12, WHITE, False)]],
    anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
footer(s, 5)

out = "/home/user/deepdive-advisory/Flash_Financials_Summary.pptx"
prs.save(out)
print("saved", out)
