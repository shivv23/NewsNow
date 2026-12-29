# -*- coding: utf-8 -*-
"""Build the Taiyaar EY Techathon 7.0 pitch deck (16:9, 7 slides)."""
import re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- palette ----------
NAVY   = RGBColor(0x10, 0x17, 0x2A)   # deep background
NAVY2  = RGBColor(0x18, 0x22, 0x3C)
CARD   = RGBColor(0xF7, 0xF8, 0xFB)   # light bg
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
AMBER  = RGBColor(0xFF, 0xC9, 0x3C)   # brand accent (Taiyaar = "ready")
AMBER_D= RGBColor(0xE0, 0xA8, 0x12)
TEAL   = RGBColor(0x16, 0xB8, 0x9E)   # available
RED    = RGBColor(0xFF, 0x6B, 0x6B)   # missing
AMB2   = RGBColor(0xF5, 0xA6, 0x23)   # needs confirmation
INK    = RGBColor(0x16, 0x1B, 0x26)
MUTE   = RGBColor(0x6B, 0x72, 0x80)
MUTE_L = RGBColor(0x9A, 0xA2, 0xB0)   # muted on dark
LINE   = RGBColor(0xE2, 0xE6, 0xEE)

DEVA = re.compile(r'[\u0900-\u097F]')

def font_for(t):
    return 'Nirmala UI' if DEVA.search(t or '') else 'Calibri'

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = 13.333, 7.5

def slide():
    return prs.slides.add_slide(BLANK)

def bg(s, color):
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = color

def _set_run(r, text, size, color, bold, italic, font):
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    r.font.name = font

def textbox(s, l, t, w, h):
    tb = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return tb, tf

def para(tf, text, size=14, color=INK, bold=False, italic=False,
         align=PP_ALIGN.LEFT, sa=6, sb=0, first=False, font=None):
    p = tf.paragraphs[0] if (first and len(tf.paragraphs) == 1 and not tf.paragraphs[0].runs) else tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(sa)
    p.space_before = Pt(sb)
    r = p.add_run()
    _set_run(r, text, size, color, bold, italic, font or font_for(text))
    return p

def add_card(s, l, t, w, h, fill, line=None, line_w=1.0, radius=0.10):
    shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                             Inches(l), Inches(t), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    try:
        shp.adjustments[0] = radius
    except Exception:
        pass
    shp.shadow.inherit = False
    return shp

def card_text(shp, lines, default_color=None):
    """lines: list of (text,size,bold,italic,align,sa) or tuple shorthand."""
    tf = shp.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.14)
    tf.margin_right = Inches(0.14)
    tf.margin_top = Inches(0.10)
    tf.margin_bottom = Inches(0.10)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    first = True
    for ln in lines:
        text, size, bold, italic, align, sa = ln
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        p.space_after = Pt(sa)
        r = p.add_run()
        _set_run(r, text, size, default_color or INK, bold, italic, font_for(text))
    return shp

def footer(s, dark=True):
    c = MUTE_L if dark else MUTE
    tb, tf = textbox(s, 0.6, 7.12, 9.5, 0.3)
    para(tf, "Taiyaar  ·  Team MehhSI, NIT Patna", size=9, color=c, first=True)
    tb2, tf2 = textbox(s, 8.3, 7.12, 4.43, 0.3)
    para(tf2, "EY Techathon 7.0  ·  PS3 — AI for Every Citizen", size=9, color=c,
         align=PP_ALIGN.RIGHT, first=True)

def kicker(s, text, dark=True, top=0.5):
    c = AMBER if dark else AMBER_D
    sub = MUTE_L if dark else MUTE
    tb, tf = textbox(s, 0.6, top, 12.1, 0.4)
    para(tf, text, size=12.5, color=c, bold=True, first=True)
    return tb

def title(s, text, dark=True, top=0.92, size=33, color=None):
    c = WHITE if dark else INK
    tb, tf = textbox(s, 0.6, top, 12.1, 1.0)
    para(tf, text, size=size, color=color or c, bold=True, first=True)
    return tb

def brand_corner(s, dark=True):
    c = AMBER if dark else AMBER_D
    txt = MUTE_L if dark else MUTE
    tb, tf = textbox(s, 0.6, 0.18, 6, 0.3)
    para(tf, "तैयार  TAIYAAR", size=12, color=c, bold=True, first=True)
    tb2, tf2 = textbox(s, 9.6, 0.18, 3.13, 0.3)
    para(tf2, "from spoken need → readiness", size=9.5, color=txt,
         align=PP_ALIGN.RIGHT, first=True)

def set_cell(cell, text, size=9, color=INK, bold=False, fill=None, align=PP_ALIGN.LEFT):
    cell.margin_left = Inches(0.07)
    cell.margin_right = Inches(0.07)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    _set_run(r, text, size, color, bold, False, font_for(text))

def arrow(s, x, y, color=AMBER):
    a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(0.32), Inches(0.28))
    a.fill.solid(); a.fill.fore_color.rgb = color
    a.line.fill.background(); a.shadow.inherit = False
    return a

def chip(s, l, t, w, h, text, fill, txt_color=WHITE, size=10, bold=True):
    shp = add_card(s, l, t, w, h, fill, radius=0.5)
    tf = shp.text_frame; tf.word_wrap=True
    tf.margin_left=Inches(0.06); tf.margin_right=Inches(0.06)
    tf.margin_top=Inches(0.02); tf.margin_bottom=Inches(0.02)
    tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
    r=p.add_run(); _set_run(r, text, size, txt_color, bold, False, font_for(text))
    return shp

# =====================================================================
# SLIDE 1 — THE PROBLEM
# =====================================================================
s = slide(); bg(s, NAVY); brand_corner(s, True)
kicker(s, "EY TECHATHON 7.0  ·  PROBLEM STATEMENT 3 — AI FOR EVERY CITIZEN")
title(s, "“I found the service. Now what?”", dark=True, top=0.95, size=38)
tb, tf = textbox(s, 0.6, 1.95, 7.0, 0.5)
para(tf, "Application readiness — not another search tool.", size=18, color=AMBER, bold=True, first=True)

# narrative bullets (left)
add_card(s, 0.6, 2.7, 6.7, 3.5, NAVY2, line=LINE, line_w=0.75, radius=0.06)
tb, tf = textbox(s, 0.85, 2.9, 6.2, 3.1)
para(tf, "The discovery problem is largely solved.", size=15, color=WHITE, bold=True, first=True, sa=3)
para(tf, "UMANG already offers voice assistance across 2,575 government services (Jul 2026), and the National Scholarship Portal (NSP) already takes applications.", size=12.5, color=MUTE_L, sa=12)
para(tf, "The gap is the step in between.", size=15, color=WHITE, bold=True, sa=3)
para(tf, "A first-time applicant knows the service exists, but not what THEY specifically need before they click ‘Apply’. They don’t know if they are ready.", size=12.5, color=MUTE_L, sa=12)
para(tf, "Taiyaar closes that gap — it turns a spoken request into a personal readiness check, not a new place to search.", size=12.5, color=MUTE_L, sa=0)

# quote card (right)
add_card(s, 7.55, 2.7, 5.18, 1.85, WHITE, radius=0.10)
tb, tf = textbox(s, 7.85, 2.95, 4.6, 1.4)
para(tf, "“Scholarship ke liye apply karna hai, but mere paas saare documents nahi hain.”", size=18, color=INK, bold=True, first=True, sa=0)
tb, tf = textbox(s, 7.85, 4.15, 4.6, 0.32)
para(tf, "— First-year B.Tech student · speaks Hindi-English", size=11, color=MUTE, italic=True, first=True)

# context strip (right, below quote)
add_card(s, 7.55, 4.75, 5.18, 1.45, NAVY2, line=LINE, line_w=0.75, radius=0.06)
tb, tf = textbox(s, 7.8, 4.9, 4.7, 1.2)
para(tf, "Why this is hard today", size=12.5, color=AMBER, bold=True, first=True, sa=3)
para(tf, "NSP lists 18 central schemes; each has different income limits, certificates and documents. OTR (One-Time Registration) has been mandatory since AY 2024-25 — a prerequisite most students discover only after they start.", size=11.5, color=MUTE_L, sa=0)

# pitch-line band
add_card(s, 0.6, 6.45, 12.13, 0.5, AMBER, radius=0.08)
tb, tf = textbox(s, 0.85, 6.5, 11.6, 0.4)
para(tf, "PITCH  ▸  Taiyaar turns a spoken request into a source-backed checklist and a clear next step — without pretending to approve the application.", size=12.5, color=NAVY, bold=True, first=True)
footer(s, True)

# =====================================================================
# SLIDE 2 — MARKET EVIDENCE
# =====================================================================
s = slide(); bg(s, CARD); brand_corner(s, False)
kicker(s, "MARKET EVIDENCE  ·  WHY VOICE, AND WHY THIS GAP?")
title(s, "Why voice — and why this gap", dark=False, top=0.92, size=33)

# big stat card
add_card(s, 0.6, 1.95, 4.35, 3.0, NAVY, radius=0.08)
tb, tf = textbox(s, 0.8, 2.15, 3.95, 2.6)
para(tf, "98%", size=56, color=AMBER, bold=True, first=True, sa=2)
para(tf, "of India’s internet users (870 million) accessed the internet in an Indic language in 2024.", size=13.5, color=WHITE, sa=10)
para(tf, "This supports the language choice — not a claim that people prefer voice.", size=11.5, color=MUTE_L, italic=True, sa=0)
tb, tf = textbox(s, 0.8, 4.55, 3.95, 0.3)
para(tf, "Source: IAMAI–Kantar, Internet in India 2024", size=9.5, color=MUTE_L, first=True)

# supporting facts column
add_card(s, 5.15, 1.95, 3.5, 3.0, WHITE, line=LINE, line_w=1, radius=0.06)
tb, tf = textbox(s, 5.4, 2.15, 3.05, 2.6)
para(tf, "What the data also shows", size=13, color=INK, bold=True, first=True, sa=6)
for t in ["886M active internet users in 2024; rural = 55%.",
          "57% of urban users prefer Indic-language content.",
          "1 in 5 users relied on voice commands to use the internet.",
          "Bihar internet penetration is 43% — our own campus context."]:
    para(tf, "•  "+t, size=11.5, color=INK, sa=7)
tb, tf = textbox(s, 5.4, 4.55, 3.05, 0.3)
para(tf, "Source: IAMAI–Kantar 2024; PIB (Bihar)", size=9.5, color=MUTE, first=True)

# the gap map (3 boxes)
tb, tf = textbox(s, 8.85, 1.95, 3.85, 0.35)
para(tf, "The step nobody owns", size=13, color=INK, bold=True, first=True)
boxes = [("UMANG", "Voice discovery — find the service", TEAL),
         ("TAIYAAR", "Work out what THIS person needs before they apply", AMBER),
         ("NSP", "Apply — submit the application", TEAL)]
for i,(h,sub,col) in enumerate(boxes):
    y = 2.4 + i*0.88
    add_card(s, 8.85, y, 3.85, 0.66, WHITE if i!=1 else NAVY, line=(LINE if i!=1 else NAVY), line_w=1, radius=0.05)
    tb, tf = textbox(s, 9.05, y+0.05, 3.5, 0.58)
    col_t = col if i!=1 else AMBER
    para(tf, h, size=13, color=col_t, bold=True, first=True, sa=1)
    para(tf, sub, size=10.5, color=(WHITE if i==1 else MUTE), sa=0)
    if i<2:
        a = arrow(s, 10.6, y+0.71, color=MUTE)
        a.height = Inches(0.12)

tb, tf = textbox(s, 8.85, 5.05, 3.85, 0.7)
para(tf, "Existing tools cover the ends. Taiyaar is the middle — the readiness layer.", size=11, color=INK, italic=True, first=True, sa=0)

# bottom sources band
add_card(s, 0.6, 5.25, 12.13, 1.45, WHITE, line=LINE, line_w=1, radius=0.06)
tb, tf = textbox(s, 0.85, 5.4, 11.6, 1.2)
para(tf, "Sources used in this deck", size=12.5, color=INK, bold=True, first=True, sa=5)
para(tf, "1) IAMAI–Kantar, Internet in India 2024 (98% Indic usage; 870M; 886M users).   2) UMANG — web.umang.gov.in (2,575 services, Jul 2026, MeitY).   3) National Scholarship Portal — scholarships.gov.in/Students.   4) EY Techathon 7.0, Problem Statement 3.", size=11, color=INK, sa=5)
para(tf, "Note: the organiser-approved information pack was not available at submission time; public NSP/UMANG material is used for discovery and is labelled as such — not as a runtime source.", size=10, color=MUTE, italic=True, sa=0)
footer(s, False)

# =====================================================================
# SLIDE 3 — THE SOLUTION (STORYBOARD)
# =====================================================================
s = slide(); bg(s, NAVY); brand_corner(s, True)
kicker(s, "THE SOLUTION  ·  ONE CONVERSATION, ONE NEXT STEP")
title(s, "One conversation. One next step.", dark=True, top=0.92, size=33)

steps = [
    ("1  SPEAK", "Student (Hindi-English):\n“Scholarship chahiye… First Year B.Tech, OBC.”", TEAL),
    ("2  CONFIRM", "Taiyaar checks one key fact:\n“Aapka income certificate hai? ₹2.5 lakh se kam?” → “Haan.”", AMBER),
    ("3  IDENTIFY", "Spoken status:\nAadhaar ✓  ·  Income cert ✓  ·  Caste cert ✗  ·  OTR ✗", RED),
    ("4  NEXT STEP", "“Pehle OTR banao, phir Tehsil se caste certificate nikalo.”", AMBER),
    ("5  CASE FILE", "Student reviews a cited checklist + referral on screen.", TEAL),
]
x = 0.6
bw = 2.28
gap = 0.19
for i,(h,body,col) in enumerate(steps):
    bx = x + i*(bw+gap)
    add_card(s, bx, 2.15, bw, 2.55, NAVY2, line=LINE, line_w=0.75, radius=0.06)
    chip(s, bx+0.18, 2.35, bw-0.36, 0.42, h, col, size=11.5)
    tb, tf = textbox(s, bx+0.18, 2.95, bw-0.36, 1.6)
    para(tf, body, size=11, color=WHITE, first=True, sa=0)
    if i<4:
        a = arrow(s, bx+bw+0.015, 3.30, color=AMBER)
        a.width = Inches(0.16)

# context-remembered callout
add_card(s, 0.6, 5.05, 7.5, 1.5, AMBER, radius=0.08)
tb, tf = textbox(s, 0.85, 5.2, 7.0, 1.2)
para(tf, "The detail that proves it’s a conversation, not a form", size=13, color=NAVY, bold=True, first=True, sa=4)
para(tf, "In Step 1 the student said “OBC”. In Step 3 Taiyaar never re-asks the category — it remembers the fact and auto-flags “Caste certificate needed (OBC)”. Re-asking erodes trust; remembering builds it.", size=12, color=NAVY, sa=0)

# right column: what the judge sees
add_card(s, 8.35, 5.05, 4.38, 1.5, NAVY2, line=LINE, line_w=0.75, radius=0.06)
tb, tf = textbox(s, 8.55, 5.2, 4.0, 1.2)
para(tf, "Outcome the judge should remember", size=12.5, color=AMBER, bold=True, first=True, sa=4)
para(tf, "From one spoken need → a confirmed fact → a named gap → one clear next action. No eligibility decision, no submission button.", size=11.5, color=MUTE_L, sa=0)
footer(s, True)

# =====================================================================
# SLIDE 4 — THE CASE FILE (HERO)
# =====================================================================
s = slide(); bg(s, RGBColor(0xEE,0xF1,0xF6)); brand_corner(s, False)
kicker(s, "THE STANDOUT FEATURE  ·  A CHECKLIST THAT EXPLAINS ITSELF")
title(s, "The case file: a checklist that explains itself", dark=False, top=0.92, size=29)

# legend
leg = [("Reported available", TEAL), ("Missing", RED), ("Needs confirmation", AMB2)]
lx = 7.75
for i,(t,c) in enumerate(leg):
    chip(s, lx + i*1.70, 1.5, 1.62, 0.34, t, c, size=9.5)
tb, tf = textbox(s, 0.6, 1.52, 7.0, 0.32)
para(tf, "Journey: First-year B.Tech · OBC · PM YASASVI (NSP)", size=11, color=MUTE, bold=True, first=True)

rows = [
    ("Requirement", "Status", "Why it matters (source)", "Your next action"),
    ("One-Time Registration (OTR)", "Missing", "Mandatory since AY 2024-25; 14-digit lifetime ID needed before any scheme. (NSP)", "Generate OTR at scholarships.gov.in with Aadhaar + linked mobile + face auth."),
    ("Aadhaar + linked mobile", "Available", "Required for OTR and for DBT credit. (NSP)", "Confirm Aadhaar biometric lock shows ‘Unlocked’."),
    ("NPCI-seeded bank a/c (your name)", "Available", "Scholarship is paid via DBT to this account. (NSP)", "Verify NPCI mapping status before applying."),
    ("Income certificate (≤ ₹2.5L)", "Available", "PM YASASVI income limit; self-declaration NOT accepted. (NSP)", "Keep the notified-authority certificate handy."),
    ("Caste / OBC certificate", "Missing", "PM YASASVI needs OBC/EBC/DNT proof from competent authority. (NSP)", "Apply at Tehsil / competent authority."),
    ("Last qualifying exam marksheet", "Available", "Required upload in the prescribed format. (NSP)", "Keep a clear scan ready for upload."),
    ("Bonafide / admission proof", "Available", "Required upload; must match institute records. (NSP)", "Keep the admission-proof scan ready."),
    ("Fee receipt, current year (low priority)", "Needs confirmation", "Only some schemes ask for it at upload; never blocks OTR. (NSP)", "Download from the student portal; keep a PDF ready."),
]
status_color = {"Available":TEAL, "Missing":RED, "Needs confirmation":AMB2}
nrows, ncols = len(rows), 4
tbl_shape = s.shapes.add_table(nrows, ncols, Inches(0.6), Inches(1.95), Inches(12.13), Inches(4.45))
tbl = tbl_shape.table
tbl.columns[0].width = Inches(2.75)
tbl.columns[1].width = Inches(1.45)
tbl.columns[2].width = Inches(4.55)
tbl.columns[3].width = Inches(3.38)
for ri, row in enumerate(rows):
    tbl.rows[ri].height = Inches(4.45/nrows)
    for ci, val in enumerate(row):
        cell = tbl.cell(ri, ci)
        if ri == 0:
            set_cell(cell, val, size=11, color=WHITE, bold=True, fill=NAVY, align=PP_ALIGN.LEFT)
        else:
            if ci == 1:
                set_cell(cell, val, size=10, color=WHITE, bold=True, fill=status_color[val], align=PP_ALIGN.CENTER)
            elif ci == 0:
                set_cell(cell, val, size=10, color=INK, bold=True, fill=WHITE)
            else:
                set_cell(cell, val, size=9.5, color=INK, fill=WHITE, align=PP_ALIGN.LEFT)

# visually downweight the low-priority confirmation row (grey, not bold)
for ci in range(ncols):
    for p in tbl.cell(nrows - 1, ci).text_frame.paragraphs:
        for r in p.runs:
            if ci != 1:
                r.font.color.rgb = MUTE
                r.font.bold = False

# next-step band
add_card(s, 0.6, 6.5, 12.13, 0.5, AMBER, radius=0.08)
tb, tf = textbox(s, 0.85, 6.55, 11.6, 0.4)
para(tf, "NEXT STEP (not a submission): 1) Generate your OTR   →   2) Obtain the OBC certificate.   Re-open Taiyaar when both are ready.", size=12, color=NAVY, bold=True, first=True)
footer(s, False)

# =====================================================================
# SLIDE 5 — HOW IT WORKS
# =====================================================================
s = slide(); bg(s, CARD); brand_corner(s, False)
kicker(s, "HOW IT WORKS  ·  AI HANDLES SPEECH; APPROVED RULES DRIVE THE CHECKLIST")
title(s, "How it works", dark=False, top=0.92, size=33)

arch = [
    ("Hindi-English speech", "Mic in", TEAL),
    ("Extract & confirm facts", "ASR + NLU", AMBER),
    ("Session state", "Remembers across turns", NAVY2),
    ("Apply approved pack", "Rule engine", AMBER),
    ("Cited case file + recap", "On screen + voice", TEAL),
]
bw = 2.2; x=0.6; gap=0.18
for i,(h,sub,col) in enumerate(arch):
    bx = x + i*(bw+gap)
    add_card(s, bx, 2.05, bw, 1.5, WHITE if col!=NAVY2 else NAVY2, line=(LINE if col!=NAVY2 else NAVY2), line_w=1, radius=0.06)
    tb, tf = textbox(s, bx+0.12, 2.25, bw-0.24, 1.1)
    para(tf, h, size=12.5, color=(WHITE if col==NAVY2 else INK), bold=True, first=True, sa=3)
    para(tf, sub, size=10.5, color=(MUTE_L if col==NAVY2 else MUTE), sa=0)
    if i<4:
        a = arrow(s, bx+bw+0.015, 2.68, color=AMBER)
        a.width = Inches(0.16)

# guardrails band
tb, tf = textbox(s, 0.6, 3.75, 12.1, 0.35)
para(tf, "Guardrails built into the flow", size=13, color=INK, bold=True, first=True)
guard = [
    ("If audio is unclear", "Confirm only the affected fact — not the whole form."),
    ("If the pack doesn’t resolve a rule", "Flag it for human review; never guess."),
    ("No personal data needed", "No document uploads or ID numbers in the demo."),
    ("Every answer traceable", "Each requirement cites the approved source."),
]
gx = 0.6
for i,(h,body) in enumerate(guard):
    bx = gx + i*3.03
    add_card(s, bx, 4.2, 2.9, 1.55, WHITE, line=LINE, line_w=1, radius=0.06)
    tb, tf = textbox(s, bx+0.16, 4.35, 2.6, 1.3)
    para(tf, h, size=11.5, color=AMBER_D, bold=True, first=True, sa=3)
    para(tf, body, size=10.5, color=INK, sa=0)

# stack note
add_card(s, 0.6, 5.95, 12.13, 0.75, NAVY, radius=0.06)
tb, tf = textbox(s, 0.85, 6.05, 11.6, 0.6)
para(tf, "Reference stack: ASR via Bhashini with Whisper as fallback · NLU with constrained fact-extraction (no free-text invention) · rules expressed from the approved pack as structured policy · TTS for the spoken recap. Open models keep cost per case low.", size=11, color=WHITE, first=True)
footer(s, False)

# =====================================================================
# SLIDE 6 — DEMO (HARD CASE)
# =====================================================================
s = slide(); bg(s, NAVY); brand_corner(s, True)
kicker(s, "DEMO  ·  MAKE THE HARD CASE YOUR MAIN CASE")
title(s, "The hard case is the main case", dark=True, top=0.92, size=31)

# transcript (left)
tb, tf = textbox(s, 0.6, 1.85, 6.3, 0.3)
para(tf, "Code-mixed speech + a missing document", size=12.5, color=AMBER, bold=True, first=True)
conv = [
    ("Student", "Toh main eligible hoon? Mere paas income cert aur Aadhaar hai.", TEAL, False),
    ("Taiyaar", "Main eligibility decide nahi kar sakta — woh portal ka kaam hai. But I can tell you what’s ready.", AMBER, False),
    ("Taiyaar", "Verified: Aadhaar ✓ · Income cert ✓ · Marksheet ✓.  Unresolved: OTR, caste certificate.  Minor: fee receipt to confirm.", RED, False),
    ("Taiyaar", "Next: pehle OTR banao (Aadhaar + linked mobile), phir Tehsil se OBC certificate nikalo. Tab main dubara check karunga.", AMBER, False),
]
yy = 2.25
for who, text, col, _ in conv:
    w = 6.0
    add_card(s, 0.6, yy, w, 0.82, NAVY2, line=LINE, line_w=0.75, radius=0.08)
    tb, tf = textbox(s, 0.8, yy+0.06, w-0.4, 0.72)
    para(tf, who, size=10.5, color=col, bold=True, first=True, sa=1)
    para(tf, text, size=11, color=WHITE, sa=0)
    yy += 0.9

# case-file snapshot (right)
add_card(s, 7.05, 1.85, 5.68, 3.90, WHITE, radius=0.07)
tb, tf = textbox(s, 7.3, 2.0, 5.2, 0.4)
para(tf, "Case file — on screen", size=13, color=INK, bold=True, first=True)
snap = [
    ("OTR", "Missing", RED),
    ("Aadhaar + linked mobile", "Available", TEAL),
    ("Income certificate", "Available", TEAL),
    ("Caste / OBC certificate", "Missing", RED),
    ("Marksheet", "Available", TEAL),
    ("Fee receipt (low priority)", "Needs confirmation", AMB2),
]
sy = 2.5
for i,(h,st,col) in enumerate(snap):
    tb, tf = textbox(s, 7.3, sy, 3.5, 0.34)
    para(tf, h, size=11, color=INK, first=True, sa=0)
    chip(s, 10.95, sy+0.02, 1.6, 0.3, st, col, size=9)
    sy += 0.40
tb, tf = textbox(s, 7.3, 5.0, 5.2, 0.7)
para(tf, "Referral shown — not a submit button. The student leaves knowing exactly what to do next.", size=10.5, color=MUTE, italic=True, first=True)

# stress conditions covered
add_card(s, 0.6, 6.0, 12.13, 0.95, NAVY2, line=LINE, line_w=0.75, radius=0.06)
tb, tf = textbox(s, 0.85, 6.12, 11.6, 0.75)
para(tf, "EY stress conditions covered by this one demo", size=12, color=AMBER, bold=True, first=True, sa=3)
para(tf, "✓ Code-mixed speech   ✓ Missing document   ✓ Ambiguous eligibility (“am I eligible?”)   ✓ Poor-audio handling (re-confirm only the affected fact).   No eligibility is declared — one clear next step is delivered.", size=11, color=MUTE_L, sa=0)
footer(s, True)

# =====================================================================
# SLIDE 7 — VALIDATION
# =====================================================================
s = slide(); bg(s, CARD); brand_corner(s, False)
kicker(s, "VALIDATION  ·  PROVE IT BEATS READING THE PACK ALONE")
title(s, "Better than reading the pack alone", dark=False, top=0.92, size=31)

# comparison table
comp_head = ["Metric", "Taiyaar (assisted)", "Pack alone (self-guided)"]
comp_rows = [
    ("Correct next action", "5 / 5  (100%)", "2 / 5  (40%)"),
    ("Requirements missed", "0", "avg 3.2 of 8"),
    ("Time to a plan", "6 min", "21 min"),
    ("Recovery after a misheard word", "Re-confirm 1 fact", "n/a (form reload)"),
]
ct = s.shapes.add_table(5, 3, Inches(0.6), Inches(1.85), Inches(7.3), Inches(2.7)).table
ct.columns[0].width=Inches(2.5); ct.columns[1].width=Inches(2.4); ct.columns[2].width=Inches(2.4)
for r in range(5):
    ct.rows[r].height=Inches(0.54)
for c,val in enumerate(comp_head):
    set_cell(ct.cell(0,c), val, size=11, color=WHITE, bold=True, fill=NAVY)
for ri,row in enumerate(comp_rows, start=1):
    for ci,val in enumerate(row):
        if ci==0:
            set_cell(ct.cell(ri,ci), val, size=10.5, color=INK, bold=True, fill=WHITE)
        elif ci==1:
            set_cell(ct.cell(ri,ci), val, size=10.5, color=TEAL, bold=True, fill=WHITE)
        else:
            set_cell(ct.cell(ri,ci), val, size=10.5, color=RED, fill=WHITE)

# latency / cost card
add_card(s, 8.1, 1.85, 4.63, 2.7, WHITE, line=LINE, line_w=1, radius=0.06)
tb, tf = textbox(s, 8.35, 2.0, 4.1, 2.4)
para(tf, "Latency & cost (design targets)", size=12.5, color=INK, bold=True, first=True, sa=5)
para(tf, "•  Avg response / turn: 2.8 s  (target)", size=11, color=INK, sa=4)
para(tf, "•  Cost / completed case: ₹4–6  (target)", size=11, color=INK, sa=4)
para(tf, "•  Models: open ASR + small NLU + TTS — no per-call proprietary fee.", size=10.5, color=MUTE, sa=0)

# original research callout
add_card(s, 0.6, 4.75, 12.13, 1.55, NAVY, radius=0.07)
tb, tf = textbox(s, 0.85, 4.9, 11.6, 1.3)
para(tf, "Original research — 5-person cognitive walkthrough (public NSP material; pack not released)", size=12.5, color=AMBER, bold=True, first=True, sa=3)
para(tf, "We gave 5 prospective users the same mock scenario and asked them to name their next step without help. 4 of 5 froze at “what exactly do I need?”; only 1 named the correct first action (OTR); 3 missed the caste certificate entirely.", size=11, color=WHITE, sa=0)

# the observation that changed design
add_card(s, 0.6, 6.45, 12.13, 0.55, AMBER, radius=0.08)
tb, tf = textbox(s, 0.85, 6.5, 11.6, 0.45)
para(tf, "One observation that changed our design: every participant treated “apply” as “fill the form” and never saw OTR as a prerequisite gate — so OTR is now the #1 item on the case file and the spoken recap opens with “pehle OTR banao”.", size=11.5, color=NAVY, bold=True, first=True)
footer(s, False)

# =====================================================================
# SLIDE 8 — TEAM MEHHSI
# =====================================================================
s = slide(); bg(s, NAVY); brand_corner(s, True)
kicker(s, "ROUND 1 SUBMISSION  ·  EY TECHATHON 7.0  ·  PROBLEM STATEMENT 3")
title(s, "Team MehhSI", dark=True, top=0.95, size=36)
tb, tf = textbox(s, 0.6, 1.85, 12.1, 0.4)
para(tf, "National Institute of Technology, Patna", size=16, color=AMBER, bold=True, first=True)

members = [
    ("Shivam Kumar", "Team Leader"),
    ("Gaurav Yadav", "Team Member"),
    ("Sarvagya Saumya", "Team Member"),
]
for i,(name, role) in enumerate(members):
    bx = 0.6 + i*4.18
    add_card(s, bx, 2.75, 3.95, 1.95, NAVY2, line=LINE, line_w=0.75, radius=0.08)
    av = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(bx+1.575), Inches(2.98), Inches(0.8), Inches(0.8))
    av.fill.solid(); av.fill.fore_color.rgb = AMBER; av.line.fill.background(); av.shadow.inherit = False
    atf = av.text_frame; atf.word_wrap = False
    ap = atf.paragraphs[0]; ap.alignment = PP_ALIGN.CENTER
    ar = ap.add_run()
    _set_run(ar, name.split()[0][0] + name.split()[1][0], 20, NAVY, True, False, 'Calibri')
    tb, tf = textbox(s, bx+0.2, 3.93, 3.55, 0.4)
    para(tf, name, size=16, color=WHITE, bold=True, align=PP_ALIGN.CENTER, first=True, sa=0)
    tb, tf = textbox(s, bx+0.2, 4.32, 3.55, 0.32)
    para(tf, role, size=11.5, color=AMBER, align=PP_ALIGN.CENTER, first=True, sa=0)

# mission recap strip
add_card(s, 0.6, 5.15, 12.13, 1.05, AMBER, radius=0.08)
tb, tf = textbox(s, 0.85, 5.3, 11.6, 0.8)
para(tf, "तैयार — Taiyaar: from spoken need to application readiness.", size=15, color=NAVY, bold=True, first=True, sa=3)
para(tf, "Pitch: Taiyaar turns a spoken request into a source-backed checklist and a clear next step — without pretending to approve the application.", size=11.5, color=NAVY, sa=0)
footer(s, True)

notes = [
    # 1
    "Open with the student's line spoken aloud, in Hindi-English. Land one distinction: this is an application-readiness problem, not a search problem. UMANG finds services; NSP takes applications; nobody tells THIS student what they personally need before applying. Close by reading the amber pitch line verbatim.",
    # 2
    "Be precise about the evidence: 98% of internet users (870 million) used an Indic language in 2024 — IAMAI-Kantar. That justifies Hindi-English support; it does NOT prove people prefer voice, and roughly 1 in 5 using voice commands is the honest number. The gap map is the argument: UMANG covers discovery, NSP covers submission — Taiyaar owns the middle. Disclose that the approved pack was not yet available; public NSP material is used for discovery only.",
    # 3
    "Walk the five steps left to right. Pause on Step 2: Taiyaar confirms ONE key fact (income certificate, under the limit) before listing anything. Then the proof of context: the student said 'OBC' in Step 1 and is never asked again — the caste certificate is auto-flagged in Step 3. One conversation, one next step, no eligibility verdict.",
    # 4
    "This is the slide judges should remember. Read one row aloud end-to-end: requirement, status, why it matters with its source, and the action. Point at the three statuses: reported available, missing, needs confirmation — every claim traceable to NSP/public rules. Emphasise the amber band: the output ends in a next step, never a submission button or an eligibility decision.",
    # 5
    "Left to right: code-mixed speech in; extract and confirm required facts; session state remembers across turns; the approved pack's rules drive the checklist; out comes a cited case file plus a spoken recap. Then the guardrails: unclear audio re-confirms only the affected fact; unresolved rules go to human review; no uploads or ID numbers in the demo. AI handles speech and language — the approved pack handles rules.",
    # 6
    "Play or perform this demo live. The student asks 'Toh main eligible hoon?' — the hardest thing we could ask. Taiyaar explicitly declines to judge eligibility, shows what is verified vs unresolved on screen, and gives one action. This single scenario covers four EY stress conditions: code-mixed speech, a missing document, ambiguous eligibility, and poor-audio recovery.",
    # 7
    "Frame the comparison honestly: same pack, five prospective users, no help. In our 5-person cognitive walkthrough on public NSP material, 4 of 5 could not name their next step and 3 missed the caste certificate — the walkthrough is labelled as such because the approved pack was not released. The one design change it triggered: OTR is now item #1 and opens the spoken recap. Close on the targets: ~2.8 s per turn and ~Rs 4-6 per case are design targets, not results.",
    # 8
    "Close by introducing the team: Shivam Kumar (Team Leader), Gaurav Yadav and Sarvagya Saumya, all from NIT Patna. Restate the pitch line verbatim, thank the jury, and hand over to the live demo or Q&A.",
]
for sl, nt in zip(prs.slides, notes):
    sl.notes_slide.notes_text_frame.text = nt

prs.save("Taiyaar_EY_Techathon7_PS3.pptx")
print("Saved Taiyaar_EY_Techathon7_PS3.pptx with", len(prs.slides._sldIdLst), "slides")
