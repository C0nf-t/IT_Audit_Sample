import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

OUT = sys.argv[1]
NAVY = RGBColor(0x1B, 0x2A, 0x41)
NAVY2 = RGBColor(0x2A, 0x3D, 0x5C)
ICE = RGBColor(0xC9, 0xD6, 0xEA)
TEAL = RGBColor(0x0F, 0x7C, 0x80)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x1F, 0x29, 0x33)
MUTED = RGBColor(0x5B, 0x67, 0x75)
LIGHT = RGBColor(0xF2, 0xF4, 0xF7)
HIGH = RGBColor(0xC0, 0x39, 0x2B)
MED = RGBColor(0xD6, 0x89, 0x10)
HIGH_T = RGBColor(0xF6, 0xC9, 0xC4)
MED_T = RGBColor(0xFB, 0xE6, 0xB8)
LOW_T = RGBColor(0xD4, 0xEF, 0xDB)
HEAD, BODY = "Cambria", "Calibri"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


def bg(slide, color):
    f = slide.background.fill
    f.solid(); f.fore_color.rgb = color


def box(slide, x, y, w, h, fill=None, shape=MSO_SHAPE.RECTANGLE, line=None, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line; s.line.width = Pt(1)
    s.shadow.inherit = False
    if name: s.name = name
    return s


def text(slide, x, y, w, h, runs, size=14, color=INK, font=BODY, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, shape=None, margin=0.0, spacing=0):
    """runs: str | list of paragraphs; paragraph = str | list of (text, {opts})"""
    if shape is None:
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    lr, tb = margin if isinstance(margin, tuple) else (margin, margin)
    tf.margin_left = tf.margin_right = Inches(lr)
    tf.margin_top = tf.margin_bottom = Inches(tb)
    paras = runs if isinstance(runs, list) else [runs]
    for i, p_ in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if spacing: p.space_after = Pt(spacing)
        segs = p_ if isinstance(p_, list) else [(p_, {})]
        for seg, o in segs:
            r = p.add_run(); r.text = seg
            r.font.size = Pt(o.get("size", size)); r.font.name = o.get("font", font)
            r.font.bold = o.get("bold", bold); r.font.italic = o.get("italic", False)
            r.font.color.rgb = o.get("color", color)
    return shape


def title(slide, t, color=NAVY):
    text(slide, 0.6, 0.4, 12.1, 0.9, t, size=32, color=color, font=HEAD, bold=True, anchor=MSO_ANCHOR.MIDDLE)


def pill(slide, x, y, w, h, label, fill, size=12, color=WHITE):
    s = box(slide, x, y, w, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE)
    s.adjustments[0] = 0.5
    text(slide, 0, 0, 0, 0, label, size=size, color=color, bold=True, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, shape=s)
    return s


def num(slide, x, y, d, n, fill, size=16):
    s = box(slide, x, y, d, d, fill, MSO_SHAPE.OVAL)
    text(slide, 0, 0, 0, 0, str(n), size=size, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, shape=s)
    return s


# ---------- Slide 1: title + background ----------
s = prs.slides.add_slide(BLANK); bg(s, NAVY)
text(s, 0.7, 0.9, 6.6, 1.6, ["Fernway Software", "IT Audit (sample)"], size=40, color=WHITE, font=HEAD, bold=True)
text(s, 0.7, 2.45, 6.6, 0.5, "Findings and a 12-month roadmap", size=20, color=ICE)
text(s, 0.7, 3.0, 6.6, 0.4, "Gary Foster  ·  Independent sample audit (fictional company)  ·  December 2026", size=14, color=ICE)
text(s, 0.7, 4.05, 6.4, 0.4, "Key assumptions", size=16, color=WHITE, bold=True)
text(s, 0.7, 4.5, 6.4, 2.2, [
    [("US-based B2B SaaS; ", {"bold": True, "color": WHITE}), ("no health data or stored card data", {})],
    [("Platform runs in a public cloud; ", {"bold": True, "color": WHITE}), ("central identity provider exists", {})],
    [("No policies, risk assessment or pentest yet; ", {"bold": True, "color": WHITE}), ("ratings are preliminary inherent risk", {})],
    [("Full list of 8 assumptions in the written report", {"italic": True, "size": 12})],
], size=14, color=ICE, spacing=8)
text(s, 0.7, 6.15, 6.4, 0.75, [[("Approach: ", {"bold": True, "color": WHITE}),
     ("assessed against NIST CSF 2.0; roadmap leads to a SOC 2 report", {})]], size=14, color=ICE)
stats = [("180", "remote workstations\n(Windows + macOS)"), ("20", "servers\n(Windows Server + Linux)"),
         ("100%", "of revenue from one\nSaaS platform"), ("0", "prior IT audits")]
for i, (big, lab) in enumerate(stats):
    cx = 7.75 + (i % 2) * 2.55; cy = 1.0 + (i // 2) * 2.75
    c = box(s, cx, cy, 2.35, 2.5, NAVY2, MSO_SHAPE.ROUNDED_RECTANGLE); c.adjustments[0] = 0.08
    text(s, cx + 0.2, cy + 0.3, 1.95, 1.0, big, size=44, color=WHITE, font=HEAD, bold=True)
    text(s, cx + 0.2, cy + 1.35, 1.95, 1.0, lab.split("\n"), size=13, color=ICE)
s.notes_slide.notes_text_frame.text = (
    "~2:30. This is an independent sample audit of a fictional SaaS company, presented as if "
    "to its leadership. I assessed Fernway against NIST CSF 2.0, and the roadmap leads to a SOC 2 report. CSF told us "
    "where the gaps are; SOC 2 is how Fernway proves to customers they're closed. "
    "Fernway is remote-first: about 180 laptops, 20 servers, and one SaaS platform that holds "
    "customer data and earns all of the revenue. They've never been audited. The scenario is thin on purpose, so "
    "three assumptions shaped my conclusions: B2B SaaS with no regulated data, a cloud-hosted platform with a "
    "central identity provider, and no formal program yet. That last one means every rating is inherent risk, "
    "because nothing has been tested. If any assumption is wrong, I'll show you what changes.")

# ---------- Slide 2: five areas ----------
s = prs.slides.add_slide(BLANK); bg(s, WHITE)
title(s, "Five areas carry most of Fernway's risk")
hub = box(s, 0.8, 2.15, 3.2, 3.2, NAVY, MSO_SHAPE.OVAL)
text(s, 0, 0, 0, 0, [[("SaaS platform", {"bold": True, "size": 20})], [("+ customer data", {"size": 16})],
                     [("100% of revenue", {"size": 13, "color": ICE})]],
     color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=hub, margin=0.2)
areas = [
    ("Identity and access", "PR.AA-03", "Remote-first, so identity is the perimeter. Stolen passwords are the #1 way in.", HIGH),
    ("Customer data protection", "PR.DS-01 / PR.DS-02", "Fernway's highest-value asset. A breach puts every customer relationship at risk.", HIGH),
    ("Endpoints and vulnerabilities", "PR.PS-02", "180 home-network laptops, mixed servers, patching unknown.", HIGH),
    ("Backup, recovery and incident response", "PR.DS-11", "Platform down = zero revenue. Ransomware is the worst case.", MED),
    ("Change management", "ID.RA-07", "Every unreviewed change can break or expose the platform.", MED),
]
for i, (a, csf, why, col) in enumerate(areas):
    y = 1.5 + i * 1.02
    r = box(s, 4.6, y, 8.1, 0.88, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE); r.adjustments[0] = 0.12
    num(s, 4.78, y + 0.17, 0.54, i + 1, col)
    text(s, 5.55, y + 0.08, 7.0, 0.75, [[(a, {"bold": True, "size": 16, "color": NAVY}),
                                         ("   CSF " + csf, {"size": 11, "color": TEAL, "bold": True})],
                                        [(why, {"size": 13, "color": MUTED})]])
text(s, 4.6, 6.62, 8.1, 0.55, [[("Root cause across all five: ", {"bold": True, "color": NAVY}),
                             ("no formal security program, so controls aren't documented, owned or verified", {})]],
     size=13, color=MUTED)
text(s, 0.8, 5.55, 3.2, 0.8, [[("Number color = risk rating", {"size": 11, "color": MUTED})],
                              [("CSF = primary NIST CSF 2.0 subcategory", {"size": 11, "color": MUTED})]], align=PP_ALIGN.CENTER)
s.notes_slide.notes_text_frame.text = (
    "~3:00. I picked areas by starting from Fernway's highest-value asset, the platform and its customer data, and asking what "
    "is most likely to reach it and hurt the business. 1: remote-first means there's no office network, so "
    "identity is the perimeter. 2: customer data is what customers will ask about first. 3: 180 laptops on home "
    "networks plus aging servers. 4: if the platform is down, revenue is zero. 5: change management, because "
    "every change touches the revenue engine and it's the first control a SOC 2 auditor tests. Underneath all "
    "five is one root cause: there's no formal program. I considered governance, logging and vendor risk; "
    "governance is built into the roadmap rather than rated separately.")

# ---------- Slide 3: heat map ----------
s = prs.slides.add_slide(BLANK); bg(s, WHITE)
title(s, "Identity, data and endpoints rate highest")
gx, gy, c = 1.45, 1.75, 1.35
zone = {(2, 2): HIGH_T, (2, 1): HIGH_T, (1, 2): HIGH_T, (1, 1): MED_T, (2, 0): MED_T, (0, 2): MED_T}
for li in range(3):          # likelihood row: 2=High at top
    for ii in range(3):      # impact col: 0=Low left
        fill = zone.get((li, ii), LOW_T)
        box(s, gx + ii * c, gy + (2 - li) * c, c - 0.06, c - 0.06, fill)
for ii, lab in enumerate(["Low", "Medium", "High"]):
    text(s, gx + ii * c, gy + 3 * c + 0.02, c - 0.06, 0.3, lab, size=12, color=MUTED, align=PP_ALIGN.CENTER)
    text(s, gx - 1.0, gy + (2 - ii) * c + 0.5, 0.9, 0.3, lab, size=12, color=MUTED, align=PP_ALIGN.RIGHT)
text(s, gx, gy + 3 * c + 0.32, 3 * c, 0.35, "Impact", size=13, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
text(s, gx - 1.0, gy - 0.4, 2.0, 0.35, "Likelihood", size=13, color=NAVY, bold=True)
points = {1: (2, 2, HIGH), 2: (1, 2, HIGH), 3: (2, 1, HIGH), 4: (0, 2, MED), 5: (1, 1, MED)}
for n, (li, ii, col) in points.items():
    num(s, gx + ii * c + (c - 0.06) / 2 - 0.3, gy + (2 - li) * c + (c - 0.06) / 2 - 0.3, 0.6, n, NAVY, 18)
rows = [
    ("High", HIGH, "1  Identity and access", "High likelihood × High impact"),
    ("High", HIGH, "2  Customer data protection", "Medium likelihood × High impact"),
    ("High", HIGH, "3  Endpoints and vulnerabilities", "High likelihood × Medium impact"),
    ("Medium", MED, "4  Backup, recovery and IR", "Low likelihood × High impact"),
    ("Medium", MED, "5  Change management", "Medium likelihood × Medium impact"),
]
for i, (lab, col, a, why) in enumerate(rows):
    y = 1.75 + i * 0.9
    pill(s, 6.45, y + 0.12, 1.15, 0.42, lab, col, size=12)
    text(s, 7.8, y, 5.0, 0.8, [[(a, {"bold": True, "size": 16, "color": NAVY})], [(why, {"size": 13, "color": MUTED})]])
text(s, 6.45, 6.35, 6.3, 0.7, [[("Method: ", {"bold": True, "color": NAVY}),
     ("likelihood × impact on a 3×3 matrix, with areas mapped to NIST CSF 2.0. Inherent risk: no controls tested yet.", {})]],
     size=13, color=MUTED)
s.notes_slide.notes_text_frame.text = (
    "~3:00. Method in one sentence: likelihood times impact on a 3-by-3 matrix, and because nothing has been "
    "tested, these are inherent risks. Identity is High/High: credential theft is the most common attack, and "
    "one admin account reaches everything. Customer data is High because the impact is the whole revenue base, "
    "even though an attacker needs a foothold first. Endpoints are High because with 180 remote devices an "
    "unpatched entry point is likely, though one device is usually contained. Backup is Medium only because I "
    "assumed the cloud provider's backups are on by default; if they're not, it goes to High. Change management "
    "is Medium: a bad change is plausible but usually reversible.")

# ---------- Slide 4: roadmap ----------
s = prs.slides.add_slide(BLANK); bg(s, WHITE)
title(s, "A 12-month roadmap closes the gaps")
phases = [
    ("0–30 days", "Close the biggest doors", TEAL, [
        ("MFA for all staff and admins", "1"), ("Remove former-employee and inactive accounts", "1"),
        ("Confirm backups can be restored", "4"), ("Inventory devices and customer data stores", "2·3")]),
    ("30–90 days", "Build the controls", NAVY2, [
        ("Device management, EDR and patch deadlines", "3"), ("Encrypt data; restrict database access", "2"),
        ("Peer-reviewed changes in the pipeline", "5"), ("Core policies and an incident response plan", "4")]),
    ("3–12 months", "Prove it", NAVY, [
        ("SOC 2 readiness assessment", ""), ("SOC 2 Type I, then Type II (Security + Availability)", ""),
        ("Penetration test of the SaaS platform", "2"), ("Quarterly access reviews and restore tests", "1·4")]),
]
for i, (when, what, col, items) in enumerate(phases):
    x = 0.6 + i * 4.1
    ch = box(s, x, 1.55, 4.0, 0.95, col, MSO_SHAPE.CHEVRON if i else MSO_SHAPE.PENTAGON)
    text(s, 0, 0, 0, 0, [[(when, {"bold": True, "size": 18})], [(what, {"size": 13, "color": ICE})]],
         color=WHITE, anchor=MSO_ANCHOR.MIDDLE, shape=ch, margin=(0.4, 0.04))
    card = box(s, x + 0.05, 2.7, 3.75, 3.55, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE); card.adjustments[0] = 0.05
    for j, (it, tag) in enumerate(items):
        y = 2.9 + j * 0.84
        text(s, x + 0.25, y, 2.75, 0.8, it, size=14, color=INK)
        if tag:
            pill(s, x + 3.05, y + 0.05, 0.6, 0.32, tag, col, size=11)
ms = box(s, 0.65, 6.45, 12.05, 0.6, NAVY, MSO_SHAPE.ROUNDED_RECTANGLE); ms.adjustments[0] = 0.3
text(s, 0, 0, 0, 0, [[("Outcome at 12 months: ", {"bold": True}), ("a SOC 2 Type II report for customers, and a program that produces its own evidence", {"color": ICE})]],
     size=14, color=WHITE, anchor=MSO_ANCHOR.MIDDLE, shape=ms, margin=(0.25, 0.04))
s.notes_slide.notes_text_frame.text = (
    "~3:30. Tags show which area each step addresses. CSF told us where the gaps are; SOC 2 is how Fernway proves "
    "to customers they're closed. First 30 days: the cheapest, highest-impact moves: MFA "
    "everywhere, clean out accounts that shouldn't exist, and prove the backups restore. Days 30 to 90: build "
    "the real controls: device management and patching, data encryption and database access, change approvals "
    "in the pipeline, and the written policies and incident plan an auditor will ask for. Months 3 to 12: prove "
    "it. A readiness assessment, then SOC 2 Type I and Type II with Security and Availability, because the "
    "platform's uptime is the revenue. The goal is a program that produces evidence as a by-product of doing "
    "the work, not a scramble before each audit.")

# ---------- Slide 5: looking ahead ----------
s = prs.slides.add_slide(BLANK); bg(s, NAVY)
title(s, "Looking ahead: growth and AI", color=WHITE)
text(s, 0.6, 1.45, 6.0, 0.4, "As Fernway grows, the program grows with it", size=16, color=WHITE, bold=True)
triggers = [("Enterprise customers (now)", "SOC 2 Type II"), ("International expansion", "ISO 27001 + 27701"),
            ("AI features in the platform", "ISO 42001"), ("Health or card data", "HIPAA / PCI DSS")]
for i, (t_, fw) in enumerate(triggers):
    y = 2.0 + i * 0.82
    r = box(s, 0.6, y, 6.0, 0.68, NAVY2, MSO_SHAPE.ROUNDED_RECTANGLE); r.adjustments[0] = 0.15
    text(s, 0.8, y, 3.2, 0.68, t_, size=14, color=ICE, anchor=MSO_ANCHOR.MIDDLE)
    pill(s, 4.15, y + 0.14, 2.3, 0.4, fw, TEAL, size=12)
text(s, 7.1, 1.45, 5.6, 0.4, "AI, from three angles", size=16, color=WHITE, bold=True)
ai = [("Govern AI use now", "An AI-use policy keeps customer data out of public AI tools."),
      ("Use AI to run the program", "Automated evidence and continuous monitoring keep compliance sustainable."),
      ("Plan for AI-enabled threats", "Better phishing makes phishing-resistant MFA more urgent.")]
for i, (h, b) in enumerate(ai):
    y = 2.0 + i * 1.1
    r = box(s, 7.1, y, 5.6, 0.95, NAVY2, MSO_SHAPE.ROUNDED_RECTANGLE); r.adjustments[0] = 0.12
    text(s, 0, 0, 0, 0, [[(h, {"bold": True, "size": 15, "color": WHITE})], [(b, {"size": 13})]], color=ICE,
         anchor=MSO_ANCHOR.MIDDLE, shape=r, margin=(0.2, 0.05))
nx = box(s, 0.6, 5.55, 12.1, 1.35, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE); nx.adjustments[0] = 0.12
text(s, 0.85, 5.65, 3.0, 0.4, "Next steps for Fernway", size=16, color=NAVY, bold=True)
for i, st in enumerate(["Confirm the assumptions with leadership", "Send the evidence request list",
                        "Schedule control walkthroughs with owners"]):
    x = 0.85 + i * 3.95
    num(s, x, 6.15, 0.5, i + 1, TEAL, 14)
    text(s, x + 0.65, 6.1, 3.2, 0.65, st, size=14, color=INK, anchor=MSO_ANCHOR.MIDDLE)
s.notes_slide.notes_text_frame.text = (
    "~2:00. SOC 2 comes first because US business customers ask for it. The same controls can be mapped to ISO "
    "27001 if Fernway expands internationally, ISO 42001 if it builds AI into the platform, and sector frameworks "
    "only if it takes on regulated data. On AI: employees are almost certainly using AI tools already, so an "
    "acceptable-use policy is a cheap first step. AI can also make the program sustainable through automated "
    "evidence collection. And AI-written phishing makes area 1 more urgent. Next steps: confirm the "
    "assumptions, send the evidence request list, and schedule walkthroughs. Happy to take questions.")

prs.save(OUT)
print("saved", OUT)
