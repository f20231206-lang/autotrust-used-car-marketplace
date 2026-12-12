from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor


OUT = r"D:\p2p-intelligence\docs\AutoTrust_Used_Car_Financing_Case_Study.pptx"

W, H = 13.333, 7.5
NAVY = "10253A"
INK = "17324D"
MUTED = "5F7183"
LIGHT = "F7FAFC"
WHITE = "FFFFFF"
BLUE = "2498D5"
CYAN = "56C4E8"
PALE_CYAN = "DDF5FB"
PALE_BLUE = "EAF4FB"
GREEN = "2DAA8C"
PALE_GREEN = "E6F7F2"
AMBER = "F2A43A"
PALE_AMBER = "FFF3DE"
CORAL = "F16B5B"
PALE_CORAL = "FFF0ED"
GRID = "D8E3EA"

prs = Presentation()
prs.slide_width = Inches(W)
prs.slide_height = Inches(H)
blank = prs.slide_layouts[6]


def rgb(value):
    return RGBColor.from_string(value)


def rect(slide, x, y, w, h, fill=WHITE, line=None, radius=False):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    shp.line.color.rgb = rgb(line or fill)
    return shp


def text(slide, value, x, y, w, h, size=16, color=INK, bold=False,
         align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, margin=0):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = Inches(margin)
    frame.vertical_anchor = valign
    p = frame.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = value
    run.font.name = "Aptos"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    return box


def circle(slide, x, y, d, fill, label="", color=WHITE, size=11):
    rect(slide, x, y, d, d, fill=fill, line=fill, radius=True)
    if label:
        text(slide, label, x, y, d, d, size=size, color=color, bold=True,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


def line(slide, x1, y1, x2, y2, color=GRID, width=1.2):
    ln = slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width)
    return ln


def pill(slide, value, x, y, w, fill=PALE_CYAN, color=BLUE):
    rect(slide, x, y, w, 0.34, fill=fill, line=fill, radius=True)
    text(slide, value, x, y, w, 0.34, size=9, color=color, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


def card(slide, x, y, w, h, title, body, accent=BLUE, fill=WHITE,
         title_size=15, body_size=11):
    rect(slide, x, y, w, h, fill=fill, line=GRID, radius=True)
    rect(slide, x, y, 0.08, h, fill=accent, line=accent)
    text(slide, title, x + 0.28, y + 0.22, w - 0.48, 0.34,
         title_size, NAVY, bold=True)
    text(slide, body, x + 0.28, y + 0.69, w - 0.48, h - 0.86,
         body_size, MUTED)


def add_nav(slide, active):
    labels = ["Overview", "User segment", "User insights", "Problem framing",
              "Solution space", "Wireframing", "Metrics & pitfalls"]
    x = 0.35
    widths = [1.55, 1.72, 1.65, 1.70, 1.65, 1.53, 1.83]
    for i, (label, w) in enumerate(zip(labels, widths)):
        fill = BLUE if label == active else PALE_CYAN
        color = WHITE if label == active else INK
        rect(slide, x, 0.22, w, 0.42, fill=fill, line=fill, radius=True)
        text(slide, label, x, 0.22, w, 0.42, size=10, color=color, bold=True,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        x += w + 0.05


def base_slide(section, title, subtitle=None, active="Overview"):
    slide = prs.slides.add_slide(blank)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(LIGHT)
    add_nav(slide, active)
    text(slide, title, 0.72, 0.92, 11.9, 0.55, 27, NAVY, bold=True)
    if subtitle:
        text(slide, subtitle, 0.72, 1.48, 11.9, 0.35, 12, MUTED)
    line(slide, 0.72, 7.10, 12.62, 7.10, GRID, 0.8)
    text(slide, "AUTOTRUST · USED-CAR FINANCING CASE STUDY", 0.72, 7.16,
         6.2, 0.18, 8, MUTED, bold=True)
    text(slide, f"{len(prs.slides):02d}", 12.15, 7.16, 0.47, 0.18, 8,
         MUTED, bold=True, align=PP_ALIGN.RIGHT)
    return slide


def add_bullets(slide, items, x, y, w, h, size=12, color=INK):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = Inches(0)
    for i, item in enumerate(items):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = item
        p.font.name = "Aptos"
        p.font.size = Pt(size)
        p.font.color.rgb = rgb(color)
        p.space_after = Pt(8)
    return box


def add_metric(slide, x, y, w, value, label, accent=BLUE):
    rect(slide, x, y, w, 1.05, fill=WHITE, line=GRID, radius=True)
    text(slide, value, x + 0.18, y + 0.14, w - 0.36, 0.38, 22, accent, bold=True)
    text(slide, label, x + 0.18, y + 0.61, w - 0.36, 0.25, 9, MUTED, bold=True)


# 1. Cover
slide = prs.slides.add_slide(blank)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = rgb(NAVY)
rect(slide, 0, 0, W, H, fill=NAVY, line=NAVY)
circle(slide, 9.65, 0.65, 2.35, GREEN)
circle(slide, 11.35, 2.45, 1.15, AMBER)
circle(slide, 8.82, 3.20, 0.60, BLUE)
text(slide, "AUTOTRUST", 0.74, 0.58, 2.70, 0.30, 13, GREEN, bold=True)
text(slide, "Used-car financing\nmarketplace case study", 0.74, 1.40, 8.15, 1.60,
     36, WHITE, bold=True)
text(slide, "How might we help sellers create trusted listings and help lenders make\nfaster, evidence-led vehicle-financing decisions?", 0.74, 3.40, 8.05, 0.90,
     16, "C9D9E6")
pill(slide, "PROBLEM → RESEARCH → MVP → VALIDATION", 0.74, 5.34, 3.65,
     fill="17394E", color=GREEN)
text(slide, "Working prototype · assumption-based market sizing · 2026", 0.74, 6.18,
     6.3, 0.35, 11, "91AABD", bold=True)
line(slide, 0.74, 7.10, 12.62, 7.10, "355169", 0.8)
text(slide, "PRODUCT CASE STUDY", 0.74, 7.16, 2.5, 0.18, 8, "91AABD", bold=True)

# 2. Overview / market landscape
slide = base_slide("Overview", "A large financing opportunity — but trust is the bottleneck",
                   "The opportunity is meaningful only if vehicle-history evidence improves lender confidence.", "Overview")
rect(slide, 0.72, 2.10, 4.15, 4.55, fill=PALE_CYAN, line=PALE_CYAN, radius=True)
pill(slide, "BOTTOM-UP MARKET SIZING", 0.96, 2.38, 2.30)
text(slide, "₹94k Cr", 0.96, 2.92, 3.30, 0.58, 34, NAVY, bold=True)
text(slide, "estimated annual used-car financing opportunity", 0.96, 3.52, 3.30, 0.55,
     13, INK, bold=True)
text(slide, "6.0m transactions × 40% financing penetration × ₹3.9 lakh average loan",
     0.96, 4.32, 3.30, 0.88, 13, MUTED)
pill(slide, "ASSUMPTION-BASED", 0.96, 5.63, 1.62, fill=PALE_AMBER, color="9A6200")
text(slide, "Validate transaction volume, penetration and ticket size before external use.",
     0.96, 6.02, 3.30, 0.42, 10, "9A6200", bold=True)
text(slide, "MARKET LANDSCAPE", 5.25, 2.15, 2.40, 0.25, 11, BLUE, bold=True)
headers = ["Player type", "Current strength", "Unmet gap"]
xs = [5.25, 7.38, 9.73]
ws = [2.00, 2.22, 2.85]
for x, w, h in zip(xs, ws, headers):
    rect(slide, x, 2.55, w, 0.42, fill=NAVY, line=NAVY)
    text(slide, h, x + 0.12, 2.63, w - 0.24, 0.22, 9, WHITE, bold=True)
rows = [
    ("Cars24 / Spinny", "Inventory + trust", "Asset-heavy, limited lender evidence"),
    ("CarDekho / CarWale", "Discovery + content", "Weak transaction and finance handoff"),
    ("OLX / classifieds", "High supply", "Low trust, weak verification"),
    ("Lenders / NBFCs", "Capital + underwriting", "Slow checks and fragmented history"),
]
for r, row in enumerate(rows):
    y = 3.00 + r * 0.69
    fill = WHITE if r % 2 == 0 else "EFF4F7"
    for c, (x, w, val) in enumerate(zip(xs, ws, row)):
        rect(slide, x, y, w, 0.64, fill=fill, line=GRID)
        text(slide, val, x + 0.12, y + 0.13, w - 0.24, 0.39, 10,
             NAVY if c == 0 else MUTED, bold=(c == 0))
pill(slide, "KEY ACTORS", 5.25, 6.03, 1.15, fill=PALE_GREEN, color=GREEN)
text(slide, "Sellers · dealers · lenders · insurers · service providers · buyers",
     6.58, 6.03, 5.85, 0.34, 12, NAVY, bold=True)

# 3. Hypothesis + research
slide = base_slide("User segment", "The hypothesis: evidence quality can improve lender penetration",
                   "We should validate the problem before claiming that trust is the only blocker.", "User segment")
rect(slide, 0.72, 2.10, 4.10, 4.52, fill=NAVY, line=NAVY, radius=True)
pill(slide, "HYPOTHESIS", 0.98, 2.40, 1.30, fill="17394E", color=GREEN)
text(slide, "If a lender receives a grounded, cited vehicle-history summary at the point of application...",
     0.98, 3.00, 3.42, 1.15, 17, WHITE, bold=True)
text(slide, "then decision time and lender uncertainty may fall, improving loan-origination conversion.",
     0.98, 4.60, 3.42, 1.22, 15, "C9D9E6")
pill(slide, "TO VALIDATE", 0.98, 6.10, 1.20, fill="17394E", color=AMBER)
text(slide, "Trust is the bottleneck; history is usable; lenders accept the evidence.",
     2.28, 6.10, 2.12, 0.34, 9, WHITE, bold=True)
text(slide, "RESEARCH APPROACH", 5.22, 2.15, 2.35, 0.25, 11, BLUE, bold=True)
methods = [
    ("Secondary", "RBI/NBFC reports, VAHAN, FADA, industry reports", BLUE),
    ("Lender interviews", "10–12 credit, operations and risk leaders", GREEN),
    ("Seller / dealer interviews", "15–20 sellers and 5–10 dealers", AMBER),
    ("Workflow observation", "Shadow 20 loan applications and KYC checks", CORAL),
]
for i, (title, body, accent) in enumerate(methods):
    y = 2.58 + i * 0.87
    rect(slide, 5.22, y, 7.34, 0.70, fill=WHITE, line=GRID, radius=True)
    circle(slide, 5.48, y + 0.15, 0.40, accent, str(i + 1), size=10)
    text(slide, title, 6.05, y + 0.13, 1.82, 0.28, 12, NAVY, bold=True)
    text(slide, body, 7.91, y + 0.13, 4.38, 0.40, 11, MUTED)
rect(slide, 5.22, 6.14, 7.34, 0.48, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "GO / NO-GO: lenders confirm the trust gap and accept a cited evidence layer.",
     5.45, 6.25, 6.84, 0.25, 11, "9A6200", bold=True)

# 4. User segment + personas
slide = base_slide("User insights", "Primary segment: lenders need confidence; sellers need a fast path to trust",
                   "The marketplace connects two sides — the MVP prioritizes lender evidence and seller onboarding.", "User insights")
rect(slide, 0.72, 2.10, 3.85, 4.50, fill=NAVY, line=NAVY, radius=True)
pill(slide, "PRIMARY USER", 0.98, 2.38, 1.45, fill="17394E", color=GREEN)
text(slide, "Lender operations / credit teams", 0.98, 2.92, 3.13, 0.72, 21, WHITE, bold=True)
text(slide, "Used-car NBFCs, banks and fintech lenders with:\n• High application volume\n• Manual vehicle checks\n• Pressure for faster TAT",
     0.98, 3.92, 3.13, 1.44, 13, "C9D9E6")
pill(slide, "SECONDARY USER", 0.98, 5.70, 1.68, fill="17394E", color=AMBER)
text(slide, "Sellers / dealers who need an easy, trusted listing.", 0.98, 6.05, 3.13, 0.40,
     10, WHITE, bold=True)
personas = [
    ("Ravi", "Lender Ops Lead", "Needs faster evidence and fewer manual follow-ups.", BLUE),
    ("Nisha", "Credit Manager", "Needs traceable history, not another opaque AI answer.", GREEN),
    ("Arjun", "Used-car dealer", "Needs RC-to-listing speed and buyer confidence.", AMBER),
]
for i, (name, role, need, accent) in enumerate(personas):
    x = 4.97 + (i % 2) * 3.82
    y = 2.10 + (i // 2) * 2.22
    if i == 2:
        x = 4.97
        y = 4.32
    rect(slide, x, y, 3.48, 1.88, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.24, y + 0.22, 0.48, accent, name[0], size=12)
    text(slide, name, x + 0.88, y + 0.22, 1.40, 0.26, 14, NAVY, bold=True)
    text(slide, role, x + 0.88, y + 0.59, 2.20, 0.25, 10, MUTED)
    text(slide, need, x + 0.24, y + 1.10, 2.97, 0.50, 11, INK)
rect(slide, 8.79, 4.32, 3.48, 1.88, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "Why this segment?", 9.04, 4.60, 2.32, 0.28, 14, NAVY, bold=True)
text(slide, "The lender decision is the economic bottleneck; the seller workflow creates the evidence.",
     9.04, 5.10, 2.86, 0.72, 11, MUTED)

# 5. Pain points / problem framing
slide = base_slide("Problem framing", "The real problem is fragmented trust — not lack of listings",
                   "The user does not need another generic vehicle answer. They need evidence they can act on.", "Problem framing")
problems = [
    ("Seller", "RC details are re-entered manually", "Slow listing creation", BLUE),
    ("Dealer", "Vehicle facts are inconsistent", "Buyer confidence drops", AMBER),
    ("Lender", "History is fragmented across sources", "Manual verification and slower TAT", GREEN),
    ("Risk team", "AI answers lack traceability", "No defensible decision support", CORAL),
]
for i, (actor, pain, impact, accent) in enumerate(problems):
    y = 2.10 + i * 0.98
    rect(slide, 0.72, y, 12.0, 0.80, fill=WHITE, line=GRID, radius=True)
    rect(slide, 0.72, y, 0.10, 0.80, fill=accent, line=accent)
    pill(slide, actor.upper(), 1.02, y + 0.22, 1.15, fill=PALE_BLUE, color=BLUE)
    text(slide, pain, 2.38, y + 0.16, 4.20, 0.28, 13, NAVY, bold=True)
    text(slide, impact, 6.82, y + 0.16, 5.25, 0.34, 12, MUTED)
rect(slide, 0.72, 6.26, 12.0, 0.48, fill=NAVY, line=NAVY, radius=True)
text(slide, "JTBD", 0.98, 6.38, 0.55, 0.20, 9, GREEN, bold=True)
text(slide, "When a lender reviews a used-car application, help me understand the vehicle's history so I can decide faster with defensible evidence.",
     1.68, 6.33, 10.42, 0.28, 12, WHITE, bold=True)

# 6. Solution / MVP prioritization
slide = base_slide("Solution space", "MVP: prove the evidence loop — RC → listing → cited history",
                   "The MVP is deliberately narrow: validate the core trust handoff before adding broader marketplace features.", "Solution space")
pill(slide, "MVP · MUST HAVE", 0.72, 2.05, 1.75, fill=PALE_GREEN, color=GREEN)
features = [
    ("1", "RC parse + review", "OCR/text extraction with human correction", BLUE),
    ("2", "Listing generation", "Template-based copy with a clear disclaimer", GREEN),
    ("3", "History Q&A", "Grounded answer with source citations", AMBER),
    ("4", "Decision guardrail", "Evidence support only — no loan approval", CORAL),
]
for i, (n, title, body, accent) in enumerate(features):
    y = 2.54 + i * 0.78
    rect(slide, 0.72, y, 7.46, 0.64, fill=WHITE, line=GRID, radius=True)
    circle(slide, 0.96, y + 0.12, 0.40, accent, n, size=10)
    text(slide, title, 1.53, y + 0.12, 2.10, 0.25, 13, NAVY, bold=True)
    text(slide, body, 3.76, y + 0.12, 4.12, 0.30, 11, MUTED)
pill(slide, "NEXT · AFTER VALIDATION", 8.55, 2.05, 2.25, fill=PALE_AMBER, color="9A6200")
later = [
    ("Live VAHAN / insurance", "Requires data agreements"),
    ("Loan application / eKYC", "Requires compliance and integrations"),
    ("Pricing / valuation", "Needs market and model evidence"),
    ("Dealer SaaS / payments", "Adds operational complexity"),
]
for i, (title, body) in enumerate(later):
    y = 2.54 + i * 0.78
    rect(slide, 8.55, y, 4.17, 0.64, fill="F8FAFC", line=GRID, radius=True)
    text(slide, title, 8.78, y + 0.12, 1.80, 0.25, 11, NAVY, bold=True)
    text(slide, body, 10.63, y + 0.12, 1.80, 0.35, 9, MUTED)
rect(slide, 8.55, 5.78, 4.17, 0.78, fill=NAVY, line=NAVY, radius=True)
text(slide, "MVP BET", 8.78, 5.99, 0.82, 0.20, 9, GREEN, bold=True)
text(slide, "If cited evidence is trusted, lenders will use it in the workflow.",
     9.69, 5.93, 2.72, 0.38, 11, WHITE, bold=True)

# 7. System architecture / data flow
slide = base_slide("Solution space", "High-level system: context → evidence → action",
                   "The prototype uses local seeded evidence and deterministic templates; production integrations remain future work.", "Solution space")
nodes = [
    ("1", "Seller input", "RC image / text\nseller details", BLUE),
    ("2", "Parser", "OCR + field\nextraction", GREEN),
    ("3", "Listing", "Review +\ngenerated copy", AMBER),
    ("4", "History", "Registration →\nevidence records", CORAL),
    ("5", "Lender UI", "Question → cited\nanswer", GREEN),
]
for i, (n, title, body, accent) in enumerate(nodes):
    x = 0.72 + i * 2.40
    rect(slide, x, 2.38, 2.08, 1.62, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.16, 2.58, 0.38, accent, n, size=10)
    text(slide, title, x + 0.68, 2.58, 1.15, 0.28, 12, NAVY, bold=True)
    text(slide, body, x + 0.16, 3.13, 1.68, 0.60, 10, MUTED)
    if i < 4:
        line(slide, x + 2.08, 3.18, x + 2.40, 3.18, accent, 2)
rect(slide, 0.72, 4.48, 12.0, 1.42, fill=NAVY, line=NAVY, radius=True)
text(slide, "GUARDRAILS", 1.02, 4.80, 1.15, 0.20, 9, GREEN, bold=True)
text(slide, "Human review · source citations · confidence warning · no lending decision",
     2.36, 4.72, 9.46, 0.40, 17, WHITE, bold=True)
text(slide, "Production: VAHAN / insurance / service APIs + consent + audit log + RBAC.",
     2.36, 5.27, 9.46, 0.30, 11, "C9D9E6")
pill(slide, "PROTOTYPE", 0.72, 6.27, 1.10, fill=PALE_GREEN, color=GREEN)
text(slide, "Local Node API · React seller app · React lender app · seeded evidence",
     2.02, 6.27, 8.85, 0.30, 12, NAVY, bold=True)

# 8. Wireframes
slide = base_slide("Wireframing", "The UI makes the trust handoff visible",
                   "Three screens demonstrate the core flow; they are concept wireframes, not production UI.", "Wireframing")
screens = [
    ("01", "Seller", "Parse RC", "Upload image or paste OCR text\nReview extracted fields", BLUE),
    ("02", "Seller", "Create listing", "Add kilometres, fuel, owners\nGenerate buyer-ready copy", GREEN),
    ("03", "Lender", "Ask history", "Select vehicle\nAsk question → see cited evidence", AMBER),
]
for i, (num, actor, title, body, accent) in enumerate(screens):
    x = 0.72 + i * 4.08
    rect(slide, x, 2.10, 3.68, 4.38, fill=WHITE, line=GRID, radius=True)
    rect(slide, x + 0.26, 2.38, 3.16, 0.60, fill=NAVY, line=NAVY, radius=True)
    text(slide, num, x + 0.52, 2.52, 0.35, 0.23, 11, GREEN, bold=True)
    text(slide, actor, x + 1.01, 2.51, 1.40, 0.24, 11, WHITE, bold=True)
    text(slide, title, x + 0.38, 3.34, 2.92, 0.46, 19, NAVY, bold=True)
    line(slide, x + 0.38, 4.20, x + 3.30, 4.20, GRID, 1)
    text(slide, body, x + 0.38, 4.50, 2.92, 1.10, 12, MUTED)
    rect(slide, x + 0.38, 5.78, 2.92, 0.42, fill=accent, line=accent, radius=True)
    text(slide, "PRIMARY ACTION", x + 0.38, 5.78, 2.92, 0.42, 9, WHITE, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

# 9. User journey
slide = base_slide("Wireframing", "End-to-end journey: seller trust → lender evidence → referral",
                   "The journey is complete only when the lender can act on the evidence.", "Wireframing")
stages = [
    ("1", "Seller uploads RC", "Extract fields", BLUE),
    ("2", "Seller reviews", "Correct errors", GREEN),
    ("3", "Listing generated", "Publish / share", AMBER),
    ("4", "Lender opens case", "Select registration", CORAL),
    ("5", "Lender asks question", "Retrieve cited evidence", GREEN),
    ("6", "Decision support", "Continue underwriting", BLUE),
]
line(slide, 1.12, 4.18, 12.15, 4.18, GRID, 2)
for i, (n, title, body, accent) in enumerate(stages):
    x = 0.72 + i * 2.03
    circle(slide, x + 0.55, 3.90, 0.56, accent, n, size=12)
    text(slide, title, x, 2.52, 1.66, 0.50, 12, NAVY, bold=True, align=PP_ALIGN.CENTER)
    text(slide, body, x, 3.10, 1.66, 0.42, 10, MUTED, align=PP_ALIGN.CENTER)
    text(slide, "Evidence checkpoint", x, 4.90, 1.66, 0.28, 9, accent, bold=True,
         align=PP_ALIGN.CENTER)
rect(slide, 0.72, 5.76, 12.0, 0.80, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "CRITICAL MOMENT", 0.98, 6.02, 1.52, 0.20, 9, GREEN, bold=True)
text(slide, "A lender must understand why the answer is trustworthy — source, date and confidence.",
     2.70, 5.95, 9.24, 0.34, 14, NAVY, bold=True)

# 10. Metrics
slide = base_slide("Metrics and pitfalls", "Measure evidence trust and workflow completion",
                   "The North Star should capture value delivered — not simply page views.", "Metrics & pitfalls")
add_metric(slide, 0.72, 2.10, 2.72, "≥85%", "RC parse field accuracy", BLUE)
add_metric(slide, 3.66, 2.10, 2.72, "≥70%", "Seller reviews / publishes", GREEN)
add_metric(slide, 6.60, 2.10, 2.72, "≥60%", "Lender evidence query completion", AMBER)
add_metric(slide, 9.54, 2.10, 2.72, "≥4/5", "Evidence usefulness score", CORAL)
pill(slide, "LEADING", 0.72, 3.52, 1.05, fill=PALE_GREEN, color=GREEN)
text(slide, "Parse success · correction rate · listing completion · cited-answer use",
     1.92, 3.52, 5.45, 0.34, 12, NAVY, bold=True)
pill(slide, "LAGGING", 7.72, 3.52, 1.05, fill=PALE_AMBER, color="9A6200")
text(slide, "Qualified applications · disbursement · referral conversion · D7 usage",
     8.91, 3.52, 3.40, 0.34, 12, NAVY, bold=True)
rect(slide, 0.72, 4.32, 12.0, 1.28, fill=NAVY, line=NAVY, radius=True)
text(slide, "NORTH STAR", 1.02, 4.66, 1.20, 0.22, 9, GREEN, bold=True)
text(slide, "Lender-qualified vehicle decisions per week",
     2.38, 4.55, 5.50, 0.44, 19, WHITE, bold=True)
text(slide, "Guardrail: no metric should reward AI output without evidence or human review.",
     2.38, 5.10, 8.90, 0.28, 11, "C9D9E6")
pill(slide, "VALIDATION", 0.72, 6.18, 1.20, fill=PALE_CORAL, color=CORAL)
text(slide, "Pilot 3 lenders + 10 dealers; compare TAT, evidence usefulness and application completion.",
     2.10, 6.18, 9.98, 0.30, 12, NAVY, bold=True)

# 11. Monetization + distribution
slide = base_slide("Metrics and pitfalls", "Monetize the handoff — distribute through trusted lender / dealer networks",
                   "The model is asset-light, but the first paying clients must validate willingness to pay.", "Metrics & pitfalls")
text(slide, "MONETIZATION", 0.72, 2.10, 2.10, 0.25, 11, BLUE, bold=True)
tiers = [
    ("Seller fee", "Listing / verification uplift", "Test at ₹99–₹299", BLUE),
    ("Lender referral", "Paid per qualified application", "Test per successful lead", GREEN),
    ("Dealer SaaS", "Listing tools + history access", "Monthly subscription", AMBER),
]
for i, (title, body, price, accent) in enumerate(tiers):
    y = 2.55 + i * 1.02
    rect(slide, 0.72, y, 5.92, 0.84, fill=WHITE, line=GRID, radius=True)
    rect(slide, 0.72, y, 0.10, 0.84, fill=accent, line=accent)
    text(slide, title, 1.02, y + 0.18, 1.62, 0.25, 12, NAVY, bold=True)
    text(slide, body, 2.74, y + 0.18, 2.15, 0.30, 10, MUTED)
    text(slide, price, 5.02, y + 0.18, 1.30, 0.30, 10, accent, bold=True)
text(slide, "DISTRIBUTION", 7.04, 2.10, 2.10, 0.25, 11, BLUE, bold=True)
channels = [
    ("1", "Lender partnerships", "3 pilot lenders with a high-volume used-car desk"),
    ("2", "Dealer networks", "10–20 dealers using RC-to-listing workflow"),
    ("3", "Referral / seller loop", "Seller brings buyer; lender referral converts"),
]
for i, (n, title, body) in enumerate(channels):
    y = 2.55 + i * 1.02
    rect(slide, 7.04, y, 5.68, 0.84, fill=WHITE, line=GRID, radius=True)
    circle(slide, 7.28, y + 0.21, 0.42, [BLUE, GREEN, AMBER][i], n, size=10)
    text(slide, title, 7.87, y + 0.16, 1.75, 0.25, 12, NAVY, bold=True)
    text(slide, body, 9.67, y + 0.16, 2.65, 0.42, 10, MUTED)
rect(slide, 0.72, 6.04, 12.0, 0.64, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "92% contribution margin", 0.98, 6.22, 2.35, 0.28, 13, "9A6200", bold=True)
text(slide, "Illustrative assumption — validate variable costs, data-provider charges and support effort.",
     3.42, 6.22, 8.85, 0.28, 11, NAVY, bold=True)

# 12. Risks / roadmap / assumptions
slide = base_slide("Metrics and pitfalls", "The idea can fail at data, trust or workflow — not just technology",
                   "The mitigation plan must be visible in the MVP.", "Metrics & pitfalls")
risks = [
    ("Data availability", "History is incomplete or inconsistent", "Source coverage audit + missing-data state", BLUE),
    ("Hallucination", "AI invents a vehicle fact", "Retrieve from evidence + citations + confidence", GREEN),
    ("Lender compliance", "Evidence cannot be used in underwriting", "Consent, audit log, policy review", AMBER),
    ("Low adoption", "Lenders prefer current process", "Pilot with clear TAT / conversion comparison", CORAL),
]
for i, (risk, failure, mitigation, accent) in enumerate(risks):
    x = 0.72 + (i % 2) * 6.05
    y = 2.10 + (i // 2) * 1.55
    rect(slide, x, y, 5.72, 1.32, fill=WHITE, line=GRID, radius=True)
    rect(slide, x, y, 0.10, 1.32, fill=accent, line=accent)
    text(slide, risk, x + 0.34, y + 0.20, 1.90, 0.27, 14, NAVY, bold=True)
    text(slide, failure, x + 2.15, y + 0.20, 3.10, 0.30, 10, MUTED)
    text(slide, "MITIGATION", x + 0.34, y + 0.78, 0.93, 0.20, 9, accent, bold=True)
    text(slide, mitigation, x + 1.38, y + 0.74, 3.87, 0.38, 10, INK, bold=True)
rect(slide, 0.72, 5.55, 12.0, 0.78, fill=NAVY, line=NAVY, radius=True)
text(slide, "ROADMAP", 0.98, 5.81, 0.82, 0.20, 9, GREEN, bold=True)
text(slide, "2 weeks research → 2 weeks prototype → 4 weeks lender / dealer pilot → decide",
     1.94, 5.72, 10.20, 0.36, 14, WHITE, bold=True)
rect(slide, 0.72, 6.48, 12.0, 0.38, fill=PALE_CORAL, line=PALE_CORAL, radius=True)
text(slide, "Assumption register: ₹94k Cr market sizing, 92% margin, trust-gap hypothesis and lender willingness are not yet externally validated.",
     0.92, 6.56, 11.60, 0.22, 9, CORAL, bold=True)


prs.save(OUT)
print(OUT)
