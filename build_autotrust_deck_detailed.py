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
PURPLE = "6D60D3"
PALE_PURPLE = "EFECFF"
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
    frame.word_wrap = True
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
    text(slide, title, x + 0.28, y + 0.20, w - 0.48, 0.34,
         title_size, NAVY, bold=True)
    text(slide, body, x + 0.28, y + 0.66, w - 0.48, h - 0.82,
         body_size, MUTED)


def add_nav(slide, active):
    labels = ["Overview", "User segment", "User insights", "Problem framing",
              "Solution space", "Wireframing", "Metrics & pitfalls"]
    widths = [1.52, 1.68, 1.60, 1.66, 1.62, 1.50, 1.80]
    x = 0.35
    for label, w in zip(labels, widths):
        fill = BLUE if label == active else PALE_CYAN
        color = WHITE if label == active else INK
        rect(slide, x, 0.22, w, 0.42, fill=fill, line=fill, radius=True)
        text(slide, label, x, 0.22, w, 0.42, size=9, color=color, bold=True,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        x += w + 0.05


def base_slide(section, title, subtitle=None, active="Overview"):
    slide = prs.slides.add_slide(blank)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(LIGHT)
    add_nav(slide, active)
    text(slide, title, 0.72, 0.92, 11.9, 0.58, 26, NAVY, bold=True)
    if subtitle:
        text(slide, subtitle, 0.72, 1.48, 11.9, 0.40, 12, MUTED)
    line(slide, 0.72, 7.10, 12.62, 7.10, GRID, 0.8)
    text(slide, "AUTOTRUST · USED-CAR FINANCING CASE STUDY", 0.72, 7.16,
         6.2, 0.18, 8, MUTED, bold=True)
    text(slide, f"{len(prs.slides):02d}", 12.15, 7.16, 0.47, 0.18, 8,
         MUTED, bold=True, align=PP_ALIGN.RIGHT)
    return slide


def add_bullets(slide, items, x, y, w, h, size=11, color=INK, spacing=7):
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
        p.space_after = Pt(spacing)
    return box


def metric(slide, x, y, w, value, label, accent=BLUE):
    rect(slide, x, y, w, 1.06, fill=WHITE, line=GRID, radius=True)
    text(slide, value, x + 0.18, y + 0.13, w - 0.36, 0.38, 22, accent, bold=True)
    text(slide, label, x + 0.18, y + 0.62, w - 0.36, 0.26, 9, MUTED, bold=True)


def table(slide, x, y, widths, headers, rows, row_h=0.55, header_fill=NAVY):
    xx = x
    for w, h in zip(widths, headers):
        rect(slide, xx, y, w, 0.42, fill=header_fill, line=header_fill)
        text(slide, h, xx + 0.10, y + 0.10, w - 0.20, 0.22, 9, WHITE, bold=True)
        xx += w
    for r, row in enumerate(rows):
        yy = y + 0.42 + r * row_h
        xx = x
        fill = WHITE if r % 2 == 0 else "EFF4F7"
        for c, (w, val) in enumerate(zip(widths, row)):
            rect(slide, xx, yy, w, row_h, fill=fill, line=GRID)
            text(slide, val, xx + 0.10, yy + 0.10, w - 0.20, row_h - 0.16,
                 9 if c == 0 else 9, NAVY if c == 0 else MUTED,
                 bold=(c == 0))
            xx += w


# 1. Cover
slide = prs.slides.add_slide(blank)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = rgb(NAVY)
rect(slide, 0, 0, W, H, fill=NAVY, line=NAVY)
circle(slide, 9.65, 0.66, 2.35, GREEN)
circle(slide, 11.35, 2.45, 1.15, AMBER)
circle(slide, 8.82, 3.20, 0.60, BLUE)
text(slide, "AUTOTRUST", 0.74, 0.58, 2.70, 0.30, 13, GREEN, bold=True)
text(slide, "Used-car financing\nmarketplace case study", 0.74, 1.35, 8.30, 1.60,
     36, WHITE, bold=True)
text(slide, "How might we help sellers create trusted listings and help lenders make\nfaster, evidence-led vehicle-financing decisions?", 0.74, 3.38, 8.10, 0.88,
     16, "C9D9E6")
pill(slide, "PROBLEM → RESEARCH → MVP → VALIDATION", 0.74, 5.34, 3.65,
     fill="17394E", color=GREEN)
text(slide, "Working prototype · assumption-based market sizing · 2026", 0.74, 6.18,
     6.3, 0.35, 11, "91AABD", bold=True)
line(slide, 0.74, 7.10, 12.62, 7.10, "355169", 0.8)
text(slide, "PRODUCT CASE STUDY", 0.74, 7.16, 2.5, 0.18, 8, "91AABD", bold=True)

# 2. Executive summary
slide = base_slide("Overview", "Executive summary",
                   "A two-sided prototype built around one economic bottleneck: lender confidence.", "Overview")
rect(slide, 0.72, 2.10, 12.0, 1.12, fill=NAVY, line=NAVY, radius=True)
text(slide, "CORE THESIS", 0.98, 2.40, 1.40, 0.22, 9, GREEN, bold=True)
text(slide, "Vehicle-history trust is the missing handoff between a seller's listing and a lender's decision.",
     2.45, 2.29, 9.40, 0.48, 18, WHITE, bold=True)
card(slide, 0.72, 3.55, 3.78, 2.48, "Problem",
     "Used-car information is fragmented across RC, insurance, service, ownership and dealer records. The lender must reassemble evidence manually, while sellers cannot easily prove listing accuracy.",
     accent=CORAL)
card(slide, 4.78, 3.55, 3.78, 2.48, "Product response",
     "A seller app parses RC details and generates a reviewable listing. A lender app retrieves grounded history answers and shows source citations, dates and confidence.",
     accent=GREEN)
card(slide, 8.84, 3.55, 3.78, 2.48, "MVP bet",
     "If lenders trust a cited evidence layer, they will use it in underwriting and reduce manual verification time. This is a hypothesis, not a claim of proven impact.",
     accent=AMBER)
rect(slide, 0.72, 6.28, 12.0, 0.52, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "What is already built", 0.98, 6.42, 1.56, 0.20, 9, GREEN, bold=True)
text(slide, "RC OCR/text parse · field review · template listing · seeded history RAG · source citations · guardrails",
     2.70, 6.38, 9.40, 0.28, 12, NAVY, bold=True)

# 3. Case study structure
slide = base_slide("Overview", "How this case study is structured",
                   "The deck follows the reference format: hypothesis, research, users, problem, solution, MVP, UI, metrics and risks.", "Overview")
sections = [
    ("1", "Market & hypothesis", "Opportunity, market landscape and thesis", BLUE),
    ("2", "Research", "Primary + secondary validation plan", GREEN),
    ("3", "User segment", "Primary lender and secondary seller personas", AMBER),
    ("4", "Problem", "Pain points, JTBD and problem statement", CORAL),
    ("5", "Solution", "Feature prioritization and MVP scope", PURPLE),
    ("6", "Experience", "Wireframes, system flow and journey", BLUE),
    ("7", "Business", "Metrics, monetization, GTM and risks", GREEN),
]
for i, (n, title, body, accent) in enumerate(sections):
    x = 0.72 + (i % 4) * 3.04
    y = 2.12 + (i // 4) * 2.12
    rect(slide, x, y, 2.72, 1.82, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.22, y + 0.24, 0.48, accent, n, size=11)
    text(slide, title, x + 0.22, y + 0.86, 2.22, 0.32, 14, NAVY, bold=True)
    text(slide, body, x + 0.22, y + 1.23, 2.22, 0.42, 10, MUTED)
rect(slide, 9.84, 4.24, 2.72, 1.82, fill=NAVY, line=NAVY, radius=True)
text(slide, "Evidence status", 10.08, 4.50, 2.15, 0.28, 12, GREEN, bold=True)
text(slide, "Prototype facts are labeled separately from assumptions and future integrations.",
     10.08, 4.94, 2.15, 0.80, 10, "C9D9E6")

# 4. Market landscape
slide = base_slide("Overview", "Market landscape: many discovery platforms, few trust-led financing handoffs",
                   "The competitive gap is not vehicle supply. It is evidence quality at the lender decision point.", "Overview")
table(slide, 0.72, 2.10, [2.15, 2.70, 3.10, 3.45],
      ["Player type", "Strength", "Current limitation", "Opportunity for AutoTrust"],
      [
          ("Cars24 / Spinny", "Inventory, inspection, brand", "Asset-heavy and not lender-evidence native", "Evidence layer for lender workflow"),
          ("CarDekho / CarWale", "Discovery, content, reach", "Weak transaction / finance handoff", "Listing-to-application handoff"),
          ("OLX / classifieds", "High supply and seller reach", "Low verification and fragmented trust", "RC-first trusted listing"),
          ("NBFC / bank lender", "Capital and underwriting", "Manual history checks and slow TAT", "Cited evidence at application"),
      ], row_h=0.78)
rect(slide, 0.72, 6.05, 12.0, 0.72, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "WHITE SPACE", 0.98, 6.28, 1.16, 0.20, 9, GREEN, bold=True)
text(slide, "A lightweight evidence and referral layer — without owning inventory or lending capital.",
     2.28, 6.22, 9.62, 0.32, 14, NAVY, bold=True)

# 5. Market sizing
slide = base_slide("Overview", "Bottom-up sizing: ₹94,000 Cr annual financing opportunity",
                   "This is an assumption-based estimate of annual loan originations, not a verified market statistic.", "Overview")
rect(slide, 0.72, 2.10, 12.0, 1.12, fill=NAVY, line=NAVY, radius=True)
text(slide, "₹94,000 Cr", 1.02, 2.37, 2.45, 0.55, 34, GREEN, bold=True)
text(slide, "estimated annual used-car loan originations", 3.56, 2.44, 8.12, 0.40,
     17, WHITE, bold=True)
steps = [
    ("A", "6.0m", "used-car transactions", BLUE),
    ("B", "40%", "financing penetration", GREEN),
    ("C", "₹3.9 lakh", "average loan ticket", AMBER),
]
for i, (letter, value, label, accent) in enumerate(steps):
    x = 0.72 + i * 4.08
    rect(slide, x, 3.58, 3.68, 1.52, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.22, 3.82, 0.42, accent, letter, size=10)
    text(slide, value, x + 0.82, 3.78, 2.44, 0.38, 21, accent, bold=True)
    text(slide, label, x + 0.82, 4.28, 2.44, 0.32, 11, MUTED)
text(slide, "6.0m × 40% × ₹3.9 lakh = ₹93.6k Cr ≈ ₹94k Cr",
     0.72, 5.50, 12.0, 0.50, 19, NAVY, bold=True, align=PP_ALIGN.CENTER)
rect(slide, 0.72, 6.20, 12.0, 0.52, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "Required validation", 0.98, 6.34, 1.45, 0.20, 9, "9A6200", bold=True)
text(slide, "Volume source · financing penetration · average ticket · year · annual originations vs outstanding book",
     2.55, 6.30, 9.40, 0.28, 11, NAVY, bold=True)

# 6. Hypothesis
slide = base_slide("Overview", "Hypothesis: trust is the missing layer, not product awareness",
                   "The hypothesis is intentionally narrow and testable.", "Overview")
rect(slide, 0.72, 2.10, 12.0, 1.28, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "IF", 0.98, 2.50, 0.45, 0.22, 10, GREEN, bold=True)
text(slide, "a lender receives a grounded, cited vehicle-history summary at the point of application",
     1.55, 2.38, 5.48, 0.55, 16, NAVY, bold=True)
text(slide, "THEN", 7.24, 2.50, 0.68, 0.22, 10, GREEN, bold=True)
text(slide, "manual verification and decision uncertainty may fall.",
     8.05, 2.38, 4.10, 0.55, 16, NAVY, bold=True)
for i, (title, body, accent) in enumerate([
    ("Problem hypothesis", "Vehicle-history fragmentation blocks lender confidence.", CORAL),
    ("Behavior hypothesis", "Citations and confidence will improve evidence trust.", BLUE),
    ("Business hypothesis", "Faster evidence will improve application conversion.", GREEN),
    ("Adoption hypothesis", "Lenders will accept an evidence layer before full integration.", AMBER),
]):
    x = 0.72 + i * 3.04
    rect(slide, x, 3.75, 2.72, 2.22, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.22, 4.02, 0.42, accent, str(i + 1), size=10)
    text(slide, title, x + 0.22, 4.60, 2.22, 0.34, 14, NAVY, bold=True)
    text(slide, body, x + 0.22, 5.10, 2.22, 0.58, 10, MUTED)
rect(slide, 0.72, 6.30, 12.0, 0.48, fill=NAVY, line=NAVY, radius=True)
text(slide, "VALIDATION GATE", 0.98, 6.42, 1.35, 0.20, 9, GREEN, bold=True)
text(slide, "Lenders confirm the trust gap, accept the evidence format and show intent to use it in a pilot.",
     2.50, 6.38, 9.60, 0.28, 12, WHITE, bold=True)

# 7. Research approach
slide = base_slide("User segment", "Research approach: validate the problem before the recommendation",
                   "Primary and secondary research should answer whether trust is the bottleneck and what evidence lenders need.", "User segment")
methods = [
    ("1", "Secondary research", "RBI / NBFC reports, FADA, VAHAN, insurer and service-provider data", "Market size, loan penetration, source availability", BLUE),
    ("2", "Lender interviews", "10–12 credit, operations and risk leaders", "Current workflow, pain, evidence requirements", GREEN),
    ("3", "Seller / dealer interviews", "15–20 sellers and 5–10 dealers", "RC friction, listing trust, willingness to pay", AMBER),
    ("4", "Workflow observation", "Shadow 20 applications and manual checks", "TAT, handoffs, data gaps and exception paths", CORAL),
]
for i, (n, title, sample, output, accent) in enumerate(methods):
    y = 2.10 + i * 1.00
    rect(slide, 0.72, y, 12.0, 0.82, fill=WHITE, line=GRID, radius=True)
    circle(slide, 0.96, y + 0.18, 0.46, accent, n, size=10)
    text(slide, title, 1.62, y + 0.15, 2.13, 0.28, 13, NAVY, bold=True)
    text(slide, sample, 3.87, y + 0.15, 3.35, 0.38, 10, MUTED)
    text(slide, output, 7.40, y + 0.15, 4.85, 0.38, 11, INK, bold=True)
rect(slide, 0.72, 6.23, 12.0, 0.52, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "GO / NO-GO", 0.98, 6.37, 1.15, 0.20, 9, "9A6200", bold=True)
text(slide, "Proceed if ≥3 lenders describe the same evidence gap and accept a cited pilot format.",
     2.28, 6.33, 9.72, 0.28, 12, NAVY, bold=True)

# 8. User segment
slide = base_slide("User segment", "Target segment: lender operations and credit teams",
                   "The primary economic user is the lender. Sellers and dealers are enabling users.", "User segment")
rect(slide, 0.72, 2.10, 4.12, 4.48, fill=NAVY, line=NAVY, radius=True)
pill(slide, "PRIMARY USER", 0.98, 2.38, 1.40, fill="17394E", color=GREEN)
text(slide, "Used-car lender operations / credit", 0.98, 2.92, 3.24, 0.72, 21, WHITE, bold=True)
text(slide, "Used-car NBFCs, banks and fintech lenders with:\n• High application volume\n• Manual vehicle-history checks\n• Pressure for faster TAT\n• Need for traceable evidence",
     0.98, 3.94, 3.24, 1.62, 13, "C9D9E6")
pill(slide, "SECONDARY USER", 0.98, 5.86, 1.68, fill="17394E", color=AMBER)
text(slide, "Seller / dealer who creates the listing and provides the registration.",
     0.98, 6.16, 3.24, 0.30, 10, WHITE, bold=True)
text(slide, "SEGMENTING LOGIC", 5.20, 2.15, 2.20, 0.25, 11, BLUE, bold=True)
segments = [
    ("High intent", "Used-car lending is core, not a side product", BLUE),
    ("High pain", "Manual checks and fragmented evidence", GREEN),
    ("High frequency", "Repeated application reviews", AMBER),
    ("Accessible pilot", "Small number of lenders can be interviewed", CORAL),
]
for i, (title, body, accent) in enumerate(segments):
    y = 2.54 + i * 0.84
    rect(slide, 5.20, y, 7.52, 0.68, fill=WHITE, line=GRID, radius=True)
    circle(slide, 5.44, y + 0.14, 0.40, accent, str(i + 1), size=10)
    text(slide, title, 6.02, y + 0.13, 1.65, 0.25, 12, NAVY, bold=True)
    text(slide, body, 7.82, y + 0.13, 4.40, 0.30, 11, MUTED)
rect(slide, 5.20, 6.02, 7.52, 0.54, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "WHY THIS SEGMENT?", 5.44, 6.16, 1.55, 0.20, 9, GREEN, bold=True)
text(slide, "A narrow segment creates a measurable pilot and a clear value proposition.",
     7.16, 6.12, 5.14, 0.28, 11, NAVY, bold=True)

# 9. Personas
slide = base_slide("User insights", "Three personas reveal three jobs-to-be-done",
                   "The primary persona is the lender; seller and dealer personas enable the evidence flow.", "User insights")
personas = [
    ("Ravi", "Lender Ops Lead", "High application volume", "Needs a faster, consistent evidence check.", "Current: manual calls and fragmented records.", BLUE),
    ("Nisha", "Credit Manager", "Risk and policy accountable", "Needs traceable evidence, not opaque AI.", "Current: asks for documents and exception notes.", GREEN),
    ("Arjun", "Used-car Dealer", "Fast listing and buyer trust", "Needs RC-to-listing speed and buyer confidence.", "Current: re-enters details and explains history.", AMBER),
]
for i, (name, role, context, need, current, accent) in enumerate(personas):
    x = 0.72 + i * 4.08
    rect(slide, x, 2.10, 3.68, 4.48, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.28, 2.38, 0.58, accent, name[0], size=14)
    text(slide, name, x + 1.02, 2.38, 1.65, 0.28, 16, NAVY, bold=True)
    text(slide, role, x + 1.02, 2.82, 2.10, 0.28, 10, MUTED)
    pill(slide, context.upper(), x + 0.28, 3.33, 2.72, fill=PALE_BLUE, color=BLUE)
    text(slide, "JOB", x + 0.28, 3.86, 0.42, 0.20, 9, accent, bold=True)
    text(slide, need, x + 0.28, 4.20, 3.10, 0.62, 12, INK, bold=True)
    text(slide, "CURRENT WORKAROUND", x + 0.28, 5.10, 1.85, 0.20, 9, MUTED, bold=True)
    text(slide, current, x + 0.28, 5.46, 3.10, 0.62, 10, MUTED)

# 10. Pain points
slide = base_slide("User insights", "Pain points: every actor experiences a different trust failure",
                   "The product should solve the handoff across the workflow — not only one user.", "User insights")
pains = [
    ("Seller", "RC details are re-entered, inconsistently formatted and often unverified.", "Listing creation takes time and buyer confidence is weak.", BLUE),
    ("Dealer", "Vehicle facts are shared across WhatsApp, Excel and memory.", "A buyer or lender receives conflicting information.", AMBER),
    ("Lender Ops", "History is fragmented across service, insurance and ownership sources.", "Manual follow-ups slow TAT and create exceptions.", GREEN),
    ("Credit / Risk", "AI-generated answers are not traceable to source evidence.", "The team cannot use them defensibly in a decision.", CORAL),
]
for i, (actor, pain, impact, accent) in enumerate(pains):
    y = 2.10 + i * 1.03
    rect(slide, 0.72, y, 12.0, 0.86, fill=WHITE, line=GRID, radius=True)
    rect(slide, 0.72, y, 0.10, 0.86, fill=accent, line=accent)
    pill(slide, actor.upper(), 1.02, y + 0.24, 1.35, fill=PALE_BLUE, color=BLUE)
    text(slide, pain, 2.60, y + 0.16, 4.20, 0.40, 12, NAVY, bold=True)
    text(slide, impact, 7.05, y + 0.16, 5.10, 0.42, 11, MUTED)
rect(slide, 0.72, 6.28, 12.0, 0.48, fill=PALE_CORAL, line=PALE_CORAL, radius=True)
text(slide, "SYNTHESIS", 0.98, 6.42, 0.98, 0.20, 9, CORAL, bold=True)
text(slide, "The trust failure is cumulative: one weak handoff creates manual work, uncertainty and slower lending.",
     2.10, 6.38, 9.90, 0.28, 12, NAVY, bold=True)

# 11. Problem statement
slide = base_slide("Problem framing", "Problem framing: fragmented evidence slows lender decisions",
                   "A structured problem statement keeps the team focused on the decision, not just the interface.", "Problem framing")
rect(slide, 0.72, 2.10, 7.62, 4.48, fill=NAVY, line=NAVY, radius=True)
pill(slide, "WHAT IS THE REAL PROBLEM?", 1.02, 2.40, 2.42, fill="17394E", color=GREEN)
text(slide, "Used-car lenders receive incomplete, fragmented and hard-to-trace vehicle history.",
     1.02, 3.05, 6.70, 0.72, 22, WHITE, bold=True)
text(slide, "They must manually combine RC, insurance, ownership and service records, creating slow turnaround, inconsistent checks and weak defensibility.",
     1.02, 4.10, 6.70, 1.14, 14, "C9D9E6")
pill(slide, "HOW DO WE KNOW?", 1.02, 5.66, 1.62, fill="17394E", color=AMBER)
text(slide, "To validate through lender interviews, workflow observation and source coverage audit.",
     2.85, 5.66, 4.82, 0.38, 10, WHITE, bold=True)
rect(slide, 8.66, 2.10, 4.06, 2.10, fill=WHITE, line=GRID, radius=True)
text(slide, "WHO FACES IT?", 8.96, 2.40, 1.40, 0.22, 9, BLUE, bold=True)
text(slide, "Lender operations, credit and risk teams; sellers and dealers are upstream.",
     8.96, 2.82, 3.40, 0.74, 13, NAVY, bold=True)
rect(slide, 8.66, 4.48, 4.06, 2.10, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "WHY SOLVE NOW?", 8.96, 4.78, 1.55, 0.22, 9, GREEN, bold=True)
text(slide, "Used-car lending is growing, but manual evidence checks limit TAT and lender confidence.",
     8.96, 5.20, 3.40, 0.74, 13, NAVY, bold=True)
rect(slide, 0.72, 6.72, 12.0, 0.24, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "JTBD: When I review a used-car application, help me understand the vehicle history so I can decide faster with defensible evidence.",
     0.92, 6.75, 11.60, 0.18, 9, "9A6200", bold=True)

# 12. Competitive analysis
slide = base_slide("Problem framing", "Competitive analysis: existing players solve adjacent parts",
                   "No platform in the current hypothesis owns the lender evidence handoff.", "Problem framing")
table(slide, 0.72, 2.10, [2.08, 2.42, 3.24, 3.15],
      ["Competitor", "Focus", "Strength", "Gap / differentiation"],
      [
          ("Cars24 / Spinny", "Inventory + inspection", "Strong brand and certification", "Asset-heavy; not evidence-native for lenders"),
          ("CarDekho / CarWale", "Discovery + content", "High traffic and vehicle data", "Weak application / finance handoff"),
          ("OLX / classifieds", "Seller supply", "Large long-tail inventory", "Trust and verification remain fragmented"),
          ("Lender / NBFC", "Credit and capital", "Underwriting and disbursement", "Manual history checks and slow TAT"),
      ], row_h=0.78)
rect(slide, 0.72, 6.12, 12.0, 0.66, fill=NAVY, line=NAVY, radius=True)
text(slide, "AUTOTRUST EDGE", 0.98, 6.34, 1.45, 0.20, 9, GREEN, bold=True)
text(slide, "A lightweight, cited evidence layer between listing and underwriting — not a full inventory or lending business.",
     2.60, 6.27, 9.26, 0.30, 13, WHITE, bold=True)

# 13. Solution overview
slide = base_slide("Solution space", "Introducing AutoTrust: a trust handoff for used-car financing",
                   "The product connects seller onboarding and lender evidence in one workflow.", "Solution space")
rect(slide, 0.72, 2.10, 12.0, 1.18, fill=NAVY, line=NAVY, radius=True)
text(slide, "AUTOTRUST", 1.02, 2.42, 1.58, 0.26, 11, GREEN, bold=True)
text(slide, "A dual-app prototype that turns RC details into trusted listing content and grounded vehicle-history evidence.",
     2.80, 2.30, 9.22, 0.48, 18, WHITE, bold=True)
for i, (title, body, accent) in enumerate([
    ("Seller app", "Upload/paste RC → review fields → generate listing.", BLUE),
    ("Lender app", "Select registration → ask history → see cited evidence.", GREEN),
    ("API layer", "Parse, generate, retrieve and return structured evidence.", AMBER),
]):
    x = 0.72 + i * 4.08
    rect(slide, x, 3.68, 3.68, 2.10, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.24, 3.96, 0.48, accent, str(i + 1), size=11)
    text(slide, title, x + 0.24, 4.62, 3.12, 0.32, 15, NAVY, bold=True)
    text(slide, body, x + 0.24, 5.10, 3.12, 0.52, 11, MUTED)
rect(slide, 0.72, 6.18, 12.0, 0.58, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "CORE VALUE", 0.98, 6.37, 1.15, 0.20, 9, GREEN, bold=True)
text(slide, "Seller trust + lender evidence + a human review guardrail.",
     2.28, 6.33, 9.62, 0.28, 13, NAVY, bold=True)

# 14. Feature prioritization
slide = base_slide("Solution space", "MVP feature prioritization: prove the trust loop first",
                   "The MVP should test whether cited evidence improves lender confidence and workflow completion.", "Solution space")
table(slide, 0.72, 2.10, [2.20, 3.38, 2.22, 1.62, 1.40],
      ["Problem", "MVP feature", "Evidence value", "Score", "Priority"],
      [
          ("RC re-entry", "RC OCR/text parse + review", "High", "27", "MUST"),
          ("Listing inconsistency", "Template listing generator", "Medium", "24", "MUST"),
          ("Fragmented history", "Grounded Q&A + citations", "Very high", "29", "MUST"),
          ("AI trust risk", "Confidence + missing-data guardrail", "High", "26", "MUST"),
          ("Loan decision", "Full underwriting / approval", "Future", "12", "LATER"),
      ], row_h=0.64)
rect(slide, 0.72, 6.10, 12.0, 0.66, fill=NAVY, line=NAVY, radius=True)
text(slide, "WHY THIS MVP?", 0.98, 6.32, 1.26, 0.20, 9, GREEN, bold=True)
text(slide, "It tests the riskiest assumption: will lenders trust and use cited evidence in their workflow?",
     2.42, 6.26, 9.50, 0.30, 13, WHITE, bold=True)

# 15. MVP scope
slide = base_slide("Solution space", "MVP scope: one focused loop, intentionally limited",
                   "The MVP removes full lending, payments and live data integrations to reduce risk.", "Solution space")
stages = [
    ("01", "Seller input", "RC image or pasted text\nseller details", BLUE),
    ("02", "Review", "Human correction\nfield confidence", GREEN),
    ("03", "Listing", "Template-based\nbuyer-ready copy", AMBER),
    ("04", "Lender query", "Registration + question\ncited evidence", CORAL),
]
for i, (n, title, body, accent) in enumerate(stages):
    x = 0.72 + i * 3.04
    rect(slide, x, 2.14, 2.72, 3.18, fill=WHITE, line=GRID, radius=True)
    text(slide, n, x + 0.24, 2.46, 0.52, 0.34, 20, accent, bold=True)
    text(slide, title, x + 0.24, 3.08, 2.20, 0.34, 16, NAVY, bold=True)
    text(slide, body, x + 0.24, 3.68, 2.20, 0.72, 11, MUTED)
    if i < 3:
        line(slide, x + 2.72, 3.72, x + 3.04, 3.72, accent, 2)
rect(slide, 0.72, 5.72, 12.0, 1.04, fill=NAVY, line=NAVY, radius=True)
text(slide, "IN SCOPE", 0.98, 6.02, 0.90, 0.20, 9, GREEN, bold=True)
text(slide, "RC parse · field review · listing generation · seeded history · Q&A · citations · guardrail",
     2.04, 5.96, 9.75, 0.32, 13, WHITE, bold=True)
text(slide, "OUT OF SCOPE", 0.98, 6.40, 1.14, 0.20, 9, AMBER, bold=True)
text(slide, "Live VAHAN / insurer APIs · loan approval · eKYC · payments · valuation · full marketplace",
     2.28, 6.36, 9.50, 0.28, 11, "C9D9E6")

# 16. System architecture
slide = base_slide("Solution space", "System architecture: a lightweight, modular prototype",
                   "The current system is deliberately simple; production integrations are shown as future boundaries.", "Solution space")
nodes = [
    ("Seller app", "React\nRC / listing UI", BLUE),
    ("API", "Express\nparse / generate / query", GREEN),
    ("OCR", "Tesseract\ntext extraction", AMBER),
    ("Evidence store", "Seeded JSON\nvehicle records", CORAL),
    ("Lender app", "React\nhistory Q&A UI", PURPLE),
]
for i, (title, body, accent) in enumerate(nodes):
    x = 0.72 + i * 2.40
    rect(slide, x, 2.38, 2.08, 1.62, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.16, 2.58, 0.38, accent, str(i + 1), size=10)
    text(slide, title, x + 0.68, 2.58, 1.17, 0.28, 12, NAVY, bold=True)
    text(slide, body, x + 0.16, 3.12, 1.68, 0.62, 10, MUTED)
    if i < 4:
        line(slide, x + 2.08, 3.18, x + 2.40, 3.18, accent, 2)
rect(slide, 0.72, 4.50, 12.0, 1.42, fill=NAVY, line=NAVY, radius=True)
text(slide, "PRODUCTION BOUNDARY", 1.02, 4.82, 1.78, 0.22, 9, GREEN, bold=True)
text(slide, "VAHAN / insurance / service APIs + consent + audit log + RBAC + monitoring",
     2.96, 4.72, 9.05, 0.42, 17, WHITE, bold=True)
text(slide, "The current prototype does not connect to live government or insurer data.",
     2.96, 5.30, 9.05, 0.28, 11, "C9D9E6")
pill(slide, "CURRENT", 0.72, 6.26, 0.92, fill=PALE_GREEN, color=GREEN)
text(slide, "Local Node API · React seller app · React lender app · deterministic templates · seeded evidence",
     1.80, 6.26, 10.05, 0.30, 12, NAVY, bold=True)

# 17. Data flow
slide = base_slide("Solution space", "Data flow: every answer should be traceable to evidence",
                   "The core design rule is to separate extraction, retrieval and presentation.", "Solution space")
steps = [
    ("1", "Input", "RC text / image\nseller details", BLUE),
    ("2", "Extract", "OCR + field\nnormalization", GREEN),
    ("3", "Review", "Human correction\nconfidence warning", AMBER),
    ("4", "Retrieve", "Registration →\nmatching evidence", CORAL),
    ("5", "Answer", "Grounded text\nsource citations", PURPLE),
]
for i, (n, title, body, accent) in enumerate(steps):
    x = 0.72 + i * 2.40
    rect(slide, x, 2.38, 2.08, 1.62, fill=WHITE, line=GRID, radius=True)
    circle(slide, x + 0.16, 2.58, 0.38, accent, n, size=10)
    text(slide, title, x + 0.68, 2.58, 1.17, 0.28, 12, NAVY, bold=True)
    text(slide, body, x + 0.16, 3.12, 1.68, 0.60, 10, MUTED)
    if i < 4:
        line(slide, x + 2.08, 3.18, x + 2.40, 3.18, accent, 2)
rect(slide, 0.72, 4.50, 12.0, 1.42, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "TRACEABILITY", 1.02, 4.82, 1.20, 0.22, 9, GREEN, bold=True)
text(slide, "Source ID · source name · date · confidence · missing-data state",
     2.36, 4.72, 9.52, 0.42, 17, NAVY, bold=True)
text(slide, "If evidence is missing, the UI says so instead of inventing an answer.",
     2.36, 5.30, 9.52, 0.28, 11, MUTED)
pill(slide, "GUARDRAIL", 0.72, 6.26, 1.10, fill=PALE_CORAL, color=CORAL)
text(slide, "Evidence support only — no loan approval, rejection or final underwriting decision.",
     2.02, 6.26, 9.80, 0.30, 12, NAVY, bold=True)

# 18. Seller wireframe
slide = base_slide("Wireframing", "Seller wireframe: RC → review → listing",
                   "The UI minimizes re-entry and makes human review visible.", "Wireframing")
for i, (title, step, body, accent) in enumerate([
    ("1 · Parse", "Upload RC", "Image upload or paste OCR text\nParse button", BLUE),
    ("2 · Review", "Confirm details", "Registration, make, model, year\nowner, chassis, engine", GREEN),
    ("3 · Publish", "Generate listing", "Kilometres, fuel, owners, price\nAI-style listing copy", AMBER),
]):
    x = 0.72 + i * 4.08
    rect(slide, x, 2.10, 3.68, 4.48, fill=WHITE, line=GRID, radius=True)
    rect(slide, x + 0.26, 2.38, 3.16, 0.58, fill=NAVY, line=NAVY, radius=True)
    text(slide, title, x + 0.48, 2.52, 2.70, 0.24, 11, WHITE, bold=True)
    text(slide, step, x + 0.38, 3.32, 2.92, 0.34, 17, NAVY, bold=True)
    line(slide, x + 0.38, 3.92, x + 3.30, 3.92, GRID, 1)
    text(slide, body, x + 0.38, 4.24, 2.92, 1.02, 11, MUTED)
    rect(slide, x + 0.38, 5.80, 2.92, 0.42, fill=accent, line=accent, radius=True)
    text(slide, "PRIMARY ACTION", x + 0.38, 5.80, 2.92, 0.42, 9, WHITE, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
rect(slide, 0.72, 6.72, 12.0, 0.24, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "UX rule: never publish without review; show a warning for low-confidence OCR.",
     0.92, 6.75, 11.60, 0.18, 9, "9A6200", bold=True)

# 19. Lender wireframe
slide = base_slide("Wireframing", "Lender wireframe: ask the history, see the evidence",
                   "The answer and the evidence are shown together; missing evidence is explicit.", "Wireframing")
rect(slide, 0.72, 2.10, 3.45, 4.48, fill=NAVY, line=NAVY, radius=True)
text(slide, "VEHICLE QUEUE", 1.02, 2.40, 1.55, 0.22, 9, GREEN, bold=True)
for i, val in enumerate(["MH02AB1234", "DL8CAF8086"]):
    y = 2.92 + i * 0.82
    rect(slide, 1.02, y, 2.85, 0.62, fill="17394E", line="17394E", radius=True)
    text(slide, val, 1.22, y + 0.17, 2.35, 0.25, 12, WHITE, bold=True)
text(slide, "Demo records only", 1.02, 5.74, 2.70, 0.28, 10, "C9D9E6")
rect(slide, 4.50, 2.10, 8.22, 4.48, fill=WHITE, line=GRID, radius=True)
text(slide, "SELECTED VEHICLE", 4.82, 2.40, 1.55, 0.22, 9, BLUE, bold=True)
text(slide, "MH02AB1234", 4.82, 2.82, 2.85, 0.38, 22, NAVY, bold=True)
rect(slide, 4.82, 3.52, 7.58, 0.56, fill=LIGHT, line=GRID, radius=True)
text(slide, "Was this vehicle accident-free?", 5.02, 3.68, 6.95, 0.24, 12, INK)
rect(slide, 4.82, 4.34, 7.58, 1.14, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "GROUNDED ANSWER", 5.04, 4.55, 1.55, 0.20, 9, GREEN, bold=True)
text(slide, "No accident repair or chassis damage was recorded in the service record.",
     5.04, 4.88, 6.85, 0.40, 12, NAVY, bold=True)
rect(slide, 4.82, 5.76, 7.58, 0.50, fill=PALE_BLUE, line=PALE_BLUE, radius=True)
text(slide, "Evidence cited: Service record · 2025-09-14 · ID mh02-1",
     5.04, 5.91, 6.90, 0.22, 10, BLUE, bold=True)

# 20. User journey
slide = base_slide("Wireframing", "End-to-end journey: seller trust → lender evidence → referral",
                   "The journey is complete only when the lender understands why the evidence is usable.", "Wireframing")
journey = [
    ("1", "Seller uploads RC", "Extract fields", BLUE),
    ("2", "Seller reviews", "Correct errors", GREEN),
    ("3", "Listing generated", "Publish / share", AMBER),
    ("4", "Lender opens case", "Select registration", CORAL),
    ("5", "Lender asks question", "Retrieve evidence", PURPLE),
    ("6", "Decision support", "Continue underwriting", GREEN),
]
line(slide, 1.12, 4.18, 12.15, 4.18, GRID, 2)
for i, (n, title, body, accent) in enumerate(journey):
    x = 0.72 + i * 2.03
    circle(slide, x + 0.55, 3.90, 0.56, accent, n, size=12)
    text(slide, title, x, 2.52, 1.66, 0.50, 12, NAVY, bold=True, align=PP_ALIGN.CENTER)
    text(slide, body, x, 3.10, 1.66, 0.42, 10, MUTED, align=PP_ALIGN.CENTER)
    text(slide, "Evidence checkpoint", x, 4.90, 1.66, 0.28, 9, accent, bold=True,
         align=PP_ALIGN.CENTER)
rect(slide, 0.72, 5.76, 12.0, 0.80, fill=PALE_GREEN, line=PALE_GREEN, radius=True)
text(slide, "CRITICAL MOMENT", 0.98, 6.02, 1.52, 0.20, 9, GREEN, bold=True)
text(slide, "The lender must see source, date and confidence — not only an answer.",
     2.70, 5.95, 9.24, 0.34, 14, NAVY, bold=True)

# 21. Metrics
slide = base_slide("Metrics and pitfalls", "Success metrics: measure evidence trust and workflow completion",
                   "The North Star captures value delivered — not simply page views.", "Metrics & pitfalls")
metric(slide, 0.72, 2.10, 2.72, "≥85%", "RC parse field accuracy", BLUE)
metric(slide, 3.66, 2.10, 2.72, "≥70%", "Seller review / publish", GREEN)
metric(slide, 6.60, 2.10, 2.72, "≥60%", "Lender query completion", AMBER)
metric(slide, 9.54, 2.10, 2.72, "≥4/5", "Evidence usefulness", CORAL)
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

# 22. Monetization
slide = base_slide("Metrics and pitfalls", "Monetization: monetize the handoff, not the inventory",
                   "The model is asset-light, but pricing and willingness to pay remain hypotheses.", "Metrics & pitfalls")
tiers = [
    ("Seller fee", "Listing / verification uplift", "₹99–₹299 test", BLUE),
    ("Lender referral", "Paid per qualified application", "Per lead / conversion", GREEN),
    ("Dealer SaaS", "Listing tools + history access", "Monthly subscription", AMBER),
]
for i, (title, body, price, accent) in enumerate(tiers):
    x = 0.72 + i * 4.08
    rect(slide, x, 2.10, 3.68, 2.28, fill=WHITE, line=GRID, radius=True)
    pill(slide, title.upper(), x + 0.28, 2.38, 1.68, fill=PALE_BLUE, color=BLUE)
    text(slide, body, x + 0.28, 3.02, 3.08, 0.50, 12, NAVY, bold=True)
    text(slide, price, x + 0.28, 3.72, 3.08, 0.28, 11, accent, bold=True)
rect(slide, 0.72, 4.72, 12.0, 1.18, fill=NAVY, line=NAVY, radius=True)
text(slide, "92% CONTRIBUTION MARGIN", 1.02, 5.02, 2.45, 0.24, 11, GREEN, bold=True)
text(slide, "Illustrative assumption based on an 8% variable-cost ratio.",
     3.70, 4.94, 8.10, 0.40, 16, WHITE, bold=True)
text(slide, "Validate data-provider fees, OCR/API costs, support effort and customer acquisition.",
     3.70, 5.42, 8.10, 0.28, 11, "C9D9E6")
rect(slide, 0.72, 6.26, 12.0, 0.48, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "Pricing rule: prove a successful evidence handoff before introducing a high subscription fee.",
     0.98, 6.38, 11.36, 0.24, 11, "9A6200", bold=True)

# 23. GTM
slide = base_slide("Metrics and pitfalls", "Go-to-market: win first paying clients through trusted networks",
                   "The first 100 users should come from a repeatable wedge — not a broad campaign.", "Metrics & pitfalls")
channels = [
    ("1", "Lender partnership", "Target 3 lenders with high used-car application volume", "Pilot evidence workflow", BLUE),
    ("2", "Dealer network", "Target 10–20 dealers with RC and listing friction", "RC-to-listing workflow", GREEN),
    ("3", "Referral loop", "Seller brings buyer; lender referral converts", "Qualified application", AMBER),
]
for i, (n, title, target, outcome, accent) in enumerate(channels):
    y = 2.10 + i * 1.22
    rect(slide, 0.72, y, 8.02, 1.02, fill=WHITE, line=GRID, radius=True)
    circle(slide, 0.98, y + 0.24, 0.54, accent, n, size=12)
    text(slide, title, 1.76, y + 0.16, 2.42, 0.28, 14, NAVY, bold=True)
    text(slide, target, 4.32, y + 0.16, 4.00, 0.34, 11, MUTED)
    pill(slide, outcome.upper(), 4.32, y + 0.58, 1.92, fill=PALE_GREEN, color=GREEN)
rect(slide, 9.13, 2.10, 3.59, 3.70, fill=NAVY, line=NAVY, radius=True)
text(slide, "ACTIVATION PLAY", 9.44, 2.42, 1.55, 0.22, 9, GREEN, bold=True)
text(slide, "Partner demo → RC parse → cited answer → lender feedback → paid pilot",
     9.44, 3.02, 2.68, 1.34, 18, WHITE, bold=True)
text(slide, "Best channel: a trusted lender or dealer network where the workflow is already painful.",
     9.44, 4.74, 2.68, 0.68, 11, "C9D9E6")

# 24. Risks
slide = base_slide("Metrics and pitfalls", "Risk factors and mitigation",
                   "The product can fail at data, trust, compliance or workflow adoption.", "Metrics & pitfalls")
risks = [
    ("Data availability", "History is incomplete or inconsistent", "Coverage audit + explicit missing-data state", BLUE),
    ("Hallucination", "AI invents a vehicle fact", "Retrieve from evidence + citation + confidence", GREEN),
    ("Compliance", "Evidence cannot be used in underwriting", "Consent, audit log, policy review", AMBER),
    ("Low adoption", "Lenders prefer the current process", "Pilot with TAT / conversion comparison", CORAL),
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
text(slide, "TOP RISK", 0.98, 5.81, 0.82, 0.20, 9, GREEN, bold=True)
text(slide, "A credible-looking answer that does not change lender behavior.",
     1.94, 5.72, 10.20, 0.36, 14, WHITE, bold=True)
rect(slide, 0.72, 6.48, 12.0, 0.38, fill=PALE_CORAL, line=PALE_CORAL, radius=True)
text(slide, "Mitigation principle: make evidence, uncertainty and human review visible in the interface.",
     0.92, 6.56, 11.60, 0.22, 10, CORAL, bold=True)

# 25. Roadmap
slide = base_slide("Metrics and pitfalls", "Validation roadmap: prove value in 8–12 weeks",
                   "A staged plan keeps the riskiest assumptions visible.", "Metrics & pitfalls")
phases = [
    ("WEEK 1–2", "Research", "12 lender interviews · 5 dealer interviews · source audit", BLUE),
    ("WEEK 3–4", "Prototype", "Clickable seller + lender flow · evidence format", GREEN),
    ("WEEK 5–8", "Pilot", "3 lenders · 10 dealers · 30–50 cases", AMBER),
    ("WEEK 9–12", "Decision", "TAT · usefulness · conversion · paid intent", CORAL),
]
for i, (when, title, body, accent) in enumerate(phases):
    x = 0.72 + i * 3.04
    rect(slide, x, 2.24, 2.72, 3.48, fill=WHITE, line=GRID, radius=True)
    text(slide, when, x + 0.24, 2.55, 1.95, 0.25, 10, accent, bold=True)
    text(slide, title, x + 0.24, 3.12, 2.15, 0.35, 18, NAVY, bold=True)
    text(slide, body, x + 0.24, 3.72, 2.17, 1.10, 12, MUTED)
    if i < 3:
        line(slide, x + 2.72, 3.70, x + 3.04, 3.70, accent, 2)
rect(slide, 0.72, 6.10, 12.0, 0.70, fill=NAVY, line=NAVY, radius=True)
text(slide, "GO / NO-GO", 0.98, 6.32, 1.25, 0.22, 10, GREEN, bold=True)
text(slide, "Proceed only if lenders use the evidence format, report lower uncertainty and show paid-pilot intent.",
     2.38, 6.25, 9.45, 0.34, 14, WHITE, bold=True)

# 26. Assumptions and evidence
slide = base_slide("Metrics and pitfalls", "Evidence status and assumption register",
                   "The case study clearly separates implemented facts, research hypotheses and proposed assumptions.", "Metrics & pitfalls")
rect(slide, 0.72, 2.10, 5.72, 4.48, fill=WHITE, line=GRID, radius=True)
text(slide, "IMPLEMENTED / VERIFIED", 1.02, 2.40, 2.38, 0.22, 10, GREEN, bold=True)
add_bullets(slide, [
    "React seller app: RC OCR/text parse and field review.",
    "React lender app: vehicle queue and history Q&A.",
    "Node API: parse, listing generation and grounded query.",
    "Two seeded vehicle records and source citations.",
    "Server tests and production builds pass.",
], 1.02, 2.86, 5.02, 2.90, size=11)
rect(slide, 6.74, 2.10, 5.98, 4.48, fill=WHITE, line=GRID, radius=True)
text(slide, "ASSUMPTIONS / FUTURE VALIDATION", 7.04, 2.40, 2.86, 0.22, 10, CORAL, bold=True)
add_bullets(slide, [
    "₹94,000 Cr market sizing: 6m × 40% × ₹3.9 lakh.",
    "92% contribution margin: illustrative 8% variable-cost ratio.",
    "Trust gap: lenders need a cited evidence layer.",
    "Live data: VAHAN, insurer and service integrations.",
    "Pricing: seller fee, lender referral and dealer SaaS.",
], 7.04, 2.86, 5.28, 2.90, size=11)
rect(slide, 0.72, 6.72, 12.0, 0.24, fill=PALE_AMBER, line=PALE_AMBER, radius=True)
text(slide, "Research status: no external market or lender claim should be presented as validated until primary research and source review are complete.",
     0.92, 6.75, 11.60, 0.18, 9, "9A6200", bold=True)


prs.save(OUT)
print(OUT)
