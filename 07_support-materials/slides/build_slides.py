from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

DARK = RGBColor(0x0B, 0x3C, 0x49)
TEAL = RGBColor(0x00, 0xB0, 0xAA)
DEEP = RGBColor(0x0B, 0x6E, 0x6A)
GRAY = RGBColor(0x44, 0x55, 0x66)
AMBER = RGBColor(0xF5, 0xA6, 0x23)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

def add_slide(title, subtitle=None):
    s = prs.slides.add_slide(BLANK)
    bar = s.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(0.18))
    bar.fill.solid(); bar.fill.fore_color.rgb = TEAL; bar.line.fill.background()
    tb = s.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(12.1), Inches(1.0))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; r = p.add_run(); r.text = title
    r.font.size = Pt(30); r.font.bold = True; r.font.color.rgb = DARK
    if subtitle:
        p2 = tf.add_paragraph(); r2 = p2.add_run(); r2.text = subtitle
        r2.font.size = Pt(15); r2.font.color.rgb = GRAY
    return s

def bullets(s, items, top=1.6, size=17):
    tb = s.shapes.add_textbox(Inches(0.8), Inches(top), Inches(11.8), Inches(5.4))
    tf = tb.text_frame; tf.word_wrap = True
    first = True
    for item in items:
        if isinstance(item, tuple):
            text = item[0]
            level = item[1] if len(item) > 1 and isinstance(item[1], int) else 0
            bold = item[-1] if len(item) > 1 and isinstance(item[-1], bool) else False
        else:
            text, level, bold = item, 0, False
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r = p.add_run(); r.text = text
        r.font.size = Pt(size if level == 0 else size - 2)
        r.font.bold = bold
        r.font.color.rgb = DARK if bold else GRAY
        p.level = level
        p.space_after = Pt(8)
    return tb

def accent(s, text, color=TEAL, top=6.6):
    box = s.shapes.add_shape(1, Inches(0.6), Inches(top), Inches(12.1), Inches(0.6))
    box.fill.solid(); box.fill.fore_color.rgb = color; box.line.fill.background()
    tf = box.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    r = p.add_run(); r.text = text
    r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = WHITE

# 1 Title
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
bg.fill.solid(); bg.fill.fore_color.rgb = DARK; bg.line.fill.background()
tb = s.shapes.add_textbox(Inches(0.9), Inches(2.3), Inches(11.5), Inches(2.6))
tf = tb.text_frame; tf.word_wrap = True
p = tf.paragraphs[0]; r = p.add_run()
r.text = "Applying for an MSCA Postdoctoral Fellowship\nwith the University of Graz"
r.font.size = Pt(40); r.font.bold = True; r.font.color.rgb = WHITE
p2 = tf.add_paragraph(); r2 = p2.add_run()
r2.text = "Applicant briefing — compiled from the Uni Graz Research Management & FFG guidance\nFocus: Call 2026 · year-neutral where possible · Uni Graz = host institution (beneficiary)"
r2.font.size = Pt(17); r2.font.color.rgb = TEAL

# 2 What is an MSCA PF
s = add_slide("What is an MSCA Postdoctoral Fellowship?", "An EU grant you propose for yourself — research project + your career development, at a host of your choice")
bullets(s, [
    ("A working contract at Uni Graz for 12–24 months + allowances for mobility, family and training", 0, True),
    ("European Fellowship (EF): 12–24 months at Uni Graz — the standard choice", 0),
    ("Global Fellowship (GF): 12–24 months outside EU/associated countries + 12-month return phase at Uni Graz", 0),
    ("Optional add-ons: secondment (up to ½ of duration, worldwide), non-academic placement (1–6 months at the end, in Europe), short visits / field work", 0),
    ("Two key aspects in the proposal: the research project AND you — the “perfect match” of fellow + project + host", 0, True),
])
accent(s, "You propose a research project, but also yourself, your career ambitions and a training plan.")

# 3 Eligibility
s = add_slide("Eligibility — all four must be true", "Checked at the call deadline")
bullets(s, [
    ("1 · Doctoral degree at the call deadline", 0, True),
    ("2 · Max. 8 years' full-time-equivalent research experience after the PhD (exceptions apply)", 0, True),
    ("3 · Mobility rule: max. 12 months' residence/main activity in Austria in the 36 months before the deadline", 0, True),
    ("4 · A mentor at the University of Graz approves supporting your application", 0, True),
    ("Mentor suggestion & workshop: harald.kleinberger-pierer@uni-graz.at · msca@uni-graz.at", 1),
    ("Unsure about any condition? Ask msca@uni-graz.at BEFORE writing.", 0),
])
accent(s, "Eligibility infographic: 07_support-materials/infographics/eligibility-at-a-glance.svg", AMBER)

# 4 Timeline
s = add_slide("Timeline — Call 2026", "Year-neutral: replace with the current call's dates")
bullets(s, [
    ("9 Apr 2026 — call opens; register in the EU Funding & Tenders Portal, download templates", 0),
    ("Apr–May — draft CV (Part B section 4), outline project (3–4 pages), start Part A in the portal", 0),
    ("16–17 Jun 2026 — Uni Graz MSCA workshop (apply early; travel costs up to €600 reimbursable if you submit with Uni Graz)", 0, True),
    ("Jul–Aug — write the proposal; free proposal check by FFG + Uni Graz (send mature draft to Marie.Curie@ffg.at and msca@uni-graz.at)", 0),
    ("End of August — MANDATORY internal Uni Graz registration (PDMS), via your mentor", 0, True),
    ("5 Sep — test submission (you can re-submit as often as you like; the last version counts)", 0),
    ("9 Sep 2026, 17:00 Brussels time — DEADLINE. Do not touch the system that day.", 0, True),
])
accent(s, "Timeline infographic: 07_support-materials/infographics/timeline-call-2026.svg", AMBER)

# 5 Uni Graz support
s = add_slide("Support at the University of Graz", "Research Management & Service · Research Careers Campus (PostDoc Office)")
bullets(s, [
    ("General questions (Part A, eligibility, sections): msca@uni-graz.at", 0, True),
    ("Contacts: H. Kleinberger-Pierer · M. Mueller · R. Fuchs (Research Management)", 1),
    ("Internal registration & portal support: Thomas Russold (thomas.russold@uni-graz.at)", 1),
    ("University PIC (organisation code): 999873188", 0, True),
    ("Free proposal check with the Austrian NCP (FFG): send Part B1 + B2 (Word/PDF)", 0),
    ("Online Coffee Talks for applicants; add a Research Management contact to your proposal so formalities are double-checked", 0),
    ("PostDoc Office / Research Careers Campus: coaching, writing retreats, community (rcc@uni-graz.at)", 0),
])
accent(s, "Details: 04_uni-graz-support/MSCA at UniGraz_2026 V3.pdf")

# 6 Proposal package
s = add_slide("The proposal package", "Submitted in the EU Funding & Tenders Portal")
bullets(s, [
    ("Part A — online forms only: title, acronym, keywords, abstract, personal data, residences of the last 5 years", 0, True),
    ("Part B1 — sections 1–3, MAX 10 pages, submitted as separate PDF", 0, True),
    ("Part B2 — sections 4–8, no overall page limit, second separate PDF", 0, True),
    ("You MUST use the official template (RTF from the portal); final submission as PDF", 0),
    ("Submit early, re-submit often — the last submitted version is evaluated", 0, True),
])
accent(s, "Template: 03_application-part-b/Tpl_Application Form (Part B).rtf · A-form guide: 02_application-part-a/")

# 7 Part B1 structure & scoring
s = add_slide("Part B1 in 10 pages — structure & scoring", "Follow the template structure exactly; do not modify section titles")
bullets(s, [
    ("Section 1 Excellence — 50% of the score (≈ 5 pages)", 0, True),
    ("Section 2 Impact — 30% (≈ 2 pages)", 0, True),
    ("Section 3 Implementation — 20% (≈ 3 pages)", 0, True),
    ("Space your text according to the weights; organise research already along work packages", 0),
    ("Recommended writing order: start with section 4 (CV), then sections 1–3", 0),
    ("Header of every page (font 8): Call: HORIZON-MSCA-2026-PF-01 … – YOUR ACRONYM", 1),
])
accent(s, "Infographic: 07_support-materials/infographics/part-b-structure-scoring.svg", AMBER)

# 8 Excellence
s = add_slide("Section 1 — Excellence (50%)")
bullets(s, [
    ("1.1 Objectives: measurable, verifiable, realistically achievable; open with a “hook”", 0, True),
    ("1.2 Methodology: interdisciplinarity, gender/diversity aspects, open science practices; organise along WPs", 0, True),
    ("1.3 Why you? — your qualities, linked to your CV (section 4)", 0),
    ("1.4 Why Uni Graz? — host expertise, infrastructure, strategic alignment", 0),
    ("Tell one coherent story: someone who doesn't know your project should follow it easily", 0),
])
accent(s, "How-to details: 03_application-part-b/MSCA_PF_CoachingWorkshop_UniGraz_SlidesFFG_2026.pdf")

# 9 Impact
s = add_slide("Section 2 — Impact (30%)", "Mind the narrative: builds on section 1 and your CV")
bullets(s, [
    ("2.1 Career development: skills before (1.4) vs. after the fellowship; state your concrete next career step", 0, True),
    ("2.2 Measures to maximise outcomes — be specific about what, for whom, when", 0, True),
    ("Know the difference: dissemination (scientific) vs. communication (public) vs. exploitation", 1),
    ("2.3 Contribution to science, society, economy — distinguish results → outcomes → impacts", 0),
])
accent(s, "Everything you promise here must reappear concretely in section 3.", DEEP)

# 10 Implementation
s = add_slide("Section 3 — Implementation (20%)", "FFG: coherence is key — mirror sections 1 and 2 exactly")
bullets(s, [
    ("Work plan: WPs with names/numbering identical to section 1; deliverables, milestones, appropriate effort", 0, True),
    ("Risk table: risk → likelihood → impact → mitigation/contingency", 0, True),
    ("Gantt chart: develop outside the template, embed as image, mention it in the text", 0),
    ("3.2 Hosting arrangements: quality/capacity of Uni Graz + participating organisations (secondment/NAP hosts)", 0),
    ("Consistency check: a “conference” in 2.2 must still be a “conference” in 3.1", 0),
])
accent(s, "Dedicated FFG guide: 03_application-part-b/PFGuide_Implementation_FFG.pdf")

# 11 Sections 4-8 + formalities
s = add_slide("Sections 4–8 (Part B2) & formalities")
bullets(s, [
    ("4 CV: start with this; full dates (dd/mm/yyyy), reverse chronological, matches Part A, no photo/birthdate, ~5 pages", 0, True),
    ("5 Capacity of participating organisations · 6 Ethics & security · 7 Financial capacity · 8 Operational capacity", 0, True),
    ("Formalities: margins ≥ 15 mm, body text ≥ 11 pt; delete template instructions; keep footer numbering", 1),
    ("References as footnotes within the 10 pages — never behind hyperlinks", 1),
    ("Calm visual style, few fonts, consistent terminology, consistent person", 1),
])
accent(s, "Full checklist: 07_support-materials/checklists/02_part-b-proposal-checklist.md")

# 12 Budget
s = add_slide("What the fellowship pays — Austria (Call 2026)", "'Gross-gross' monthly amounts, incl. employer & employee deductions")
bullets(s, [
    ("Living allowance: 6,350 × 1.094 (CCC AT) = €6,946.90 / month", 0, True),
    ("Mobility allowance €710 · Family allowance €660 (if eligible)", 0, True),
    ("Research, training & networking €1,000 + management/indirect €650 (to the host)", 0),
    ("24-month EF + 6-month non-academic placement: €279,207 (with family allowance: €299,007)", 0, True),
    ("Extras with extra budget: secondment (worldwide, up to ½ duration), non-academic placement (1–6 months, Europe)", 0),
])
accent(s, "Infographic + reimbursement checklist: 07_support-materials/infographics/budget-austria.svg", AMBER)

# 13 Compliance
s = add_slide("Compliance essentials", "All five areas are scored or required — plan them from day one")
bullets(s, [
    ("Ethics self-assessment: fill the Part A table honestly; every “Yes” needs a page reference and safeguards in section 6", 0, True),
    ("Data Management Plan: use the Horizon Europe template; FAIR principles; free help from the Uni Graz RDM office (helmut.klug@uni-graz.at)", 0),
    ("Gender dimension: integrate sex/gender analysis into research content where meaningful — or justify why not", 0, True),
    ("MSCA Green Charter: sustainable travel/events choices reflected in the work plan", 0),
    ("Open science: open access publishing, open data/source where appropriate — in 1.2 and 2.2", 0),
])
accent(s, "Checklist: 07_support-materials/checklists/04_compliance-checklist.md · templates in 05_compliance/")

# 14 Next steps
s = add_slide("Your next steps", "Start here: 00_START_HERE.md")
bullets(s, [
    ("1 · Self-check eligibility (checklist 01) and find a Uni Graz mentor", 0, True),
    ("2 · Register in the EU portal, start Part A, download the Part B template", 0, True),
    ("3 · Apply for the Uni Graz workshop (limited places, €600 travel reimbursement)", 0, True),
    ("4 · Write with the checklists; send a mature draft to the free proposal check", 0, True),
    ("5 · Register internally (PDMS) by end of August; test-submit by 5 Sep; re-submit often", 0, True),
    ("Questions: msca@uni-graz.at · Workshop reimbursement: cordula.gallas@uni-graz.at", 0),
])
accent(s, "Good luck — the University of Graz looks forward to your proposal!", TEAL)

prs.save("MSCA-PF-at-Uni-Graz_Applicant-Briefing.pptx")
print("saved", len(prs.slides.__iter__.__self__._sldIdLst), "slides")
