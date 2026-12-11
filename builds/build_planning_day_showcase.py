"""Planning-day showcase (Dec 2026): the Maths Planner Review + the 2027 Number Fluency
scope and sequences, in the CATCH template. 11 slides: title, 4 review, 2 scope and
sequence, 1 Friday Speedy facts.

python builds/build_planning_day_showcase.py
Screenshots live in assets/planning_day/ (cropped from Maths Planner Review.docx and the
scope and sequence PDFs)."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _catch_lib import *  # noqa: F401,F403

ASSETS = os.path.join(ROOT, "assets", "planning_day")
OUT_DIR = os.path.join(ROOT, "output", "CATCH_DCE_Model_Examples", "Planning Day Showcase")
OUT_NAME = "Maths Planner Review and Fluency - Planning Day.pptx"

NAVY = RGBColor(0x1F, 0x38, 0x64)
INK = RGBColor(0x1F, 0x23, 0x28)
MUTED = RGBColor(0x5F, 0x66, 0x6D)
YES = RGBColor(0x6A, 0xA8, 0x4F)
PARTLY = RGBColor(0xF1, 0xC2, 0x32)
NO = RGBColor(0xD9, 0x4B, 0x3B)
YES_SOFT = RGBColor(0xE3, 0xF0, 0xDC)
NO_SOFT = RGBColor(0xF8, 0xDD, 0xD9)
SOFT = RGBColor(0xF3, 0xF4, 0xF6)
LINK_SOFT = RGBColor(0xFF, 0xF4, 0xCC)
GOLD = RGBColor(0xC9, 0x9A, 0x00)
# Session colours from the scope and sequence documents
OPS = [("1  Addition", RGBColor(0x1F, 0x77, 0xB4)), ("2  Subtraction", RGBColor(0xD9, 0x34, 0x25)),
       ("3  Multiplication", RGBColor(0x43, 0x9A, 0x45)), ("4  Division", RGBColor(0x6B, 0x4F, 0xA0)),
       ("5  Speedy Facts", RGBColor(0xE8, 0x77, 0x22))]
# DCE model stages (new wording: I Do / We Do / You Do (apply), CFU)
STAGES = [("Review", "5", RGBColor(0x8E, 0x7C, 0xC3)), ("Fluency", "5", RGBColor(0x5B, 0x8D, 0xD9)),
          ("I Do", "5-10", ORANGE), ("CFU", "", YES), ("We Do", "20-25", ORANGE),
          ("CFU", "", YES), ("You Do (apply)", "15-20", RGBColor(0x00, 0x8C, 0xC8))]

B_TITLE = 1
B_HEADER = 8


def img(name):
    return os.path.join(ASSETS, name)


def rich(slide, x, y, w, h, paras, size=16, color=INK, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, space=6):
    """paras: list of paragraphs; each a str or a list of (text, bold[, color])."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = 0
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space)
        for run_def in ([(para, False)] if isinstance(para, str) else para):
            r = p.add_run()
            r.text = run_def[0]
            r.font.bold = run_def[1]
            r.font.size = Pt(size)
            r.font.name = FONT
            r.font.color.rgb = run_def[2] if len(run_def) > 2 else color
    return box


def panel(slide, x, y, w, h, fill, line=None, rounded=True):
    s = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, x, y, w, h)
    if rounded:
        s.adjustments[0] = 0.08
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1.25)
    return s


def chip(slide, x, y, w, h, label, fill, size=16, color=WHITE, bold=True):
    s = panel(slide, x, y, w, h, fill)
    s.adjustments[0] = 0.25
    tf = s.text_frame
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = FONT
    r.font.color.rgb = color
    return s


def picture(slide, path, x, y, w=None, h=None, border=True):
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y),
                                   Inches(w) if w else None, Inches(h) if h else None)
    if border:
        pic.line.color.rgb = RGBColor(0xBF, 0xC4, 0xCA)
        pic.line.width = Pt(1)
    return pic


def model_link(slide, dce, vtlm, y=6.45):
    """Bottom strip: how this slide connects to the DCE CATCH Maths Model and VTLM 2.0."""
    panel(slide, 0.45, y, 12.43, 0.82, LINK_SOFT, rounded=True).adjustments[0] = 0.2
    rich(slide, 0.65, y + 0.06, 6.0, 0.7, [[("DCE CATCH Maths Model  ", True, NAVY), (dce, False)]],
         size=14, anchor=MSO_ANCHOR.MIDDLE, space=0)
    rich(slide, 6.85, y + 0.06, 5.9, 0.7, [[("VTLM 2.0  ", True, NAVY), (vtlm, False)]],
         size=14, anchor=MSO_ANCHOR.MIDDLE, space=0)


def header_slide(prs, title, note_lines):
    sl = clone_slide(prs, B_HEADER)
    keep_only(sl, 822, 823)
    t = one(sl, 822)
    t.left, t.width = Inches(4.95), Inches(8.15)
    set_runs(t, [title], size=34)
    notes(sl, "\n".join(note_lines))
    return sl


# ------------------------------------------------------------------------------------
# Slides
# ------------------------------------------------------------------------------------

def title_slide(prs):
    sl = clone_slide(prs, B_TITLE)
    set_runs(one(sl, 731), ["Planning Day     December 2026"])
    set_runs(one(sl, 734), ["Maths Planner Review and 2027 Number Fluency"])
    notes(sl, "\n".join([
        "SAY: A quick showcase of two pieces of work: the review of our maths planners, and the "
        "new Number Fluency scope and sequences for 2027.",
        "Every slide links back to our DCE CATCH Maths Model and VTLM 2.0. The full documents are "
        "shared, so read them in detail later.",
    ]))


def stage_bar(sl, x, y, w, h=0.5):
    weights = [1.0, 1.05, 0.85, 0.72, 1.0, 0.72, 1.5]
    unit = (w - 0.06 * (len(STAGES) - 1)) / sum(weights)
    shapes = []
    for (label, mins, colour), wt in zip(STAGES, weights):
        cw = unit * wt
        shapes.append(chip(sl, x, y, cw, h, label, colour, size=12))
        if mins:
            shapes.append(textbox(sl, x, y + h + 0.02, cw, 0.28, mins + " min", size=11,
                                  color=MUTED, align=PP_ALIGN.CENTER))
        x += cw + 0.06
    return shapes


def what_why_slide(prs):
    sl = header_slide(prs, "What I did and why", [
        "SAY: I reviewed a recent planner from each level: Grade 1, Grade 2, Grade 3/4 and Grade 5/6.",
        "CLICK 1: each planner was checked against two things: our DCE CATCH Maths Model and the "
        "Victorian Teaching and Learning Model, VTLM 2.0.",
        "CLICK 2: the why. Consistency between the areas, so a student moving up a level meets the "
        "same lesson shape, the same routines and the same language.",
        "EVIDENCE: the screenshot is page 1 of the Maths Planner Review. Green = meets it, amber = "
        "partly, red = not met.",
        "ANIMATION: 2 clicks.",
    ])
    rich(sl, 0.55, 2.2, 6.0, 0.4, [[("Reviewed a recent planner from each level", True)]], size=19)
    for i, g in enumerate(["Grade 1", "Grade 2", "Grade 3/4", "Grade 5/6"]):
        chip(sl, 0.55 + i * 1.5, 2.72, 1.38, 0.5, g, NAVY, size=15)

    step1 = capture(sl, lambda: (
        rich(sl, 0.55, 3.45, 6.0, 0.4, [[("Assessed against", True)]], size=19),
        chip(sl, 0.55, 3.92, 2.75, 0.5, "DCE CATCH Maths Model", ORANGE, size=14),
        chip(sl, 3.45, 3.92, 2.95, 0.5, "VTLM 2.0", RGBColor(0x00, 0x8C, 0xC8), size=14),
        stage_bar(sl, 0.55, 4.6, 5.85, 0.42),
    ))
    step2 = capture(sl, lambda: (
        panel(sl, 0.55, 5.45, 5.85, 0.82, YES_SOFT, line=YES),
        rich(sl, 0.75, 5.45, 5.5, 0.82, [[("Why?  ", True, NAVY),
                                          ("Consistency between the areas", True)]],
             size=20, anchor=MSO_ANCHOR.MIDDLE, space=0),
    ))
    picture(sl, img("review_dce_table.png"), 6.75, 2.2, w=6.1)
    textbox(sl, 6.75, 6.08, 6.1, 0.3, "Maths Planner Review, page 1: fit with our learning model",
            size=11, color=MUTED, italic=True)
    model_link(sl, "the lesson shape every planner was checked against, row by row.",
               "Planning: one shared, curriculum-aligned way of planning in every area.", y=6.45)
    click_reveal(sl, [step1, step2])
    set_fade(sl)


# Rows from the review: Yes / Partly / No across the 31 DCE CATCH Maths Model checks
# (review sections 1 and 2 together: the DCE model and CATCH Maths are one model)
SCORES = [("Grade 1", 12, 14, 5), ("Grade 2", 13, 11, 7), ("Grade 3/4", 21, 5, 5), ("Grade 5/6", 8, 6, 17)]
AREAS = [
    ("Grade 1", "Two CFUs, a short lead-in and an exit ticket every session; game-day Friday; strongest notes",
     "I Do revealed in one click; fluency has no model or practice set"),
    ("Grade 2", "Rich tasks and a games-day Friday; students choose their own fluency level",
     "No exit ticket; fluency has no modelled method"),
    ("Grade 3/4", "Meets the most of our model (21 of 31): think-aloud I Do, faded We Do, re-teach slides",
     "Fluency operations not fixed; long lead-in before the I Do"),
    ("Grade 5/6", "Tight teacher notes; best spaced Daily Review across terms",
     "Different template; I Do revealed in one click; no Friday session"),
]


def strengths_slide(prs):
    sl = header_slide(prs, "Strengths in every area", [
        "SAY: Each planner was checked on the same 31 points from our DCE CATCH Maths Model, 124 "
        "checks in all. The graph shows how many were met, partly met or not met.",
        "CLICKS 1-4: one area each. Green is a strength the rest of us can borrow; red is the "
        "biggest gap.",
        "Grade 3/4 meets the most of our model, 21 of 31. Grade 1 has the strongest daily shape "
        "and notes. Grade 2 has the games Friday. Grade 5/6 has the best spaced review.",
        "EVIDENCE: Maths Planner Review sections 1-3.",
        "ANIMATION: 4 clicks.",
    ])
    totals = [("Yes", YES, WHITE), ("Partly", PARTLY, INK), ("No", NO, WHITE)]
    counts = [sum(row[k] for row in SCORES) for k in (1, 2, 3)]
    total = sum(counts)
    rich(sl, 0.55, 2.15, 4.6, 0.75, [[("%d checks across all four planners" % total, True)],
                                     [("31 checks per planner", False, MUTED)]],
         size=17, space=2)
    base, top, col_w = 5.75, 3.3, 1.15
    for i, ((label, colour, fg), count) in enumerate(zip(totals, counts)):
        x = 0.75 + i * 1.45
        h = (base - top) * count / max(counts)
        panel(sl, x, base - h, col_w, h, colour, rounded=False)
        textbox(sl, x - 0.1, base - h - 0.42, col_w + 0.2, 0.38, "%d  (%d%%)" % (count, round(100.0 * count / total)),
                size=15, bold=True, align=PP_ALIGN.CENTER)
        textbox(sl, x - 0.1, base + 0.06, col_w + 0.2, 0.32, label, size=15, bold=True,
                color=colour if colour != PARTLY else GOLD, align=PP_ALIGN.CENTER)
    panel(sl, 0.6, base, 4.45, 0.03, MUTED, rounded=False)

    steps = []
    for i, (g, plus, minus) in enumerate(AREAS):
        x = 5.4 + (i % 2) * 3.78
        y = 2.15 + (i // 2) * 2.1
        steps.append(capture(sl, lambda x=x, y=y, g=g, plus=plus, minus=minus: (
            panel(sl, x, y, 3.62, 1.98, WHITE, line=RGBColor(0xBF, 0xC4, 0xCA)),
            chip(sl, x + 0.12, y + 0.1, 1.45, 0.36, g, NAVY, size=13),
            rich(sl, x + 0.12, y + 0.54, 3.4, 0.9, [[("+  ", True, YES), (plus, False)]], size=13, space=0),
            rich(sl, x + 0.12, y + 1.4, 3.4, 0.55, [[("-  ", True, NO), (minus, False)]], size=13, space=0),
        )))
    model_link(sl, "Grade 3/4 meets the most checks (21 of 31); every area has something to share.",
               "Explicit teaching strongest in Grade 3/4; spaced review strongest in Grade 5/6.",
               y=6.45)
    click_reveal(sl, steps)
    set_fade(sl)


# The 31 checks split by the kind of change they need (review sections 1-2, all four planners)
SPLIT = [
    ("Simple slide fixes for consistency", NAVY, 13, (14, 18, 20),
     "Front matter, learning model slide and session names match in 3 of 4 areas",
     "Our Week every session (0/4); Your Turn on one slide (0/4); misconception click on "
     "CFU slides (0/4); slow-fade transitions (1/4)"),
    ("VTLM 2.0 teaching changes", RGBColor(0x00, 0x8C, 0xC8), 18, (40, 18, 14),
     "Review, Fluency, two CFUs, a 15-20 min You Do and a Daily Review in 4 of 4 areas",
     "Same fluency operation each day (0/4); modelled fluency, step-by-step I Do with a "
     "think-aloud, Do Now and find-the-mistake exit ticket (1/4 each)"),
]


def split_slide(prs):
    sl = header_slide(prs, "Slide fixes vs teaching changes", [
        "SAY: The same 124 checks, split by the kind of change each one needs.",
        "SAY: Left, 13 checks per planner that are simple slide fixes for consistency: front "
        "matter, model slide, stage names, links, transitions, Our Week, CFU misconception click, "
        "Your Turn layout, gauges, CLICK notes and session names. Only 27 percent are met; 11 of "
        "the 20 No's are Grade 5/6's different template.",
        "CLICK 1: right, 18 checks per planner that are VTLM 2.0 teaching practice: Review then "
        "Fluency, two CFUs, You Do time, lead-in, explicit teaching, Friday, Daily Review, fluency, "
        "Do Now, vocabulary, I Do modelling, faded We Do, re-teach, exit ticket, tiered sheets, "
        "review session. 56 percent are already met.",
        "SAY: so most of our gaps are quick to fix. The teaching changes are fewer, and they are "
        "about modelling, faded practice and fluency.",
        "ANIMATION: 1 click.",
    ])

    def column(x, label, colour, per, counts, plus, minus):
        total = 4 * per
        out = [chip(sl, x, 2.12, 5.95, 0.48, label, colour, size=16),
               textbox(sl, x, 2.68, 5.95, 0.3, "%d checks per planner, %d in all" % (per, total),
                       size=13, color=MUTED)]
        bx = x
        for count, name, fill, fg in zip(counts, ("Yes", "Partly", "No"), (YES, PARTLY, NO),
                                         (WHITE, INK, WHITE)):
            cw = 5.95 * count / total
            c = chip(sl, bx, 3.05, cw, 0.62, "%s %d%%" % (name, round(100.0 * count / total)), fill,
                     size=16, color=fg)
            c.adjustments[0] = 0
            out.append(c)
            bx += cw
        out += [panel(sl, x, 3.85, 5.95, 0.95, YES_SOFT),
                rich(sl, x + 0.15, 3.85, 5.7, 0.95, [[("+  ", True, YES), (plus, False)]], size=13.5,
                     anchor=MSO_ANCHOR.MIDDLE, space=0),
                panel(sl, x, 4.92, 5.95, 1.35, NO_SOFT),
                rich(sl, x + 0.15, 4.92, 5.7, 1.35, [[("-  ", True, NO), (minus, False)]], size=13.5,
                     anchor=MSO_ANCHOR.MIDDLE, space=0)]
        return out

    column(0.55, *SPLIT[0])
    step1 = capture(sl, lambda: column(6.88, *SPLIT[1]))
    model_link(sl, "most of the No's are quick slide fixes; 11 of the 20 are one template.",
               "teaching is mostly there; the changes are modelling, faded practice and fluency.",
               y=6.45)
    click_reveal(sl, [step1])
    set_fade(sl)


# VTLM 2.0 elements only (review section 4)
SHARED_STRENGTHS = [
    ("4 / 4", "Explicit teaching: monitor progress with a CFU after the I Do and the We Do"),
    ("4 / 4", "Planning: multi-tiered support, with tasks pitched at more than one level"),
    ("4 / 4", "Supported application: revisit and review in a Daily Review every session"),
]
SHARED_GAPS = [
    ("0 / 4", "Supported application: vary practice, a set fluency operation each day"),
    ("1 / 4", "Explicit teaching: modelling step by step, with a think-aloud"),
    ("1 / 4", "Explicit teaching: scaffold practice with a faded We Do"),
]


def trends_slide(prs):
    sl = header_slide(prs, "Overall trends across 2026", [
        "SAY: Looking only at VTLM 2.0, three elements are strong in every area: checking for "
        "understanding after the I Do and We Do, tiered tasks, and a Daily Review to revisit learning.",
        "CLICK 1: not yet consistent. No area planned a set fluency operation for each day, so "
        "practice did not vary across the four operations. Only Grade 3/4 modelled step by step "
        "with a think-aloud and faded the We Do.",
        "CLICK 2: the theme of 2026. Every area updated its maths program this year, each in its "
        "own direction. Good ideas are sitting in one room: Grade 1 notes, the Grade 2 Friday, "
        "Grade 5/6 spaced review. The next step is to share them.",
        "CLICK 3: also to touch on. Cultural responsiveness was not evident in any planner this "
        "week. Worth thinking about where our contexts and examples could reflect our students.",
        "EVIDENCE: the screenshot is the VTLM 2.0 coverage table from the review (section 4).",
        "ANIMATION: 3 clicks.",
    ])

    def column(x, heading, rows, colour, soft):
        rich(sl, x, 2.1, 3.7, 0.4, [[(heading, True, colour)]], size=18)
        for i, (score, text) in enumerate(rows):
            y = 2.6 + i * 0.95
            chip(sl, x, y, 1.0, 0.75, score, colour, size=18)
            panel(sl, x + 1.08, y, 2.65, 0.75, soft)
            rich(sl, x + 1.15, y, 2.55, 0.75, [text], size=12.5, anchor=MSO_ANCHOR.MIDDLE, space=0)

    column(0.55, "Strong in every area", SHARED_STRENGTHS, YES, YES_SOFT)
    step1 = capture(sl, lambda: column(4.5, "Not yet consistent", SHARED_GAPS, NO, NO_SOFT))
    step2 = capture(sl, lambda: (
        panel(sl, 0.55, 5.55, 7.7, 0.78, NAVY),
        rich(sl, 0.75, 5.55, 7.35, 0.78, [[("2026: ", True, YES_SOFT),
                                           ("every area updated its program its own way. "
                                            "Good ideas are sitting in one room.", False, WHITE)]],
             size=15, anchor=MSO_ANCHOR.MIDDLE, space=0),
    ))
    picture(sl, img("review_vtlm_table.png"), 8.55, 2.1, w=4.3)
    textbox(sl, 8.55, 4.24, 4.3, 0.5, "Review section 4: VTLM 2.0 coverage by element",
            size=11, color=MUTED, italic=True)
    step3 = capture(sl, lambda: (
        panel(sl, 8.55, 4.7, 4.3, 1.6, LINK_SOFT, line=GOLD),
        rich(sl, 8.72, 4.7, 4.0, 1.6, [[("Also to touch on", True, GOLD)],
                                       [("Cultural responsiveness: ", True),
                                        ("not evident in any planner (0 / 4)", False)]],
             size=14, anchor=MSO_ANCHOR.MIDDLE, space=4),
    ))
    model_link(sl, "all four run Review, Fluency, two CFUs and a 15-20 min You Do.",
               "Next steps: a set fluency operation each day, step-by-step modelling, a faded We Do.",
               y=6.45)
    click_reveal(sl, [step1, step2, step3])
    set_fade(sl)


def sequence_slide(prs):
    sl = header_slide(prs, "A new 5-session fluency pattern", [
        "SAY: The review showed fluency was where we differed most, so I wrote a Number Fluency "
        "scope and sequence for every level, Foundation to Years 5-6.",
        "SAY: The first draft focused on one or two operations a term. Feedback from other "
        "teachers was that this did not build retention: by Term 4 students had lost Term 1.",
        "CLICK 1: so the new layout runs all four operations every week, in an ongoing progression. "
        "Session 1 Addition, Session 2 Subtraction, Session 3 Multiplication, Session 4 Division, "
        "Session 5 Speedy Number Facts.",
        "SAY: the picture is the Years 3-4 year at a glance. Read down a column for a term, across "
        "a row to see one operation grow through the year.",
        "ANIMATION: 1 click.",
    ])
    panel(sl, 0.55, 2.15, 4.3, 0.95, NO_SOFT, line=NO)
    rich(sl, 0.7, 2.15, 4.05, 0.95, [[("Before: ", True, NO), ("1-2 operations a term. ", True),
                                      ("Teachers found facts were not retained.", False)]],
         size=14, anchor=MSO_ANCHOR.MIDDLE, space=0)

    def now():
        shapes = [panel(sl, 5.05, 2.15, 7.8, 0.95, YES_SOFT, line=YES),
                  textbox(sl, 5.2, 2.15, 0.9, 0.95, "Now:", size=15, bold=True, color=YES,
                          anchor=MSO_ANCHOR.MIDDLE)]
        for i, (label, colour) in enumerate(OPS):
            shapes.append(chip(sl, 6.0 + i * 1.36, 2.33, 1.28, 0.6, label.replace("  ", "\n", 1),
                               colour, size=11.5))
        return shapes

    step1 = capture(sl, now)
    picture(sl, img("ss_glance_y34.png"), 1.67, 3.28, w=10.0)
    textbox(sl, 1.67, 6.12, 10.0, 0.26, "Years 3-4 Number Fluency Scope and Sequence: the year at a glance",
            size=11, color=MUTED, italic=True)
    model_link(sl, "Fluency, 5 minutes every day, now the same operation on the same day "
               "in every room.", "Supported application: revisit and review, vary practice. "
               "Every operation comes back every week.", y=6.5)
    click_reveal(sl, [step1])
    set_fade(sl)


def progression_slide(prs):
    sl = header_slide(prs, "Built from the progressions", [
        "SAY: Every row of every scope and sequence is one fluency session, built from the "
        "Victorian Curriculum 2.0 and the National Numeracy Learning Progressions that VTLM 2.0 "
        "asks us to plan from.",
        "SAY: Each row gives the I Do, the We Do, and six practice questions.",
        "CLICK 1: Mild, Core and Spicy. Mild is one step below the skill, Core is the skill, "
        "Spicy is one step above. Years 3-4 pitch Level 2, Levels 3-4 and Level 5.",
        "CLICK 2: the last column names the curriculum code and progression level for that row, "
        "for example VC2M3N04 and AdS7 (Additive strategies).",
        "SAY: there is one document per level: Foundation, Year 1, Year 2, Years 3-4, Years 5-6.",
        "ANIMATION: 2 clicks.",
    ])
    px, py, pw = 0.55, 2.15, 7.9
    pic = picture(sl, img("ss_term1_y34.png"), px, py, w=pw)
    ph = pic.height / 914400.0
    textbox(sl, px, py + ph + 0.05, pw, 0.28, "Years 3-4, Term 1: one row = one fluency session",
            size=11, color=MUTED, italic=True)

    def ring(f0, f1, colour, label, label_y):
        r = add_shape(sl, MSO_SHAPE.RECTANGLE, px + pw * f0, py - 0.03, pw * (f1 - f0), ph + 0.06)
        r.fill.background()
        r.line.color.rgb = colour
        r.line.width = Pt(4)
        return [r, chip(sl, px + pw * f0, label_y, pw * (f1 - f0), 0.42, label, colour, size=13)]

    step1 = capture(sl, lambda: ring(0.502, 0.903, ORANGE, "Mild / Core / Spicy",
                                     py + ph + 0.4))
    step2 = capture(sl, lambda: ring(0.903, 1.0, NAVY, "Code", py + ph + 0.4))

    covers = [("F", "Foundation"), ("Y1", "Year 1"), ("Y2", "Year 2"), ("Y34", "Years 3-4"),
              ("Y56", "Years 5-6")]
    rich(sl, 8.75, 2.1, 4.1, 0.4, [[("One for every level", True)]], size=16)
    cw = 1.3
    chh = cw * 595.3 / 841.9
    for i, (code, label) in enumerate(covers):
        row, col = (0, i) if i < 3 else (1, i - 3)
        x = 8.75 + col * 1.4 + (0.7 if row else 0)
        y = 2.6 + row * (chh + 0.45)
        picture(sl, img("ss_cover_%s.png" % code), x, y, w=cw)
        textbox(sl, x, y + chh + 0.02, cw, 0.28, label, size=12, bold=True, align=PP_ALIGN.CENTER)
    model_link(sl, "every Fluency session pitched one level either side, so all students start.",
               "Planning: plan from the curriculum and progressions; a multi-tiered system of "
               "supports.", y=6.5)
    click_reveal(sl, [step1, step2])
    set_fade(sl)


SPEEDY = [
    ("Foundation", "Quick Look", "15 pictures flashed, no timer",
     "How many? One more, one less, parts of 5 and 10", "Equal groups, pairs, doubles",
     ["dot cards", "ten frame", "dice"]),
    ("Years 1-2", "10 facts on whiteboards", "Timed, score / 10",
     "+ and - facts to 10, then 20; friends of 10", "Groups of 2, 5, 10; doubles; x3, x4 in Year 2",
     ["6 + 4", "13 - 5", "5 x 2"]),
    ("Years 3-4", "30 timed facts", "Score / 30 and time",
     "Facts to 20, tens facts, friends of 100 and 1000", "x2, x5, x10 building to all facts to 10 x 10",
     ["70 + 30", "8 x 7", "9 x 6"]),
    ("Years 5-6", "30 timed facts", "Score / 30 and time",
     "Friends of 1000; decimal and fraction friends of 1", "Facts to 12 x 12, extended facts, squares",
     ["0.4 + 0.6", "12 x 11", "40 x 7"]),
]


def speedy_slide(prs):
    sl = header_slide(prs, "Friday: Speedy Number Facts", [
        "SAY: Session 5 of fluency each week is Speedy Number Facts. The goal is fluency: quick, "
        "accurate recall, so working memory is free for the main lesson.",
        "SAY: odd weeks are addition and subtraction facts, even weeks multiplication facts. Same "
        "format every week, so students try to beat their own score.",
        "CLICKS 1-4: one level at a time. Foundation is a Quick Look of pictures, 15 with no timer. "
        "Years 1-2 do 10 facts on whiteboards, timed. Years 3-4 and 5-6 do 30 timed facts and "
        "record their score and time.",
        "SAY: each set runs Mild, Core, Spicy, so every student attempts all of it.",
        "SOURCE: the Speedy row of each level's scope and sequence, and the CATCH prompt Session 5 rules.",
        "ANIMATION: 4 clicks.",
    ])
    panel(sl, 0.55, 2.12, 12.3, 0.62, NAVY)
    rich(sl, 0.75, 2.12, 11.9, 0.62, [[("Goal: ", True, PARTLY),
                                       ("speedy facts to build fluency. ", True, WHITE),
                                       ("Odd weeks + and -,  even weeks x.  Mild, Core, Spicy in every set.",
                                        False, WHITE)]],
         size=16, anchor=MSO_ANCHOR.MIDDLE, space=0)
    steps = []
    colours = [RGBColor(0x8E, 0x7C, 0xC3), OPS[0][1], OPS[2][1], OPS[4][1]]
    for i, (level, fmt, how, odd, even, samples) in enumerate(SPEEDY):
        x = 0.55 + i * 3.1

        def card(x=x, level=level, fmt=fmt, how=how, odd=odd, even=even, samples=samples, c=colours[i]):
            out = [panel(sl, x, 2.92, 2.95, 3.45, WHITE, line=c),
                   chip(sl, x, 2.92, 2.95, 0.5, level, c, size=16),
                   rich(sl, x + 0.12, 3.5, 2.75, 0.6, [[(fmt, True)], [(how, False, MUTED)]],
                        size=13, space=0),
                   rich(sl, x + 0.12, 4.15, 2.75, 1.4, [[("Odd: ", True, NAVY), (odd, False)],
                                                         [("Even: ", True, NAVY), (even, False)]],
                        size=12.5, space=5)]
            for j, s in enumerate(samples):
                out.append(chip(sl, x + 0.12 + j * 0.92, 5.78, 0.86, 0.45, s, SOFT, size=11,
                                color=INK))
            return out

        steps.append(capture(sl, card))
    model_link(sl, "Fluency every day; Session 5 is the timed check of the week's facts.",
               "Supported application: vary practice, build mastery and automatic recall.", y=6.5)
    click_reveal(sl, steps)
    set_fade(sl)


INTRO_TOPICS = ["Student icons", "Written icons", "Teacher icons", "Mild, Warm, Spicy",
                "How a lesson flows", "Icon quick quiz", "Hinge questions (CFU)", "Your Turn slides",
                "CATCH Today, Our Week, Exit Ticket", "Show what you know"]


def intro_slides_slide(prs):
    sl = header_slide(prs, "Weeks 1-2: using the slides", [
        "SAY: Before the first unit, every class runs 10 short sessions: Introduction to Slides & "
        "Fluency. There is a deck for Years 1-2, Years 3-4 and Years 5-6.",
        "SAY: Each session is 5 minutes of Daily Review that teaches students how to use the "
        "slides, then 5 minutes of Number Fluency that teaches them how to set out their work.",
        "CLICK 1: using the slides. Students learn what each icon asks them to do, Mild, Warm and "
        "Spicy, and how to answer a hinge question on their whiteboards.",
        "CLICK 2: the structure of a lesson. They put a CATCH lesson in order and learn who does "
        "the work in the I Do, We Do and Your Turn. Session 9 shows CATCH Today, Our Week and the "
        "exit ticket.",
        "ANIMATION: 2 clicks.",
    ])
    panel(sl, 0.55, 2.12, 12.3, 0.6, NAVY)
    rich(sl, 0.75, 2.12, 11.9, 0.6, [[("10 sessions:  ", True, PARTLY),
                                      ("5 min Daily Review teaches the slides, ", False, WHITE),
                                      ("then 5 min Number Fluency teaches the set-out.", False, WHITE)]],
         size=15, anchor=MSO_ANCHOR.MIDDLE, space=0)
    rich(sl, 0.55, 2.9, 5.3, 0.35, [[("Daily Review: what students learn", True)]], size=14)
    for i, topic in enumerate(INTRO_TOPICS):
        col, row = i // 5, i % 5
        x, y = 0.55 + col * 2.75, 3.35 + row * 0.6
        chip(sl, x, y, 0.5, 0.48, str(i + 1), NAVY, size=13)
        panel(sl, x + 0.55, y, 2.1, 0.48, SOFT)
        rich(sl, x + 0.6, y, 2.0, 0.48, [topic], size=11.5, anchor=MSO_ANCHOR.MIDDLE, space=0)

    def shot(name, label, x, y, colour):
        w = 2.75
        return [chip(sl, x, y, w, 0.28, label, colour, size=11),
                picture(sl, img(name), x, y + 0.31, w=w)]

    step1 = capture(sl, lambda: shot("intro_icons.png", "Using the slides: icons", 6.6, 2.82, ORANGE)
                    + shot("intro_hinge.png", "Using the slides: hinge on boards", 9.85, 2.82, ORANGE))
    step2 = capture(sl, lambda: shot("intro_order.png", "Lesson structure: put it in order", 6.6, 4.72,
                                     RGBColor(0x00, 0x8C, 0xC8))
                    + shot("intro_who.png", "Lesson structure: who does what", 9.85, 4.72,
                           RGBColor(0x00, 0x8C, 0xC8)))
    model_link(sl, "students learn every stage before it is taught: Review to You Do.",
               "Enabling learning: set routines and expectations early.", y=6.63)
    click_reveal(sl, [step1, step2])
    set_fade(sl)


def bookwork_slide(prs):
    sl = header_slide(prs, "Setting out fluency work", [
        "SAY: The fluency half of each intro session teaches students how to set out their work, "
        "so every room does it the same way.",
        "SAY: Years 1-2 do all Number Fluency on mini whiteboards: draw it, write it, box the "
        "answer, then Write it... Chin it... Show me. Speedy Facts is 10 facts on the board. "
        "From the I Do on, they work in a blank scrapbook.",
        "CLICK 1: Years 3-6 use one fluency book split into 5 tabbed sections: Addition, "
        "Subtraction, Multiplication, Division and Speedy Number Facts. The teacher sets up the "
        "tabs; the first intro slide shows how. Margins, date and title, one digit in each box, "
        "rule off at the end. Years 5-6 put up to 2 digits a box in equations, 1 digit a box in "
        "algorithms.",
        "ANIMATION: 1 click.",
    ])
    chip(sl, 0.55, 2.12, 3.9, 0.48, "Years 1-2: mini whiteboards", RGBColor(0x8E, 0x7C, 0xC3), size=15)
    picture(sl, img("intro_y12_draw.png"), 0.55, 2.75, w=3.9)
    rich(sl, 0.55, 5.05, 3.9, 1.35, [[("Draw it, write it, box it, ", True), ("then Show me", False)],
                                     [("Speedy: ", True), ("10 facts on the board", False)],
                                     [("Scrapbook ", True), ("from the I Do onwards", False)]],
         size=13, space=4)

    def years36():
        out = [chip(sl, 4.75, 2.12, 8.1, 0.48, "Years 3-6: one fluency book, split into 5 sections",
                    NAVY, size=15)]
        for i, (label, colour) in enumerate(OPS):
            out.append(chip(sl, 4.75 + i * 1.64, 2.7, 1.54, 0.42, label.split("  ")[1], colour, size=12))
        for x, name, head, line in (
                (4.75, "intro_y34_box.png", "Years 3-4: ", "one digit in each box; margins, date, title; rule off"),
                (8.85, "intro_y56_box.png", "Years 5-6: ", "up to 2 digits a box in equations, 1 in algorithms")):
            out.append(picture(sl, img(name), x, 3.27, w=4.0))
            out.append(rich(sl, x, 5.6, 4.0, 0.8, [[(head, True), (line, False)]], size=13, space=0))
        return out

    step1 = capture(sl, years36)
    model_link(sl, "Fluency every day, set out the same way in every room.",
               "Enabling learning: clear routines for how work is set out and kept.", y=6.55)
    click_reveal(sl, [step1])
    set_fade(sl)


TODAY_STEPS = [
    ("Optional: the Review and the Scope & Sequence",
     "See what your team excels in and what could change. Is the fluency scope what your students "
     "should learn this year, in that order? Tell us any changes or skills to prioritise.",
     529, 632),
    ("Introduction to Slides & Fluency, in presenter view",
     "Does it suit what your students can do and how you run maths? Does the bookwork fit your "
     "idea? Do the icons and structure fit?",
     471, 525),
    ("DCE Model Example, in presenter view",
     "What needs changing? Name the slide or the part of the session. The more detail the better.",
     298, 352),
]


def today_slide(prs):
    sl = header_slide(prs, "Today: what your team will do", [
        "SAY: Everything is in your team's folder in Google Drive: DCE CATCH and VTLM Model 2027, "
        "then your team. The Review, the Years 3-4 Fluency Scope and Sequence, the Introduction to Slides & Fluency deck, the DCE Model "
        "Example week, a blank CATCH week template and the grid book tabs.",
        "CLICK 1 (optional): look at the Review to see what your team excels in and what could use "
        "changing, and look at the Scope & Sequence for Fluency. Is that what you want your students "
        "to learn this year, in that order? Give feedback on any changes or skills you want the "
        "scope to prioritise.",
        "CLICK 2: open the Fluency & Daily Review Introduction in presenter view. Does it suit what "
        "your students are able to do and how you want to run your maths lessons? Does the bookwork "
        "fit your idea? Do the icons and structure fit your idea?",
        "CLICK 3: open the DCE Model example in presenter view and give feedback on what needs "
        "changing. It helps if you name slides or parts of sessions. The more detail the better.",
        "ANIMATION: 3 clicks.",
    ])
    ix, iy, iw = 0.55, 2.62, 5.3
    k = iw / 898.0  # drive_folder.png is 898 x 634; row bounds are its pixel rows
    chip(sl, ix, 2.12, iw, 0.4, "Your team folder in Google Drive", NAVY, size=14)
    picture(sl, img("drive_folder.png"), ix, iy, w=iw)
    steps = []
    for i, (head, body, top, bottom) in enumerate(TODAY_STEPS):
        y = 2.12 + i * 1.45
        colour = MUTED if i == 0 else ORANGE

        def draw(i=i, head=head, body=body, top=top, bottom=bottom, y=y, colour=colour):
            ring = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, ix + 0.05, iy + top * k,
                             iw - 0.1, (bottom - top) * k)
            ring.fill.background()
            ring.line.color.rgb = colour
            ring.line.width = Pt(3.5)
            return [ring,
                    panel(sl, 6.15, y, 6.7, 1.33, SOFT),
                    chip(sl, 6.27, y + 0.12, 0.62, 0.62, str(i + 1), colour, size=20),
                    rich(sl, 7.02, y + 0.08, 5.7, 1.2, [[(head, True)], [(body, False)]],
                         size=12.5, space=3)]

        steps.append(capture(sl, draw))
    model_link(sl, "your feedback shapes the one model every area uses in 2027.",
               "Planning: teams plan together from shared evidence and the curriculum.", y=6.55)
    click_reveal(sl, steps)
    set_fade(sl)


def build():
    prs = Presentation(TEMPLATE)
    n_template = len(prs.slides)
    title_slide(prs)
    what_why_slide(prs)
    strengths_slide(prs)
    split_slide(prs)
    trends_slide(prs)
    sequence_slide(prs)
    progression_slide(prs)
    speedy_slide(prs)
    intro_slides_slide(prs)
    bookwork_slide(prs)
    today_slide(prs)
    set_fade(prs.slides[n_template])
    delete_slides(prs, range(1, n_template + 1))
    for p in check_bounds(prs):
        print("BOUNDS", p)
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, OUT_NAME)
    prs.save(out)
    print(out)


if __name__ == "__main__":
    build()
