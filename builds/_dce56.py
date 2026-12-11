"""
DCE MODEL EXAMPLE - Grade 5/6, Term 4 Week 6: Fractions, Decimals and
Percentages. Shared pieces for `_dce56_s1` .. `_dce56_s5b`.

The Grade 5/6 planner the team supplied mixed a Statistics session with three
lessons of a fractions, decimals and percentages week on a different template.
This rebuilds that week as one CATCH week in the DCE learning model order:

    1  fractions as decimals          fluency: addition (4 and 5 digits)
    2  percentages: three names       fluency: subtraction (4 and 5 digits)
    3  compare and order              fluency: multiplication (2 x 2 digits)
    4  percentage of an amount        fluency: division (remainders)
    5  the Friday option Challenging Task (open sale day problems)
       fluency: Speedy Number Facts (Week 6 is even: multiplication facts)

Levels: Level 4 is the floor, Levels 5 and 6 the core (a 5/6 class), and
VC2M6N09 (modelling with percentages in financial contexts) the Extension
ceiling - the Level 7 wording could not be retrieved to quote.

The generic frames (hinge, review, vocab, notes) are shared with Grade 2.
"""

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Pt

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce2 as G
from _catch_lib import (BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape,
                        capture, textbox)

# The generic frames, re-exported so the session modules import one place.
built = G.built
hinge = G.hinge
reteach = G.reteach
review = G.review
do_now = G.do_now
vocab = G.vocab
story_card = G.story_card
step_line = G.step_line
grid_rows = G.grid_rows
op_chip = G.op_chip
exit_notes = G.exit_notes
li_notes = G.li_notes
reflect_notes = G.reflect_notes
summarise = G.summarise
PURPLE, TEAL, GREY, PALE_BLUE = G.PURPLE, G.TEAL, G.GREY, G.PALE_BLUE
GREEN_BAND = G.GREEN_BAND

TERM_LINE = "Discovery     Week 6, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 5 - Fractions, Decimals and %"

CURRICULUM = [
    ("Level 4 (floor)", [
        "recognise and extend the application of place value to tenths and "
        "hundredths and use the conventions of decimal notation to name and "
        "represent decimals (VC2M4N01)",
        "count by multiples of quarters, halves and thirds, including mixed "
        "numerals; locate and represent these fractions as numbers on number lines "
        "(VC2M4N04)",
    ], [
        "I can show tenths and hundredths on a bar or a grid.",
        "I can place halves and quarters on a number line.",
    ]),
    ("Level 5 (core)", [
        "interpret, compare and order numbers with more than 2 decimal places, "
        "including numbers greater than one, using place value understanding; "
        "represent these on a number line (VC2M5N01)",
        "compare and order common unit fractions with the same and related "
        "denominators, including mixed numerals, applying knowledge of factors and "
        "multiples; represent these fractions on a number line (VC2M5N03)",
        "recognise that 100% represents the complete whole and use percentages to "
        "describe, represent and compare relative size; connect familiar "
        "percentages to their decimal and fraction equivalents (VC2M5N04)",
    ], [
        "I can write tenths, hundredths and thousandths as decimals.",
        "I can show one amount as a fraction, a decimal and a percentage.",
        "I can compare and order fractions, decimals and percentages.",
    ]),
    ("Level 6 (core)", [
        "apply knowledge of equivalence to compare, order and represent common "
        "fractions, including halves, thirds and quarters, on the same number line "
        "and justify their order (VC2M6N03)",
        "solve problems that require finding a familiar fraction, decimal or "
        "percentage of a quantity, including percentage discounts, choosing "
        "efficient calculation strategies and using digital tools where "
        "appropriate (VC2M6N07)",
    ], [
        "I can rename fractions to compare and order them.",
        "I can find a percentage of an amount, including a discount.",
    ]),
    ("Extension: Level 6 modelling", [
        "use mathematical modelling to solve practical problems involving rational "
        "numbers and percentages, including financial contexts; formulate problems, "
        "choosing operations and efficient calculation strategies, and using "
        "digital tools where appropriate; interpret and communicate solutions in "
        "terms of the situation, justifying the choices made (VC2M6N09)",
    ], [
        "I can plan with discounts and budgets and justify my choice.",
    ]),
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week. Level 4 is the",
    "floor (Enabler, Enabling Scaffolds, re-teach slides). Levels 5 and 6 are",
    "the core for a 5/6 class. VC2M6N09 (financial modelling) is the ceiling.",
    "Level 7 would be the true level above for Year 6; its wording could not",
    "be retrieved to quote, so the Extension column is labelled honestly as",
    "Level 6 modelling. Add the Level 7 descriptor once checked against VCAA.",
    "CHECK THE WORDING: the Level 5 and 6 descriptors were assembled from VCAA",
    "site extracts, not copied from a downloaded document. Compare each one",
    "with the VCAA Mathematics Version 2.0 curriculum before printing.",
    "The fluency (column addition and subtraction, 2-digit multiplication,",
    "division with remainders) traces to VC2M5N06 and VC2M5N07.",
]

SHEETS = {n: "Scaffold\nExtension\nAnswer Key" for n in range(1, 5)}
SHEETS[2] = "Scaffold\nCore Template\nExtension\nAnswer Key"
SHEETS[5] = ("Opt 1: Scaffold, Core Template, Game Cards, Extension, Answer Key\n"
             "Opt 2: Scaffold, Game Cards, Extension, Answer Key")

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4", "Session 5"],
    ["DAILY REVIEW",
     "Coordinates: describe the move",
     "Angles: complementary and supplementary",
     "Area of rectangles and composite shapes",
     "Chance as a fraction and a percentage",
     "Perimeter and area"],
    ["FLUENCY (fixed)",
     "Addition: 4 and 5 digits, renaming",
     "Subtraction: 4 and 5 digits, renaming",
     "Multiplication: 2-digit x 2-digit",
     "Division: short division, remainders",
     "Speedy Number Facts (timed, 30): x facts"],
    ["LESSON FOCUS",
     "Fractions as decimals: tenths, hundredths, thousandths",
     "Percentages: three names for one amount",
     "Compare and order fractions, decimals and percentages",
     "Percentage of an amount and discounts",
     "Challenging task: open sale day problems"],
    ["RESOURCES"] + [SHEETS[n] for n in range(1, 6)],
]

TITLE_NOTES = [
    "SAY:",
    "- Five sessions this week: fractions, decimals and percentages - three ways",
    "  to name part of a whole.",
    "",
    "DO:",
    "- Whiteboards and grid books every session.",
    "",
    "TEACHER NOTES:",
    "DCE MODEL EXAMPLE: the Grade 5/6 fractions, decimals and percentages week",
    "rebuilt on the CATCH template. The supplied planner's Statistics lesson",
    "(reading graphs, conclusions) belongs to the Statistics week, so it is not",
    "repeated here; chance appears in the Session 4 Daily Review.",
    "Every session runs Review, Fluency, Launch 'I Do',",
    "Hinge, Explore 'We Do', Hinge, Summarise 'You Do' - hidden slide 4.",
    "Session 5 is the Friday option Challenging Task: open sale day problems",
    "with more than one answer.",
    "Fluency is fixed by session: addition, subtraction, multiplication,",
    "division, then timed Speedy Number Facts (Week 6 is even: x facts).",
    "Your Turn runs off one slide and the grid book. Every session has an",
    "Enabling Scaffold, an Extension and an Answer Key; Session 2 and Session",
    "5 add a Core Template (the hundred-grid and three-names frame).",
    "",
    "DECISION POINTS each session: Hinge 1, Hinge 2 and the Exit Ticket.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump to that lesson.",
    "Session 1 renames fractions as decimals. Session 2 adds the third name,",
    "percent. Session 3 compares and orders all three. Session 4 finds a",
    "percentage of an amount. Session 5 applies the week to a sale.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES, desc_size=7,
                       col_weights=[0.95, 1.30, 1.15, 1.00])
    F.overview_slide(prs, WEEKLY_OVERVIEW, 5, OVERVIEW_NOTES,
                     focus_row_height=1.25)


CORE_TEMPLATE = {2, 5}


def resource_links(key):
    if key == "5b":
        base = "Resources/Session 5 Games Day %s.pdf"
        return (base % "Enabling Scaffold",
                [("Game Cards", base % "Game Cards"),
                 ("Extension", base % "Extension"),
                 ("Answer Key", base % "Answer Key")])
    base = "Resources/Session %d %%s.pdf" % key
    extra = []
    if key in CORE_TEMPLATE:
        extra.append(("Core Template", base % "Core Template"))
    extra += [("Extension", base % "Extension"), ("Answer Key", base % "Answer Key")]
    return base % "Enabling Scaffold", extra


def explore_notes(key):
    lines = [
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off one slide and the grid book. Printing is optional.",
        "- Enabling Scaffold (two to a page): the Enabler questions with the bars",
        "  and grids drawn; it ends on a Core-style question.",
    ]
    if key in CORE_TEMPLATE:
        lines += ["- Core Template: hundred grids and the fraction / decimal /",
                  "  percent frame (no questions - they stay on the slide)."]
    if key == "5b":
        lines += ["- Game Cards: print and cut one set per group for the rotation."]
    lines += ["- Extension (two to a page) for early finishers. Click the links",
              "  to open them."]
    return lines


# The scope-and-sequence row each session's fluency teaches: its skill is the
# divider text and the title in the example book.
FLUENCY_ROWS = {1: "Y56-T1W2-S1", 2: "Y56-T1W2-S2", 3: "Y56-T1W2-S3", 4: "Y56-T1W2-S4",
                5: "Y56-T2W6-S5"}
FLUENCY_TITLES = {1: "Addition 4-digit", 2: "Subtraction 4-digit",
                  3: "Long Multiplication", 4: "Division with Remainders",
                  5: "Speedy Facts"}


def session(prs, cfg):
    key = cfg["resource_key"]
    href, extra = resource_links(key)
    return F.session_dce(prs, dict(
        cfg, practice_href=href, explore_links=extra,
        fluency_row=FLUENCY_ROWS[cfg["session"]],
        fluency_title=FLUENCY_TITLES[cfg["session"]],
        explore_label="Enabling Scaffold", explore_notes=explore_notes(key)))


# --------------------------------------------------------------------------------------
# Our Week
# --------------------------------------------------------------------------------------

CARDS = ["Fractions as decimals", "Percentages", "Compare and order",
         "Percent of an amount", "Apply and play"]
QUESTIONS = ["What is the whole?", "Out of how many?", "Rename it.",
             "Compare or calculate.", "Does it make sense?"]
TODAY = {
    1: "write fractions as decimals",
    2: "name one amount three ways: fraction, decimal, percent",
    3: "compare and order fractions, decimals and percentages",
    4: "find a percentage of an amount",
    5: "use everything at a sale - and play games",
}


def _card_picture(sl, index, x, y):
    if index == 0:
        return PV.tenths_bar(sl, x, y + 0.30, 1.80, 0.40, 3)
    if index == 1:
        return PV.hundredths_grid(sl, x + 0.45, y, 0.95, shaded_tenths=3,
                                  shaded_hundredths=5)
    if index == 2:
        parts = PV.number_line(sl, x, y + 0.45, 1.80, 0, 1, 0.5,
                               labels=["0", "", "1"], label_size=10)
        return parts["axis"] + parts["marks"]
    if index == 3:
        return [textbox(sl, x - 0.10, y + 0.20, 2.00, 0.60, "10% of 50", size=18,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER)]
    return (G.op_chip(sl, x + 0.20, y + 0.20, "%", 0.70, fill=ORANGE)
            + G.op_chip(sl, x + 1.00, y + 0.20, "$", 0.70, fill=GREEN_BAND))


def organiser(prs, session_no, today=None):
    today = today or TODAY[session_no]

    def draw(sl):
        def cards():
            made = []
            for index, title in enumerate(CARDS):
                number = index + 1
                state = ("done" if number < session_no else
                         "now" if number == session_no else "next")
                x = 0.55 + index * 2.48
                box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.05, 2.30, 3.55)
                box.fill.solid()
                box.fill.fore_color.rgb = (PALE_BLUE if state != "next"
                                           else RGBColor(0xEE, 0xEE, 0xEE))
                box.line.color.rgb = BLUE if state == "now" else GREY
                box.line.width = Pt(3.0 if state == "now" else 1.25)
                made.append(box)
                made.append(textbox(sl, x + 0.06, 2.15, 2.18, 0.70, title, size=17,
                                    bold=True, color=CHALK if state != "next" else GREY,
                                    align=PP_ALIGN.CENTER))
                made += _card_picture(sl, index, x + 0.25, 3.05)
                tag = {"done": "Done", "now": "Today",
                       "next": "Session %d" % number}[state]
                made.append(textbox(sl, x + 0.06, 5.10, 2.18, 0.40, tag, size=16,
                                    bold=True, color={"done": GREEN, "now": BLUE,
                                                      "next": GREY}[state],
                                    align=PP_ALIGN.CENTER))
            return made

        def strip():
            gap, w, y, h = 0.12, 12.20, 5.90, 0.58
            chip_w = (w - gap * 4) / 5.0
            made = []
            for i, text in enumerate(QUESTIONS):
                cx = 0.55 + i * (chip_w + gap)
                box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx, y, chip_w, h)
                box.fill.solid()
                box.fill.fore_color.rgb = G.Q_FILL[i]
                box.line.fill.background()
                made += [box, textbox(sl, cx + 0.04, y, chip_w - 0.08, h, text,
                                      size=16, bold=True, color=WHITE,
                                      align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]
            return made

        return [capture(sl, cards), capture(sl, strip)]

    return built(
        prs, "Our Week: Fractions, Decimals and Percentages", "teacher", draw,
        [
            "SAY:",
            "- This week: three names for part of a whole.",
            "- Today is the card with the blue border: %s." % today,
            "- Every time, we ask the same five questions.",
            "- Read them with me. Everyone, together, on three.",
            "",
            "DO:",
            "- Choral read the five questions. Point back to them in the I Do, the",
            "  We Do and Your Turn.",
            "",
            "CLICK 1 - the five sessions, today's one highlighted.",
            "CLICK 2 - the five questions we ask every time.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning).",
        ],
        prompt="Five sessions this week. Today is the blue one.")


# --------------------------------------------------------------------------------------
# Small drawing helpers
# --------------------------------------------------------------------------------------

def big_text(sl, x, y, w, text, size=30, color=BLACK, h=0.70, align=PP_ALIGN.CENTER):
    return textbox(sl, x, y, w, h, text, size=size, bold=True, color=color,
                   align=align, anchor=MSO_ANCHOR.MIDDLE)


def three_names(sl, x, y, w, frac, dec, pct, hide=(), size=28, h=0.80):
    """Three linked boxes: fraction = decimal = percent. Returns (base, late)
    where late[name] holds the shapes of a hidden box's answer."""
    base, late = [], {}
    bw = (w - 2 * 0.60) / 3.0
    for i, (name, text) in enumerate((("fraction", frac), ("decimal", dec),
                                      ("percent", pct))):
        bx = x + i * (bw + 0.60)
        box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, bx, y, bw, h)
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = (TEAL, ORANGE, PURPLE)[i]
        box.line.width = Pt(2.5)
        base.append(box)
        base.append(textbox(sl, bx, y - 0.34, bw, 0.32, name, size=14, bold=True,
                            color=(TEAL, ORANGE, PURPLE)[i], align=PP_ALIGN.CENTER))
        shape = textbox(sl, bx, y, bw, h, text, size=size, bold=True,
                        color=GREEN if name in hide else BLACK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE)
        if name in hide:
            late[name] = [shape]
        else:
            base.append(shape)
        if i < 2:
            base.append(textbox(sl, bx + bw, y, 0.60, h, "=", size=size, bold=True,
                                color=CHALK, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE))
    return base, late


def line01(sl, x, y, w, lo=0.0, hi=1.0, step=0.1, labels=None, size=15):
    parts = PV.number_line(sl, x, y, w, lo, hi, step, labels=labels, decimals=1,
                           label_size=size)
    return parts["axis"] + parts["marks"]


def pointer(sl, x, w, y, lo, hi, value, label, color=RED):
    return PV.line_pointer(sl, x, w, y, lo, hi, value, label=label, color=color)


# --------------------------------------------------------------------------------------
# Fluency
# --------------------------------------------------------------------------------------

def quick_facts_fn(prs, focus, model, turn, practice):
    F.quick_facts_fluency(prs, focus, **model)
