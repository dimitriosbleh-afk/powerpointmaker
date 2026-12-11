"""
Term 4 Week 8, 2026 - Number: Worded Problems and Vertical Algorithms (Year 3/4).
This unit's own content: the curriculum table, the weekly overview, the topic
and resource names, the advance organiser and the Do Now.

Everything that is the same for every CATCH unit lives in _catch_frames.py and
is re-exported here so the session modules can import from one place.

Four sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief. Week 4 taught the column algorithms on their own; this week the
algorithm is the "Solve it" step inside one routine - Read it, Draw it (bar
model), Write it (number sentence), Solve it (columns or the division
bracket), Answer it (a sentence, checked against an estimate):

    Session 1  add or subtract? the whole or a part is missing   VC2M3N04,
               (part-part-whole bar, unknowns like 248 + box = 615) VC2M4N06,
                                                                  VC2M4N09,
                                                                  VC2M4A01
    Session 2  equal groups and times as many (2-digit x 1-digit) VC2M3N05,
                                                                  VC2M3N08,
                                                                  VC2M4N06
    Session 3  share or group (2-digit divided by 1-digit, no     VC2M3N08,
               remainder; division and multiplication sentences)  VC2M4N06,
                                                                  VC2M4A02
    Session 4  review and application: choose the operation,      VC2M4N09
               two-step problems, estimate to check

Level 2 (VC2M2N04-N06, VC2M2A03-A04) is the floor - Mild parts, enabling
scaffolds and every re-teach slide. Level 5 (VC2M5N02-N10, VC2M5A01-A02) is the
ceiling - the Extension slides and sheets only.
"""

from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, ROOT, built, link_overview, reteach, review_slide,
    vocab_card, vocab_title, you_do_extension, you_do_parts,
)
from _catch_lib import BLUE, CHALK, GREEN, add_shape, capture, textbox
import _wp_vis as WP


def hinge(prs, question, prompt, draw, misc_heading, misc_body, note_lines,
          **kw):
    """The shared hinge frame, with this unit's CLICK lines moved to the end of
    the notes so they sit next to the misconception click the frame appends -
    one block a teacher can find at a glance on the iPad."""
    clicks = [line for line in note_lines if line.startswith("CLICK ")]
    rest = [line for line in note_lines if not line.startswith("CLICK ")]
    tidy = []
    for line in rest:
        if line == "" and tidy and tidy[-1] == "":
            continue
        tidy.append(line)
    while tidy and tidy[-1] == "":
        tidy.pop()
    return F.hinge(prs, question, prompt, draw, misc_heading, misc_body,
                   tidy + [""] + clicks, **kw)

TERM_LINE = "Challenge     Week 8, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 4 - Number: Worded Problems"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Add or Subtract? Draw the Bar",
    2: "Equal Groups and Times as Many",
    3: "Share or Group? Divide",
    4: "Choose the Operation",
}


def resource_links(session):
    """The Explore slide links to that session's two printed sheets. There is
    no practice sheet this week: Your Turn runs off the slides and the grid
    book."""
    return ("Resources/Session %d Enabling Scaffold.pdf" % session,
            [("Extension", "Resources/Session %d Extension.pdf" % session),
             ("Answer Key", "Resources/Session %d Answer Key.pdf" % session)])


CURRICULUM = [
    ("Level 2", [
        "VC2M2N04: add and subtract one- and two-digit numbers, represent problems "
        "using number sentences and solve using part-part-whole reasoning and a "
        "variety of calculation strategies.",
        "VC2M2N06: use mathematical modelling to solve practical problems involving "
        "additive and multiplicative situations, including money transactions; "
        "represent situations and choose calculation strategies; interpret and "
        "communicate solutions in terms of the context.",
        "VC2M2N05: multiply and divide by one-digit numbers using repeated "
        "addition, equal grouping, arrays and partitioning to support a variety of "
        "calculation strategies.",
        "VC2M2A03: recall and demonstrate proficiency with multiplication facts for "
        "twos; extend and apply facts to develop the related division facts using "
        "doubling and halving.",
        "VC2M2A04: apply repetition in arithmetic operations, including "
        "multiplication as repeated addition and division as repeated subtraction.",
    ], [
        "I can draw a bar model for a story with 2-digit numbers.",
        "I can use an array or equal groups to multiply and share.",
        "I can say which operation a story needs.",
    ]),
    ("Level 3", [
        "VC2M3N04: add and subtract two- and three-digit numbers using place value "
        "to partition, rearrange and regroup numbers to assist in calculations "
        "without a calculator.",
        "VC2M3N05: multiply and divide one- and two-digit numbers, representing "
        "problems using number sentences, diagrams and arrays, and using a variety "
        "of calculation strategies.",
        "VC2M3N08: use mathematical modelling to solve practical problems involving "
        "additive and multiplicative situations, including financial contexts; "
        "formulate problems using number sentences and choose calculation "
        "strategies, using digital tools where appropriate; interpret and "
        "communicate solutions in terms of the situation.",
    ], [
        "I can tell if the whole or a part is missing.",
        "I can write a number sentence for a word problem.",
        "I can write a division and a multiplication sentence for one story.",
    ]),
    ("Level 4", [
        "VC2M4N06: develop efficient mental and written strategies and use "
        "appropriate digital tools for solving problems involving addition and "
        "subtraction, and multiplication and division where there is no "
        "remainder.",
        "VC2M4N09: use mathematical modelling to solve practical problems that "
        "involve additive and multiplicative situations, including financial "
        "contexts; formulate the problems using number sentences and choose "
        "efficient calculation strategies, using digital tools where appropriate; "
        "interpret and communicate solutions in terms of the situation.",
        "VC2M4A01: find unknown values in numerical equations involving addition "
        "and subtraction, using the properties of numbers and operations.",
        "VC2M4N05: solve problems involving multiplying or dividing natural numbers "
        "by multiples and powers of 10 without a calculator, using the "
        "multiplicative relationship between the place value of digits.",
        "VC2M4N10: follow and create algorithms involving a sequence of steps and "
        "decisions that use addition or multiplication to generate sets of "
        "numbers; identify and describe any emerging patterns.",
        "VC2M4A02: recall and demonstrate proficiency with multiplication facts up "
        "to 10 × 10 and related division facts, and explain the patterns in "
        "these; extend and apply facts to develop efficient mental and written "
        "strategies for computation with larger numbers without a calculator.",
    ], [
        "I can solve word problems in columns and answer in a sentence.",
        "I can find the missing number in 248 + □ = 615.",
        "I can solve a two-step problem and estimate to check.",
    ]),
    ("Level 5", [
        "VC2M5N09: use mathematical modelling to solve practical problems involving "
        "additive and multiplicative situations, including simple financial "
        "planning contexts; formulate the problems, choosing operations and "
        "efficient mental and written calculation strategies, and using digital "
        "tools where appropriate; interpret and communicate solutions in terms of "
        "the situation.",
        "VC2M5N08: check and explain the reasonableness of solutions to problems, "
        "including financial contexts using estimation strategies appropriate to "
        "the context.",
        "VC2M5N02: express natural numbers as products of their factors, recognise "
        "multiples and determine if one number is divisible by another.",
        "VC2M5N06: solve problems involving multiplication of larger numbers by "
        "one- or two-digit numbers, choosing efficient mental and written "
        "calculation strategies and using digital tools where appropriate; check "
        "the reasonableness of answers.",
        "VC2M5N07: solve problems involving division, choosing efficient mental and "
        "written strategies and using digital tools where appropriate; interpret "
        "any remainder according to the context and express results as a whole "
        "number, decimal or fraction.",
        "VC2M5N10: follow a mathematical algorithm involving branching and "
        "repetition (iteration); create and use algorithms involving a sequence "
        "of steps and decisions and digital tools to experiment with factors, "
        "multiples and divisibility; identify, interpret and describe emerging "
        "patterns.",
        "VC2M5A01: recognise and explain the connection between multiplication "
        "and division as inverse operations and use this to develop families of "
        "number facts.",
        "VC2M5A02: find unknown values in numerical equations involving "
        "multiplication and division using the properties of numbers and "
        "operations.",
    ], [
        "I can solve multi-step money problems.",
        "I can estimate to check an answer is reasonable.",
        "I can explain what a remainder means in the story.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW",
     "Shape: use 2D shapes to describe the faces of 3D objects",
     "Shape: recognise and name cubes, prisms, cylinders, pyramids, cones and "
     "spheres",
     "Maps: read a grid reference map of the showgrounds",
     "Maps: locate places on a park map using grid references"],
    ["FLUENCY (PLC)", "Rounding to the nearest 10", "Rounding to the nearest 100",
     "Rounding to the nearest 1000", "Mixed rounding"],
    ["LESSON FOCUS",
     "Add or subtract? Draw a bar, find what is missing, solve in columns",
     "Equal groups and times as many: multiply a 2-digit number in columns",
     "Share or group: divide in the division bracket, check by multiplying",
     "Review and apply: choose the operation, solve two-step problems"],
    ["RESOURCES", "Scaffold\nExtension\nAnswer Key", "Scaffold\nExtension\nAnswer Key",
     "Scaffold\nExtension\nAnswer Key", "Scaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about word problems.",
    "- Every problem gets the same five steps: read it, draw it, write it,",
    "  solve it, answer it.",
    "",
    "DO:",
    "- Whiteboards and grid books every session.",
    "- Session 2 and 3 need counters for arrays and sharing.",
    "",
    "TEACHER NOTES:",
    "Week 4 taught column addition, subtraction and multiplication on their",
    "own; the division bracket was met in Term 3 division fluency. This week the",
    "written method is step 4 of a word problem. The new learning is steps 2",
    "and 3: drawing the bar model and writing the number sentence.",
    "Say rename all week, never carry or borrow.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each problem.",
    "Every session has three sheets in the Resources folder: an Enabling",
    "Scaffold and an Extension (both two to a page) and an Answer Key. Your Turn",
    "runs off the slides and the grid book - there is no practice sheet to print.",
    "",
    "DECISION POINTS each session: Hinge 1 (before the We Do), Hinge 2 (before",
    "Your Turn) and the Exit Ticket (before the next session).",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, Levels 2 to 5,",
    "each listed once. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild parts, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: two-step money problems, estimating to check, the",
    "doubling and rounding tricks for multiplying, and remainders in context",
    "appear only on the Extension slides and sheets.",
    "VC2M4N05 (multiplying by 10) appears in the Session 2 Extension.",
    "VC2M4N10 is listed because it was briefed; no session is built on it.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week; only the lesson",
    "focus changes.",
    "Session 1 is the foundation: the part-part-whole bar, and whether the",
    "whole or a part is missing. Session 2 adds equal groups. Session 3 runs",
    "equal groups backwards - the hardest move of the week. Session 4 mixes all",
    "three, including two-step problems.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES, desc_size=7,
                       col_weights=[0.95, 0.75, 1.20, 1.35])
    F.overview_slide(prs, WEEKLY_OVERVIEW, 4, OVERVIEW_NOTES,
                     focus_row_height=1.25)


def session(prs, cfg):
    """Link the Explore slide to this session's sheets, use the rounding
    fluency, then run the shared assembler."""
    href, extra = resource_links(cfg["session"])
    return F.session(prs, dict(cfg, practice_href=href, explore_links=extra,
                               explore_label="Enabling Scaffold",
                               fluency_fn=WP.round_fluency))


# --------------------------------------------------------------------------------------
# Advance organiser and Do Now
# --------------------------------------------------------------------------------------

ORGANISER_STATES = {
    1: ["now", "next", "next"],
    2: ["done", "now", "next"],
    3: ["done", "done", "now"],
    4: ["done", "done", "done"],
}

TODAY = {
    1: "join or take away: is the whole or a part missing?",
    2: "equal groups and times as many: we multiply",
    3: "share or group: we divide",
    4: "choose the operation, and solve two-step problems",
}

CARDS = [
    ("Join or take away", "Session 1", "+   -"),
    ("Equal groups", "Session 2", "×"),
    ("Share or group", "Session 3", "÷"),
]


def _card_bar(sl, index, x, y, live):
    """The small bar picture on each organiser card."""
    w = 2.90
    if index == 0:
        parts = WP.ppw(sl, x, y, w, 83, 35, 48, hide="whole" if live else None,
                       h=0.40, size=16)
        return WP.ppw_shapes(parts)
    if index == 1:
        return WP.bar_shapes(WP.group_bar(sl, x, y, w, 4, 16, 64,
                                          hide="total" if live else None, h=0.40,
                                          size=16))
    return WP.bar_shapes(WP.group_bar(sl, x, y, w, 4, 18, 72,
                                      hide="each" if live else None, h=0.40,
                                      size=16))


def organiser_cards(sl, states, y=2.05, h=3.55):
    out = []
    for index, ((title, when, ops), state) in enumerate(zip(CARDS, states)):
        x = 0.70 + index * 4.07
        before = set(s.shape_id for s in sl.shapes)
        live = state != "next"
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 3.80, h)
        box.fill.solid()
        box.fill.fore_color.rgb = WP.PALE_BLUE if live else WP.RGBColor(0xEE, 0xEE,
                                                                        0xEE)
        box.line.color.rgb = BLUE if state == "now" else WP.GREY
        box.line.width = Pt(3.0 if state == "now" else 1.25)
        textbox(sl, x + 0.10, y + 0.08, 3.60, 0.44, title, size=21, bold=True,
                color=CHALK if live else WP.GREY, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.10, y + 0.56, 3.60, 0.60, ops, size=32, bold=True,
                color=BLUE if live else WP.GREY, align=PP_ALIGN.CENTER)
        _card_bar(sl, index, x + 0.45, y + 1.35, live)
        tag = {"done": "Done", "now": "Today", "next": "Coming: " + when}[state]
        textbox(sl, x + 0.10, y + h - 0.50, 3.60, 0.40, tag, size=16, bold=True,
                color={"done": GREEN, "now": BLUE, "next": WP.GREY}[state],
                align=PP_ALIGN.CENTER)
        out.append([s for s in sl.shapes if s.shape_id not in before])
    return out


def organiser(prs, session):
    def draw(sl):
        return [
            [s for card in organiser_cards(sl, ORGANISER_STATES[session]) for s in card],
            capture(sl, lambda: WP.routine_strip(sl, 0.70, 5.90, 11.94)),
        ]

    return built(
        prs, "Our Week: Three Kinds of Word Problem", "teacher", draw,
        [
            "SAY:",
            ("- This week we solve three kinds of word problem." if session < 4 else
             "- This week we solved three kinds of word problem."),
            ("- Today is the card with the blue border: %s" % TODAY[session]
             if session < 4 else
             "- Every card is done. Today we %s." % TODAY[session]),
            "- Whatever the problem, we use the same five steps.",
            "- Read them with me. Everyone, together, on three: read it, draw it,",
            "  write it, solve it, answer it.",
            "",
            "DO:",
            "- Choral read the five steps. Point back to them in the I Do, the",
            "  We Do and Your Turn.",
            "",
            ("CLICK 1 - the three kinds of problem, today's one highlighted."
             if session < 4 else "CLICK 1 - the three kinds of problem, all done."),
            "CLICK 2 - the five steps we use every time.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
            "The bar on each card is the picture students draw at step 2.",
        ],
        prompt=("Three kinds of word problem. Today is the blue one."
                if session < 4 else "Three kinds of word problem. Which one is it?"),
    )


def do_now(prs, title, questions, note_lines):
    """A short retrieval check on this week's earlier sessions, after the Daily
    Review, so the week's own content is spaced as well."""
    sl = review_slide(prs, "Do Now: " + title,
                      "From earlier this week. Answer on your whiteboard.",
                      questions, ["OPTIONAL: skip this Do Now if the Daily Review ran "
                                  "past 5 minutes.", ""] + note_lines,
                      question_size=20, answer_size=21)
    F.optional_icon(sl, 10.80, 0.18, 1.05)
    textbox(sl, 0.60, 4.70, 12.20, 0.44, "Every word problem:", size=18, bold=True,
            color=CHALK)
    WP.routine_strip(sl, 0.60, 5.20, 12.20)
    return sl



# --------------------------------------------------------------------------------------
# Daily Review on a grid map (Sessions 3 and 4)
# --------------------------------------------------------------------------------------

def map_review(prs, key, title, prompt, questions, note_lines, cell=0.78):
    """A grid map on the left, four questions on the right. Each click reveals
    one answer and rings its cell on the map.

    questions: (question, answer, grid reference to ring). The answers are
    checked against _map_data.json by the caller with M.at / M.ref / M.walk.
    """
    import _map_vis as M

    def draw(sl):
        d = M.grid_map(sl, key, 1.55, 2.55, cell, compass=None)
        # Top-left corner, clear of the row numbers and the slide edge.
        M.compass_rose(sl, 0.62, 2.40, r=0.20, size=11, gap=0.10)
        steps = []
        for i, (q, a, grid_ref) in enumerate(questions):
            y = 2.15 + i * 1.18
            F.V.panel(sl, 6.45, y, 6.35, 1.06)
            textbox(sl, 6.60, y + 0.06, 6.10, 0.46, "%d.  %s" % (i + 1, q), size=19,
                    bold=True, color=CHALK)
            steps.append(capture(sl, lambda y=y, a=a, g=grid_ref: [
                textbox(sl, 6.95, y + 0.54, 5.70, 0.44, a, size=20, bold=True,
                        color=GREEN),
                M.cell_ring(sl, d, *M.cell_of(g))]))
        return steps

    return built(prs, title, "whiteboard", draw, note_lines, prompt=prompt,
                 prompt_size=18)
